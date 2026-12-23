"""Excel 모델과 별도로 작성한 LBO 계산. 같은 입력(data/assumptions.json, data/raw/financials.json)을 읽지만 수식은 공유하지 않는다. 단위: 억원"""
from __future__ import annotations
import copy
import json
from dataclasses import dataclass
from datetime import date
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
REG = ["국내", "아시아", "유럽", "미국", "기타"]
GK = ["g_dom", "g_asia", "g_eu", "g_us", "g_oth"]


def load():
    A = json.loads((ROOT / "data/assumptions.json").read_text(encoding="utf-8"))
    F = json.loads((ROOT / "data/raw/financials.json").read_text(encoding="utf-8"))
    return A, F


def ltm(F, tab, key, scale=1e8):
    t = F[tab]
    c = t["cols"]
    return (t[key][c.index("2025")] + t[key][c.index("9M26")] - t[key][c.index("9M25")]) / scale


def driver(A, k, s):
    """시나리오 s의 입력. 정의되지 않은 시나리오는 기본값을 쓰고, 6~10번은 기본값에 변화폭을 더한다."""
    d = A["drivers"][k]
    x = list(d.get(str(s)) or d["1"])
    dl = A["deltas"].get(str(s), {})
    if k in GK and "growth" in dl:
        x = [v + dl["growth"] for v in x]
    if k == "mat" and "mat" in dl:
        x = [v + dl["mat"] for v in x]
    if k == "wage" and "wage" in dl:
        x = [v + dl["wage"] for v in x]
    if k in ("cx_m", "cx_g") and "capex" in dl:
        x = [v * (1 + dl["capex"]) for v in x]
    if k == "ar" and "ar" in dl:
        x = [v + dl["ar"] for v in x]
    if s == 5:
        v = A["vcp"]
        if k == "m_adj":
            x = [a + b + c for a, b, c in zip(x, v["freight"], v["proc"])]
        if k == "ar":
            x = [a + b for a, b in zip(x, v["ar_days"])]
    return x


@dataclass
class Ops:
    rev: list; ebitda: list; da: list; capex: list; dnwc: list; stub: dict; reg: list


def operate(A, F, s=1):
    o = A["ops"]
    rev0 = [ltm(F, "region", r, 1e5) for r in REG]
    R0 = sum(rev0)
    nat = {k: ltm(F, "nature", k, 1e5) for k in ["급여", "소모품비", "외주가공비", "운반보관비", "지급수수료"]}
    ratios = sum(nat[k] / R0 for k in ["소모품비", "외주가공비", "운반보관비", "지급수수료"]) + o["warranty"] + o["lt_other_ratio"]
    g = [driver(A, k, s) for k in GK]
    mat, adj, wage, ar = (driver(A, k, s) for k in ("mat", "m_adj", "wage", "ar"))
    cxm, cxg = driver(A, "cx_m", s), driver(A, "cx_g", s)
    vc = A["vcp"]["cost"] if s == 5 else [0] * 8
    prev, R, lab, rev, eb, regs = rev0, R0, nat["급여"], [], [], []
    for t in range(8):
        cur = [p * (1 + g[i][t]) for i, p in enumerate(prev)]
        Rn = sum(cur)
        lab = lab * (1 + wage[t] + o["labor_elastic"] * (Rn / R - 1))
        rev.append(Rn); regs.append(cur)
        eb.append(Rn * (1 - mat[t] - ratios + adj[t]) - lab - vc[t])
        prev, R = cur, Rn
    # 상각: 기존 상각대상 순장부가액 × 연차별 비율 + 신규 투자 정액상각(투자 첫해 절반)
    B = {k: v[-1] / 1e8 for k, v in F["bs"].items() if isinstance(v, list) and k != "cols"}
    land = F["misc"]["land_book"] / 1e8
    base = B["ppe"] - land + B["intang"]
    roud = ltm(F, "da", "rou")
    capex = [cxm[t] + cxg[t] + o["int_capex"] for t in range(8)]
    L = o["new_life"]
    # t=0은 9개월(2026.10~2027.6)
    cx = [capex[0] * .75] + capex[1:]
    da = []
    for t in range(8):
        new = cx[t] / L / 2 * (.75 if t == 0 else 1) + sum(cx[k] / L for k in range(t))
        da.append(base * A["existing_dep"][t] + new + roud * (.75 if t == 0 else 1))
    # 운전자본
    q3 = F["is"]
    R3 = q3["revenue"][-1] / 1e8
    E3 = (q3["op"][-1] + F["da"]["total"][-1]) / 1e8
    cogs0 = ltm(F, "is", "cogs"); sga0 = ltm(F, "is", "sga")
    idays, pdays = B["inv"] / cogs0 * 365, B["ap"] / cogs0 * 365
    # 연환산 상각비: 종결 LTM = 3Q26 실적 + 9개월 추정
    da_ltm = [da[0] + F["da"]["total"][-1] / 1e8] + da[1:]
    cogs = [rev[t] - eb[t] + da_ltm[t] - rev[t] * sga0 / R0 for t in range(8)]
    nwc = [rev[t] * ar[t] / 365 + cogs[t] * (idays - pdays) / 365 for t in range(8)]
    n0 = B["ar"] + B["inv"] - B["ap"]
    dn = [nwc[0] - n0] + [nwc[t] - nwc[t - 1] for t in range(1, 8)]
    # 종결 전 9개월 영업현금 (배당과 대여금 회수 전)
    M = F["misc"]
    e9 = eb[0] - E3
    cash0 = B["cash"] + (M["st_deposit"] - M["restricted"]) / 1e8
    inc = cash0 * o["cash_yield"] * .75
    tax9 = max(0, e9 - da[0] + inc) * o["tax"]
    lease9 = roud * .75
    int9 = B["debt"] * M["debt_rate"] * .75
    flow9 = e9 + inc - tax9 - cx[0] - dn[0] - lease9 - int9
    stub = dict(flow=flow9, e9=e9, tax=tax9, cash0=cash0, div=-ltm(F, "cf", "dividend"))
    return Ops(rev, eb, da_ltm, cx, dn, stub, regs)


def base_items(A, F):
    M, S = F["misc"], F["separate_3q26"]
    B = {k: v[-1] / 1e8 for k, v in F["bs"].items() if isinstance(v, list) and k != "cols"}
    dbl = M["net_dbl"] / 1e8 * (1 - A["ops"]["tax"])
    dep = (M["st_deposit"] - M["restricted"]) / 1e8
    return dict(shares=M["shares"] / 1e8, ltm=ltm(F, "is", "op") + ltm(F, "da", "total"), nc26=B["cash"] + dep - B["debt"] - B["lease_l"] - dbl,
                dom0=S["cash"] / 1e8, for0=B["cash"] - S["cash"] / 1e8 + dep, min_dom=(S["cogs_9m"] + S["sga_9m"]) / 9 / 1e8 * A["ops"]["dom_months"],
                refi=B["debt"], lease=B["lease_l"], dbl=dbl, rou=ltm(F, "da", "rou"), dy=M["loan_dy"] / 1e8, dya=M["loan_dya"] / 1e8, stake=B["assoc"])


def closing(A, K, P, acc, rec_dya=None):
    """종결 시점 국내, 해외 현금과 순현금"""
    C, a = A["cash"], A["affil"]
    _, aE, aD, aF, aX, sh = C["cases"][acc - 1]
    rec = a["rec_dya"] if rec_dya is None else rec_dya
    fl = P.stub["flow"]
    for9 = (1 - C["dom_share"]) * fl
    up9 = aF * max(0, for9)
    dom = K["dom0"] + C["dom_share"] * fl + up9 * (1 - C["wht"]) + a["rec_dy"] * K["dy"] + rec * K["dya"] - P.stub["div"]
    fgn = K["for0"] + for9 - up9
    return dom, fgn, dom + fgn - K["refi"] - K["lease"] - K["dbl"]


def lbo(A, F, s=None, price=None, debt=None, rate=None, exit_mult=None, hold=None, shock=0.0, acc=None, rec_dya=None, emb_dya=None, v_dya=None, v_stake=None, lend=None, fxd=None, mrec=None, ops=None):
    D, d, o, C, a = A["deal"], A["debt"], A["ops"], A["cash"], A["affil"]
    df = lambda v, k: a[k] if v is None else v
    s, acc = s or D["scenario"], acc or C["case"]
    rec_dya, emb_dya, v_dya, v_stake, lend = df(rec_dya, "rec_dya"), df(emb_dya, "emb_dya"), df(v_dya, "v_dya"), df(v_stake, "v_stake"), df(lend, "lend")
    fxd, mrec = C["fx_disc"] if fxd is None else fxd, C["min_rec"] if mrec is None else mrec
    P, K = ops or operate(A, F, s), base_items(A, F)
    _, aE, aD, aF, aX, shs = C["cases"][acc - 1]
    w, sd, tau, cy = C["wht"], C["dom_share"], o["tax"], o["cash_yield"]
    price = D["offer"] if price is None else price
    N = D["hold"] if hold is None else hold
    dom, fgn, ncc = closing(A, K, P, acc, rec_dya)
    head = price * K["shares"]                                   # 고정 지분대금
    pay = head + (ncc - K["nc26"] if D["price_type"] == 2 else 0)  # 2: 종결 순현금 조정 방식
    debt = min(d["leverage"] * K["ltm"], d["ltv_cap"] * pay) if debt is None else debt
    rate = d["cd"] + d["spread"] if rate is None else rate
    xm = D["exit_mult"] if exit_mult is None else exit_mult
    lim0 = d["rcf_limit"] if debt > 0 else 0
    ffee = d["fin_fee"] * (debt + lim0)
    equity = pay * (1 + D["deal_fee"]) + K["refi"] + ffee - debt
    # 종결 후 재원 구분: U 상환에 쓸 수 있는 현금, L 국내에 묶인 현금(최소현금 포함), X 해외 현금
    ex = dom - K["min_dom"]
    ux = aX * fgn
    U = aE * max(0, ex) + min(0, ex) + ux * (1 - w)
    L, X = K["min_dom"] + (1 - aE) * max(0, ex), fgn - ux
    tl, rcf, rows = debt, 0.0, []
    for t in range(1, 8):
        E = P.ebitda[t] * (1 - shock)
        owed = tl + rcf > 1e-6
        lim = lim0 if t < d["maturity"] else 0                   # 만기 연도에는 인출할 수 없고 전액 상환
        fee = (lim0 - rcf) * d["rcf_undrawn"] if t <= d["maturity"] else 0
        intr = tl * rate + rcf * (d["cd"] + d["rcf_spread"]) + fee
        inc_d, inc_x = (U + L) * cy, X * cy
        am = ffee / d["maturity"] if t <= d["maturity"] else 0
        tax0 = max(0, E - P.da[t] + inc_d + inc_x) * tau
        tax = max(0, E - P.da[t] + inc_d + inc_x - (intr + am if t >= shs else 0)) * tau
        op0 = E - tax0 - P.capex[t] - P.dnwc[t] - K["rou"]
        cd_ = sd * op0 + inc_d + tax0 - tax - lend
        cx_ = (1 - sd) * op0 + inc_x
        up = aF * max(0, cx_)
        wht = w * up
        gap = max(0, -(X + cx_ - up))
        X = max(0, X + cx_ - up)
        keep = (1 - aD) * max(0, cd_)
        L += keep
        flow = cd_ - keep + up - wht - gap                       # 상환에 쓸 수 있는 현금흐름
        mand = min(tl, tl if t == d["maturity"] else d["amort"][t - 1] * debt)
        av = U + flow - intr - mand
        need = max(0, -av) + (max(0, rcf - max(0, av)) if t == d["maturity"] else 0)
        draw = min(max(0, lim - rcf), max(0, -av))
        rr = rcf if t == d["maturity"] else min(rcf, max(0, av))
        cure = need - draw
        sw = min(tl - mand, d["sweep"] * max(0, av - rr))
        U = av + draw + cure - rr - sw
        tl, rcf = tl - mand - sw, rcf + draw - rr
        net = tl + rcf - U - L
        rows.append(dict(t=t, ebitda=E, tax=tax, flow=flow, up=up, wht=wht, int=intr, mand=mand, sweep=sw, draw=draw, cure=cure, tl=tl, rcf=rcf, U=U, L=L, X=X, cash=U + L + X,
                         dscr=flow / (intr + mand) if owed else None, icr=E / intr if owed else None, gross=(tl + rcf) / E if E > 0 else (99 if tl + rcf > 1e-6 else 0), net=net / E if E > 0 else (99 if net > 0 else 0)))
    x, c = rows[N - 1], A["cov"]
    exev = x["ebitda"] * xm
    adj = -a["emb_dy"] * a["rec_dy"] * K["dy"] - emb_dya * rec_dya * K["dya"]
    side = v_dya * (1 - rec_dya) * K["dya"] + v_stake * K["stake"]
    cost = max(0, exev + adj) * D["exit_cost"]
    raw = exev + adj - cost + x["U"] + x["L"] - (1 - mrec) * K["min_dom"] + x["X"] * (1 - w) * (1 - fxd) - x["tl"] - x["rcf"] - K["lease"] - K["dbl"] + side
    exit_eq = max(0, raw)
    cl = date.fromisoformat(A["dates"]["closing"])
    days = (date(cl.year + N, cl.month, cl.day) - cl).days
    cure = sum(r["cure"] for r in rows[:N])
    br = [r["t"] for r in rows[:N] if (r["dscr"] is not None and (r["dscr"] < c["dscr"] or r["icr"] < c["icr"])) or r["gross"] > c["gross_lev"] or r["net"] > c["net_lev"]]
    ds = [r["dscr"] for r in rows[:N] if r["dscr"] is not None]
    return dict(price=price, pay=pay, debt=debt, equity=equity, ffee=ffee, dom=dom, fgn=fgn, ncc=ncc, ev0=head - K["nc26"], evc=pay - ncc, xm=xm, rows=rows, exit_ev=exev, exit_raw=raw, exit_eq=exit_eq,
                irr=(exit_eq / equity) ** (365 / days) - 1 if cure < 1e-6 else None, moic=exit_eq / (equity + cure), cure=cure, days=days, breach=br[0] if br else None, mind=min(ds) if ds else None, K=K, ops=P)


def ok_irr(r, target):
    return r["cure"] < 1e-6 and r["exit_eq"] >= r["equity"] * (1 + target) ** (r["days"] / 365)


def ok_cov(r):
    """약정, 유동성, 만기상환을 모두 지키는지"""
    return r["cure"] < 1e-6 and r["breach"] is None


def solve(f, lo=0.0, hi=30000.0, n=50):
    """f가 참에서 거짓으로 한 번만 바뀐다고 보고 경계를 찾는다. 끝까지 참이면 hi."""
    if f(hi):
        return hi
    for _ in range(n):
        m = (lo + hi) / 2
        lo, hi = (m, hi) if f(m) else (lo, m)
    return lo


def max_price(A, F, target, s=1, **kw):
    P = operate(A, F, s)
    return solve(lambda p: ok_irr(lbo(A, F, s, price=p, ops=P, **kw), target))


def cov_price(A, F, s=1, **kw):
    P = operate(A, F, s)
    return solve(lambda p: ok_cov(lbo(A, F, s, price=p, ops=P, **kw)))


if __name__ == "__main__":
    A, F = load()
    for s in range(1, len(A["scenarios"]) + 1):
        r = lbo(A, F, s)
        print(s, A["scenarios"][s - 1], "IRR", r["irr"] and round(r["irr"], 4), "MOIC", round(r["moic"], 2), "추가자본", round(r["cure"], 1))
