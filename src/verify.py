"""Excel 결과를 독립 Python 모델과 대조한다. 입력값을 바꾼 사본도 LibreOffice로 다시 계산해 비교한다."""
from __future__ import annotations
import copy, json, tempfile
from pathlib import Path
import openpyxl
import model as m
from recalc import values

ROOT = Path(__file__).resolve().parents[1]
XL = ROOT / "model/LBO_Financial_Model.xlsx"
MAP = json.loads((ROOT / "model/cell_map.json").read_text(encoding="utf-8"))
AS = MAP["AS"]

# 이름: (Excel 입력 변경, Python 가정 변경)
CASES = {
    "기본 입력": ({}, []),
    "인수가 13,000원, 회수 배수 1.5배": ({"offer": 13000, "xm": 1.5}, [("deal", "offer", 13000), ("deal", "exit_mult", 1.5)]),
    "회수 배수 0.7배, 회수 비용 5%": ({"xm": .7, "exit_cost": .05}, [("deal", "exit_mult", .7), ("deal", "exit_cost", .05)]),
    "차입 2.0배, LTV 70%": ({"lev": 2.0, "ltv": .7}, [("debt", "leverage", 2.0), ("debt", "ltv_cap", .7)]),
    "금리 +2%p, 세율 25%": ({"spr": .05, "tax": .25}, [("debt", "spread", .05), ("ops", "tax", .25)]),
    "보유 3년": ({"hold": 3}, [("deal", "hold", 3)]),
    "보유 7년, 목표 IRR 25%": ({"hold": 7, "target": .25}, [("deal", "hold", 7), ("deal", "target_irr", .25)]),
    "국내 현금 절반만 이전, 최소현금 2개월": ({"acc": 3, "months": 2}, [("cash", "case", 3), ("ops", "dom_months", 2)]),
    "해외 배당 중단, 국내 비중 45%": ({"acc": 4, "sd": .45}, [("cash", "case", 4), ("cash", "dom_share", .45)]),
    "의견 미확보, 스트레스": ({"acc": 6, "sel": 4}, [("cash", "case", 6), ("deal", "scenario", 4)]),
    "대여금 회수, 지분 별도 평가": ({"r_dya": 1, "e_dya": 0, "v_stk": .5}, [("affil", "rec_dya", 1), ("affil", "emb_dya", 0), ("affil", "v_stake", .5)]),
    "디와이 대여금 미회수, 관계사 지원 연 70억원": ({"r_dy": 0, "lend": 70}, [("affil", "rec_dy", 0), ("affil", "lend", 70)]),
    "복합 제약, 약세": ({"acc": 7, "sel": 2}, [("cash", "case", 7), ("deal", "scenario", 2)]),
    "해외 현금 50% 할인, 최소 운영현금 제외": ({"fxd": .5, "mrec": 0}, [("cash", "fx_disc", .5), ("cash", "min_rec", 0)]),
    "종결 순현금 조정 방식": ({"ptype": 2}, [("deal", "price_type", 2)]),
}


def excel(changes):
    if not changes:
        return openpyxl.load_workbook(XL, data_only=True)
    wb = openpyxl.load_workbook(XL)
    for k, v in changes.items():
        sh, c = AS[k].replace("$", "").split("!")
        wb[sh][c].value = v
    with tempfile.TemporaryDirectory() as d:
        p = Path(d) / "case.xlsx"
        wb.save(p)
        return values(p)


def compare(name):
    ch, py = CASES[name]
    A, F = m.load(); A = copy.deepcopy(A)
    for g, k, v in py:
        assert k in A[g], (g, k)
        A[g][k] = v
    wb = excel(ch); ce, mb = wb["Case_Engine"], wb["Max_Bid"]
    I, X, E = MAP["IC"], MAP["XC"], MAP["EC"]
    ops = {s: m.operate(A, F, s) for s in range(1, MAP["NS"] + 1)}
    worst, n = 0.0, 0
    for r in range(5, ce.max_row + 1):
        if ce[f"A{r}"].value is None:
            continue
        num = lambda c: ce[f"{c}{r}"].value if isinstance(ce[f"{c}{r}"].value, (int, float)) else None
        g = lambda k: num(I[k])
        s = int(g("scen"))
        ov = MAP["XOV"].get(f"Case_Engine!{r}", {})
        rd = lambda e: float(e) if e in ("0", "1") else wb[e.split("!")[0]][e.split("!")[1].replace("$", "")].value
        ov = {k: rd(e) for k, e in ov.items()}
        res = m.lbo(A, F, s, price=g("price"), debt=g("debt"), rate=g("rate"), exit_mult=g("xm"), hold=int(g("hold")), shock=g("shock") or 0, acc=int(g("acc")), rec_dya=g("rdya"), emb_dya=g("edya"), v_dya=g("vdya"), v_stake=g("vstk"), lend=g("lend"), ops=ops[s], **ov)
        pairs = [(g("eq"), res["equity"]), (g("ncc"), res["ncc"]), (num(X["xEQ"]), res["exit_eq"]), (num(X["xC"]), res["cure"])]
        irr, md = num(X["irr"]), num(X["mind"])
        assert (irr is None) == (res["irr"] is None), (name, r, irr, res["irr"])
        assert num(X["fb"]) == res["breach"], (name, r, "약정 위반 연차", num(X["fb"]), res["breach"])
        if irr is not None: pairs.append((irr, res["irr"]))
        if res["mind"] is not None and abs(res["mind"]) < 100: pairs.append((md, res["mind"]))
        for t in range(7):
            q = res["rows"][t]
            pairs += [(num(E[k][t]), q[v]) for k, v in (("tl", "tl"), ("rc", "rcf"), ("U", "U"), ("Lk", "L"), ("X", "X"), ("flow", "flow"))]
        for a, b in pairs:
            worst, n = max(worst, abs(a - b)), n + 1
    # 최대가격 역산 대조 (목표 IRR과 약정)
    pw = 0
    for sc, r in MAP["MB"]["m"].items():
        for c, t in zip("CDEF", (0, .15, A["deal"]["target_irr"], .25)):
            pw = max(pw, abs(mb[f"{c}{r}"].value - m.max_price(A, F, t, int(sc)))); n += 1
        pw = max(pw, abs(mb[f"G{r}"].value - m.cov_price(A, F, int(sc)))); n += 1
    for i, r in MAP["MB"]["a"].items():
        for c, f in (("C", lambda: m.max_price(A, F, A["deal"]["target_irr"], 1, acc=int(i))), ("D", lambda: m.max_price(A, F, 0, 2, acc=int(i))), ("E", lambda: m.cov_price(A, F, 1, acc=int(i))), ("F", lambda: m.cov_price(A, F, 2, acc=int(i)))):
            pw = max(pw, abs(mb[f"{c}{r}"].value - f())); n += 1
    # 회수 현금 할인과 복합 제약의 역산
    for i in range(4):
        q = MAP["SE"]["fx"] + i
        pw = max(pw, abs(wb["Sensitivity"][f"I{q}"].value - m.max_price(A, F, A["deal"]["target_irr"], 1, acc=1, hold=5, fxd=wb["Sensitivity"][f"B{q}"].value))); n += 1
    C7, cs = MAP["CX7"], wb["Cash_Access"]; dw = 0
    for k, sc in (("d1", 1), ("d2", 2)):
        dw = max(dw, abs(cs[f"C{C7[k]}"].value - m.solve(lambda d: m.ok_cov(m.lbo(A, F, sc, debt=d, acc=7, hold=5, ops=ops[sc])), 0, 1500))); n += 1
    assert dw < .5, ("복합 제약 차입 여력", dw)
    return dict(case=name, compared=n, max_diff=worst, max_price_diff=pw, checks=wb["Checks"][f"E{MAP['CK'][2]}"].value)


if __name__ == "__main__":
    out = [compare(k) for k in CASES]
    for o in out:
        print(f"{o['case']}: {o['compared']}개 비교, 최대 차이 {o['max_diff']:.6f}, 최대가격 차이 {o['max_price_diff']:.3f}원, 모델 검증 {o['checks']}")
    (ROOT / "model/verification.json").write_text(json.dumps(out, ensure_ascii=False, indent=1), encoding="utf-8")
