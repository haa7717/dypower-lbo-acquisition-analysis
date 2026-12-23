"""재계산된 Excel에서 보고서용 숫자를 읽는다. 보고서와 PPT는 이 모듈만 참조한다."""
from __future__ import annotations
import json
from pathlib import Path
import openpyxl

ROOT = Path(__file__).resolve().parents[1]
W = openpyxl.load_workbook(ROOT / "model/LBO_Financial_Model.xlsx", data_only=True)
M = json.loads((ROOT / "model/cell_map.json").read_text(encoding="utf-8"))
A = json.loads((ROOT / "data/assumptions.json").read_text(encoding="utf-8"))
F = json.loads((ROOT / "data/raw/financials.json").read_text(encoding="utf-8"))
L = openpyxl.utils.get_column_letter


def v(sheet, ref):
    x = W[sheet][ref].value
    assert x is not None, f"{sheet}!{ref} 비어 있음"
    return x


assert v("Checks", f"E{M['CK'][2]}") == "모두 통과", "모델 검증을 먼저 확인"
asm = lambda k: W[M["AS"][k].split("!")[0]][M["AS"][k].split("!")[1].replace("$", "")].value
su = lambda k: v("Sources_Uses", M["SU"][k].split("!")[1].replace("$", ""))
hist = lambda k, c="J": v("Historical", f"{c}{M['H'][k]}")
bal = lambda k, c="H": v("Historical", f"{c}{M['BR'][k]}")
reg = lambda k, c="G": v("Historical", f"{c}{M['RG'][k]}")
debt = lambda k, t: v("Debt", f"{L(3 + t)}{M['DB'][k]}")
ret = lambda k, h=5: v("Returns", f"{ {3: 'C', 5: 'D', 7: 'E'}[h]}{M['RT'][k]}")
vc = lambda k, c="C": v("Value_Creation", f"{c}{M['VC'][k]}")
sen = lambda k, i, c: v("Sensitivity", f"{c}{M['SE'][k] + i}")
rs = lambda k, c="C": v("Sensitivity", f"{c}{M['SE']['rs_' + k]}")
sc = lambda i, c: v("Sensitivity", f"{c}{M['SE']['sc'] + i - 1}")   # D 매출, E EBITDA, F G H IRR 3 5 7년, I MOIC, J DSCR, K 첫 위반, L 추가자본, M 상태
lad = lambda i, c: v("Sensitivity", f"{c}{M['SE']['pl'] + i}")       # 가격 사다리: G 기본, H 약세, I 스트레스, J 반덤핑 없음, K MOIC
mb = lambda s_, c="E": v("Max_Bid", f"{c}{M['MB']['m'][str(s_)]}")
acc = lambda i, c: v("Max_Bid", f"{c}{M['MB']['a'][str(i)]}")        # C D E F 조건별 가격, G 네 조건 상한, H 정한 조건
ca = lambda i, c: v("Cash_Access", f"{c}{M['CA5'] + i - 1}")         # C 기본 IRR, D DSCR, E 상태, F 약세 IRR, G DSCR, H 상태, I 스트레스 상태, J K 상한
cond = lambda k, c="C": v("Max_Bid", f"{c}{M['MB']['c'][k]}")
cap_debt = lambda k, c="C": v("Max_Bid", f"{c}{M['MB']['d'][str(k)]}")
car = lambda k: v("Cash_Access", f"C{M['CAR'][k]}")
tr = lambda k, c: v("Cash_Access", f"{c}{M['TR'][k]}")
cx7 = lambda k, c="C": v("Cash_Access", f"{c}{M['CX7'][k]}")      # C 가격, D 텀론, E IRR, F MOIC, G DSCR, H 첫 위반, I 추가자본, J 상태
fxs = lambda i, c: v("Sensitivity", f"{c}{M['SE']['fx'] + i}")     # 해외 현금 할인: B 할인율, D 회수금액, E MOIC, F G 기본, 약세 IRR, H 배당 중단 IRR, I 가격
mns = lambda i, c: v("Sensitivity", f"{c}{M['SE']['mn'] + i}")
CAP_IRR, CAP, CAP_NO = (v("Max_Bid", f"C{M['MB'][k]}") for k in ("cap_irr", "cap_eff", "cap_no"))
VERDICT = v("Summary", M["SM"]["verdict"])
op = lambda k, sc, i: v("Operating_Model", f"{L(M['C0'][sc - 1] + 1 + i)}{M['OP'][k]}")
nwc = lambda k, sc, i: v("NWC", f"{L(M['C0'][sc - 1] + 1 + i)}{M['NW'][k]}")
capex = lambda k, sc, i: v("CAPEX_DA", f"{L(M['C0'][sc - 1] + 1 + i)}{M['CX'][k]}")
misc = F["misc"]

n = lambda x, d=0: "-" if round(x, d) == 0 else f"{x:,.{d}f}" if x > 0 else f"({abs(x):,.{d}f})"
p = lambda x, d=1: f"{x * 100:.{d}f}%"
x_ = lambda x, d=2: f"{x:.{d}f}배"
irr = lambda x: p(x) if isinstance(x, (int, float)) else str(x)
