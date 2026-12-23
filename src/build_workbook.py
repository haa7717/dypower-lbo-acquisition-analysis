"""assumptions.json과 원자료로 LBO_Financial_Model.xlsx를 만든다. 결과값은 모두 Excel 수식이다."""
from __future__ import annotations
import json
from datetime import date
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.formatting.rule import CellIsRule, FormulaRule

ROOT = Path(__file__).resolve().parents[1]
A = json.loads((ROOT / "data/assumptions.json").read_text(encoding="utf-8"))
J = lambda n: json.loads((ROOT / f"data/raw/{n}.json").read_text(encoding="utf-8"))
F, PE, DL, SR = J("financials"), J("peers")["rows"], J("deals"), J("sources")
OUT = ROOT / "model/LBO_Financial_Model.xlsx"

FN = "맑은 고딕"
INK, BUR, GRY, LGT = "292929", "713743", "8F8A84", "F3F1EE"
BLUE, GREEN = "0000FF", "007A33"
N0, N1, N2 = '#,##0;(#,##0);"-"', '#,##0.0;(#,##0.0);"-"', '#,##0.00;(#,##0.00);"-"'
P1, P2, X1, X2 = '0.0%;(0.0%);"-"', '0.00%;(0.00%);"-"', '0.0"x";(0.0"x");"-"', '0.00"x";(0.00"x");"-"'
DT = "yyyy-mm-dd"
hair, thin, med = Side(style="hair", color="B8B4AE"), Side(style="thin", color=GRY), Side(style="medium", color=INK)

wb = Workbook(); wb.remove(wb.active)
WS = {}
for n in ["Summary", "Assumptions", "Sources_Uses", "Cash_Access", "Debt", "Returns", "Value_Creation", "Sensitivity", "Max_Bid", "Screening", "Historical", "Operating_Model", "NWC", "CAPEX_DA", "Fin_Statements", "Checks", "Sources", "Raw_Data", "Case_Engine", "Solver"]:
    WS[n] = wb.create_sheet(n); WS[n].sheet_view.showGridLines = False
MAP = {}


def put(s, ref, v, fmt=None, b=False, c=None, sz=10, fill=None, al=None, wrap=False):
    x = WS[s][ref]; x.value = v
    if c is None:
        c = INK
        if isinstance(v, str) and v.startswith("="):
            c = GREEN if "!" in v else INK
    x.font = Font(name=FN, size=sz, bold=b, color=c)
    if fmt: x.number_format = fmt
    if fill: x.fill = PatternFill("solid", fgColor=fill)
    if sz == 9 and c == "666666" and ref[0] not in "B": x.alignment = Alignment(indent=1)
    if al or wrap: x.alignment = Alignment(horizontal=al, vertical="center" if not wrap else "top", wrap_text=wrap)
    return x


def inp(s, ref, v, fmt=None): return put(s, ref, v, fmt, c=BLUE)
def title(s, t, sub=None):
    put(s, "B1", t, b=True, c=BUR, sz=14)
    if sub: put(s, "B2", sub, c="666666", sz=9)
    WS[s].column_dimensions["A"].width = 2
def head(s, r, vals, c0=2, fill=LGT):
    for i, v in enumerate(vals):
        if v is None: continue
        x = put(s, f"{L(c0 + i)}{r}", v, b=True, fill=fill, al="left" if i == 0 else "center"); x.border = Border(top=thin, bottom=thin)
def sec(s, r, t): put(s, f"B{r}", t, b=True, c=BUR, sz=11)
def total(s, r, c1, c2):
    for c in range(c1, c2 + 1):
        x = WS[s].cell(r, c); x.border = Border(top=thin); x.font = Font(name=FN, size=10, bold=True, color=x.font.color or INK)
def widths(s, d):
    for k, w in d.items(): WS[s].column_dimensions[k].width = w


# ───────── Raw_Data
s = "Raw_Data"; title(s, "원자료", "공시에 적힌 단위 그대로 입력. 파란 글씨는 직접 입력한 값, 다른 시트는 이 시트를 참조해 억원으로 환산")
RAW, r = {}, 4
LAB = dict(revenue="매출액", cogs="매출원가", sga="판매비와관리비", op="영업이익", pretax="세전이익", tax="법인세비용", ni="당기순이익", ppe="유형자산", intang="무형자산", rou="사용권자산", total="상각비 합계", cfo="영업활동현금흐름", capex="유형자산 취득", grant="정부보조금 수취", lease="리스부채 지급", dividend="배당금 지급", tax_paid="법인세 납부", cash="현금및현금성자산", ar="매출채권", inv="재고자산", deriv_a="파생상품자산", ofa_c="기타유동금융자산", oca="기타유동자산", assoc="관계기업투자", ofa_nc="기타비유동금융자산", onca="기타비유동자산", assets="자산총계", ap="매입채무", debt="차입금", lease_l="리스부채", oth_l="기타부채", liab="부채총계", equity="자본총계")
TT = dict(**{"is": "연결 손익계산서 (원)"}, da="감가상각비 (원)", cf="연결 현금흐름표 (원)", region="지역별 매출 (천원)", nature="비용의 성격별 분류 (천원)", bs="연결 재무상태표 (원)")
SRC = dict(**{"is": "D1 D2 D3"}, da="D1 D2 D3 D4", cf="D1 D2 D3", region="D1 D2 (주석 17, 28)", nature="D1 D2 (주석 18, 29)", bs="D1 D2 D3")
for t in ["is", "da", "cf", "region", "nature", "bs"]:
    d = F[t]; sec(s, r, TT[t]); put(s, f"N{r}", "출처 " + SRC[t], c="666666", sz=9); r += 1
    head(s, r, ["항목"] + d["cols"]); r += 1
    for k, v in d.items():
        if k in ("cols", "_unit"): continue
        lab = "유무형자산 관련 " + LAB[k] if t == "cf" and k == "intang" else LAB.get(k, k)
        put(s, f"B{r}", "무형자산 취득" if t == "cf" and k == "intang" else lab)
        for i, x in enumerate(v):
            if x is None: put(s, f"{L(3 + i)}{r}", "미수집", c=GRY, al="right"); continue
            inp(s, f"{L(3 + i)}{r}", x, N0); RAW[(t, k, d["cols"][i])] = f"Raw_Data!${L(3 + i)}${r}"
        r += 1
    r += 1
MISC = [("shares", "발행주식총수 (주)", "D1"), ("dy_shares", "디와이 보유주식 (주)", "D1"), ("loan_dy_principal", "디와이 단기대여금 원금 (원)", "D1 대손충당금 설정현황"), ("loan_dya_principal", "장기대여금 원금, DY America로 추정 (원)", "D1 대손충당금 설정현황"), ("debt_rate", "기존 차입금 이자율", "D1 주석 13"), ("dya_equity", "DY America 순자산 (원)", "D1 주석 11"), ("dya_ca", "DY America 유동자산 (원)", "D1 주석 11"), ("dya_cl", "DY America 유동부채 (원)", "D1 주석 11"), ("dya_op", "DY America 영업이익, 1~9월 (원)", "D1 주석 11"), ("dya_ci", "DY America 총포괄손익, 1~9월 (원)", "D1 주석 11"), ("dy_related_shares", "최대주주등 합산 보유주식, 12월 23일 (주)", "N1"), ("vip_shares", "브이아이피자산운용 보유주식 (주)", "D1"), ("nps_shares", "국민연금 보유주식 (주)", "D1"), ("loan_dy", "디와이 기타자산, 대여금 포함 (원)", "D1 주석 25"), ("loan_dya", "DY America 기타자산, 대여금 포함 (원)", "D1 주석 25"), ("st_deposit", "단기금융상품 (원)", "D1 유동성위험 표"), ("restricted", "사용제한 금융자산 (원)", "D1 주석 24"), ("net_dbl", "순확정급여부채, 주석 금액 (원)", "D1 주석 14"), ("land_book", "토지 장부금액 (원)", "D1"), ("land_official", "토지 공시 시가 (원)", "D1"), ("rel_sales_9m", "특수관계자 매출, 1~9월 (원)", "D1 주석 25"), ("dya_sales_9m", "DY America 매출, 1~9월 (원)", "D1 주석 25"), ("dyj_sales_9m", "DY Japan 매출, 1~9월 (원)", "D1 주석 25"), ("rel_ar", "특수관계자 매출채권 (원)", "D1 주석 25"), ("capa_24", "생산능력 2024 (원)", "D1"), ("prod_24", "생산실적 2024 (원)", "D1"), ("capa_25", "생산능력 2025 (원)", "D1"), ("prod_25", "생산실적 2025 (원)", "D1"), ("capa_9m26", "생산능력 1~9월 2026 (원)", "D1"), ("prod_9m26", "생산실적 1~9월 2026 (원)", "D1"), ("capex_plan26", "2026년 연간 투자 예상액 (원)", "D1"), ("china_op", "중국 법인 영업이익, 1~9월 (원)", "D1 주석 1"), ("india_op", "인도 법인 영업이익, 1~9월 (원)", "D1 주석 1")]
sec(s, r, "기타 공시 항목"); r += 1; head(s, r, ["항목", "값", "출처"]); r += 1
for k, l, src in MISC:
    put(s, f"B{r}", l); inp(s, f"C{r}", F["misc"][{"capa_9m26": "capa_9m", "prod_9m26": "prod_9m"}.get(k, k)], P2 if k == "debt_rate" else N0); put(s, f"D{r}", src, c="666666"); RAW[k] = f"Raw_Data!$C${r}"; r += 1
r += 1; sec(s, r, "2026년 9월 말 연결 재무상태표 (공시 원문 그대로, 조정 전)"); r += 1
for k, l in [("assets", "자산총계"), ("liab", "부채총계, 표시 금액"), ("equity", "자본총계"), ("liab_equity", "자본과부채총계, 표시 금액"), ("dbo_line", "비유동 순확정급여부채, 표시 금액"), ("plan_assets", "사외적립자산 공정가치 (주석 14)")]:
    put(s, f"B{r}", l); inp(s, f"C{r}", F["bs_reported_3q26"][k], N0); RAW["rep_" + k] = f"Raw_Data!$C${r}"; r += 1
r += 1; sec(s, r, "2026년 3분기 별도재무제표 (원)"); r += 1
for k, l in [("cash", "현금및현금성자산"), ("revenue_9m", "매출, 1~9월"), ("cogs_9m", "매출원가, 1~9월"), ("sga_9m", "판관비, 1~9월"), ("op_9m", "영업이익, 1~9월"), ("retained", "이익잉여금"), ("equity", "자본총계"), ("capital", "자본금"), ("surplus", "자본잉여금"), ("op_cash_9m", "영업에서 창출된 현금, 1~9월"), ("int_9m", "이자 수취, 1~9월"), ("div_9m", "종속기업 배당 수취, 1~9월"), ("tax_9m", "법인세 납부, 1~9월"), ("capex_9m", "유형자산 취득, 1~9월")]:
    put(s, f"B{r}", l); inp(s, f"C{r}", F["separate_3q26"][k], N0); RAW["sep_" + k] = f"Raw_Data!$C${r}"; r += 1
r += 1; sec(s, r, "국내 법인의 현금흐름과 관계기업 자금 (별도 현금흐름표, 특수관계자 주석, 원)"); put(s, f"N{r}", "출처 D1 D2 D3 D4", c="666666", sz=9); r += 1
head(s, r, ["항목"] + F["transfer"]["cols"]); r += 1
for k, l in [("sep_cfo", "별도 영업활동현금흐름 (배당 수취 포함)"), ("sub_div", "종속기업 배당 수취 (중국 법인)"), ("sep_capex", "유형자산 취득"), ("sep_intang", "무형자산 취득"), ("sep_grant", "정부보조금"), ("aff_equity", "종속, 관계기업 출자"), ("aff_loan", "DY America 대여"), ("div_paid", "주주 배당"), ("sep_cash", "기말 현금")]:
    put(s, f"B{r}", l)
    for i, x in enumerate(F["transfer"][k]): inp(s, f"{L(3 + i)}{r}", x, N0); RAW[("tr", k, F["transfer"]["cols"][i])] = f"Raw_Data!${L(3 + i)}${r}"
    r += 1
widths(s, {"B": 42, **{L(i): 18 for i in range(3, 13)}}); WS[s].freeze_panes = "C4"
R = lambda t, k, c: RAW[(t, k, c)]
def LTM(t, k): return f"({R(t, k, '2025')}+{R(t, k, '9M26')}-{R(t, k, '9M25')})"

# ───────── Assumptions
s = "Assumptions"; title(s, "가정", "모든 입력값은 이 시트에서 관리. 파란 글씨만 바꾸면 전체 모델이 다시 계산됨. 단위는 별도 표시가 없으면 억원")
AS, r = {}, 4
def block(t, rows):
    global r
    sec("Assumptions", r, t); r += 1; head("Assumptions", r, ["항목", "값", "단위", "구분", "근거"]); r += 1
    for k, l, v, f, u, g, w in rows:
        put("Assumptions", f"B{r}", l)
        (put if isinstance(v, str) and v.startswith("=") else inp)("Assumptions", f"C{r}", v, f)
        put("Assumptions", f"D{r}", u, c="666666", al="center"); put("Assumptions", f"E{r}", g, c="666666", al="center"); put("Assumptions", f"F{r}", w, c="666666", sz=9)
        AS[k] = f"Assumptions!$C${r}"; r += 1
    r += 1
D, B, C, O, CA, AF = A["deal"], A["debt"], A["cov"], A["ops"], A["cash"], A["affil"]
d8 = lambda k: date.fromisoformat(A["dates"][k])
block("선택", [("sel", "표시할 시나리오 번호 (1~11)", D["scenario"], "0", "번호", "선택", "Debt, Fin_Statements, Returns, Value_Creation 시트에 적용. 이름은 아래 시나리오 표"), ("acc", "현금 이전 조건 번호 (1~6)", CA["case"], "0", "번호", "선택", "국내, 해외 현금을 상환에 쓸 수 있는 정도. 아래 현금 이전 조건 표"), ("hold", "보유기간 (3, 5, 7)", D["hold"], "0", "년", "작성자 가정", "기본 5년"), ("target", "목표 IRR", D["target_irr"], P1, "", "작성자 가정", "이 프로젝트의 심의 기준. 업계 공통 기준이 아님")])
block("기준일", [("d_val", "평가기준일, 정보수집 기준일", d8("valuation"), DT, "", "기준", "이날 이후 정보는 반영하지 않음"), ("d_px", "주가 기준일", d8("price"), DT, "", "기준", "12월 23일 종가 (P1)"), ("d_fin", "재무 기준일", d8("financial"), DT, "", "기준", "최신 공시인 3분기 분기보고서"), ("d_close", "가상 거래종결일", d8("closing"), DT, "", "작성자 가정", "반덤핑 예비판정(조사 개시 후 140일, 연장 가능)을 확인한 뒤 종결하는 일정")])
block("인수조건", [("px0", "기준주가", D["price0"], N0, "원", "시장 자료", "P1. 12월 23일 종가 (Investing.com 일별 자료). KRX 원자료와는 대조하지 못함"), ("offer", "주당 인수가격 (검토 가격)", D["offer"], N0, "원", "작성자 가정", "기준주가와 같은 가격에서 출발. 상한은 Max_Bid에서 따로 계산"), ("ptype", "대금 방식 (1 고정 지분대금, 2 종결 순현금 조정)", D["price_type"], "0", "", "작성자 가정", "1: 상장사 공개매수는 주당 가격이 고정되어 9월 이후 쌓인 현금이 인수자에게 귀속. 2: 순현금 증가분을 매도자에게 지급"), ("deal_fee", "거래비용 (자문, 실사, 공개매수)", D["deal_fee"], P1, "지분대금 대비", "작성자 가정", "견적 없음. 실사에서 확정")])
block("회수 가정 (인수가격과 연결하지 않음)", [("xm", "기본 회수 EV/EBITDA", D["exit_mult"], X2, "", "작성자 가정", "평가기준일 시장 배수 (LTM 1.03배, 정상화 1.11배)보다 낮은 1.0배. 회수 연도 EBITDA 마진이 정상화 수준보다 낮으므로 별도 할인은 하지 않음"), ("xlow", "하락 회수 배수", D["exit_low"], X2, "", "작성자 가정", "비교기업 하단인 대창단조 0.80배보다 낮은 수준"), ("xhigh", "상승 회수 배수", D["exit_high"], X2, "", "작성자 가정", "비교용. 투자판단에 쓰지 않음"), ("exit_cost", "회수 비용", D["exit_cost"], P1, "회수 EV 대비", "작성자 가정", "매각 자문 등. Sensitivity 10번에 민감도")])
block("인수금융 (모두 가상 조건, 확약된 금융 아님)", [("lev", "선순위 텀론 한도, LTM EBITDA 배수", B["leverage"], X2, "", "작성자 가정", "약세 시나리오에서 국내 현금 이전이 절반으로 줄거나 해외 배당이 끊겨도 약정을 지키는 규모 이내 (Max_Bid 5번 표)"), ("ltv", "선순위 텀론 한도, 지분 인수대금 대비", B["ltv_cap"], P1, "", "작성자 가정", "참고 사례인 위아공작기계 인수의 인수금융 비중은 29% (R3)"), ("cd", "기준금리 CD 91일", B["cd"], P2, "", "시장 자료", "I1, 12월 16일"), ("spr", "텀론 가산금리", B["spread"], P2, "", "작성자 가정", "합산 6.42%. AA- 회사채 4.2%와 BBB- 10.1% 사이 (I1, I2)"), ("rlim", "한도대출 (RCF) 한도", B["rcf_limit"], N0, "억원", "작성자 가정", "최소현금 부족 시에만 인출"), ("rspr", "한도대출 가산금리", B["rcf_spread"], P2, "", "작성자 가정", ""), ("rund", "미사용 수수료", B["rcf_undrawn"], P2, "", "작성자 가정", ""), ("ffee", "금융 수수료", B["fin_fee"], P2, "약정액 대비", "작성자 가정", "5년 정액 상각"), ("mat", "텀론 만기", B["maturity"], "0", "년", "작성자 가정", "만기에 잔액 전액 상환"), ("sweep", "초과현금 조기상환 비율", B["sweep"], P1, "", "작성자 가정", "최소현금과 필수상환을 뺀 현금에 적용"), ("fixmat", "한도대출 만기", B["maturity"], "0", "년", "작성자 가정", "텀론과 같음. 만기 연도에는 새로 인출할 수 없고 잔액을 전부 상환. 리파이낸싱은 가정하지 않음")])
block("가상 재무약정", [("c_lev", "총차입금 / EBITDA 상한", C["gross_lev"], X1, "", "작성자 가정", "연말 텀론과 한도대출 합계 기준"), ("c_net", "순차입금 / EBITDA 상한", C["net_lev"], X1, "", "작성자 가정", "차입금에서 국내 현금만 차감. 해외 현금은 빼지 않음"), ("c_dscr", "DSCR 하한", C["dscr"], X1, "", "작성자 가정", "SPC로 이전할 수 있는 현금흐름 ÷ (현금이자 + 필수 원금상환). 기존 보유현금은 분자에 넣지 않음"), ("c_icr", "이자보상배율 하한", C["icr"], X1, "", "작성자 가정", "EBITDA ÷ 현금이자")])
block("운영 공통 가정", [("tax", "법인세율", O["tax"], P1, "", "공시 대용치", "2025년 적용세율 23.0% (D2 주석 33). 확정급여부채의 세금효과에도 같은 세율 적용"), ("cy", "보유현금 이자율", O["cash_yield"], P1, "", "작성자 가정", "LTM 이자수익 ÷ 평균 현금 약 2.6%보다 낮게 적용"), ("months", "국내 최소현금 (별도 월평균 비용의 개월 수)", O["dom_months"], "0.0", "개월", "작성자 가정", "별도 매출원가와 판관비 (1~9월) 기준"), ("elas", "인건비의 매출 탄력성", O["labor_elastic"], "0.0", "", "작성자 가정", "매출 1% 변화 시 인원 0.3% 조정"), ("oth", "기타비용률", O["lt_other_ratio"], P2, "매출 대비", "작성자 가정", "2025년 5.1%와 LTM 3.6%의 가운데. LTM이 낮아 되돌림을 반영"), ("war", "판매보증비율", O["warranty"], P2, "매출 대비", "작성자 가정", "2025년 0.39%, LTM 0.12%"), ("icx", "무형자산 투자", O["int_capex"], N0, "억원/년", "공시 대용치", "2025년 12억원, LTM 14억원"), ("life", "신규 투자 내용연수", O["new_life"], "0", "년", "작성자 가정", "정액법, 투자 첫해는 절반")])
block("현금 이전 공통 가정", [("sd", "연결 영업현금흐름 중 국내 비중", CA["dom_share"], P1, "", "공시 기반 가정", "2023~2026.9 별도 (배당 제외) ÷ 연결 잉여현금흐름은 53~66%. Cash_Access 표"), ("wht", "해외 배당 원천세율", CA["wht"], P1, "", "작성자 가정", "한중 조세조약 제한세율 5%를 가정. 적용 요건은 세무 검토 필요"), ("fxd", "회수 시 해외 현금 할인율", CA["fx_disc"], P1, "", "민감도용", "원천세를 뺀 잔액에 적용. 기본 0%는 매수자가 전액 인정한다는 가정이며 시장에서 확인된 할인율이 아님"), ("mrec", "회수 시 최소 운영현금 인정 비율", CA["min_rec"], P1, "", "민감도용", "EV를 현금 전액 차감으로 정의했으므로 기본 100%. Sensitivity 11번 표")])
sec("Assumptions", r, "현금 이전 조건"); put("Assumptions", f"I{r}", "기존 현금과 미래 현금 중 SPC 상환에 쓸 수 있는 비율. 적법성을 판단한 것이 아니라 결과를 비교하기 위한 가정", c="666666", sz=9); r += 1
head("Assumptions", r, ["조건", "번호", "국내 초과현금 이전", "국내 미래현금 이전", "해외 현금흐름 배당", "해외 기존현금 이전", "이자 공제 시작 연차"]); r += 1; ACC0 = r
for i, row in enumerate(CA["cases"]):
    put("Assumptions", f"B{r}", row[0]); put("Assumptions", f"C{r}", i + 1, "0", al="center")
    for j, v in enumerate(row[1:]): inp("Assumptions", f"{L(4 + j)}{r}", v, "0" if j == 4 else '0%')
    r += 1
put("Assumptions", f"B{r}", "해외 배당 60%는 2020~2026.9 배당 실적이 있는 중국 법인의 이익 비중 (약 64%)을 근거로 함. 인도 법인은 배당 실적이 없음. 이자 공제 9년차는 기간 내 공제 없음을 뜻함", c="666666", sz=9); r += 2
block("관계사 자산", [("r_dy", "디와이 대여금 종결 전 회수율", AF["rec_dy"], '0%', "", "작성자 가정", "단기대여금 50억원. 종결 선행조건"), ("e_dy", "디와이 대여금이 시장 배수에 반영된 비율", AF["emb_dy"], '0%', "", "작성자 가정", "회수하면 현금은 늘고 회수 EV에서는 같은 금액을 뺌. 이중 계상 방지"), ("r_dya", "DY America 대여금 종결 전 회수율", AF["rec_dya"], '0%', "", "작성자 가정", "기본은 회수하지 못한다고 봄. 회사는 손실충당금을 쌓지 않았으나 (D2) 회수 일정은 공시되지 않음"), ("e_dya", "DY America 대여금이 시장 배수에 반영된 비율", AF["emb_dya"], '0%', "", "작성자 가정", "100%면 회수해도 회수 EV가 같은 금액만큼 줄어듦"), ("v_dya", "회수 시점 대여금 별도 가치", AF["v_dya"], '0%', "장부 대비", "작성자 가정", "기본 0%. 시장 EV를 구할 때 빼지 않았으므로 배수에 이미 포함된 것으로 봄"), ("v_stk", "회수 시점 DY America 지분 별도 가치", AF["v_stake"], '0%', "장부 대비", "작성자 가정", "기본 0%. 위와 같은 이유. 처분 가능성도 확인되지 않음"), ("lend", "DY America 연간 추가 자금 지원", AF["lend"], N0, "억원/년", "작성자 가정", "기본 0. 2023~2026.9 출자와 대여 합계는 연평균 약 142억원이었음")])
sec(s, r, "기존 자산 상각 일정"); r += 1
PER = ["종결 LTM 27.6E", "1년차 28.6E", "2년차 29.6E", "3년차 30.6E", "4년차 31.6E", "5년차 32.6E", "6년차 33.6E", "7년차 34.6E"]
head(s, r, ["상각대상 순장부가액 대비 비율", None, None, "9개월"] + PER[1:]); r += 1
put(s, f"B{r}", "기존 유무형자산 (토지 제외)")
for i, v in enumerate(A["existing_dep"]): inp(s, f"{L(5 + i)}{r}", v, P1)
EXD = r; put(s, f"M{r}", "작성자 가정. LTM 상각비 121억원 ÷ 상각대상 순장부가액 834억원 ≒ 14.6%에서 완만히 감소", c="666666", sz=9); r += 2
sec(s, r, "필수 원금상환"); r += 1; head(s, r, ["최초 원금 대비", None, None, None] + PER[1:]); r += 1
put(s, f"B{r}", "텀론 분할상환율")
for i, v in enumerate(B["amort"]): inp(s, f"{L(6 + i)}{r}", v, P1)
AMR = r; r += 2
sec(s, r, "민감도 변화폭 (6~10번 시나리오)"); r += 1
DLT = {}
for k, l, v, f in [("growth", "6번: 모든 지역 성장률", A["deltas"]["6"]["growth"], P1), ("mat", "7번: 재료비율", A["deltas"]["7"]["mat"], P1), ("wage", "8번: 임금상승률", A["deltas"]["8"]["wage"], P1), ("capex", "9번: 유형자산 투자", A["deltas"]["9"]["capex"], P1), ("ar", "10번: 매출채권 회전일", A["deltas"]["10"]["ar"], N0)]:
    put(s, f"B{r}", l); inp(s, f"C{r}", v, f); DLT[k] = f"$C${r}"; r += 1
r += 1; sec(s, r, "가치 개선 항목 (5번 조건부 시나리오에만 반영, 공개자료로 확인되지 않음)"); r += 1; head(s, r, ["항목", None, None] + PER); r += 1
VC = {}
for k, l, f, w in [("freight", "운반비율 개선 (%p)", P2, "운반비율이 2024년 3.4%에서 LTM 5.4%로 상승. 차이의 약 30% 회복"), ("proc", "구매와 공정 개선 (%p)", P2, "품목별 원가 자료 필요"), ("ar_days", "매출채권 회전일 단축 (일)", N0, "2025년 말 89일, 2024년 말 69일. 관계사 채권 542억원 회수 조건"), ("cost", "실행 비용 (억원)", N0, "작성자 가정")]:
    put(s, f"B{r}", l)
    for i, v in enumerate(A["vcp"][k]): inp(s, f"{L(5 + i)}{r}", v, f)
    put(s, f"M{r}", w, c="666666", sz=9); VC[k] = r; r += 1
r += 1; sec(s, r, "시나리오별 운영 가정"); put(s, f"E{r}", "검정 글씨는 기본 시나리오 연결 또는 변화폭을 더한 수식. 숫자를 직접 넣어 바꿀 수 있음", c="666666", sz=9); r += 1
DN = [("g_dom", "국내 매출 성장률", P1, "1~9월 -13.2%. 국내 건설기계 수요 부진 지속"), ("g_asia", "아시아 매출 성장률", P1, "1~9월 +14.5%. 원화 강세와 기저를 고려해 3%"), ("g_eu", "유럽 매출 성장률", P1, "1~9월 +17.6%"), ("g_us", "미국 매출 성장률", P1, "반덤핑 조사 (U1). 기본은 1년차 15% 감소, 약세 30%, 스트레스 80%"), ("g_oth", "기타 지역 매출 성장률", P1, "1~9월 +68.8%, 규모가 작아 정상화"), ("m_adj", "환율과 판가 시차, 개선 효과 (매출 대비)", P2, "원달러가 LTM 평균 약 1,459원에서 1,339원으로 하락. 2021년(평균 1,144원)에도 EBITDA 마진 12.3%였으므로 3년차까지 해소되는 것으로 가정"), ("mat", "재료비율", P2, "2024년 59.8%, 2025년 58.4%, LTM 59.0%"), ("wage", "임금상승률 (생산성 차감)", P2, "작성자 가정"), ("ar", "매출채권 회전일", N0, "2025년 말 89일, 2026년 9월 말 100일"), ("cx_m", "유지보수 투자", N0, "LTM 60억원은 상각비 133억원의 절반 이하. 2026년 회사 계획 135억원을 반영해 정상화"), ("cx_g", "증설과 자동화 투자", N0, "가동시간 기준 가동률 140%. 병목 해소 투자")]
NS = len(A["scenarios"]); DR = {}
sec(s, r, "시나리오 이름"); r += 1; SN0 = r
for i, n in enumerate(A["scenarios"]): put(s, f"B{r}", f"{i + 1}"); put(s, f"C{r}", n); r += 1
r += 1
for k, l, f, w in DN:
    head(s, r, [l, "번호", "시나리오"] + PER); put(s, f"M{r}", w, c="666666", sz=9); r += 1; DR[k] = r
    for sc in range(1, NS + 1):
        put(s, f"B{r}", ""); put(s, f"C{r}", sc, "0", al="center"); put(s, f"D{r}", f"=$C${SN0 + sc - 1}")
        v = A["drivers"][k].get(str(sc)); b0 = DR[k]
        for i in range(8):
            c = f"{L(5 + i)}{r}"; base = f"{L(5 + i)}${b0}"
            if v: inp(s, c, v[i], f); continue
            fx = f"={base}"
            if sc == 6 and k.startswith("g_"): fx += f"+{DLT['growth']}"
            if sc == 7 and k == "mat": fx += f"+{DLT['mat']}"
            if sc == 8 and k == "wage": fx += f"+{DLT['wage']}"
            if sc == 9 and k in ("cx_m", "cx_g"): fx += f"*(1+{DLT['capex']})"
            if sc == 10 and k == "ar": fx += f"+{DLT['ar']}"
            if sc == 5 and k == "m_adj": fx += f"+{L(5 + i)}${VC['freight']}+{L(5 + i)}${VC['proc']}"
            if sc == 5 and k == "ar": fx += f"+{L(5 + i)}${VC['ar_days']}"
            put(s, c, fx, f)
        r += 1
    r += 1
widths(s, {"B": 46, "C": 14, "D": 22, "E": 14, "F": 14, **{L(i): 13 for i in range(7, 13)}, "M": 70}); WS[s].freeze_panes = "C4"
a = lambda k: AS[k]
AC = lambda j, idx: f"INDEX(Assumptions!${L(4 + j)}${ACC0}:${L(4 + j)}${ACC0 + len(CA['cases']) - 1},{idx})"
drv = lambda k, sc, i: f"Assumptions!{L(5 + i)}${DR[k] + sc - 1}"

# ───────── Historical
s = "Historical"; title(s, "과거 실적 (연결)", "억원. 분기보고서와 사업보고서 원문을 Raw_Data에서 연결. LTM은 2025년 + 2026년 1~9월 - 2025년 1~9월")
YC = ["2021", "2022", "2023", "2024", "2025", "9M25", "9M26"]; HC = {y: L(3 + i) for i, y in enumerate(YC)}; HC["LTM"] = "J"; H = {}; r = 4
head(s, r, ["손익"] + YC + ["LTM 26.9"]); r += 1
def hrow(k, lab, t, key, sc, sg=1, bold=False):
    global r
    put(s, f"B{r}", lab, b=bold); H[k] = r
    for y in YC:
        if (t, key, y) in RAW: put(s, f"{HC[y]}{r}", f"={'-' if sg < 0 else ''}{R(t, key, y)}/{sc}", N1, b=bold)
        else: put(s, f"{HC[y]}{r}", "미수집", c=GRY, al="right")
    put(s, f"J{r}", f"=G{r}+I{r}-H{r}", N1, b=bold); r += 1
def hcalc(k, lab, fn, fmt=P1, cols=YC + ["LTM"], bold=False):
    global r
    put(s, f"B{r}", lab, b=bold); H[k] = r
    for y in cols: put(s, f"{HC[y]}{r}", "=" + fn(HC[y]), fmt, b=bold)
    r += 1
hrow("rev", "매출", "is", "revenue", 1e8, bold=True); hrow("cogs", "매출원가", "is", "cogs", 1e8); hrow("sga", "판매비와관리비", "is", "sga", 1e8); hrow("op", "영업이익", "is", "op", 1e8, bold=True)
hrow("da", "감가상각비 (유형, 무형, 사용권)", "da", "total", 1e8); hcalc("ebitda", "공시 기준 EBITDA (영업이익 + 상각비)", lambda c: f"{c}{H['op']}+{c}{H['da']}", N1, bold=True)
hcalc("adjs", "조정항목 (공시로 확인된 비경상 손익)", lambda c: "0", N1); hcalc("aebitda", "조정 EBITDA", lambda c: f"{c}{H['ebitda']}+{c}{H['adjs']}", N1, bold=True)
hcalc("mg", "EBITDA 마진", lambda c: f"{c}{H['ebitda']}/{c}{H['rev']}"); hcalc("opm", "영업이익률", lambda c: f"{c}{H['op']}/{c}{H['rev']}"); hrow("ni", "당기순이익", "is", "ni", 1e8)
r += 1; sec(s, r, "EBITDA 정의 구분"); r += 1; head(s, r, ["구분", "억원", "마진", "설명"]); r += 1
E1 = r; put(s, f"B{r}", "LTM EBITDA (2026.9)"); put(s, f"C{r}", f"=J{H['ebitda']}", N1, b=True); put(s, f"D{r}", f"=C{r}/J{H['rev']}", P1); put(s, f"E{r}", "인수 배수의 분모. 공시 수치만으로 계산", c="666666"); r += 1
E2 = r; put(s, f"B{r}", "정상화 EBITDA (5년 평균 마진 × LTM 매출)"); put(s, f"C{r}", f"=D{r}*J{H['rev']}", N1, b=True); put(s, f"D{r}", f"=SUM(C{H['ebitda']}:G{H['ebitda']})/SUM(C{H['rev']}:G{H['rev']})", P1); put(s, f"E{r}", "2021~2025년 매출가중 평균. 경기 중간 수준의 수익성", c="666666"); r += 1
E3 = r; put(s, f"B{r}", "거래종결 시점 추정 EBITDA (LTM 2027.6E)"); put(s, f"E{r}", "Operating_Model의 선택 시나리오", c="666666"); r += 1
put(s, f"B{r}", "조정 EBITDA의 조정액은 0으로 둠. 3분기 순이익 급감은 영업외 외환손실이라 EBITDA에 영향이 없고, 경상개발비 증가와 지주사 자문료는 비경상 여부를 공시로 확인할 수 없어 실사 항목으로 분류", c="666666", sz=9); r += 2
AS["ltm"], AS["norm"], AS["normm"] = f"Historical!$C${E1}", f"Historical!$C${E2}", f"Historical!$D${E2}"
head(s, r, ["현금흐름"] + YC + ["LTM 26.9"]); r += 1
for k, l in [("cfo", "영업활동현금흐름"), ("capex", "유형자산 취득"), ("intang", "무형자산 취득"), ("grant", "정부보조금"), ("lease", "리스부채 지급"), ("dividend", "배당금 지급"), ("tax_paid", "법인세 납부")]: hrow("cf_" + k, l, "cf", k, 1e8)
hcalc("fcf", "잉여현금흐름 (영업CF - 투자 + 보조금 - 리스)", lambda c: f"SUM({c}{H['cf_cfo']}:{c}{H['cf_lease']})", N1, bold=True); hcalc("conv", "현금전환율 (FCF ÷ EBITDA)", lambda c: f"{c}{H['fcf']}/{c}{H['ebitda']}"); hcalc("cxd", "유형자산 투자 ÷ 상각비", lambda c: f"-{c}{H['cf_capex']}/{c}{H['da']}")
r += 1; BC = ["2021", "2022", "2023", "2024", "2025", "2026.9"]; head(s, r, ["재무상태와 회전일"] + BC); r += 1; BR = {}
for k, l in [("cash", "현금및현금성자산"), ("ar", "매출채권"), ("inv", "재고자산"), ("ap", "매입채무"), ("debt", "차입금"), ("lease_l", "리스부채"), ("assets", "자산총계"), ("liab", "부채총계 (9월 말은 분석 조정 후)"), ("equity", "자본총계")]:
    put(s, f"B{r}", l); BR[k] = r
    for i, y in enumerate(BC):
        if ("bs", k, y) in RAW: put(s, f"{L(3 + i)}{r}", f"={R('bs', k, y)}/1E8", N1)
        else: put(s, f"{L(3 + i)}{r}", "별도 표시 없음", c=GRY, al="right")
    r += 1
rc = ["C", "D", "E", "F", "G", "J"]
for k, l, fn in [("ard", "매출채권 회전일", lambda i: f"{L(3 + i)}{BR['ar']}/{rc[i]}{H['rev']}*365"), ("ind", "재고 회전일 (매출원가)", lambda i: f"{L(3 + i)}{BR['inv']}/{rc[i]}{H['cogs']}*365"), ("apd", "매입채무 회전일 (매출원가)", lambda i: f"{L(3 + i)}{BR['ap']}/{rc[i]}{H['cogs']}*365")]:
    put(s, f"B{r}", l); BR[k] = r
    for i in range(6):
        if k == "apd" and i < 2: put(s, f"{L(3 + i)}{r}", "-", al="right"); continue
        put(s, f"{L(3 + i)}{r}", "=" + fn(i), N1)
    r += 1
AS["ind"], AS["apd"] = f"Historical!$H${BR['ind']}", f"Historical!$H${BR['apd']}"
put(s, f"B{r}", "순차입금 (차입금 + 리스 - 현금)", b=True); BR["nd"] = r
for i in range(6): put(s, f"{L(3 + i)}{r}", f"={L(3 + i)}{BR['debt']}+{L(3 + i)}{BR['lease_l']}-{L(3 + i)}{BR['cash']}", N1, b=True)
r += 2; NC = ["2024", "2025", "9M25", "9M26"]; NCL = dict(zip(NC, "CDEF")); head(s, r, ["지역별 매출"] + NC + ["LTM 26.9", "LTM 비중", "1~9월 증감"]); r += 1; RG = {}; g0 = r
for k in ["국내", "아시아", "유럽", "미국", "기타"]:
    put(s, f"B{r}", k); RG[k] = r
    for y in NC: put(s, f"{NCL[y]}{r}", f"={R('region', k, y)}/1E5", N1)
    put(s, f"G{r}", f"=D{r}+F{r}-E{r}", N1); put(s, f"H{r}", f"=G{r}/SUM(G${g0}:G${g0 + 4})", P1); put(s, f"I{r}", f"=F{r}/E{r}-1", P1); r += 1
r += 1; head(s, r, ["비용의 성격별 분류"] + NC + ["LTM 26.9", "매출 대비 2024", "2025", "LTM"]); r += 1; NT = {}
for k in ["재료비", "급여", "소모품비", "외주가공비", "운반보관비", "지급수수료", "판매보증", "기타", "상각비"]:
    put(s, f"B{r}", k); NT[k] = r
    for y in NC: put(s, f"{NCL[y]}{r}", f"={R('nature', k, y)}/1E5", N1)
    put(s, f"G{r}", f"=D{r}+F{r}-E{r}", N1); put(s, f"H{r}", f"=C{r}/F${H['rev']}", P1); put(s, f"I{r}", f"=D{r}/G${H['rev']}", P1); put(s, f"J{r}", f"=G{r}/J${H['rev']}", P1); r += 1
r += 1; head(s, r, ["생산과 관계사", "2024", "2025", "1~9월 2026"]); r += 1
put(s, f"B{r}", "생산실적 ÷ 생산능력 (금액)"); UT = r
for c, y in zip("CDE", ["24", "25", "9m26"]): put(s, f"{c}{r}", f"={RAW['prod_' + y]}/{RAW['capa_' + y]}", P1)
r += 1; put(s, f"B{r}", "특수관계자 매출 비중"); put(s, f"E{r}", f"={RAW['rel_sales_9m']}/{R('is', 'revenue', '9M26')}", P1); RS = r; r += 1
put(s, f"B{r}", "해외법인 영업이익 비중 (단순 합산)"); put(s, f"E{r}", f"=({RAW['china_op']}+{RAW['india_op']})/{R('is', 'op', '9M26')}", P1); OV = r; r += 1
r += 1; sec(s, r, "2026년 9월 말 연결 재무상태표 조정"); r += 1; head(s, r, ["억원", "공시 원문", "분석 조정", "조정 후", "근거"]); r += 1; ADJ = r
for l, x, y in [("자산총계", RAW["rep_assets"], "0"), ("부채총계", RAW["rep_liab"], f"-{RAW['rep_plan_assets']}/1E8"), ("자본총계", RAW["rep_equity"], "0")]:
    put(s, f"B{r}", l); put(s, f"C{r}", f"={x}/1E8", N1); put(s, f"D{r}", f"={y}", N1); put(s, f"E{r}", f"=C{r}+D{r}", N1); r += 1
put(s, f"F{ADJ + 1}", "비유동 순확정급여부채에 확정급여채무 274.7억원 총액이 표시됨. 주석 14의 사외적립자산 267.8억원을 차감. 자본위험 주석의 부채 734.9억원과 일치", c="666666", sz=9)
put(s, f"B{r}", "자산 - 부채 - 자본", b=True)
for c in "CE": put(s, f"{c}{r}", f"=ROUND({c}{ADJ}-{c}{ADJ + 1}-{c}{ADJ + 2},4)", N1, b=True)
put(s, f"F{r}", "12월 23일까지 회사의 정정공시는 없음 (D5). 회사가 확인한 정정이 아니라 주석에 따른 분석 목적의 조정", c="666666", sz=9); MAP["ADJ"] = ADJ; r += 1
widths(s, {"B": 46, **{L(i): 13 for i in range(3, 11)}}); WS[s].freeze_panes = "C5"
MAP["H"], MAP["BR"], MAP["RG"], MAP["NT"], MAP["UT"], MAP["RS"], MAP["OV"] = H, BR, RG, NT, UT, RS, OV

# ───────── 시나리오 블록 (Operating_Model, NWC, CAPEX_DA)
c0 = lambda sc: 3 + (sc - 1) * 10          # LTM 26.9A 열
col = lambda sc, i: L(c0(sc) + 1 + i)       # i=0 종결, 1~7년차
for s, t, sub in [("Operating_Model", "운영 모델", "억원. 시나리오 11개가 오른쪽으로 나란히 계산됨. LTM 26.9A는 실적, 이후는 추정"), ("NWC", "운전자본과 종결 전 현금흐름", "억원. 회전일로 추정. 종결 전 9개월(2026.10~2027.6) 현금흐름을 함께 계산"), ("CAPEX_DA", "투자와 상각", "억원. 종결 열은 9개월분. 기존 자산과 신규 투자의 상각을 나누어 계산")]:
    title(s, t, sub); widths(s, {"B": 40}); WS[s].freeze_panes = "C6"
    for sc in range(1, NS + 1):
        put(s, f"{L(c0(sc))}4", f"=Assumptions!$C${SN0 + sc - 1}", b=True, c=BUR); head(s, 5, ["LTM 26.9A"] + PER, c0(sc))
        for i in range(9): WS[s].column_dimensions[L(c0(sc) + i)].width = 12.5
        WS[s].column_dimensions[L(c0(sc) + 9)].width = 2.5
    put(s, "B5", "억원", b=True, fill=LGT)
OP = {k: 6 + i for i, k in enumerate(["국내", "아시아", "유럽", "미국", "기타지역", "rev", "g", "_1", "재료비", "급여", "소모품비", "외주가공비", "운반보관비", "지급수수료", "판매보증", "기타", "adj", "vcost", "ebitda", "mg", "_2", "da", "ebit", "sga", "cogs"])}
NW = {k: 6 + i for i, k in enumerate(["ard", "ind", "apd", "_1", "ar", "inv", "ap", "nwc", "d", "_2", "h", "cash0", "e9", "inc", "tax", "cx", "dn", "lease", "int", "flow"])}
CX = {k: 6 + i for i, k in enumerate(["m", "g", "i", "tot", "_1", "exist", "new", "rou", "da", "da_ltm"])}
def lab(s, m, d, bold=()):
    for k, l in d.items(): put(s, f"B{m[k]}", l, b=k in bold)
lab("Operating_Model", OP, dict(국내="국내 매출", 아시아="아시아 매출", 유럽="유럽 매출", 미국="미국 매출", 기타지역="기타 지역 매출", rev="매출 합계", g="증가율", 재료비="재료비", 급여="급여", 소모품비="소모품비", 외주가공비="외주가공비", 운반보관비="운반보관비", 지급수수료="지급수수료", 판매보증="판매보증비", 기타="기타비용", adj="환율과 판가 시차, 개선 효과", vcost="가치 개선 실행 비용", ebitda="EBITDA", mg="EBITDA 마진", da="감가상각비", ebit="영업이익", sga="판매비와관리비", cogs="매출원가"), ("rev", "ebitda", "ebit"))
lab("NWC", NW, dict(ard="매출채권 회전일", ind="재고 회전일", apd="매입채무 회전일", ar="매출채권", inv="재고자산", ap="매입채무", nwc="순운전자본", d="순운전자본 증가", h="종결 전 9개월 현금흐름 (종결 열)", cash0="가용현금 (현금 + 단기금융상품 - 사용제한)", e9="EBITDA (종결 LTM - 3분기 실적)", inc="이자수익", tax="법인세", cx="투자", dn="순운전자본 증가", lease="리스료", int="기존 차입금 이자", flow="종결 전 9개월 영업현금흐름 (배당, 대여금 회수 전)"), ("nwc", "flow", "h"))
lab("CAPEX_DA", CX, dict(m="유지보수 투자", g="증설과 자동화 투자", i="무형자산 투자", tot="투자 합계", exist="기존 자산 상각", new="신규 투자 상각", rou="사용권자산 상각", da="상각비 (종결 열은 9개월)", da_ltm="상각비 (12개월 기준)"), ("tot", "da"))
hs = lambda k: f"Historical!$J${H[k]}"
land_base = f"(({R('bs', 'ppe', '2026.9')}+{R('bs', 'intang', '2026.9')}-{RAW['land_book']})/1E8)"
for sc in range(1, NS + 1):
    Z = L(c0(sc))
    s = "Operating_Model"; o = OP
    for k, rk in zip(["국내", "아시아", "유럽", "미국", "기타지역"], ["국내", "아시아", "유럽", "미국", "기타"]): put(s, f"{Z}{o[k]}", f"=Historical!$G${RG[rk]}", N1)
    put(s, f"{Z}{o['rev']}", f"=SUM({Z}{o['국내']}:{Z}{o['기타지역']})", N1, b=True)
    for k in ["재료비", "급여", "소모품비", "외주가공비", "운반보관비", "지급수수료", "판매보증", "기타"]: put(s, f"{Z}{o[k]}", f"=Historical!$G${NT[k]}", N1)
    put(s, f"{Z}{o['ebitda']}", f"={Z}{o['rev']}-SUM({Z}{o['재료비']}:{Z}{o['기타']})", N1, b=True); put(s, f"{Z}{o['mg']}", f"={Z}{o['ebitda']}/{Z}{o['rev']}", P1)
    put(s, f"{Z}{o['da']}", f"={hs('da')}", N1); put(s, f"{Z}{o['ebit']}", f"={Z}{o['ebitda']}-{Z}{o['da']}", N1, b=True); put(s, f"{Z}{o['sga']}", f"={hs('sga')}", N1); put(s, f"{Z}{o['cogs']}", f"={Z}{o['rev']}-{Z}{o['ebit']}-{Z}{o['sga']}", N1)
    for i in range(8):
        c, p = col(sc, i), L(c0(sc) + i); s = "Operating_Model"
        for k, dk in zip(["국내", "아시아", "유럽", "미국", "기타지역"], ["g_dom", "g_asia", "g_eu", "g_us", "g_oth"]): put(s, f"{c}{o[k]}", f"={p}{o[k]}*(1+{drv(dk, sc, i)})", N1)
        put(s, f"{c}{o['rev']}", f"=SUM({c}{o['국내']}:{c}{o['기타지역']})", N1, b=True); put(s, f"{c}{o['g']}", f"={c}{o['rev']}/{p}{o['rev']}-1", P1)
        put(s, f"{c}{o['재료비']}", f"={c}{o['rev']}*{drv('mat', sc, i)}", N1)
        put(s, f"{c}{o['급여']}", f"={p}{o['급여']}*(1+{drv('wage', sc, i)}+{a('elas')}*{c}{o['g']})", N1)
        for k in ["소모품비", "외주가공비", "운반보관비", "지급수수료"]: put(s, f"{c}{o[k]}", f"={c}{o['rev']}*${Z}${o[k]}/${Z}${o['rev']}", N1)
        put(s, f"{c}{o['판매보증']}", f"={c}{o['rev']}*{a('war')}", N1); put(s, f"{c}{o['기타']}", f"={c}{o['rev']}*{a('oth')}", N1)
        put(s, f"{c}{o['adj']}", f"={c}{o['rev']}*{drv('m_adj', sc, i)}", N1)
        put(s, f"{c}{o['vcost']}", f"=-Assumptions!{L(5 + i)}${VC['cost']}" if sc == 5 else "=0", N1)
        put(s, f"{c}{o['ebitda']}", f"={c}{o['rev']}-SUM({c}{o['재료비']}:{c}{o['기타']})+{c}{o['adj']}+{c}{o['vcost']}", N1, b=True); put(s, f"{c}{o['mg']}", f"={c}{o['ebitda']}/{c}{o['rev']}", P1)
        put(s, f"{c}{o['da']}", f"=CAPEX_DA!{c}{CX['da_ltm']}", N1); put(s, f"{c}{o['ebit']}", f"={c}{o['ebitda']}-{c}{o['da']}", N1, b=True)
        put(s, f"{c}{o['sga']}", f"={c}{o['rev']}*${Z}${o['sga']}/${Z}${o['rev']}", N1); put(s, f"{c}{o['cogs']}", f"={c}{o['rev']}-{c}{o['ebit']}-{c}{o['sga']}", N1)
        s = "CAPEX_DA"; x = CX; st = "*9/12" if i == 0 else ""
        put(s, f"{c}{x['m']}", f"={drv('cx_m', sc, i)}{st}", N1); put(s, f"{c}{x['g']}", f"={drv('cx_g', sc, i)}{st}", N1); put(s, f"{c}{x['i']}", f"={a('icx')}{st}", N1); put(s, f"{c}{x['tot']}", f"=SUM({c}{x['m']}:{c}{x['i']})", N1, b=True)
        put(s, f"{c}{x['exist']}", f"={land_base}*Assumptions!{L(5 + i)}${EXD}", N1)
        prior = f"+SUM({col(sc, 0)}{x['tot']}:{p}{x['tot']})/{a('life')}" if i else ""
        put(s, f"{c}{x['new']}", f"={c}{x['tot']}/{a('life')}/2{st}{prior}", N1); put(s, f"{c}{x['rou']}", f"={LTM('da', 'rou')}/1E8{st}", N1)
        put(s, f"{c}{x['da']}", f"=SUM({c}{x['exist']}:{c}{x['rou']})", N1, b=True); put(s, f"{c}{x['da_ltm']}", f"={c}{x['da']}" + (f"+{R('da', 'total', '3Q26')}/1E8" if i == 0 else ""), N1)
        s = "NWC"; w = NW
        put(s, f"{c}{w['ard']}", f"={drv('ar', sc, i)}", N1); put(s, f"{c}{w['ind']}", f"={a('ind')}", N1); put(s, f"{c}{w['apd']}", f"={a('apd')}", N1)
        put(s, f"{c}{w['ar']}", f"=Operating_Model!{c}{OP['rev']}*{c}{w['ard']}/365", N1); put(s, f"{c}{w['inv']}", f"=Operating_Model!{c}{OP['cogs']}*{c}{w['ind']}/365", N1); put(s, f"{c}{w['ap']}", f"=Operating_Model!{c}{OP['cogs']}*{c}{w['apd']}/365", N1)
        put(s, f"{c}{w['nwc']}", f"={c}{w['ar']}+{c}{w['inv']}-{c}{w['ap']}", N1, b=True); put(s, f"{c}{w['d']}", f"={c}{w['nwc']}-{p}{w['nwc']}", N1)
    s = "CAPEX_DA"; put(s, f"{Z}{CX['m']}", f"=-{hs('cf_capex')}", N1); put(s, f"{Z}{CX['i']}", f"=-{hs('cf_intang')}", N1); put(s, f"{Z}{CX['tot']}", f"={Z}{CX['m']}+{Z}{CX['i']}", N1, b=True); put(s, f"{Z}{CX['da']}", f"={hs('da')}", N1, b=True)
    s = "NWC"; w = NW
    for k in ("ar", "inv", "ap"): put(s, f"{Z}{w[k]}", f"=Historical!$H${BR[k]}", N1)
    put(s, f"{Z}{w['nwc']}", f"={Z}{w['ar']}+{Z}{w['inv']}-{Z}{w['ap']}", N1, b=True)
    put(s, f"{Z}{w['ard']}", f"={Z}{w['ar']}/Operating_Model!{Z}{OP['rev']}*365", N1); put(s, f"{Z}{w['ind']}", f"={a('ind')}", N1); put(s, f"{Z}{w['apd']}", f"={a('apd')}", N1)
    c = col(sc, 0)
    put(s, f"{c}{w['cash0']}", f"=({R('bs', 'cash', '2026.9')}+{RAW['st_deposit']}-{RAW['restricted']})/1E8", N1)
    put(s, f"{c}{w['e9']}", f"=Operating_Model!{c}{OP['ebitda']}-({R('is', 'op', '3Q26')}+{R('da', 'total', '3Q26')})/1E8", N1)
    put(s, f"{c}{w['inc']}", f"={c}{w['cash0']}*{a('cy')}*9/12", N1); put(s, f"{c}{w['tax']}", f"=-MAX(0,{c}{w['e9']}-CAPEX_DA!{c}{CX['da']}+{c}{w['inc']})*{a('tax')}", N1)
    put(s, f"{c}{w['cx']}", f"=-CAPEX_DA!{c}{CX['tot']}", N1); put(s, f"{c}{w['dn']}", f"=-{c}{w['d']}", N1); put(s, f"{c}{w['lease']}", f"=-CAPEX_DA!{c}{CX['rou']}", N1)
    put(s, f"{c}{w['int']}", f"=-{R('bs', 'debt', '2026.9')}/1E8*{RAW['debt_rate']}*9/12", N1); put(s, f"{c}{w['flow']}", f"=SUM({c}{w['e9']}:{c}{w['int']})", N1, b=True)
put("Historical", f"C{E3}", f"=INDEX(Operating_Model!$A${OP['ebitda']}:${L(c0(NS) + 9)}${OP['ebitda']},({a('sel')}-1)*10+4)", N1, b=True); put("Historical", f"D{E3}", f"=INDEX(Operating_Model!$A${OP['mg']}:${L(c0(NS) + 9)}${OP['mg']},({a('sel')}-1)*10+4)", P1)
LASTC = L(c0(NS) + 9)
def opv(sheet, row, scen, i): return f"INDEX({sheet}!$A${row}:${LASTC}${row},({scen}-1)*10+{4 + i})"

# ───────── Sources_Uses
s = "Sources_Uses"; title(s, "인수대금, 기업가치, 자금 조달", "억원. 개인 가상 검토이며 확약된 금융이나 실제 매각 절차가 아님"); SU = {}; r = 4
def su(k, l, f, fmt=N1, w="", b=False, sh="Sources_Uses"):
    global r
    put(sh, f"B{r}", l, b=b); put(sh, f"C{r}", f, fmt, b=b); put(sh, f"D{r}", w, c="666666", sz=9); SU[k] = f"{sh}!$C${r}"; r += 1
z = lambda k: SU[k]; q = lambda k: SU[k].split("!")[1]
b26_ = lambda k: f"{R('bs', k, '2026.9')}/1E8"
sec(s, r, "1. 평가기준일 시장 EV (거래분석용 조정 EV: 비교기업용 EV + 순확정급여부채)"); r += 1; head(s, r, ["항목", "값", "설명"]); r += 1
su("sh", "발행주식총수 (백만주)", f"={RAW['shares']}/1E6", '#,##0.00', "자기주식 없음. 희석증권 없음 (기본주당이익 = 희석주당이익)"); su("mc", "시가총액", f"={a('px0')}*{RAW['shares']}/1E8")
su("cash", "차감: 현금및현금성자산", f"=-{b26_('cash')}"); su("dep", "차감: 단기금융상품 (사용제한 제외)", f"=-({RAW['st_deposit']}-{RAW['restricted']})/1E8"); su("debt", "가산: 차입금", f"={b26_('debt')}"); su("lea", "가산: 리스부채", f"={b26_('lease_l')}", N1, "EBITDA에서 리스료를 빼지 않으므로 부채에 포함하고, CFADS에서는 리스료를 차감")
su("dbl", "가산: 순확정급여부채 (세후)", f"={RAW['net_dbl']}/1E8*(1-{a('tax')})", N1, "주석 14의 순액 7.0억원에 법인세율을 적용. 재무상태표 표시 금액 274.7억원은 사외적립자산 차감 전 총액")
su("evm", "시장 EV", f"=SUM({q('mc')}:{q('dbl')})", b=True); su("ncadj", "9월 말 순현금 (공시 기준)", f"={q('mc')}-{q('evm')}"); su("mm", "시장 EV ÷ LTM EBITDA", f"={q('evm')}/{a('ltm')}", X2, "관계사 대여금과 지분을 빼지 않은 값. 이 자산의 가치는 배수에 섞여 있음", True); su("mm2", "시장 EV ÷ 정상화 EBITDA", f"={q('evm')}/{a('norm')}", X2)
su("mmx", "참고: 관계사 자산을 장부금액으로 빼면", f"=({q('evm')}-({RAW['loan_dy']}+{RAW['loan_dya']})/1E8-{b26_('assoc')})/{a('ltm')}", X2, "대여금 256억원과 지분 220억원을 장부대로 인정하면 영업 가치가 거의 남지 않음. 시장이 장부금액대로 보지 않는다는 뜻")
su("evs", "참고: 비교기업용 EV (퇴직급여 제외)", f"={q('evm')}-{q('dbl')}", N1, "Screening 시트의 EV. 비교기업의 순확정급여부채를 같은 기준으로 모으지 않아 여섯 회사 모두 제외"); su("evsd", "거래분석용 EV와의 차이", f"={q('evm')}-{q('evs')}", N1, "세후 순확정급여부채. LTM 배수로 약 0.01배")
r += 1; sec(s, r, "2. 가상 종결 시점 인수 EV (선택 시나리오)"); r += 1; head(s, r, ["항목", "값", "설명"]); r += 1; CLR = r
# 종결 현금은 Cash_Access에서 계산하므로 참조 주소를 미리 정한다
CAR = {k: 6 + i for i, k in enumerate(["dom0", "for0", "flow", "domf", "forf", "up9", "wht9", "ldy", "ldya", "div", "domc", "forc", "mind", "exd", "useU", "lockL", "forX", "ncc"])}
ca = lambda k: f"Cash_Access!$C${CAR[k]}"
su("eq0", "고정 지분대금", f"={a('offer')}*{RAW['shares']}/1E8"); su("ncc", "종결 시점 예상 순현금", f"={ca('ncc')}", N1, "Cash_Access 1번 표"); su("dnc", "9월 말 이후 순현금 증가", f"={q('ncc')}-{q('ncadj')}", N1, "종결 전 영업현금 + 디와이 대여금 회수 - 배당")
su("adj", "매도자에게 지급할 순현금 조정", f"=IF({a('ptype')}=2,{q('dnc')},0)", N1, "고정 지분대금 방식에서는 0. 종결 전 증가분은 인수자에게 귀속되고, 종결 전 배당은 기존 주주에게 귀속")
su("eq", "지분 100% 인수대금", f"={q('eq0')}+{q('adj')}", b=True); su("evc", "종결 시점 인수 EV", f"={q('eq')}-{q('ncc')}", b=True); su("emc", "종결 EV ÷ 종결 LTM EBITDA", f"={q('evc')}/Historical!$C${E3}", X2, "거래 분석용 인수 배수", True)
su("emn", "종결 EV ÷ 정상화 EBITDA", f"={q('evc')}/{a('norm')}", X2); su("prem", "기준주가 대비 프리미엄", f"={a('offer')}/{a('px0')}-1", P1); su("pbr", "인수가 ÷ 장부상 순자산", f"={q('eq')}/({b26_('equity')})", X2)
r += 1; sec(s, r, "3. 회수 시점 EV"); r += 1; head(s, r, ["항목", "값", "설명"]); r += 1
su("xm", "회수 EV/EBITDA", f"={a('xm')}", X2, "인수가격과 연결하지 않은 별도 입력"); RXE = r; r += 2
sec(s, r, "4. Sources & Uses (종결일)"); r += 1; head(s, r, ["Uses", "억원", "비중"]); r += 1; u0 = r
su("u_eq", "지분 인수대금", f"={q('eq')}"); su("u_ref", "기존 차입금 상환", f"={q('debt')}", N1, "10월 만기 차입금. 종결까지 연장한 뒤 상환한다고 가정"); su("u_fee", "거래비용", f"={q('eq')}*{a('deal_fee')}"); r_ff = r; r += 1; su("u_tot", "합계", f"=SUM(C{u0}:C{r - 1})", b=True); ut = r - 1; r += 1
head(s, r, ["Sources", "억원", "비중"]); r += 1; s0 = r
su("tl", "선순위 텀론", f"=MIN({a('lev')}*{a('ltm')},{a('ltv')}*{q('eq')})", N1); su("rcf", "한도대출 (종결 시 미인출)", "=0", N1); su("spe", "Sponsor 자기자본", f"={q('u_tot')}-{q('tl')}-{q('rcf')}", N1); su("s_tot", "합계", f"=SUM(C{s0}:C{r - 1})", b=True); st_ = r - 1
rr = r; r = r_ff; su("u_ff", "금융 수수료", f"={a('ffee')}*({q('tl')}+{a('rlim')})"); r = rr
for i in list(range(u0, ut + 1)): put(s, f"D{i}", f"=C{i}/$C${ut}", P1, al="right")
for i in (s0, s0 + 1, s0 + 2, st_): put(s, f"D{i}", f"=C{i}/$C${st_}", P1, al="right")
su("chk", "Sources - Uses", f"={q('s_tot')}-{q('u_tot')}", N2); su("lv1", "텀론 ÷ LTM EBITDA", f"={q('tl')}/{a('ltm')}", X2); su("lv2", "텀론 ÷ 종결 LTM EBITDA", f"={q('tl')}/Historical!$C${E3}", X2)
put(s, f"B{r}", "대상회사 현금은 SPC가 종결일에 쓸 수 없으므로 Sources에 넣지 않음. 순현금은 EV 계산과 종결 후 상환 재원에만 사용", c="666666", sz=9); r += 2
sec(s, r, "5. 인수구조 비교 (같은 주당 가격)"); r += 1; head(s, r, ["구조", "지분율", "매수 주식 (백만주)", "인수대금", "특징과 판단"]); r += 1; ST0 = r
for l, p, w in [("A. 지분 100% 공개매수 후 상장폐지", "=1", "대상회사 배당이 모두 SPC로 이전. 소수주주가 남으면 상장폐지와 합병이 지연. 분석 기본안"), ("B. 50% + 1주 (의무공개매수 법안 기준)", f"=({RAW['shares']}/2+1)/{RAW['shares']}", "법안은 법사위를 통과했고 본회의 의결 전 (L1). 배당의 절반이 외부 주주에게 나감"), ("C. 디와이 보유 지분만", f"={RAW['dy_shares']}/{RAW['shares']}", "상장 유지로 현금 이전이 제한됨. 법안 시행 시 추가 매수 의무 가능성")]:
    put(s, f"B{r}", l); put(s, f"C{r}", p, P1); put(s, f"D{r}", f"=C{r}*{RAW['shares']}/1E6", N2); put(s, f"E{r}", f"=C{r}*{q('eq')}", N1); put(s, f"F{r}", w, c="666666", sz=9); r += 1
MAP["ST0"] = ST0; widths(s, {"B": 46, "C": 14, "D": 18, "E": 14, "F": 60})

# ───────── Cash_Access
s = "Cash_Access"; title(s, "현금 이전 가능성", "억원. 대상회사와 해외법인의 현금을 나누고, SPC가 상환에 쓸 수 있는 금액만 재원으로 계산"); w9 = lambda k: opv("NWC", NW[k], a("sel"), 0)
sec(s, 4, "1. 종결 시점 현금 (선택 시나리오와 현금 이전 조건)"); head(s, 5, ["항목", "값", "성격", "설명"])
acn = a("acc")
def cr(k, l, f, kind, w="", b=False, fmt=N1):
    rr_ = CAR[k]; put("Cash_Access", f"B{rr_}", l, b=b); put("Cash_Access", f"C{rr_}", "=" + f, fmt, b=b); put("Cash_Access", f"D{rr_}", kind, c="666666", al="center"); put("Cash_Access", f"E{rr_}", w, c="666666", sz=9)
c_ = lambda k: f"C{CAR[k]}"
cr("dom0", "국내 법인 현금, 2026.9", f"{RAW['sep_cash']}/1E8", "공시", "별도 재무상태표"); cr("for0", "해외법인 현금, 2026.9", f"({R('bs', 'cash', '2026.9')}-{RAW['sep_cash']}+{RAW['st_deposit']}-{RAW['restricted']})/1E8", "공시 차감", "연결 현금 - 별도 현금 + 사용제한 없는 단기금융상품. 단기금융상품은 별도 기타금융자산 대부분이 관계사 채권이어서 해외 보유로 간주. 사용제한 6.8억원 제외")
cr("flow", "종결 전 9개월 연결 영업현금흐름", w9("flow"), "추정", "NWC 시트"); cr("domf", "국내 발생분", f"{c_('flow')}*{a('sd')}", "가정"); cr("forf", "해외 발생분", f"{c_('flow')}-{c_('domf')}", "가정"); cr("up9", "해외법인 배당", f"{AC(2, acn)}*MAX(0,{c_('forf')})", "가정"); cr("wht9", "배당 원천세", f"-{c_('up9')}*{a('wht')}", "가정")
cr("ldy", "디와이 대여금 회수", f"{a('r_dy')}*{RAW['loan_dy']}/1E8", "가정", "종결 선행조건"); cr("ldya", "DY America 대여금 회수", f"{a('r_dya')}*{RAW['loan_dya']}/1E8", "가정", "기본은 회수하지 않음"); cr("div", "종결 전 배당 (기존 주주 귀속)", f"Historical!$J${H['cf_dividend']}", "가정", "2025년분과 같은 금액")
cr("domc", "국내 현금, 종결", f"{c_('dom0')}+{c_('domf')}+SUM({c_('up9')}:{c_('div')})", "추정", b=True); cr("forc", "해외 현금, 종결", f"{c_('for0')}+{c_('forf')}-{c_('up9')}", "추정", b=True)
cr("mind", "국내 최소 운영현금", f"({RAW['sep_cogs_9m']}+{RAW['sep_sga_9m']})/9/1E8*{a('months')}", "가정", "별도 월평균 비용 × 개월 수"); cr("exd", "국내 초과현금", f"{c_('domc')}-{c_('mind')}", "추정")
cr("useU", "종결 직후 SPC로 이전 가능", f"{AC(0, acn)}*MAX(0,{c_('exd')})+MIN(0,{c_('exd')})+{AC(3, acn)}*{c_('forc')}*(1-{a('wht')})", "가정", "배당가능이익 한도는 아래 2번 표에서 별도 확인", True); cr("lockL", "국내에 남는 현금", f"{c_('mind')}+(1-{AC(0, acn)})*MAX(0,{c_('exd')})", "추정"); cr("forX", "해외에 남는 현금", f"{c_('forc')}*(1-{AC(3, acn)})", "추정")
cr("ncc", "종결 순현금 (전체 현금 - 차입금 - 리스 - 퇴직급여)", f"{c_('domc')}+{c_('forc')}-{z('debt')}-{z('lea')}-{z('dbl')}", "추정", b=True)
SU["minc"] = ca("mind")
r = 26; sec(s, r, "2. 배당가능이익 참고치 (별도 재무제표, 2026.9)"); r += 1; head(s, r, ["항목", "값", "성격", "설명"]); r += 1; DP = r
for l, f, k, w in [("별도 이익잉여금", f"={RAW['sep_retained']}/1E8", "공시", ""), ("차감: 이익준비금 최대 적립액 (자본금의 50%)", f"=-{RAW['sep_capital']}*0.5/1E8", "추정", "실제 적립액은 분기보고서에 별도 표시되지 않음"), ("배당가능이익 참고치", f"=C{DP}+C{DP + 1}", "추정", "미실현이익, 자본준비금, 임의적립금은 반영하지 않음. 법정 한도는 전문가 산정 필요"), ("5년간 SPC 이전 예상액", None, "추정", "선택 조건의 1~5년차 상환과 이자 합계"), ("한도 이내인지", f"=IF(C{DP + 3}<=C{DP + 2},\"이내\",\"초과\")", "", "금액 기준으로는 배당가능이익보다 현금이 먼저 제약이 됨")]:
    put(s, f"B{r}", l, b=l.startswith("배당가능")); 
    if f: put(s, f"C{r}", f, N1, al="right")
    put(s, f"D{r}", k, c="666666", al="center"); put(s, f"E{r}", w, c="666666", sz=9); r += 1
r += 1; sec(s, r, "3. 과거 현금 이전과 관계기업 자금 지원"); r += 1; TC = F["transfer"]["cols"]; head(s, r, ["억원"] + TC + ["2023~2026.9"]); r += 1; TR = {}
hcol = {"2021": "C", "2022": "D", "2023": "E", "2024": "F", "2025": "G", "9M26": "I"}
def trow(k, l, fn, fmt=N1, b=False, tot="sum"):
    global r
    put("Cash_Access", f"B{r}", l, b=b); TR[k] = r
    for i, y in enumerate(TC): put("Cash_Access", f"{L(3 + i)}{r}", "=" + fn(y, L(3 + i)), fmt, b=b)
    put("Cash_Access", f"I{r}", f"=SUM(E{r}:H{r})" if tot == "sum" else "=" + tot, fmt, b=True); r += 1
trow("con", "연결 잉여현금흐름", lambda y, c: f"Historical!{hcol[y]}{H['fcf']}", b=True); trow("dom", "국내 잉여현금흐름 (해외 배당 제외)", lambda y, c: "(" + "+".join(f"{RAW[('tr', k, y)]}" for k in ("sep_cfo", "sep_capex", "sep_intang", "sep_grant")) + f"-{RAW[('tr', 'sub_div', y)]})/1E8")
trow("shr", "국내 비중", lambda y, c: f"IF({c}{TR['con']}>0,{c}{TR['dom']}/{c}{TR['con']},\"-\")", P1, tot=f"I{r - 1}/I{r - 2}"); trow("sdv", "중국 법인 배당 수취", lambda y, c: f"{RAW[('tr', 'sub_div', y)]}/1E8"); trow("aff", "종속, 관계기업 출자와 대여", lambda y, c: f"({RAW[('tr', 'aff_equity', y)]}+{RAW[('tr', 'aff_loan', y)]})/1E8"); trow("afr", "잉여현금흐름 대비 자금 지원", lambda y, c: f"IF({c}{TR['con']}>0,{c}{TR['aff']}/{c}{TR['con']},\"-\")", P1, tot=f"I{r - 1}/I{TR['con']}")
put(s, f"B{r}", "2023년 이후 출자와 대여는 모두 DY America에 대한 것. 2022년은 상대방을 구분하지 못함. 인도 법인의 배당 실적은 없음", c="666666", sz=9); r += 2
sec(s, r, "4. 관계사 자산 (2026.9)"); r += 1; head(s, r, ["억원", "장부금액", "그중 대여금 원금", "이자 등 기타", "공시 근거와 판단"]); r += 1; AFR = r
for l, x, y, w in [("디와이 기타자산", RAW["loan_dy"], RAW["loan_dy_principal"], "단기대여금 50억원. 종결 전 회수를 선행조건으로 둠"), ("DY America 기타자산", RAW["loan_dya"], RAW["loan_dya_principal"], "장기대여금 205.3억원을 DY America 원금으로 봄 (기말 잔액과 거래내역이 대응). 손실충당금 0. 만기와 담보는 미공시"), ("DY America 지분 33.48%", R("bs", "assoc", "2026.9"), None, "지분법 장부금액. 순자산 676.7억원 × 33.48% + 투자차액 - 미실현손익. 대여금과 별개 자산")]:
    put(s, f"B{r}", l); put(s, f"C{r}", f"={x}/1E8", N1)
    if y: put(s, f"D{r}", f"={y}/1E8", N1); put(s, f"E{r}", f"=C{r}-D{r}", N1)
    put(s, f"F{r}", w, c="666666", sz=9); r += 1
put(s, f"B{r}", "DY America 유동자산 - 유동부채"); put(s, f"C{r}", f"=({RAW['dya_ca']}-{RAW['dya_cl']})/1E8", N1); put(s, f"F{r}", "1~9월 영업이익 78.7억원, 총포괄손실 25.2억원. 지분 100% 기준", c="666666", sz=9); r += 2
CA5 = r; WS[s].freeze_panes = "C4"

# ───────── Debt (선택 시나리오)
s = "Debt"; title(s, "차입금 상환과 재무약정", "억원. 선택한 시나리오와 현금 이전 조건. 이자는 기초 잔액으로 계산해 순환참조가 없으며 상환은 연말에 일어난다고 봄")
put(s, "B3", f"=\"시나리오: \"&INDEX(Assumptions!$C${SN0}:$C${SN0 + NS - 1},{a('sel')})&\"  /  현금 이전 조건: \"&INDEX(Assumptions!$B${ACC0}:$B${ACC0 + len(CA['cases']) - 1},{acn})", b=True)
head(s, 4, ["", "종결 27.6E"] + PER[1:]); yc = lambda t: L(3 + t)
ROWS = [("S", "1. 연결 영업현금흐름"), ("ebitda", "EBITDA"), ("tax0", "법인세 (SPC 이자 공제 전)"), ("cx", "투자"), ("dn", "순운전자본 증가"), ("lea", "리스료"), ("op", "영업현금흐름 (CFADS)"), ("sv", "이자 공제에 따른 세금 절감"), ("S", "2. 국내와 해외로 나눈 현금흐름"), ("dom", "국내 현금흐름"), ("fgn", "해외 현금흐름"), ("up", "해외법인 배당"), ("wht", "배당 원천세"), ("gap", "해외법인 부족액 지원"), ("keep", "국내에 유보되는 금액"), ("flow", "SPC 상환에 쓸 수 있는 현금흐름"),
        ("S", "3. SPC 상환 재원"), ("U0", "기초 이전 가능 현금"), ("itl", "텀론 이자"), ("ircf", "한도대출 이자와 미사용 수수료"), ("mand", "필수 원금상환 (만기 포함)"), ("av", "조기상환 가능 현금 (음수는 부족액)"), ("draw", "한도대출 인출"), ("rr", "한도대출 상환"), ("cure", "추가 자기자본 필요액"), ("sw", "텀론 조기상환"), ("U", "기말 이전 가능 현금"), ("Lk", "기말 국내 유보현금"), ("X", "기말 해외 현금"), ("cash", "기말 현금 합계"),
        ("S", "4. 차입금 잔액"), ("tl0", "텀론 기초"), ("tl1", "텀론 기말"), ("rc0", "한도대출 기초"), ("rc1", "한도대출 기말"), ("fb", "이연 금융수수료 잔액"), ("S", "5. 상환 능력"), ("dscr", "DSCR (SPC 이전 가능 현금 기준)"), ("dcon", "참고: 연결 CFADS 기준 DSCR"), ("icr", "이자보상배율"), ("gl", "총차입금 ÷ EBITDA"), ("nl", "순차입금 ÷ EBITDA (국내 현금만 차감)"), ("S", "6. 가상 재무약정 판정"), ("f1", "총차입금"), ("f2", "순차입금"), ("f3", "DSCR"), ("f4", "이자보상배율"), ("f5", "최소현금과 추가 자기자본"), ("f6", "만기 상환")]
pos, r = {}, 5
for k, l in ROWS:
    if k == "S": r += 1; sec(s, r, l); r += 1; continue
    pos[k] = r; put(s, f"B{r}", l, b=k in ("op", "flow", "cash", "tl1", "dscr")); r += 1
g = lambda k, c: f"{c}{pos[k]}"; DBEND = r
for k, v in (("U", ca("useU")), ("Lk", ca("lockL")), ("X", ca("forX")), ("tl1", z("tl")), ("rc1", z("rcf")), ("fb", z("u_ff"))): put(s, f"C{pos[k]}", "=" + v, N1, b=k == "tl1")
put(s, f"C{pos['cash']}", f"=C{pos['U']}+C{pos['Lk']}+C{pos['X']}", N1, b=True); put(s, f"C{pos['gl']}", f"=C{pos['tl1']}/{a('ltm')}", X2)
lim0 = f"IF({z('tl')}>0,{a('rlim')},0)"; tlf = f"({a('ffee')}*{z('tl')})"; rcff = f"({z('u_ff')}-{tlf})"
for t in range(1, 8):
    c, p = yc(t), yc(t - 1); G = lambda k, v, f=N1, b=False: put(s, g(k, c), "=" + v, f, b=b)
    X_ = lambda k: g(k, c); own = f"({X_('tl0')}+{X_('rc0')}>0.000001)"; aD, aF, shs = AC(1, acn), AC(2, acn), AC(4, acn); sel = a("sel")
    incd, incx = f"({g('U', p)}+{g('Lk', p)})*{a('cy')}", f"{g('X', p)}*{a('cy')}"
    G("ebitda", opv("Operating_Model", OP["ebitda"], sel, t)); da_ = opv("CAPEX_DA", CX["da"], sel, t); G("tax0", f"-MAX(0,{X_('ebitda')}-{da_}+{incd}+{incx})*{a('tax')}"); G("cx", "-" + opv("CAPEX_DA", CX["tot"], sel, t)); G("dn", "-" + opv("NWC", NW["d"], sel, t)); G("lea", "-" + opv("CAPEX_DA", CX["rou"], sel, t)); G("op", f"SUM({c}{pos['ebitda']}:{c}{pos['lea']})", b=True)
    G("sv", f"-{X_('tax0')}-MAX(0,{X_('ebitda')}-{da_}+{incd}+{incx}-IF({t}>={shs},-{X_('itl')}-{X_('ircf')}+IF({t}<={a('mat')},{z('u_ff')}/{a('mat')},0),0))*{a('tax')}")
    G("dom", f"{a('sd')}*{X_('op')}+{incd}+{X_('sv')}-{a('lend')}"); G("fgn", f"(1-{a('sd')})*{X_('op')}+{incx}"); G("up", f"{aF}*MAX(0,{X_('fgn')})"); G("wht", f"-{X_('up')}*{a('wht')}"); G("gap", f"-MAX(0,-({g('X', p)}+{X_('fgn')}-{X_('up')}))"); G("keep", f"-(1-{aD})*MAX(0,{X_('dom')})"); G("flow", f"{X_('dom')}+SUM({c}{pos['up']}:{c}{pos['keep']})", b=True)
    G("U0", g("U", p)); G("tl0", g("tl1", p)); G("rc0", g("rc1", p)); G("itl", f"-{X_('tl0')}*({a('cd')}+{a('spr')})"); G("ircf", f"-{X_('rc0')}*({a('cd')}+{a('rspr')})-IF({t}<={a('mat')},({lim0}-{X_('rc0')})*{a('rund')},0)")
    G("mand", f"-MIN({X_('tl0')},IF({t}={a('mat')},{X_('tl0')},Assumptions!{L(5 + t)}${AMR}*{z('tl')}))"); G("av", f"{X_('U0')}+{X_('flow')}+SUM({c}{pos['itl']}:{c}{pos['mand']})")
    G("draw", f"MIN(MAX(0,IF({t}<{a('mat')},{lim0},0)-{X_('rc0')}),MAX(0,-{X_('av')}))"); G("rr", f"-IF({t}={a('mat')},{X_('rc0')},MIN({X_('rc0')},MAX(0,{X_('av')})))"); G("cure", f"MAX(0,-{X_('av')})-{X_('draw')}+IF({t}={a('mat')},MAX(0,{X_('rc0')}-MAX(0,{X_('av')})),0)"); G("sw", f"-MIN({X_('tl0')}+{X_('mand')},{a('sweep')}*MAX(0,{X_('av')}+{X_('rr')}))")
    G("U", f"SUM({c}{pos['av']}:{c}{pos['sw']})"); G("Lk", f"{g('Lk', p)}-{X_('keep')}"); G("X", f"MAX(0,{g('X', p)}+{X_('fgn')}-{X_('up')})"); G("cash", f"SUM({c}{pos['U']}:{c}{pos['X']})", b=True)
    G("tl1", f"{X_('tl0')}+{X_('mand')}+{X_('sw')}", b=True); G("rc1", f"{X_('rc0')}+{X_('draw')}+{X_('rr')}"); G("fb", f"IF({t}>={a('mat')},0,{tlf}*MIN(1-{t}/{a('mat')},IF({z('tl')}>0,{X_('tl1')}/{z('tl')},0))+{rcff}*(1-{t}/{a('mat')}))")
    svc = f"-({X_('itl')}+{X_('ircf')}+{X_('mand')})"; na = '"차입금 없음"'
    G("dscr", f"IF{own[:-1]},{X_('flow')}/({svc}),{na})", X2, True); G("dcon", f"IF{own[:-1]},({X_('op')}+{X_('sv')})/({svc}),{na})", X2); G("icr", f"IF{own[:-1]},{X_('ebitda')}/-({X_('itl')}+{X_('ircf')}),{na})", X1)
    G("gl", f"IF({X_('ebitda')}>0,({X_('tl1')}+{X_('rc1')})/{X_('ebitda')},IF({X_('tl1')}+{X_('rc1')}>0.000001,99,0))", X2); nd = f"({X_('tl1')}+{X_('rc1')}-{X_('U')}-{X_('Lk')})"; G("nl", f"IF({X_('ebitda')}>0,{nd}/{X_('ebitda')},IF({nd}>0,99,0))", X2)
    G("f1", f"IF({X_('gl')}<={a('c_lev')},\"충족\",\"위반\")"); G("f2", f"IF({X_('nl')}<={a('c_net')},\"충족\",\"위반\")"); G("f3", f"IF(ISNUMBER({X_('dscr')}),IF({X_('dscr')}>={a('c_dscr')},\"충족\",\"위반\"),\"해당 없음\")"); G("f4", f"IF(ISNUMBER({X_('icr')}),IF({X_('icr')}>={a('c_icr')},\"충족\",\"위반\"),\"해당 없음\")"); G("f5", f"IF({X_('cure')}<0.0001,\"충족\",\"추가자본 필요\")"); G("f6", f"IF({t}={a('mat')},IF({X_('cure')}<0.0001,\"상환\",\"추가자본 필요\"),\"-\")")
    for k in ("f1", "f2", "f3", "f4", "f5", "f6", "icr", "dscr", "dcon"): WS[s][g(k, c)].alignment = Alignment(horizontal="right")
WS[s].conditional_formatting.add(f"D{pos['f1']}:J{pos['f6']}", FormulaRule(formula=[f'OR(D{pos["f1"]}="위반",D{pos["f1"]}="추가자본 필요")'], font=Font(color=BUR, bold=True)))
put(s, f"B{DBEND + 1}", "약정을 위반하면 대주의 유예나 리파이낸싱이 필요하므로 정상 투자안으로 보지 않음. 배당가능이익, 합병형 LBO의 배임 위험, 해외 배당 원천세는 전문가 검토가 필요함", c="666666", sz=9)
widths(s, {"B": 40, **{L(i): 13 for i in range(3, 11)}}); WS[s].freeze_panes = "C5"; MAP["DB"] = pos; dd = lambda k, t: f"Debt!{yc(t)}{pos[k]}"
put("Cash_Access", f"C{DP + 3}", f"=-SUM(Debt!D{pos['itl']}:H{pos['mand']})-SUM(Debt!D{pos['sw']}:H{pos['sw']})-SUM(Debt!D{pos['rr']}:H{pos['rr']})", N1, al="right")
hh = lambda k: f"INDEX(Debt!$D${pos[k]}:$J${pos[k]},{a('hold')})"
rr = r; r = RXE; put("Sources_Uses", f"B{r}", "회수 EV (선택 보유기간)", b=True); put("Sources_Uses", f"C{r}", f"={hh('ebitda')}*{a('xm')}", N1, b=True); SU["evx"] = f"Sources_Uses!$C${r}"; put("Sources_Uses", f"D{r}", "세 시점의 EV는 정의와 기준일이 달라 서로 바꿔 쓰지 않음", c="666666", sz=9); r = rr

# ───────── Fin_Statements
s = "Fin_Statements"; title(s, "추정 재무제표", "억원. 선택 시나리오. 장부금액을 유지한 가상 Pro Forma이며 취득자산의 공정가치 배분(PPA)은 하지 않음")
FS = {}; r = 4; head(s, r, ["손익계산서", "9개월 27.6E", None, None, None] + PER[1:]); r += 1; fc = lambda t: L(6 + t)
def frow(k, l, fn, st=None, b=False, fmt=N1):
    global r
    put("Fin_Statements", f"B{r}", l, b=b); FS[k] = r
    if st: put("Fin_Statements", f"C{r}", "=" + st, fmt, b=b)
    for t in range(1, 8): put("Fin_Statements", f"{fc(t)}{r}", "=" + fn(t, fc(t)), fmt, b=b)
    r += 1
ov = lambda sh, m, k, t: opv(sh, m[k], a("sel"), t); f_ = lambda k, c: f"{c}{FS[k]}"; dp = lambda k, t: f"Debt!{yc(t - 1)}{pos[k]}"
frow("rev", "매출", lambda t, c: ov("Operating_Model", OP, "rev", t), f"{ov('Operating_Model', OP, 'rev', 0)}-{R('is', 'revenue', '3Q26')}/1E8", True); frow("cogs", "매출원가", lambda t, c: "-" + ov("Operating_Model", OP, "cogs", t)); frow("sga", "판매비와관리비", lambda t, c: "-" + ov("Operating_Model", OP, "sga", t))
frow("ebit", "영업이익", lambda t, c: f"SUM({c}{FS['rev']}:{c}{FS['sga']})", f"{ov('NWC', NW, 'e9', 0)}-{ov('CAPEX_DA', CX, 'da', 0)}", True)
frow("da", "상각비 (비용에 포함)", lambda t, c: ov("CAPEX_DA", CX, "da", t), ov("CAPEX_DA", CX, "da", 0)); frow("eb", "EBITDA", lambda t, c: f"{f_('ebit', c)}+{f_('da', c)}", f"C{r - 2}+C{r - 1}", True)
frow("int", "이자비용", lambda t, c: f"{dd('itl', t)}+{dd('ircf', t)}", ov("NWC", NW, "int", 0)); frow("am", "금융수수료 상각 (조기상환분은 즉시 비용)", lambda t, c: f"{dd('fb', t)}-{dp('fb', t)}"); frow("inc", "이자수익", lambda t, c: f"{dp('cash', t)}*{a('cy')}", ov("NWC", NW, "inc", 0))
frow("pbt", "세전이익", lambda t, c: f"{f_('ebit', c)}+SUM({c}{FS['int']}:{c}{FS['inc']})", f"C{FS['ebit']}+SUM(C{FS['int']}:C{FS['inc']})"); frow("tax", "법인세", lambda t, c: f"{dd('tax0', t)}+{dd('sv', t)}", ov("NWC", NW, "tax", 0)); frow("wht", "해외 배당 원천세", lambda t, c: dd("wht", t), ca("wht9")); frow("ni", "당기순이익", lambda t, c: f"{f_('pbt', c)}+{f_('tax', c)}+{f_('wht', c)}", f"SUM(C{FS['pbt']}:C{FS['wht']})", True)
r += 1; head(s, r, ["현금흐름표", "9개월 27.6E", None, None, None] + PER[1:]); r += 1
frow("c_ni", "당기순이익", lambda t, c: f_("ni", c), f"C{FS['ni']}"); frow("c_da", "상각비", lambda t, c: f"{f_('da', c)}-{f_('am', c)}", f"C{FS['da']}"); frow("c_wc", "순운전자본 변동", lambda t, c: dd("dn", t), ov("NWC", NW, "dn", 0)); frow("cfo", "영업활동현금흐름", lambda t, c: f"SUM({c}{FS['c_ni']}:{c}{FS['c_wc']})", f"SUM(C{FS['c_ni']}:C{FS['c_wc']})", True)
frow("cx", "투자", lambda t, c: dd("cx", t), ov("NWC", NW, "cx", 0)); frow("ln", "관계사 대여금 회수와 추가 지원", lambda t, c: f"-{a('lend')}", f"{ca('ldy')}+{ca('ldya')}"); frow("ls", "리스료", lambda t, c: dd("lea", t), ov("NWC", NW, "lease", 0)); frow("dv", "배당", lambda t, c: "0", ca("div")); frow("tlr", "텀론 상환", lambda t, c: f"{dd('mand', t)}+{dd('sw', t)}"); frow("rcn", "한도대출 순증감", lambda t, c: f"{dd('draw', t)}+{dd('rr', t)}"); frow("cu", "추가 자기자본", lambda t, c: dd("cure", t))
frow("net", "현금 증감", lambda t, c: f"SUM({c}{FS['cfo']}:{c}{FS['cu']})", f"SUM(C{FS['cfo']}:C{FS['cu']})", True)
r += 1; head(s, r, ["재무상태표", "2026.9 조정 후", "종결 직전 27.6E", "인수 조정", "종결 직후 27.6PF"] + PER[1:]); r += 1
b26 = lambda k: f"{R('bs', k, '2026.9')}/1E8"
BSL = [("bcash", "현금 (단기금융상품 포함)"), ("bar", "매출채권"), ("binv", "재고자산"), ("bfix", "유무형자산"), ("brou", "사용권자산"), ("bass", "관계기업투자"), ("both", "기타자산 (관계사 대여금 포함)"), ("bfee", "이연 금융수수료"), ("bgw", "가상 영업권"), ("bta", "자산총계"), ("bap", "매입채무"), ("bold", "기존 차입금"), ("btl", "텀론"), ("brc", "한도대출"), ("bls", "리스부채"), ("bol", "기타부채"), ("btl_", "부채총계"), ("beq", "자본총계"), ("bchk", "검증: 자산 - 부채 - 자본")]
for k, l in BSL: put(s, f"B{r}", l, b=k in ("bta", "btl_", "beq")); FS[k] = r; r += 1
def S(k, c, v, b=False, fmt=N1): put("Fin_Statements", f"{c}{FS[k]}", "=" + v, fmt, b=b)
S("bcash", "C", ov("NWC", NW, "cash0", 0)); [S(x, "C", b26(y)) for x, y in [("bar", "ar"), ("binv", "inv"), ("brou", "rou"), ("bass", "assoc"), ("bap", "ap"), ("bold", "debt"), ("bls", "lease_l"), ("bol", "oth_l")]]
S("bfix", "C", f"{b26('ppe')}+{b26('intang')}"); S("both", "C", f"({R('bs', 'deriv_a', '2026.9')}+{R('bs', 'ofa_c', '2026.9')}+{R('bs', 'oca', '2026.9')}+{R('bs', 'ofa_nc', '2026.9')}+{R('bs', 'onca', '2026.9')}-{RAW['st_deposit']}+{RAW['restricted']})/1E8"); S("beq", "C", b26("equity"), True)
S("bcash", "D", f"C{FS['bcash']}+C{FS['net']}")
for x, y in [("bar", "ar"), ("binv", "inv"), ("bap", "ap")]: S(x, "D", ov("NWC", NW, y, 0))
S("bfix", "D", f"C{FS['bfix']}-C{FS['cx']}-(C{FS['da']}+C{FS['ls']})"); S("both", "D", f"C{FS['both']}-C{FS['ln']}"); S("beq", "D", f"C{FS['beq']}+C{FS['ni']}+C{FS['dv']}", True)
for x in ("brou", "bass", "bold", "bls", "bol"): S(x, "D", f"C{FS[x]}")
S("bold", "E", f"-{z('u_ref')}"); S("btl", "E", z("tl")); S("bfee", "E", z("u_ff")); S("bgw", "E", f"MAX(0,{z('eq')}-D{FS['beq']})"); S("beq", "E", f"{z('spe')}-{z('u_fee')}+MAX(0,D{FS['beq']}-{z('eq')})-D{FS['beq']}", True); S("bcash", "E", f"{z('s_tot')}-{z('u_tot')}")
for k, _ in BSL:
    if k not in ("bta", "btl_", "bchk"): S(k, "F", f"D{FS[k]}+E{FS[k]}", k == "beq")
for t in range(1, 8):
    c, p = fc(t), L(5 + t)
    S("bcash", c, f"{p}{FS['bcash']}+{c}{FS['net']}")
    for x, y in [("bar", "ar"), ("binv", "inv"), ("bap", "ap")]: S(x, c, ov("NWC", NW, y, t))
    S("bfix", c, f"{p}{FS['bfix']}-{c}{FS['cx']}-({c}{FS['da']}+{c}{FS['ls']})"); S("bfee", c, dd("fb", t)); S("btl", c, dd("tl1", t)); S("brc", c, dd("rc1", t)); S("beq", c, f"{p}{FS['beq']}+{c}{FS['ni']}+{c}{FS['cu']}", True); S("both", c, f"{p}{FS['both']}-{c}{FS['ln']}")
    for x in ("brou", "bass", "bgw", "bold", "bls", "bol"): S(x, c, f"{p}{FS[x]}")
for c in ["C", "D", "E", "F"] + [fc(t) for t in range(1, 8)]:
    S("bta", c, f"SUM({c}{FS['bcash']}:{c}{FS['bgw']})", True); S("btl_", c, f"SUM({c}{FS['bap']}:{c}{FS['bol']})", True); S("bchk", c, f"ROUND({c}{FS['bta']}-{c}{FS['btl_']}-{c}{FS['beq']},4)", fmt=N2)
put(s, f"B{r}", "장부 순자산과 인수대금의 차이 (가상 Pro Forma 조정)"); put(s, f"C{r}", f"=D{FS['beq']}-{z('eq')}", N1); FS["pf"] = r; r += 1
put(s, f"B{r}", "이 차이는 PPA로 확정되는 염가매수차익이 아님. 실제 회계처리는 식별가능 자산과 부채를 공정가치로 다시 측정한 뒤 결정되며, 상각비와 이연법인세도 달라질 수 있음. 사용권자산은 리스 갱신을 가정해 잔액을 유지하고 리스료와 상각비를 같게 둠", c="666666", sz=9)
widths(s, {"B": 44, **{L(i): 14 for i in range(3, 14)}}); WS[s].freeze_panes = "C5"; MAP["FS"] = FS

# ───────── 엔진 (Case_Engine, Solver)
IN = ["no", "lab", "scen", "price", "debt", "rate", "xm", "hold", "shock", "acc", "rdya", "edya", "vdya", "vstk", "lend"]
CL = ["flow9", "aE", "aD", "aF", "aX", "sh", "dom", "fgn", "ncc", "pay", "tl", "lim", "ff", "eq", "U", "Lk", "X"]
FD = ["E", "tax0", "sv", "dom", "fgn", "up", "flow", "int", "mand", "av", "draw", "rr", "cure", "sw", "U", "Lk", "X", "tl", "rc", "dscr", "icr", "br"]; NF = len(FD)
XF = ["evx", "adj", "cost", "xEQ", "xC", "days", "moic", "irr", "mind", "minU", "fb", "fc", "bin", "lo", "hi", "tg", "ok"]
ic = lambda k: L(1 + (IN + CL).index(k)); Y0 = len(IN + CL) + 1; ec = lambda k, t: L(Y0 + (t - 1) * NF + FD.index(k)); X0 = Y0 + 7 * NF; xc = lambda k: L(X0 + XF.index(k))
KN = dict(no="번호", lab="케이스", scen="시나리오", price="주당 가격", debt="차입금 지정", rate="금리", xm="회수 배수", hold="보유기간", shock="EBITDA 감소율", acc="현금 이전 조건", rdya="DYA 대여금 회수율", edya="배수 반영률", vdya="대여금 회수가치", vstk="지분 회수가치", lend="추가 지원", flow9="종결 전 현금흐름", aE="기존 국내", aD="미래 국내", aF="해외 배당", aX="기존 해외", sh="공제 연차", dom="국내 현금", fgn="해외 현금", ncc="종결 순현금", pay="인수대금", tl="텀론", lim="RCF 한도", ff="금융수수료", eq="자기자본", U="이전 가능", Lk="국내 유보", X="해외 유보",
          E="EBITDA", tax0="세금(공제 전)", sv="절세", fgn_="해외", up="해외 배당", flow="상환가능 CF", int="이자", mand="필수상환", av="가능현금", draw="RCF 인출", rr="RCF 상환", cure="추가자본", sw="조기상환", rc="RCF", dscr="DSCR", icr="ICR", br="위반", evx="회수 EV", adj="대여금 회수 조정", cost="회수비용", xEQ="회수 지분가치", xC="누적 추가자본", days="보유일수", moic="MOIC", irr="IRR", mind="최소 DSCR", minU="최소 이전가능 현금", fb="첫 위반 연차", fc="첫 추가자본 연차", bin="약정과 유동성", lo="하한", hi="상한", tg="목표", ok="만족")
def eng_head(s, t, sub):
    title(s, t, sub)
    for k in IN + CL: put(s, f"{ic(k)}4", KN[k], b=True, fill=LGT, sz=8)
    for t_ in range(1, 8):
        for k in FD: put(s, f"{ec(k, t_)}4", f"{t_}년 {KN[k]}", b=True, fill=LGT, sz=8)
    for k in XF: put(s, f"{xc(k)}4", KN[k], b=True, fill=LGT, sz=8)
    WS[s].freeze_panes = "D5"; widths(s, {"A": 6, "B": 46, "C": 9})
ENG_R = {}; XOV = {}
def eng(s, r, label, scen, price, debt="", rate=None, xm=None, hold=None, shock="0", acc=None, rdya=None, edya=None, vdya=None, vstk=None, lend=None, no=None, fxd=None, mrec=None):
    w = lambda c, v, f=N1: put(s, f"{c}{r}", v if not isinstance(v, str) or v == "" or v.startswith("=") else "=" + v, f, sz=8)
    I = lambda k: f"${ic(k)}{r}"
    w("A", r - 4, "0"); put(s, f"B{r}", label, sz=8); w(ic("scen"), scen, "0"); w(ic("price"), price, N0); w(ic("debt"), debt); w(ic("rate"), rate or f"{a('cd')}+{a('spr')}", P2); w(ic("xm"), xm or a("xm"), X2); w(ic("hold"), hold or a("hold"), "0"); w(ic("shock"), shock, P1); w(ic("acc"), acc or acn, "0")
    for k, v, d_ in (("rdya", rdya, "r_dya"), ("edya", edya, "e_dya"), ("vdya", vdya, "v_dya"), ("vstk", vstk, "v_stk")): w(ic(k), v or a(d_), '0%')
    w(ic("lend"), lend or a("lend")); w(ic("flow9"), opv("NWC", NW["flow"], I("scen"), 0))
    for j, k in enumerate(["aE", "aD", "aF", "aX", "sh"]): w(ic(k), AC(j, I("acc")), "0" if k == "sh" else '0%')
    f9 = f"MAX(0,(1-{a('sd')})*{I('flow9')})"
    w(ic("dom"), f"{ca('dom0')}+{a('sd')}*{I('flow9')}+{I('aF')}*{f9}*(1-{a('wht')})+{ca('ldy')}+{I('rdya')}*{RAW['loan_dya']}/1E8+{ca('div')}"); w(ic("fgn"), f"{ca('for0')}+(1-{a('sd')})*{I('flow9')}-{I('aF')}*{f9}"); w(ic("ncc"), f"{I('dom')}+{I('fgn')}-{z('debt')}-{z('lea')}-{z('dbl')}")
    w(ic("pay"), f"{I('price')}*{RAW['shares']}/1E8+IF({a('ptype')}=2,{I('ncc')}-{z('ncadj')},0)"); w(ic("tl"), f"IF(ISNUMBER({I('debt')}),{I('debt')},MIN({a('lev')}*{a('ltm')},{a('ltv')}*{I('pay')}))"); w(ic("lim"), f"IF({I('tl')}>0,{a('rlim')},0)", N0); w(ic("ff"), f"{a('ffee')}*({I('tl')}+{I('lim')})"); w(ic("eq"), f"{I('pay')}*(1+{a('deal_fee')})+{z('u_ref')}+{I('ff')}-{I('tl')}")
    if fxd or mrec: XOV[f"{s}!{r}"] = dict(fxd=fxd or a("fxd"), mrec=mrec or a("mrec"))
    ex = f"({I('dom')}-{ca('mind')})"; w(ic("U"), f"{I('aE')}*MAX(0,{ex})+MIN(0,{ex})+{I('aX')}*{I('fgn')}*(1-{a('wht')})"); w(ic("Lk"), f"{ca('mind')}+(1-{I('aE')})*MAX(0,{ex})"); w(ic("X"), f"{I('fgn')}*(1-{I('aX')})")
    for t in range(1, 8):
        e = lambda k: f"{ec(k, t)}{r}"; pv = lambda k: f"{ec(k, t - 1)}{r}" if t > 1 else ("0" if k == "rc" else I(k)); o = lambda sh, row: opv(sh, row, I("scen"), t)
        base = f"{e('E')}-{o('CAPEX_DA', CX['da'])}+({pv('U')}+{pv('Lk')}+{pv('X')})*{a('cy')}"; mt = a("mat")
        w(ec("E", t), f"{o('Operating_Model', OP['ebitda'])}*(1-{I('shock')})"); w(ec("tax0", t), f"MAX(0,{base})*{a('tax')}")
        w(ec("int", t), f"{pv('tl')}*{I('rate')}+{pv('rc')}*({a('cd')}+{a('rspr')})+IF({t}<={mt},({I('lim')}-{pv('rc')})*{a('rund')},0)"); w(ec("sv", t), f"{e('tax0')}-MAX(0,{base}-IF({t}>={I('sh')},{e('int')}+IF({t}<={mt},{I('ff')}/{mt},0),0))*{a('tax')}")
        opx = f"({e('E')}-{e('tax0')}-{o('CAPEX_DA', CX['tot'])}-{o('NWC', NW['d'])}-{o('CAPEX_DA', CX['rou'])})"
        w(ec("dom", t), f"{a('sd')}*{opx}+({pv('U')}+{pv('Lk')})*{a('cy')}+{e('sv')}-{I('lend')}"); w(ec("fgn", t), f"(1-{a('sd')})*{opx}+{pv('X')}*{a('cy')}"); w(ec("up", t), f"{I('aF')}*MAX(0,{e('fgn')})")
        w(ec("flow", t), f"{e('dom')}-(1-{I('aD')})*MAX(0,{e('dom')})+{e('up')}*(1-{a('wht')})-MAX(0,-({pv('X')}+{e('fgn')}-{e('up')}))")
        w(ec("mand", t), f"MIN({pv('tl')},IF({t}={mt},{pv('tl')},Assumptions!{L(5 + t)}${AMR}*{I('tl')}))"); w(ec("av", t), f"{pv('U')}+{e('flow')}-{e('int')}-{e('mand')}"); w(ec("draw", t), f"MIN(MAX(0,IF({t}<{mt},{I('lim')},0)-{pv('rc')}),MAX(0,-{e('av')}))"); w(ec("rr", t), f"IF({t}={mt},{pv('rc')},MIN({pv('rc')},MAX(0,{e('av')})))")
        w(ec("cure", t), f"MAX(0,-{e('av')})-{e('draw')}+IF({t}={mt},MAX(0,{pv('rc')}-MAX(0,{e('av')})),0)"); w(ec("sw", t), f"MIN({pv('tl')}-{e('mand')},{a('sweep')}*MAX(0,{e('av')}-{e('rr')}))"); w(ec("U", t), f"{e('av')}+{e('draw')}+{e('cure')}-{e('rr')}-{e('sw')}"); w(ec("Lk", t), f"{pv('Lk')}+(1-{I('aD')})*MAX(0,{e('dom')})"); w(ec("X", t), f"MAX(0,{pv('X')}+{e('fgn')}-{e('up')})")
        w(ec("tl", t), f"{pv('tl')}-{e('mand')}-{e('sw')}"); w(ec("rc", t), f"{pv('rc')}+{e('draw')}-{e('rr')}"); w(ec("dscr", t), f"IF({pv('tl')}+{pv('rc')}>0.000001,{e('flow')}/({e('int')}+{e('mand')}),\"\")", X2); w(ec("icr", t), f"IF({pv('tl')}+{pv('rc')}>0.000001,{e('E')}/{e('int')},\"\")", X1)
        gd = f"({e('tl')}+{e('rc')})"; w(ec("br", t), f"IF(OR(IF(ISNUMBER({e('dscr')}),OR({e('dscr')}<{a('c_dscr')},{e('icr')}<{a('c_icr')}),FALSE),AND({gd}>0.000001,{gd}>{a('c_lev')}*{e('E')}),{gd}-{e('U')}-{e('Lk')}>{a('c_net')}*MAX(0,{e('E')})),1,0)", "0")
    H_ = I("hold"); ch = lambda k: f"CHOOSE({H_}," + ",".join(f"{ec(k, t)}{r}" for t in range(1, 8)) + ")"; x = lambda k: f"{xc(k)}{r}"
    w(xc("evx"), f"{ch('E')}*{I('xm')}"); w(xc("adj"), f"-{a('e_dy')}*{ca('ldy')}-{I('edya')}*{I('rdya')}*{RAW['loan_dya']}/1E8"); w(xc("cost"), f"MAX(0,{x('evx')}+{x('adj')})*{a('exit_cost')}")
    w(xc("xEQ"), f"MAX(0,{x('evx')}+{x('adj')}-{x('cost')}+{ch('U')}+{ch('Lk')}-(1-{mrec or a('mrec')})*{ca('mind')}+{ch('X')}*(1-{a('wht')})*(1-{fxd or a('fxd')})-{ch('tl')}-{ch('rc')}-{z('lea')}-{z('dbl')}+{I('vdya')}*(1-{I('rdya')})*{RAW['loan_dya']}/1E8+{I('vstk')}*{b26_('assoc')})")
    w(xc("xC"), "+".join(f"({t}<={H_})*{ec('cure', t)}{r}" for t in range(1, 8))); w(xc("days"), f"EDATE({a('d_close')},12*{H_})-{a('d_close')}", "0"); w(xc("moic"), f"{x('xEQ')}/({I('eq')}+{x('xC')})", X2); w(xc("irr"), f"IF({x('xC')}>0.000001,\"추가자본 필요\",({x('xEQ')}/{I('eq')})^(365/{x('days')})-1)", P1)
    ds = "MIN(" + ",".join(f"IF(AND({t}<={H_},ISNUMBER({ec('dscr', t)}{r})),{ec('dscr', t)}{r},1E9)" for t in range(1, 8)) + ")"; w(xc("mind"), f"IF({ds}<1E9,{ds},\"-\")", X2); w(xc("minU"), "MIN(" + ",".join(f"IF({t}<={H_},{ec('U', t)}{r},1E9)" for t in range(1, 8)) + ")")
    nest = lambda k, cd: "".join(f"IF(AND({t}<={H_},{ec(k, t)}{r}{cd}),{t}," for t in range(1, 8)) + "\"없음\"" + ")" * 7
    w(xc("fb"), nest("br", "=1"), "0"); w(xc("fc"), nest("cure", ">0.000001"), "0"); w(xc("bin"), f"IF({x('xC')}>0.000001,\"추가자본 필요\",IF(ISNUMBER({x('fb')}),\"약정 위반\",\"충족\"))")
eng_head("Case_Engine", "케이스 계산", "한 행이 하나의 거래. 최소 DSCR, 첫 위반, 추가자본은 보유기간 안에서만 판정. Sensitivity와 Max_Bid 표가 이 행을 참조")
er = 5
def add(key, label, **kw):
    global er
    eng("Case_Engine", er, label, **kw); ENG_R[key] = er; er += 1
CE = lambda k, e: f"=Case_Engine!{xc(k)}{e}"; CI = lambda k, e: f"=Case_Engine!{ic(k)}{e}"
of = a("offer"); add("sel", "현재 선택", scen=a("sel"), price=of)
for sc in range(1, NS + 1): add(("sc", sc, 5), f"{A['scenarios'][sc - 1]}, 5년", scen=str(sc), price=of, hold="5")
for h in (3, 7):
    for sc in (1, 2, 3, 4, 5, 11): add(("sc", sc, h), f"{A['scenarios'][sc - 1]}, {h}년", scen=str(sc), price=of, hold=str(h))
for h in (3, 5, 7): add(("un", h), f"무차입, {h}년", scen="1", price=of, debt="0", hold=str(h))
for k_, x_ in (("low", a("xlow")), ("same", z("emc")), ("high", a("xhigh"))):
    for sc in (1, 2): add(("xm", k_, sc), f"회수 배수 {k_}, {A['scenarios'][sc - 1]}", scen=str(sc), price=of, xm=x_)
add("unsel", "선택 시나리오 무차입", scen=a("sel"), price=of, debt="0")

# ───────── Sensitivity
s = "Sensitivity"; title(s, "시나리오, 민감도, 역스트레스 테스트", "각 칸은 Case_Engine 결과. 추가 자기자본이 필요하면 수익률을 표시하지 않음. 약정 위반으로 표시된 행의 IRR은 대주가 위반을 유예한다는 전제의 계산값이며 정상 투자안이 아님"); SE = {}
yr_ = '0"년차"'
r = 4; sec(s, r, "1. 시나리오별 결과 (현재 인수가격, 5년 보유가 기본)"); r += 1
head(s, r, ["시나리오", "종결 LTM EBITDA", "5년차 매출", "5년차 EBITDA", "IRR 3년", "IRR 5년", "IRR 7년", "MOIC 5년", "최소 DSCR", "첫 약정위반", "추가자본", "상태"]); r += 1; SE["sc"] = r
for sc in range(1, NS + 1):
    e = ENG_R[("sc", sc, 5)]; put(s, f"B{r}", f"=Assumptions!$C${SN0 + sc - 1}")
    put(s, f"C{r}", f"=Operating_Model!{col(sc, 0)}{OP['ebitda']}", N0); put(s, f"D{r}", f"=Operating_Model!{col(sc, 5)}{OP['rev']}", N0); put(s, f"E{r}", f"=Operating_Model!{col(sc, 5)}{OP['ebitda']}", N0)
    put(s, f"G{r}", CE("irr", e), P1, b=True, al="right"); put(s, f"I{r}", CE("moic", e), X2); put(s, f"J{r}", CE("mind", e), X2); put(s, f"K{r}", CE("fb", e), yr_, al="right"); put(s, f"L{r}", CE("xC", e), N0); put(s, f"M{r}", CE("bin", e), al="right")
    for h, c in ((3, "F"), (7, "H")):
        if ("sc", sc, h) in ENG_R: put(s, f"{c}{r}", CE("irr", ENG_R[("sc", sc, h)]), P1, al="right")
    r += 1
put(s, f"B{r}", "무차입 (기본)"); SE["un"] = r
for h, c in ((3, "F"), (5, "G"), (7, "H")): put(s, f"{c}{r}", CE("irr", ENG_R[("un", h)]), P1, al="right")
put(s, f"I{r}", CE("moic", ENG_R[("un", 5)]), X2); r += 2
sec(s, r, "2. 인수가격 사다리"); r += 1; head(s, r, ["주당 가격 (원)", "프리미엄", "지분대금", "종결 EV", "종결 EV ÷ 종결 LTM EBITDA", "기본 IRR", "약세 IRR", "스트레스 IRR", "반덤핑 영향 없음", "기본 MOIC", "비고"]); r += 1; SE["pl"] = r
PL = [8000, 9000, None, 11000, 12000, 13000, 15000, 20000]; NOTE = ["", "", "기준주가", "", "프리미엄 20%", "프리미엄 30%", "프리미엄 50%", "프리미엄 100%"]
for i, p in enumerate(PL):
    put(s, f"B{r}", f"={a('px0')}" if p is None else p, N0, c=None if p is None else BLUE, b=p is None)
    for sc, c in ((1, "G"), (2, "H"), (4, "I"), (11, "J")): add(("pl", i, sc), f"가격 사다리 {i + 1}, {A['scenarios'][sc - 1]}", scen=str(sc), price=f"Sensitivity!$B${r}"); put(s, f"{c}{r}", CE("irr", er - 1), P1, al="right")
    e = ENG_R[("pl", i, 1)]; put(s, f"C{r}", f"=B{r}/{a('px0')}-1", P1); put(s, f"D{r}", CI("pay", e), N0); put(s, f"E{r}", f"=Case_Engine!{ic('pay')}{e}-Case_Engine!{ic('ncc')}{e}", N0); put(s, f"F{r}", f"=E{r}/Operating_Model!{col(1, 0)}{OP['ebitda']}", X2); put(s, f"K{r}", CE("moic", e), X2); put(s, f"L{r}", NOTE[i], c="666666", sz=9); r += 1
r += 1; sec(s, r, "3. 인수가격과 회수 배수 (기본 시나리오 IRR, 두 값은 서로 독립)"); r += 1; SE["g1"] = r
head(s, r, ["주당 가격", "회수 배수 →"]); XMS = [0.5, None, "m", None, 2.0]
for j, v in enumerate([0.5, a("xlow"), a("xm"), a("xhigh"), 2.0]): put(s, f"{L(4 + j)}{r}", v if isinstance(v, float) else "=" + v, X2, b=True, fill=LGT, al="center", c=BLUE if isinstance(v, float) else None)
r += 1
for i, dp_ in enumerate([-2000, -1000, 0, 1500, 3000]):
    put(s, f"B{r}", f"={of}{dp_:+d}" if dp_ else f"={of}", '#,##0"원"', b=True, al="left")
    for j in range(5):
        c = L(4 + j); add(("g1", i, j), f"가격 {dp_:+d}, 회수배수 {j + 1}", scen="1", price=f"Sensitivity!$B${r}", xm=f"Sensitivity!${c}${SE['g1']}"); put(s, f"{c}{r}", CE("irr", er - 1), P1, al="right", b=(i == 2 and j == 2), fill=LGT if i == 2 and j == 2 else None)
    r += 1
r += 1; sec(s, r, "4. 인수금융 규모와 금리 (기본 시나리오 IRR)"); r += 1; SE["g2"] = r; head(s, r, ["텀론 ÷ 지분대금", "텀론 ÷ LTM EBITDA"])
for j, dx in enumerate([-0.02, -0.01, 0, 0.01, 0.02]): put(s, f"{L(4 + j)}{r}", f"={a('cd')}+{a('spr')}{dx:+.2f}" if dx else f"={a('cd')}+{a('spr')}", P2, b=True, fill=LGT, al="center")
r += 1
for i, v in enumerate([0.2, 0.3, None, 0.5, 0.6]):
    put(s, f"B{r}", f"={z('tl')}/{z('eq')}" if v is None else v, P1, b=True, al="left", c=None if v is None else BLUE); put(s, f"C{r}", f"=B{r}*{z('eq')}/{a('ltm')}", X2)
    for j in range(5):
        c = L(4 + j); add(("g2", i, j), f"차입 비중 {i + 1}, 금리 {j + 1}", scen="1", price=of, debt=f"Sensitivity!$B${r}*{z('eq')}", rate=f"Sensitivity!${c}${SE['g2']}"); put(s, f"{c}{r}", CE("irr", er - 1), P1, al="right", b=(i == 2 and j == 2), fill=LGT if i == 2 and j == 2 else None)
    r += 1
r += 1; sec(s, r, "5. EBITDA 감소에 따른 약정과 유동성 (기본 시나리오, 1년차부터 전 기간 감소)"); r += 1; SE["g3"] = r; head(s, r, ["EBITDA 감소율", "3년차 EBITDA", "최소 DSCR", "첫 약정위반", "RCF 최대 잔액", "첫 추가자본", "추가자본 합계", "IRR", "MOIC", "상태"]); r += 1
for i, v in enumerate([0, 0.1, 0.2, 0.3, 0.4, 0.5, 0.6, 0.7]):
    inp(s, f"B{r}", v, '0%'); add(("g3", i), f"EBITDA {v:.0%} 감소", scen="1", price=of, shock=f"Sensitivity!$B${r}"); e = er - 1
    put(s, f"C{r}", f"=Case_Engine!{ec('E', 3)}{e}", N0); put(s, f"D{r}", CE("mind", e), X2); put(s, f"E{r}", CE("fb", e), yr_, al="right"); put(s, f"F{r}", "=MAX(" + ",".join(f"Case_Engine!{ec('rc', t)}{e}" for t in range(1, 6)) + ")", N0); put(s, f"G{r}", CE("fc", e), yr_, al="right"); put(s, f"H{r}", CE("xC", e), N0); put(s, f"I{r}", CE("irr", e), P1, al="right"); put(s, f"J{r}", CE("moic", e), X2); put(s, f"K{r}", CE("bin", e), al="right"); r += 1
r += 1; sec(s, r, "6. 차입 규모별 수익률과 상환 능력"); r += 1; SE["lv"] = r; head(s, r, ["텀론 ÷ LTM EBITDA", "텀론", "기본 IRR", "기본 최소 DSCR", "약세 IRR", "약세 최소 DSCR", "약세 상태", "스트레스 최소 DSCR", "스트레스 추가자본", "해외 배당 중단, 약세 DSCR"]); r += 1
for i, v in enumerate([0.5, 0.75, None, 1.25, 1.5, 2.0]):
    put(s, f"B{r}", v if v is not None else f"={z('lv1')}", X2, c=BLUE if v is not None else None, b=v is None, al="left"); put(s, f"C{r}", f"=B{r}*{a('ltm')}", N0)
    for sc, ac_ in ((1, None), (2, None), (4, None), (2, "4")): add(("lv", i, sc, ac_), f"차입 {i + 1}, {A['scenarios'][sc - 1]} {'해외 배당 중단' if ac_ else ''}", scen=str(sc), price=of, debt=f"Sensitivity!$C${r}", acc=ac_)
    e1, e2, e4, e5 = (ENG_R[("lv", i, k, x_)] for k, x_ in ((1, None), (2, None), (4, None), (2, "4")))
    for c, k, e, f in (("D", "irr", e1, P1), ("E", "mind", e1, X2), ("F", "irr", e2, P1), ("G", "mind", e2, X2), ("H", "bin", e2, None), ("I", "mind", e4, X2), ("J", "xC", e4, N0), ("K", "mind", e5, X2)): put(s, f"{c}{r}", CE(k, e), f, al="right", b=v is None)
    r += 1
SE["end"] = r + 1

# ───────── Solver
eng_head("Solver", "역산 계산", "첫 행에서 상한값을 시험하고, 만족하지 않으면 이분법으로 구간을 절반씩 줄임. 결과는 Max_Bid와 Sensitivity에 표시")
sr = 5; SOL = {}; NIT = 14
def solve(key, label, kind, scen, lo, hi, cond, target="0", **kw):
    """조건이 참에서 거짓으로 한 번 바뀌는 경계. 상한까지 모두 만족하면 상한값을 돌려준다."""
    global sr
    v = {"price": ic("price"), "debt": ic("debt"), "shock": ic("shock")}[kind]; f0 = sr
    for i in range(NIT):
        ar = dict(price=of); ar.update(kw); ar[kind] = str(hi) if i == 0 else f"({xc('lo')}{sr}+{xc('hi')}{sr})/2"
        eng("Solver", sr, f"{label} #{i}", scen, **ar); put("Solver", f"{xc('tg')}{sr}", f"={target}", P1, sz=8)
        if i <= 1: put("Solver", f"{xc('lo')}{sr}", lo, N2, sz=8, c=BLUE); put("Solver", f"{xc('hi')}{sr}", hi, N2, sz=8, c=BLUE)
        else: put("Solver", f"{xc('lo')}{sr}", f"=IF({xc('ok')}{sr - 1}=1,{v}{sr - 1},{xc('lo')}{sr - 1})", N2, sz=8); put("Solver", f"{xc('hi')}{sr}", f"=IF({xc('ok')}{sr - 1}=1,{xc('hi')}{sr - 1},{v}{sr - 1})", N2, sz=8)
        put("Solver", f"{xc('ok')}{sr}", "=IF(" + cond(sr) + ",1,0)", "0", sz=8); sr += 1
    SOL[key] = f"IF(Solver!{xc('ok')}{f0}=1,{hi},IF(Solver!{xc('ok')}{sr - 1}=1,Solver!{v}{sr - 1},Solver!{xc('lo')}{sr - 1}))"
irr_ok = lambda r: f"AND({xc('xC')}{r}<0.000001,{xc('xEQ')}{r}>={ic('eq')}{r}*(1+{xc('tg')}{r})^({xc('days')}{r}/365))"; cov_ok = lambda r: f"{xc('bin')}{r}=\"충족\""
PMAX = 30000

# ───────── Max_Bid
s = "Max_Bid"; title(s, "최대 인수 가능 가격", "회수 배수를 고정한 채 가격만 바꿔 역산. 목표 IRR 가격 상한과 약정, 유동성까지 지키는 가격 상한을 나누어 표시"); MB = {}
NOL = f'[>={PMAX}]"제약 없음";#,##0'
r = 4; sec(s, r, "1. 시나리오와 목표 IRR별 최대 주당 가격 (원)"); r += 1; head(s, r, ["시나리오", "원금 보전", "낮은 목표", "기준 목표", "높은 목표", "약정과 유동성"]); r += 1; tr = r
put(s, f"B{r}", "목표 IRR", b=True); inp(s, f"C{r}", 0, '0.0%'); inp(s, f"D{r}", 0.15, P1); put(s, f"E{r}", f"={a('target')}", P1); inp(s, f"F{r}", 0.25, P1); r += 1; MB["m"] = {}
for sc in (1, 2, 4, 11):
    put(s, f"B{r}", f"=Assumptions!$C${SN0 + sc - 1}")
    for c in "CDEF": solve(("p", sc, c), f"{A['scenarios'][sc - 1]} 목표 {c}", "price", str(sc), 0, PMAX, irr_ok, f"Max_Bid!${c}${tr}"); put(s, f"{c}{r}", "=" + SOL[("p", sc, c)], N0, b=c == "E")
    solve(("cv", sc), f"{A['scenarios'][sc - 1]} 약정", "price", str(sc), 0, PMAX, cov_ok); put(s, f"G{r}", "=" + SOL[("cv", sc)], NOL, al="right"); MB["m"][sc] = r; r += 1
r += 1; sec(s, r, "2. 현금 이전 조건별 가격 상한 (원)"); r += 1; head(s, r, ["현금 이전 조건", "(가) 기본 목표 IRR", "(나) 약세 원금 보전", "(다) 기본 약정과 유동성", "(라) 약세 약정과 유동성", "네 조건을 모두 지키는 가격", "상한을 정한 조건", "현재 가격의 기본 IRR", "기본 최소 DSCR", "약세 최소 DSCR", "약세 상태"]); r += 1; MB["a"] = {}
for i in range(1, 7):
    put(s, f"B{r}", f"=Assumptions!$B${ACC0 + i - 1}", b=i == 1); ac_ = str(i)
    for c, kd, sc, cd, tg in (("C", "i", 1, irr_ok, a("target")), ("D", "b", 2, irr_ok, "0"), ("E", "c", 1, cov_ok, "0"), ("F", "d", 2, cov_ok, "0")): solve(("ac", i, kd), f"조건 {i} {kd}", "price", str(sc), 0, PMAX, cd, tg, acc=ac_); put(s, f"{c}{r}", "=" + SOL[("ac", i, kd)], NOL, al="right")
    put(s, f"G{r}", f"=FLOOR(MIN(C{r}:F{r}),100)", N0, b=True); put(s, f"H{r}", f"=INDEX({{\"목표 IRR\",\"약세 원금 보전\",\"기본 약정\",\"약세 약정\"}},MATCH(MIN(C{r}:F{r}),C{r}:F{r},0))", al="right")
    for sc in (1, 2, 4): add(("ac", i, sc), f"현금 이전 조건 {i}, {A['scenarios'][sc - 1]}", scen=str(sc), price=of, acc=ac_)
    put(s, f"I{r}", CE("irr", ENG_R[("ac", i, 1)]), P1, al="right"); put(s, f"J{r}", CE("mind", ENG_R[("ac", i, 1)]), X2); put(s, f"K{r}", CE("mind", ENG_R[("ac", i, 2)]), X2); put(s, f"L{r}", CE("bin", ENG_R[("ac", i, 2)]), al="right"); MB["a"][i] = r; r += 1
r += 1; sec(s, r, "3. 가격 결정"); r += 1; MB["rule"] = r; a1, a5 = MB["a"][1], MB["a"][5]
for k, l, f, w in [("cap_irr", "목표 수익률 상한", f"=FLOOR(C{a1},100)", "기본 시나리오, 기본 현금 이전 조건에서 목표 IRR을 만족하는 가격"), ("cap", "약정과 유동성까지 지키는 상한 (기본 이전 조건)", f"=G{a1}", "네 조건의 최솟값. 법률, 세무 의견과 해외 배당이 기본 가정대로 확인된 경우에만 유효"), ("cap_eff", "개별 현금 이전 제약 기준 실질 상한", f"=MIN(G{a1}:G{a5})", "국내 이전 절반, 해외 배당 중단, 합병 지연 가운데 하나만 일어날 때 네 조건을 지키는 가격. 둘 이상이 겹치는 경우는 포함하지 않음 (Cash_Access 6번 표)"), ("cap_no", "법률, 세무 의견을 얻지 못한 경우", f"=G{MB['a'][6]}", "기존 현금을 상환에 쓸 수 없는 경우. 이 차입 구조로는 성립하지 않음")]:
    put(s, f"B{r}", l, b=k != "cap_no"); put(s, f"C{r}", f, N0, b=True, c=BUR if k == "cap_eff" else None); put(s, f"D{r}", w, c="666666", sz=9); AS[k] = f"Max_Bid!$C${r}"; MB[k] = r; r += 1
put(s, f"B{r}", "기준주가"); put(s, f"C{r}", f"={a('px0')}", N0); r += 1; put(s, f"B{r}", "목표 수익률 상한의 프리미엄"); put(s, f"C{r}", f"={AS['cap_irr']}/{a('px0')}-1", P1); r += 1; put(s, f"B{r}", "실질 상한의 프리미엄"); put(s, f"C{r}", f"={AS['cap_eff']}/{a('px0')}-1", P1); r += 2
sec(s, r, "4. 조건이 확인될 때의 목표 수익률 상한 (선택한 이전 조건)"); r += 1; head(s, r, ["조건", "최대 주당 가격", "프리미엄", "지분대금", "종결 EV", "텀론", "텀론 ÷ LTM EBITDA", "자기자본", "재입력 IRR", "최소 DSCR", "약정과 유동성", "약세 IRR", "약세 상태", "설명"]); r += 1; MB["c"] = {}
COND = [("base", "기본", "1", {}, "미국 매출 15% 감소, 회수 배수 1.0배"), ("ad", "반덤핑 영향 없음 확인", "11", {}, "미국 매출 감소를 제거"), ("loan1", "DY America 대여금 회수, 배수에 이미 반영", "1", dict(rdya="1", edya="1"), "현금은 늘지만 회수 EV에서 같은 금액을 뺌. 차이는 조기상환 효과"), ("loan0", "DY America 대여금 회수, 배수에 미반영", "1", dict(rdya="1", edya="0"), "시장이 대여금 가치를 전혀 인정하지 않았다고 볼 때의 상단"), ("both", "반덤핑 영향 없음 + 대여금 회수 (배수에 미반영)", "11", dict(rdya="1", edya="0"), "두 조건이 가장 유리하게 확인된 경우"), ("stk", "DY America 지분을 장부금액에 회수", "1", dict(vstk="1"), "시장 배수에 이미 포함됐을 수 있어 이중 계상 위험. 비교용"), ("lend", "DY America 지원이 과거 평균대로 지속", "1", dict(lend="142"), "2023~2026.9 연평균 142억원이 계속 나가는 경우"), ("vcp", "조건부 개선 계획 실현", "5", {}, "실사로 확인되지 않음. 투자판단에 쓰지 않음"), ("xsame", "회수 배수를 종결 인수 배수로 유지", "1", dict(xm=z("emc")), "검토 가격의 종결 EV 배수를 그대로 회수 배수로 쓴 경우. 종결 시점 기준으로 배수 상승이 없음"), ("xlow", "회수 배수 하락", "1", dict(xm=a("xlow")), "인수가격과 무관하게 배수만 하락"), ("xhigh", "회수 배수 상승", "1", dict(xm=a("xhigh")), "비교용. 기본 판단에 쓰지 않음")]
for k, l, sc, kw, w in COND:
    if k in ("base", "ad"): pr = SOL[("p", int(sc), "E")]
    else: solve(("c", k), l, "price", sc, 0, PMAX, irr_ok, a("target"), **kw); pr = SOL[("c", k)]
    put(s, f"B{r}", l, b=k == "base"); put(s, f"C{r}", "=" + pr, N0, b=True); add(("v", k), f"재입력 검증: {l}", scen=sc, price=f"Max_Bid!$C${r}", **kw); e = er - 1; add(("vb", k), f"약세 점검: {l}", scen="2", price=f"Max_Bid!$C${r}", **kw); e2 = er - 1
    put(s, f"D{r}", f"=C{r}/{a('px0')}-1", P1); put(s, f"E{r}", CI("pay", e), N0); put(s, f"F{r}", f"=Case_Engine!{ic('pay')}{e}-Case_Engine!{ic('ncc')}{e}", N0); put(s, f"G{r}", CI("tl", e), N0); put(s, f"H{r}", f"=G{r}/{a('ltm')}", X2); put(s, f"I{r}", CI("eq", e), N0); put(s, f"J{r}", CE("irr", e), P2, al="right"); put(s, f"K{r}", CE("mind", e), X2); put(s, f"L{r}", CE("bin", e), al="right"); put(s, f"M{r}", CE("irr", e2), P1, al="right"); put(s, f"N{r}", CE("bin", e2), al="right"); put(s, f"O{r}", w, c="666666", sz=9); MB["c"][k] = r; r += 1
r += 1; sec(s, r, "5. 차입 여력 (현재 가격에서 약정, 유동성, 만기 상환을 모두 지키는 최대 텀론)"); r += 1; head(s, r, ["시나리오와 현금 이전 조건", "최대 텀론", "÷ LTM EBITDA", "÷ 지분대금", "현재 텀론과 비교"]); r += 1; MB["d"] = {}
for k, l, sc, ac_ in [("1", "기본", "1", None), ("2", "약세", "2", None), ("4", "스트레스", "4", None), ("23", "약세, 국내 현금 절반만 이전", "2", "3"), ("24", "약세, 해외 배당 중단", "2", "4")]:
    solve(("d", k), f"차입 여력 {l}", "debt", sc, 0, 1500, cov_ok, acc=ac_); put(s, f"B{r}", l); put(s, f"C{r}", "=" + SOL[("d", k)], N0, b=True); put(s, f"D{r}", f"=C{r}/{a('ltm')}", X2); put(s, f"E{r}", f"=C{r}/{z('eq')}", P1); put(s, f"F{r}", f"=IF({z('tl')}<=C{r},\"이내\",\"초과\")", al="right"); MB["d"][k] = r; r += 1
put(s, f"B{r}", "현재 가정의 텀론"); put(s, f"C{r}", f"={z('tl')}", N0); put(s, f"D{r}", f"={z('lv1')}", X2); put(s, f"E{r}", f"={z('tl')}/{z('eq')}", P1); r += 1
widths(s, {"B": 50, **{L(i): 17 for i in range(3, 15)}, "O": 60}); WS[s].freeze_panes = "C4"; MAP["MB"] = {**{k: MB[k] for k in ("m", "a", "c", "d", "cap_irr", "cap", "cap_eff", "cap_no")}, "tr": tr}

# 역스트레스와 기타 민감도
s = "Sensitivity"; r = SE["end"]; sec(s, r, "7. 역스트레스 테스트 (현재 가격, 기본 시나리오 EBITDA를 전 기간 같은 비율로 낮춤)"); r += 1; head(s, r, ["질문", "EBITDA 감소율", "3년차 EBITDA", "LTM 대비", "설명"]); r += 1
for k, l, cd, w in [("cov", "약정 위반이 시작되는 수준", cov_ok, "보유현금으로 상환할 수 있어도 약정은 위반"), ("moic", "원금을 회수하지 못하는 수준", irr_ok, "선택 보유기간, MOIC 1.0배"), ("cure", "한도대출을 써도 추가 자기자본이 필요한 수준", lambda q_: f"{xc('xC')}{q_}<0.000001", "만기에 한도대출을 모두 갚지 못하는 경우 포함")]:
    solve(("s", k), l, "shock", "1", 0, 1, cd); put(s, f"B{r}", l); put(s, f"C{r}", "=" + SOL[("s", k)], P1, b=True); put(s, f"D{r}", f"=Operating_Model!{col(1, 3)}{OP['ebitda']}*(1-C{r})", N0); put(s, f"E{r}", f"=D{r}/{a('ltm')}-1", P1); put(s, f"F{r}", w, c="666666", sz=9); SE["rs_" + k] = r; r += 1
e = ENG_R["sel"]; put(s, f"B{r}", "목표 IRR에 필요한 회수 연도 EBITDA (선택 시나리오)"); put(s, f"D{r}", f"=Case_Engine!{xc('evx')}{e}/Case_Engine!{ic('xm')}{e}+(Case_Engine!{ic('eq')}{e}*(1+{a('target')})^(Case_Engine!{xc('days')}{e}/365)-Case_Engine!{xc('xEQ')}{e})/(Case_Engine!{ic('xm')}{e}*(1-{a('exit_cost')}))", N0, b=True); put(s, f"E{r}", f"=D{r}/{a('ltm')}-1", P1); put(s, f"F{r}", "보유기간 중 현금흐름은 그대로 두고 마지막 해 EBITDA만 바꾼 값", c="666666", sz=9); SE["rs_min"] = r; r += 2
sec(s, r, "8. 대금 방식 비교 (기본 시나리오)"); r += 1; head(s, r, ["방식", "인수대금", "종결 EV", "종결 전 현금 귀속", "설명"]); r += 1; SE["pt"] = r
put(s, f"B{r}", "고정 지분대금"); put(s, f"C{r}", f"={z('eq0')}", N1); put(s, f"D{r}", f"=C{r}-{z('ncc')}", N1); put(s, f"E{r}", "인수자"); put(s, f"F{r}", "상장사 공개매수에 맞는 방식. 종결 전 현금 유출을 막는 약정이 필요", c="666666", sz=9); r += 1
put(s, f"B{r}", "종결 순현금 조정"); put(s, f"C{r}", f"={z('eq0')}+{z('dnc')}", N1); put(s, f"D{r}", f"=C{r}-{z('ncc')}", N1); put(s, f"E{r}", "매도자"); put(s, f"F{r}", "비상장 지분 거래에서 흔한 방식. Assumptions의 대금 방식을 2로 바꾸면 전체 모델에 적용", c="666666", sz=9); r += 2
sec(s, r, "9. 회수 비용 (현재 선택)"); r += 1; head(s, r, ["회수 비용 ÷ 회수 EV", "회수 비용", "Sponsor 회수금액", "IRR"]); r += 1; SE["xc"] = r
for v in (0.01, 0.02, 0.03, 0.05):
    inp(s, f"B{r}", v, P1); WS[s][f"B{r}"].alignment = Alignment(horizontal="left"); put(s, f"C{r}", f"=MAX(0,Case_Engine!{xc('evx')}{e}+Case_Engine!{xc('adj')}{e})*B{r}", N1); put(s, f"D{r}", f"=MAX(0,Case_Engine!{xc('xEQ')}{e}+Case_Engine!{xc('cost')}{e}-C{r})", N1); put(s, f"E{r}", f"=IF(Case_Engine!{xc('xC')}{e}>0.000001,\"추가자본 필요\",(D{r}/Case_Engine!{ic('eq')}{e})^(365/Case_Engine!{xc('days')}{e})-1)", P1, al="right"); r += 1
r += 1; sec(s, r, "10. 회수 시 해외 현금의 가치 인정 (현재 가격, 5년 보유)"); r += 1; head(s, r, ["할인율", "인정되는 해외 현금", "기본 회수금액", "기본 MOIC", "기본 IRR", "약세 IRR", "해외 배당 중단 시 기본 IRR", "목표 수익률 가격 (원)", "재입력 IRR"]); r += 1; SE["fx"] = r
for i, v in enumerate((0, 0.25, 0.5, 1.0)):
    inp(s, f"B{r}", v, '0%'); WS[s][f"B{r}"].alignment = Alignment(horizontal="left"); fx = f"Sensitivity!$B${r}"
    for k_, sc, ac_ in (("b", "1", "1"), ("w", "2", "1"), ("n", "1", "4")): add(("fx", i, k_), f"해외 현금 할인 {v:.0%}, {k_}", scen=sc, price=of, hold="5", acc=ac_, fxd=fx)
    solve(("fx", i), f"해외 현금 할인 {v:.0%} 상한", "price", "1", 0, PMAX, irr_ok, a("target"), hold="5", acc="1", fxd=fx); add(("fx", i, "v"), f"재입력 검증: 해외 현금 할인 {v:.0%}", scen="1", price=f"Sensitivity!$I${r}", hold="5", acc="1", fxd=fx)
    eb, ew, en, ev_ = (ENG_R[("fx", i, k_)] for k_ in "bwnv")
    put(s, f"C{r}", f"=Case_Engine!{ec('X', 5)}{eb}*(1-{a('wht')})*(1-B{r})", N1)
    for c, k_, e_, f_m in (("D", "xEQ", eb, N1), ("E", "moic", eb, X2), ("F", "irr", eb, P1), ("G", "irr", ew, P1), ("H", "irr", en, P1), ("J", "irr", ev_, P2)): put(s, f"{c}{r}", CE(k_, e_), f_m, al="right")
    put(s, f"I{r}", "=" + SOL[("fx", i)], N0, b=True); r += 1
put(s, f"B{r}", "할인율은 매수자가 실제로 요구하는 값이 아니라 가정의 영향을 보기 위한 구간. 해외 배당 제한은 보유 중 상환 재원만 줄이고 남은 현금을 해외에 쌓으며, 할인은 회수 시 잔액에만 적용해 중복 차감하지 않음", c="666666", sz=9); r += 2
sec(s, r, "11. 최소 운영현금의 처리 (현재 가격, 5년 보유, 기본 시나리오)"); r += 1; head(s, r, ["처리 방식", "회수 배수", "회수금액", "MOIC", "IRR", "설명"]); r += 1; SE["mn"] = r
for i, (l, xm_, mr_, w) in enumerate([("현금 전액 가산 (기본)", a("xm"), "1", "시장 EV와 비교기업 EV가 운영현금을 포함한 현금 전액을 뺀 값이므로, 같은 정의의 배수를 쓰면 회수 때도 전액을 더하는 것이 일관됨"), ("회수 때만 최소 운영현금 제외", a("xm"), "0", "배수 정의와 맞지 않는 보수적 계산. 매수자가 운영현금을 값으로 쳐주지 않는 경우의 하단"), ("운영현금을 영업자산으로 보고 배수도 조정", f"{a('xm')}*({z('evm')}+{ca('mind')})/{z('evm')}", "0", "시장 EV에도 최소 운영현금을 더해 배수를 다시 계산. 기본과의 차이가 작음")]):
    add(("mn", i), f"최소 운영현금 처리 {i + 1}", scen="1", price=of, hold="5", acc="1", xm=xm_, mrec=mr_); e_ = er - 1
    put(s, f"B{r}", l); put(s, f"C{r}", CI("xm", e_), X2)
    for c, k_, f_m in (("D", "xEQ", N1), ("E", "moic", X2), ("F", "irr", P1)): put(s, f"{c}{r}", CE(k_, e_), f_m, al="right")
    put(s, f"G{r}", w, c="666666", sz=9); r += 1
widths(s, {"B": 52, **{L(i): 18 for i in range(3, 14)}}); WS[s].freeze_panes = "C4"; MAP["SE"] = SE
# Cash_Access 5번 표
s = "Cash_Access"; r = CA5; sec(s, r, "5. 현금 이전 조건별 결과 (현재 가격)"); r += 1; head(s, r, ["조건", "기본 IRR", "기본 최소 DSCR", "기본 상태", "약세 IRR", "약세 최소 DSCR", "약세 상태", "스트레스 상태", "목표 IRR 상한 (원)", "네 조건 상한 (원)"]); r += 1; MAP["CA5"] = r
for i in range(1, 7):
    e1, e2, e4 = (ENG_R[("ac", i, k)] for k in (1, 2, 4)); put(s, f"B{r}", f"=Assumptions!$B${ACC0 + i - 1}")
    for c, k, e, f in (("C", "irr", e1, P1), ("D", "mind", e1, X2), ("E", "bin", e1, None), ("F", "irr", e2, P1), ("G", "mind", e2, X2), ("H", "bin", e2, None), ("I", "bin", e4, None)): put(s, f"{c}{r}", CE(k, e), f, al="right")
    put(s, f"J{r}", f"=Max_Bid!C{MB['a'][i]}", NOL, al="right"); put(s, f"K{r}", f"=Max_Bid!G{MB['a'][i]}", N0, b=True); r += 1
put(s, f"B{r}", "약정을 위반하거나 추가 자기자본이 필요한 경우는 유예, 리파이낸싱, 증자가 있어야 하므로 정상 투자안과 구분", c="666666", sz=9)
r += 2; sec(s, r, "6. 복합 제약 스트레스: 국내 이전 50%와 해외 배당 중단이 동시에 발생 (투자판단에 반영하지 않는 별도 분석)"); r += 1; head(s, r, ["주당 가격과 시나리오", "주당 가격", "텀론", "IRR", "MOIC (추가자본 포함)", "최소 DSCR", "첫 약정위반", "추가 자기자본", "상태"]); r += 1; MAP["CX7"] = {}
def crow(key, l, px, sc, **kw):
    global r
    add(("cx", key), "복합 제약, " + l, scen=sc, price=px, hold="5", acc="7", **kw); e_ = er - 1; put(s, f"B{r}", l); put(s, f"C{r}", CI("price", e_), N0); put(s, f"D{r}", CI("tl", e_), N0)
    for c, k_, f_m in (("E", "irr", P1), ("F", "moic", X2), ("G", "mind", X2), ("H", "fb", yr_), ("I", "xC", N1), ("J", "bin", None)): put(s, f"{c}{r}", CE(k_, e_), f_m, al="right")
    MAP["CX7"][key] = r; r += 1
for k_, l_, px in (("o", "검토 가격", of), ("c", "실질 상한", AS["cap_eff"])):
    for sc in ("1", "2"): crow(k_ + sc, f"{l_}, {A['scenarios'][int(sc) - 1]}", px, sc)
r += 1; head(s, r, ["참고: 복합 제약을 견디는 차입과 가격", "값", "설명"]); r += 1
for k_, l_, sc in (("d1", "약정과 유동성을 지키는 최대 텀론, 기본", "1"), ("d2", "약정과 유동성을 지키는 최대 텀론, 약세", "2")):
    solve(("cx", k_), "복합 " + l_, "debt", sc, 0, 1500, cov_ok, acc="7", hold="5"); put(s, f"B{r}", l_); put(s, f"C{r}", "=" + SOL[("cx", k_)], N0); MAP["CX7"][k_] = r; r += 1
put(s, f"B{r}", "참고 텀론 (10억원 단위 내림)"); put(s, f"C{r}", f"=FLOOR(C{r - 1},10)", N0, b=True); put(s, f"D{r}", "약세에서도 복합 제약을 견디는 규모", c="666666", sz=9); dref = f"Cash_Access!$C${r}"; MAP["CX7"]["d"] = r; r += 1
put(s, f"B{r}", "참고 텀론 ÷ LTM EBITDA"); put(s, f"C{r}", f"=C{r - 1}/{a('ltm')}", X2); MAP["CX7"]["dx"] = r; r += 1
solve(("cx", "p"), "복합, 참고 텀론의 목표 IRR 가격", "price", "1", 0, PMAX, irr_ok, a("target"), acc="7", hold="5", debt=dref); put(s, f"B{r}", "참고 텀론에서 목표 IRR을 지키는 가격 (100원 단위 내림)"); put(s, f"C{r}", "=FLOOR(" + SOL[("cx", "p")] + ",100)", N0, b=True); pref = f"Cash_Access!$C${r}"; MAP["CX7"]["p"] = r; r += 2
head(s, r, ["참고 텀론을 적용한 재입력 결과", "주당 가격", "텀론", "IRR", "MOIC (추가자본 포함)", "최소 DSCR", "첫 약정위반", "추가 자기자본", "상태"]); r += 1
for k_, l_, px in (("ro", "검토 가격", of), ("rp", "참고 가격", pref)):
    for sc in ("1", "2"): crow(k_ + sc, f"{l_}, {A['scenarios'][int(sc) - 1]}", px, sc, debt=dref)
put(s, f"B{r}", "한 가지 제약만 있을 때는 다른 쪽 현금으로 메울 수 있지만, 둘이 겹치면 국내 현금의 절반과 국내 현금흐름의 절반만으로 상환해야 해 만기 잔액이 남음", c="666666", sz=9)
widths(s, {"B": 50, **{L(i): 17 for i in range(3, 12)}}); MAP.update(CAR=CAR, TR=TR, DP=DP, AFR=AFR)

# ───────── Returns
s = "Returns"; title(s, "회수와 투자수익률", "억원. 선택 시나리오와 현금 이전 조건. 펀드 보수와 성과보수 차감 전 거래 수익률"); RT = {}; r = 4; head(s, r, ["보유기간별 회수", "3년", "5년", "7년"]); r += 1; hc = {3: "C", 5: "D", 7: "E"}
def rrow(k, l, fn, fmt=N1, b=False):
    global r
    put("Returns", f"B{r}", l, b=b); RT[k] = r
    for h, c in hc.items(): put("Returns", f"{c}{r}", "=" + fn(h, c), fmt, b=b, al="right")
    r += 1
rrow("d", "회수일", lambda h, c: f"EDATE({a('d_close')},{12 * h})", DT); rrow("e", "회수 연도 EBITDA", lambda h, c: dd("ebitda", h)); rrow("m", "회수 EV/EBITDA", lambda h, c: a("xm"), X2); rrow("ev", "회수 기업가치", lambda h, c: f"{c}{RT['e']}*{c}{RT['m']}", b=True)
rrow("aj", "차감: 종결 전에 회수한 대여금 (배수에 반영된 몫)", lambda h, c: f"-{a('e_dy')}*{ca('ldy')}-{a('e_dya')}*{ca('ldya')}"); rrow("co", "차감: 회수 비용", lambda h, c: f"-MAX(0,{c}{RT['ev']}+{c}{RT['aj']})*{a('exit_cost')}"); rrow("ca", "가산: 국내 현금", lambda h, c: f"{dd('U', h)}+{dd('Lk', h)}-(1-{a('mrec')})*{ca('mind')}"); rrow("cx", "가산: 해외 현금 (원천세와 할인 차감)", lambda h, c: f"{dd('X', h)}*(1-{a('wht')})*(1-{a('fxd')})"); rrow("tl", "차감: 텀론과 한도대출", lambda h, c: f"-{dd('tl1', h)}-{dd('rc1', h)}"); rrow("ot", "차감: 리스부채, 순확정급여부채", lambda h, c: f"-{z('lea')}-{z('dbl')}")
rrow("sd", "가산: 관계사 자산 별도 평가", lambda h, c: f"{a('v_dya')}*(1-{a('r_dya')})*{RAW['loan_dya']}/1E8+{a('v_stk')}*{b26_('assoc')}"); rrow("x", "Sponsor 회수금액 (0 미만이면 0)", lambda h, c: f"MAX(0,SUM({c}{RT['ev']}:{c}{RT['sd']}))", b=True)
rrow("eq", "최초 자기자본", lambda h, c: z("spe")); rrow("cu", "추가 자기자본", lambda h, c: f"SUM(Debt!D{pos['cure']}:{yc(h)}{pos['cure']})"); rrow("mo", "MOIC (추가 자기자본 포함)", lambda h, c: f"{c}{RT['x']}/({c}{RT['eq']}+{c}{RT['cu']})", X2, True)
put(s, f"G{RT['ev']}", "회수 가치는 회수 비용, 차입금, 리스와 퇴직급여를 먼저 차감하고 남은 금액이 Sponsor에게 귀속. 위 순서대로 계산", c="666666", sz=9); put(s, f"G{RT['ca']}", "국내외 현금을 매수자가 전액 인정한다고 가정. 최소 운영현금을 포함하는 이유와 할인 민감도는 Sensitivity 10, 11번 표", c="666666", sz=9); put(s, f"G{RT['cx']}", "보유 중 배당에는 배당 시점의 원천세만, 회수 시 남은 잔액에는 회수 시점의 원천세만 적용해 겹치지 않음", c="666666", sz=9)
r += 1; put(s, f"B{r}", "날짜별 현금흐름", b=True); r += 1; head(s, r, ["일자", "3년 보유", "5년 보유", "7년 보유"]); r += 1; f0 = r
for t in range(8):
    put(s, f"B{r}", f"=EDATE({a('d_close')},{12 * t})", DT, al="left")
    for h, c in hc.items(): put(s, f"{c}{r}", f"=-{c}${RT['eq']}" if t == 0 else (f"=-Debt!{yc(t)}{pos['cure']}" + (f"+{c}${RT['x']}" if t == h else "") if t <= h else "=0"), N1)
    r += 1
r += 1; RT["f0"] = f0
def irow(k, l, w, fn, b=False):
    global r
    put(s, f"B{r}", l, b=b); RT[k] = r; put(s, f"G{r}", w, c="666666", sz=9)
    for h, c in hc.items(): put(s, f"{c}{r}", "=" + fn(h, c), P1 if k != "st" else None, b=b, al="right")
    r += 1
irow("irr", "XIRR", "추가 자기자본이 필요하면 표시하지 않음. 회수금액이 0이면 -100%", lambda h, c: f"IF({c}{RT['cu']}>0.000001,\"추가자본 필요\",IF({c}{RT['x']}<=0,-1,XIRR({c}{f0}:{c}{f0 + h},$B{f0}:$B{f0 + h})))", True); irow("irr2", "IRR 검산 (MOIC의 연환산)", "중간 현금흐름이 없으므로 XIRR과 같아야 함", lambda h, c: f"IF({c}{RT['cu']}>0.000001,\"추가자본 필요\",{c}{RT['mo']}^(365/({c}{RT['d']}-{a('d_close')}))-1)")
irow("un", "무차입 IRR (기본 시나리오)", "같은 가격을 전액 자기자본으로 인수", lambda h, c: f"Case_Engine!{xc('irr')}{ENG_R[('un', h)]}"); widths(s, {"B": 44, "C": 15, "D": 15, "E": 15, "F": 3, "G": 60}); MAP["RT"] = RT

# ───────── Value_Creation
s = "Value_Creation"; title(s, "투자수익 발생 원인", "억원. 선택 시나리오와 보유기간. 매출, 마진, 배수 순서로 계산해 상호작용 효과는 뒤 항목에 포함"); V = {}; r = 4; E_ = ENG_R["sel"]
head(s, r, ["계산 기준", "9월 말 (시장 EV 기준)", "회수 시점"]); r += 1
def vr(k, l, f1, f2, fmt=N1):
    global r
    put("Value_Creation", f"B{r}", l); V[k] = r
    if f1: put("Value_Creation", f"C{r}", "=" + f1, fmt)
    if f2: put("Value_Creation", f"D{r}", "=" + f2, fmt)
    r += 1
sumh = lambda k: f"SUMPRODUCT((COLUMN(Debt!$D${pos[k]}:$J${pos[k]})-3<={a('hold')})*Debt!$D${pos[k]}:$J${pos[k]})"
vr("rev", "매출 (LTM 26.9 / 회수 연도)", hs("rev"), f"CHOOSE({a('hold')}," + ",".join(ov("Operating_Model", OP, "rev", t) for t in range(1, 8)) + ")"); vr("mg", "EBITDA 마진", f"{a('ltm')}/C{r - 1}", f"{hh('ebitda')}/D{r - 1}", P2); vr("m", "EV/EBITDA", f"({z('eq0')}-{z('ncadj')})/{a('ltm')}", a("xm"), X2); vr("ev", "기업가치", f"C{r - 3}*C{r - 2}*C{r - 1}", f"D{r - 3}*D{r - 2}*D{r - 1}")
r += 1; head(s, r, ["기여 항목", "억원", "비중", "계산"]); r += 1; v0 = r
VL = [("v_rev", "매출 성장", f"(D{V['rev']}-C{V['rev']})*C{V['mg']}*C{V['m']}", "매출 변화 × 인수 마진 × 인수 배수"), ("v_mg", "EBITDA 마진 변화", f"D{V['rev']}*(D{V['mg']}-C{V['mg']})*C{V['m']}", "회수 매출 × 마진 변화 × 인수 배수"), ("v_m", "배수 변화", f"D{V['rev']}*D{V['mg']}*(D{V['m']}-C{V['m']})", "회수 EBITDA × 배수 변화"),
      ("v_pre", "종결 전 9개월 현금 증가", f"{z('dnc')}-{ca('ldy')}-{ca('ldya')}-{z('adj')}", "고정 지분대금이라 인수자에게 귀속되는 몫. 배당 차감 후, 대여금 회수 제외"), ("v_loan", "관계사 대여금 회수", f"{ca('ldy')}+{ca('ldya')}+INDEX(Returns!$C${RT['aj']}:$E${RT['aj']},1)", "늘어난 현금에서 회수 EV 차감액을 뺀 순효과"),
      ("v_op", "인수 후 영업현금흐름", f"{sumh('op')}+{sumh('sv')}", "연결 CFADS 합계. 차입금 상환은 이 현금의 사용처이므로 따로 더하지 않음"), ("v_int", "이자비용과 이자수익", f"{sumh('itl')}+{sumh('ircf')}+SUMPRODUCT((COLUMN(Fin_Statements!$G${FS['inc']}:$M${FS['inc']})-6<={a('hold')})*Fin_Statements!$G${FS['inc']}:$M${FS['inc']})", ""), ("v_wht", "해외 배당 원천세와 관계사 지원", f"{sumh('wht')}-{hh('X')}*{a('wht')}-{a('lend')}*{a('hold')}", "회수 시점 해외 현금의 원천세 포함"), ("v_disc", "회수 시 현금 할인", f"-{hh('X')}*(1-{a('wht')})*{a('fxd')}-(1-{a('mrec')})*{ca('mind')}", "기본 0"), ("v_side", "관계사 자산 별도 평가", f"INDEX(Returns!$C${RT['sd']}:$E${RT['sd']},1)", "기본 0"),
      ("v_fee", "거래비용과 금융수수료", f"-{z('u_fee')}-{z('u_ff')}", "종결 시 지출"), ("v_ex", "회수 비용", f"-Case_Engine!{xc('cost')}{E_}", "")]
for k, l, f, w in VL: put(s, f"B{r}", l); put(s, f"C{r}", "=" + f, N1); put(s, f"E{r}", w, c="666666", sz=9); V[k] = r; r += 1
put(s, f"B{r}", "합계", b=True); put(s, f"C{r}", f"=SUM(C{v0}:C{r - 1})", N1, b=True); V["tot"] = r
for i in range(v0, r + 1): put(s, f"D{i}", f"=C{i}/$C${r}", P1)
total(s, r, 2, 5); r += 1
put(s, f"B{r}", "Sponsor 회수금액 - 자기자본"); put(s, f"C{r}", f"=Case_Engine!{xc('xEQ')}{E_}-Case_Engine!{ic('eq')}{E_}", N1); V["ref"] = r; r += 1; put(s, f"B{r}", "차이"); put(s, f"C{r}", f"=C{r - 2}-C{r - 1}", N2); V["diff"] = r; r += 2
sec(s, r, "참고: 어느 EV와 비교하는지에 따른 차이"); r += 1
for k, l, f in [("ev_a", "회수 EV - 평가기준일 시장 EV", f"D{V['ev']}-C{V['ev']}"), ("ev_b", "회수 EV - 종결 시점 인수 EV", f"D{V['ev']}-{z('evc')}"), ("ev_c", "시장 EV - 종결 시점 인수 EV (종결 전 순현금 증가)", f"C{V['ev']}-{z('evc')}")]: put(s, f"B{r}", l); put(s, f"C{r}", "=" + f, N1); V[k] = r; r += 1
r += 1; sec(s, r, "참고: 보유기간 중 현금의 사용"); r += 1
for k, l, f in [("m_c0", "종결 시점 보유현금", f"{ca('domc')}+{ca('forc')}"), ("m_tl", "텀론 상환", f"-({sumh('mand')}+{sumh('sw')})"), ("m_c1", "회수 시점 보유현금", hh("cash"))]: put(s, f"B{r}", l); put(s, f"C{r}", "=" + f, N1); V[k] = r; r += 1
put(s, f"B{r}", f"기업가치 변화는 시장 EV와 회수 EV의 차이. 종결 시점 인수 EV와 비교하면 회수 EV가 더 크며, 그 차이는 종결 전에 쌓인 현금과 디와이 대여금 회수로 위 표에 따로 표시", c="666666", sz=9); r += 1
put(s, f"B{r}", "종결 시점 보유현금은 인수대금에 이미 포함된 자산이므로 가치 창출로 계산하지 않음. 추가 자기자본이 필요한 시나리오에서는 이 표를 쓰지 않음", c="666666", sz=9); widths(s, {"B": 40, "C": 20, "D": 16, "E": 70}); MAP["VC"] = V

# ───────── Screening
s = "Screening"; title(s, "인수 대상 후보 비교", "억원. 비교기업은 2025년 사업보고서와 2026년 3분기 분기보고서의 연결재무제표에서 직접 계산. 주가는 2026년 12월 23일 종가이며 KRX 원자료와는 대조하지 못함"); r = 4
HD = ["기업", "코드", "사업", "주가 (원)", "유통주식 (백만주)", "시가총액", "차입금과 리스", "비지배지분", "현금과 유동금융상품", "EV", "LTM 매출", "LTM EBITDA", "EV/EBITDA", "LTM 잉여현금흐름", "총차입금/EBITDA", "영업이익 2023", "영업이익 2024", "영업이익 2025", "판단", "접수번호"]
head(s, r, HD); r += 1; SR0 = r
put(s, f"B{r}", "디와이파워", b=True); put(s, f"C{r}", "210540"); put(s, f"D{r}", "건설기계용 유압실린더")
for c, f, m in (("E", a("px0"), N0), ("F", z("sh"), N2), ("G", z("mc"), N0), ("H", f"{z('debt')}+{z('lea')}", N0), ("I", "0", N0), ("J", f"-{z('cash')}-{z('dep')}", N0), ("K", f"G{r}+H{r}+I{r}-J{r}", N0), ("L", hs("rev"), N0), ("M", a("ltm"), N0), ("N", f"K{r}/M{r}", X2), ("O", f"Historical!$J${H['cf_cfo']}+Historical!$J${H['cf_capex']}", N0), ("P", f"H{r}/M{r}", X1), ("Q", f"Historical!E{H['op']}", N0), ("R", f"Historical!F{H['op']}", N0), ("S", f"Historical!G{H['op']}", N0)): put(s, f"{c}{r}", "=" + f, m)
put(s, f"T{r}", "분석 대상. 순현금, 5년 연속 영업흑자. 관세와 관계사 자금 지원이 쟁점", sz=9); put(s, f"U{r}", "20261112000504", sz=9); r += 1
q3 = lambda v: "=(" + f"{v[0]}+{v[1]}-{v[2]}" + ")/1E8"
for p in PE:
    put(s, f"B{r}", p["name"]); put(s, f"C{r}", p["code"]); put(s, f"D{r}", p["biz"]); inp(s, f"E{r}", p["price"], N0)
    for c, f, m in (("F", f"=({p['shares']}-{p['treasury']})/1E6", N2), ("H", f"=({p['debt']}+{p['lease']})/1E8", N0), ("I", f"={p['nci']}/1E8", N0), ("J", f"=({p['cash']}+{p['fin']})/1E8", N0), ("L", q3(p["rev"]), N0), ("M", q3(p["op"]) + "+" + q3(p["da"])[1:], N0), ("O", q3(p["cfo"]) + "-" + q3(p["capex"])[1:], N0), ("Q", f"={p['op3'][0]}/1E8", N0), ("R", f"={p['op3'][1]}/1E8", N0), ("S", f"={p['op3'][2]}/1E8", N0)): put(s, f"{c}{r}", f, m, c=BLUE)
    for c, f, m in (("G", f"=E{r}*F{r}/100", N0), ("K", f"=G{r}+H{r}+I{r}-J{r}", N0), ("N", f"=K{r}/M{r}", X2), ("P", f"=H{r}/M{r}", X1)): put(s, f"{c}{r}", f, m)
    put(s, f"T{r}", p["verdict"], sz=9); put(s, f"U{r}", " / ".join(p["rcp"]), sz=9); r += 1
r += 1
for l in ["EBITDA = 영업이익 + 유무형자산과 사용권자산 상각비. LTM = 2025년 + 2026년 1~9월 - 2025년 1~9월. 잉여현금흐름 = 영업활동현금흐름 - 유형자산 취득 (이 표에서만 쓰는 단순 정의이며 Historical의 잉여현금흐름은 무형자산, 보조금, 리스료를 더 반영)", "EV = 시가총액 (자기주식 제외) + 차입금, 사채, 리스부채 + 비지배지분 - 현금 - 유동 금융상품. 여섯 회사 모두 퇴직급여를 넣지 않은 비교기업용 정의. 거래분석용 시장 EV (Sources_Uses)는 여기에 디와이파워의 세후 순확정급여부채를 더한 값이라 약 5억원 큼. 삼익THK는 리스부채가 별도 표시되지 않아 제외했고 이익이 급감해 배수에 의미가 없음", "파란 글씨는 공시 금액을 직접 넣은 셀. 여섯 회사 모두 매각 의사나 매각 절차가 확인된 것은 아님"]: put(s, f"B{r}", l, c="666666", sz=9); r += 1
r += 1; sec(s, r, "참고 거래사례"); r += 1; head(s, r, ["시점", "대상", "인수자", "유형", "규모", "EV/LTM EBITDA", "설명"]); r += 1; DR0 = r
for row in DL["rows"]:
    for i, v in enumerate(row[:7]): put(s, f"{L(2 + i)}{r}", "미확인" if v is None else v, X1 if i == 5 else None, c=BLUE if isinstance(v, float) else None, al="right" if i == 5 else None, sz=10 if i < 6 else 9)
    put(s, f"Q{r}", row[7], sz=9); r += 1
put(s, f"B{r}", "출처 번호는 Q열. 국내 산업재 거래 중 EBITDA 배수를 원문으로 확인할 수 있는 사례를 충분히 확보하지 못함. 미국 대형 거래 배수는 회수 배수에 쓰지 않음", c="666666", sz=9)
widths(s, {"B": 18, "C": 26, "D": 28, "E": 22, "F": 24, "G": 16, **{L(i): 13 for i in range(8, 20)}, "T": 60, "U": 32}); WS[s].freeze_panes = "C5"; MAP["SR0"], MAP["DR0"], MAP["NP"] = SR0, DR0, len(PE) + 1

# ───────── Checks
s = "Checks"; title(s, "검증", "허용오차를 넘으면 '확인 필요'로 바뀌고 Summary에도 표시됨"); head(s, 4, ["항목", "차이 또는 값", "허용오차", "결과"]); r = 5
def ck(l, f, tol=0.01):
    global r
    put("Checks", f"B{r}", l); put("Checks", f"C{r}", "=" + f, '#,##0.0000;(#,##0.0000);0'); put("Checks", f"D{r}", tol, '0.0000', c=GRY); put("Checks", f"E{r}", f"=IF(ABS(C{r})<=D{r},\"통과\",\"확인 필요\")", al="center"); r += 1
YA = ["2021", "2022", "2023", "2024", "2025", "9M25", "9M26", "3Q26"]; ab = lambda it: "(" + "+".join(it) + ")/1E8"
ck("원자료: 매출 - 매출원가 - 판관비 = 영업이익", ab(f"ABS({R('is', 'revenue', y)}-{R('is', 'cogs', y)}-{R('is', 'sga', y)}-{R('is', 'op', y)})" for y in YA)); ck("원자료: 세전이익 - 법인세 = 순이익", ab(f"ABS({R('is', 'pretax', y)}-{R('is', 'tax', y)}-{R('is', 'ni', y)})" for y in YA)); ck("원자료: 상각비 항목 합계 = 총액", ab(f"ABS({R('da', 'ppe', y)}+{R('da', 'intang', y)}+{R('da', 'rou', y)}-{R('da', 'total', y)})" for y in YA))
ck("재무상태표 항등식 (9월 말은 분석 조정 후)", ab(f"ABS({R('bs', 'assets', y)}-{R('bs', 'liab', y)}-{R('bs', 'equity', y)})" for y in BC)); ck("9월 말 공시 표의 차이 = 주석 14 사외적립자산", f"({RAW['rep_liab_equity']}-{RAW['rep_assets']}-{RAW['rep_plan_assets']})/1E8"); ck("분석 조정 후 부채 = 자본위험 주석의 부채 734.89억원", f"Historical!E{MAP['ADJ'] + 1}-734.89")
ck("지역별 매출 합계 = LTM 매출", f"SUM(Historical!G{RG['국내']}:G{RG['기타']})-{hs('rev')}"); ck("성격별 비용 합계 = 매출원가 + 판관비 (LTM)", f"SUM(Historical!G{NT['재료비']}:G{NT['상각비']})-{hs('cogs')}-{hs('sga')}"); ck("운영 모델의 LTM EBITDA = 공시 기준", f"Operating_Model!C{OP['ebitda']}-{a('ltm')}")
ck("Sources = Uses", z("chk")); ck("종결 EV + 종결 순현금 = 인수대금", f"{z('evc')}+{z('ncc')}-{z('eq')}"); ck("종결 현금: 국내 + 해외 = 재무제표", f"{ca('domc')}+{ca('forc')}-Fin_Statements!F{FS['bcash']}"); ck("종결 현금 배분: 이전 가능 + 국내 유보 + 해외 (원천세 포함)", f"{ca('useU')}+{ca('lockL')}+{ca('forX')}+{AC(3, acn)}*{ca('forc')}*{a('wht')}-{ca('domc')}-{ca('forc')}")
ck("추정 재무상태표 항등식 (전 기간)", f"SUMPRODUCT(ABS(Fin_Statements!C{FS['bchk']}:M{FS['bchk']}))-IF({AC(3, acn)}>0,8*{AC(3, acn)}*{ca('forc')}*{a('wht')}*0,0)"); ck("현금흐름표 기말현금 = Debt 기말현금", "+".join(f"ABS(Fin_Statements!{fc(t)}{FS['bcash']}-Debt!{yc(t)}{pos['cash']})" for t in range(1, 8)) + f"-7*{AC(3, acn)}*{ca('forc')}*{a('wht')}")
ck("텀론: 최초 금액 - 상환 = 기말", f"{z('tl')}+SUM(Debt!D{pos['mand']}:J{pos['mand']})+SUM(Debt!D{pos['sw']}:J{pos['sw']})-Debt!J{pos['tl1']}"); ck("텀론 잔액이 음수인 연도 수", f"SUMPRODUCT(--(Debt!C{pos['tl1']}:J{pos['tl1']}<-0.0001))", 0); ck("한도대출이 한도를 넘은 연도 수", f"SUMPRODUCT(--(Debt!C{pos['rc1']}:J{pos['rc1']}>{a('rlim')}+0.0001))", 0); ck("이전 가능 현금이 음수인 연도 수", f"SUMPRODUCT(--(Debt!D{pos['U']}:J{pos['U']}<-0.0001))", 0); ck("국내 유보현금이 최소현금보다 작은 연도 수", f"SUMPRODUCT(--(Debt!D{pos['Lk']}:J{pos['Lk']}<{ca('mind')}-0.0001))", 0); ck("만기 연도 텀론과 한도대출 잔액", f"INDEX(Debt!D{pos['tl1']}:J{pos['tl1']},{a('mat')})+INDEX(Debt!D{pos['rc1']}:J{pos['rc1']},{a('mat')})"); ck("이연 금융수수료: 만기 잔액 0", f"INDEX(Debt!D{pos['fb']}:J{pos['fb']},{a('mat')})")
e = ENG_R["sel"]; ck("Case_Engine 현금 = Debt 현금 (7년차)", f"Case_Engine!{ec('U', 7)}{e}+Case_Engine!{ec('Lk', 7)}{e}+Case_Engine!{ec('X', 7)}{e}-Debt!J{pos['cash']}"); ck("Case_Engine 회수금액 = Returns 회수금액", f"Case_Engine!{xc('xEQ')}{e}-IF({a('hold')}=3,Returns!C{RT['x']},IF({a('hold')}=5,Returns!D{RT['x']},Returns!E{RT['x']}))"); ck("XIRR = MOIC 연환산 (3, 5, 7년)", "+".join(f"IF(ISNUMBER(Returns!{c}{RT['irr']}),ABS(Returns!{c}{RT['irr']}-Returns!{c}{RT['irr2']}),0)" for c in "CDE"), 0.0001)
ck("민감도 표의 가운데 값이 서로 같음", f"IF(ISNUMBER(Sensitivity!F{SE['g1'] + 3}),Sensitivity!F{SE['g1'] + 3}-Sensitivity!F{SE['g2'] + 3},IF(ISNUMBER(Sensitivity!F{SE['g2'] + 3}),1,0))", 0.0001); ck("가격이 오르면 기본 IRR이 낮아짐 (사다리 역전 수)", f"SUMPRODUCT(ISNUMBER(Sensitivity!G{SE['pl'] + 1}:G{SE['pl'] + 7})*ISNUMBER(Sensitivity!G{SE['pl']}:G{SE['pl'] + 6})*(Sensitivity!G{SE['pl'] + 1}:G{SE['pl'] + 7}>=Sensitivity!G{SE['pl']}:G{SE['pl'] + 6}))", 0); ck("가치 기여 합계 = 회수금액 - 자기자본", f"IF(OR(Case_Engine!{xc('xC')}{e}>0.0001,Case_Engine!{xc('xEQ')}{e}<=0,{AC(3, acn)}>0),0,Value_Creation!C{V['diff']})")
for k, l, *_ in COND: ck(f"최대가격 재입력 IRR이 목표 이상: {l}", f"IF(ISNUMBER(Max_Bid!J{MB['c'][k]}),MIN(0,Max_Bid!J{MB['c'][k]}-{a('target')}),IF(Max_Bid!C{MB['c'][k]}<1,0,1))", 0.0001)
ck("해외 현금 할인별 최대가격 재입력 IRR이 목표 이상", "+".join(f"MIN(0,Sensitivity!J{SE['fx'] + i}-{a('target')})" for i in range(4)), 0.0001)
ck("복합 제약 참고 텀론과 가격 재입력: 약정 충족, 목표 IRR", f"IF(AND(Cash_Access!J{MAP['CX7']['rp1']}=\"충족\",Cash_Access!J{MAP['CX7']['rp2']}=\"충족\"),MIN(0,Cash_Access!E{MAP['CX7']['rp1']}-{a('target')}),1)", 0.0001)
ck("비교기업용 EV = Screening의 디와이파워 EV", f"{z('evs')}-Screening!K{SR0}")
CK1 = r - 1; put(s, f"B{r + 1}", "종합", b=True); put(s, f"E{r + 1}", f"=IF(COUNTIF(E5:E{CK1},\"통과\")=ROWS(E5:E{CK1}),\"모두 통과\",\"확인 필요\")", b=True, al="center"); CKT = f"Checks!$E${r + 1}"; MAP["CK"] = [5, CK1, r + 1]
WS[s].conditional_formatting.add(f"E5:E{r + 1}", CellIsRule(operator="equal", formula=['"확인 필요"'], font=Font(color="FFFFFF", bold=True), fill=PatternFill("solid", bgColor=BUR))); widths(s, {"B": 66, "C": 18, "D": 12, "E": 14})

# ───────── Sources
s = "Sources"; title(s, "출처", "번호는 보고서와 같음. DART와 KIND 원문은 브라우저로 확인"); head(s, 4, ["번호", "제공자", "자료", "날짜", "성격", "링크", "사용한 내용"])
for i, row in enumerate(SR["rows"]):
    for j, v in enumerate(row): put(s, f"{L(2 + j)}{5 + i}", v, c="0563C1" if j == 5 else None)
    WS[s][f"G{5 + i}"].hyperlink = row[5]
widths(s, {"B": 8, "C": 30, "D": 52, "E": 12, "F": 12, "G": 60, "H": 70})

# ───────── Summary
s = "Summary"; title(s, "디와이파워 (210540) 가상 인수검토 요약", "공개자료 기반 개인 가상 인수검토 프로젝트. 실제 매각, 인수금융 확약, 투자위원회 승인과 무관. 억원, 원"); SM = {}
put(s, "B3", f"=\"선택: \"&INDEX(Assumptions!$C${SN0}:$C${SN0 + NS - 1},{a('sel')})&\", 보유 \"&{a('hold')}&\"년, 현금 이전 조건 '\"&INDEX(Assumptions!$B${ACC0}:$B${ACC0 + len(CA['cases']) - 1},{acn})&\"'\"", b=True); r = 5
E_ = ENG_R["sel"]; st = f"Case_Engine!{xc('bin')}{E_}"; ir = f"Case_Engine!{xc('irr')}{E_}"
sec(s, r, "투자 판단"); r += 1; SM["d0"] = r
fin = f"IF({CKT}<>\"모두 통과\",\"모델 검증 확인 필요\",IF({a('offer')}>{AS['cap_irr']},\"인수하지 않음: 목표 수익률 상한 초과\",IF({a('offer')}>{AS['cap_eff']},\"인수 보류: 개별 현금 이전 제약 기준 실질 상한 초과\",IF({st}<>\"충족\",\"추진 불가: 선택 조건에서 약정 위반 또는 추가자본 필요\",\"조건부 추진 가능: 실질 상한 이내\"))))"
for k, l, f, w in [("verdict", "가격 판단", fin, "기본, 약세 시나리오와 현금 이전 조건 1~5를 하나씩 적용한 가격 상한을 사용. 복합 제약은 별도 스트레스. 상한 이내라도 선택 조건에서 약정을 어기면 추진 불가"), ("state", "선택 시나리오의 상태", f"IF({st}=\"추가자본 필요\",\"추가 자기자본 필요: 정상 투자안 아님\",IF({st}=\"약정 위반\",\"약정 위반: 유예나 리파이낸싱 필요\",IF({ir}<{a('target')},\"약정 충족, 목표 수익률 미달\",\"약정 충족, 목표 수익률 달성\")))", "아래 수치에 적용된 시나리오의 결과"), ("chk", "모델 검증", CKT, "Checks 시트")]:
    put(s, f"B{r}", l, b=True); put(s, f"C{r}", "=" + f, b=True, c=BUR if k != "chk" else None); put(s, f"G{r}", w, c="666666", sz=9); SM[k] = f"C{r}"; r += 1
r += 1; head(s, r, ["가격과 기업가치", "값", None, "선택 시나리오의 수익률과 위험", "값"]); r += 1
LFT = [("offer", "주당 인수가격 (검토 가격, 원)", of, N0), ("eq", "지분 100% 인수대금", z("eq"), N0), ("evm", "평가기준일 시장 EV ÷ LTM EBITDA", z("mm"), X2), ("evc", "종결 시점 인수 EV", z("evc"), N0), ("emc", "종결 EV ÷ 종결 LTM EBITDA", z("emc"), X2), ("xm", "회수 EV/EBITDA (별도 입력)", a("xm"), X2), ("tl", "선순위 텀론", z("tl"), N0), ("lv", "텀론 ÷ LTM EBITDA", z("lv1"), X2), ("spe", "Sponsor 자기자본", z("spe"), N0), ("cap_irr", "목표 수익률 상한 (원)", AS["cap_irr"], N0), ("cap_eff", "실질 상한, 개별 제약 기준 (원)", AS["cap_eff"], N0), ("capp", "실질 상한의 프리미엄", f"{AS['cap_eff']}/{a('px0')}-1", P1)]
RGT = [("irr", "IRR", ir, P1), ("moic", "MOIC", f"Case_Engine!{xc('moic')}{E_}", X2), ("un", "무차입 IRR", f"Case_Engine!{xc('irr')}{ENG_R['unsel']}", P1), ("tgt", "목표 IRR", a("target"), P1), ("mind", "최소 DSCR (SPC 이전 가능 현금)", f"Case_Engine!{xc('mind')}{E_}", X2), ("fb", "첫 약정 위반", f"Case_Engine!{xc('fb')}{E_}", yr_), ("xC", "추가 자기자본 필요액", f"Case_Engine!{xc('xC')}{E_}", N0), ("b", "기본 IRR (5년)", f"Sensitivity!G{SE['sc']}", P1), ("bear", "약세 IRR (5년)", f"Sensitivity!G{SE['sc'] + 1}", P1), ("stress", "스트레스 IRR (5년)", f"Sensitivity!G{SE['sc'] + 3}", P1), ("sst", "스트레스 상태", f"Sensitivity!M{SE['sc'] + 3}", None), ("s1", "약정 위반이 시작되는 EBITDA 감소율", f"Sensitivity!C{SE['rs_cov']}", P1)]
for (k1, l1, f1, m1), (k2, l2, f2, m2) in zip(LFT, RGT): put(s, f"B{r}", l1); put(s, f"C{r}", "=" + f1, m1, b=True); put(s, f"E{r}", l2); put(s, f"F{r}", "=" + f2, m2, b=True, al="right"); SM[k1], SM["R_" + k2] = f"C{r}", f"F{r}"; r += 1
r += 1; head(s, r, ["실적과 전망", "2024A", "2025A", "LTM 26.9A"] + PER[:6]); r += 1; SM["t0"] = r
for l, hk, ok, f in [("매출", "rev", "rev", N0), ("EBITDA", "ebitda", "ebitda", N0), ("EBITDA 마진", "mg", "mg", P1)]:
    put(s, f"B{r}", l, b=l != "EBITDA 마진")
    for c, h_ in zip("CDE", "FGJ"): put(s, f"{c}{r}", f"=Historical!{h_}{H[hk]}", f)
    for i in range(6): put(s, f"{L(6 + i)}{r}", "=" + ov("Operating_Model", OP, ok, i), f)
    r += 1
for l, k, f in [("연결 CFADS", "op", N0), ("SPC 상환에 쓸 수 있는 현금흐름", "flow", N0), ("텀론 잔액", "tl1", N0), ("기말 현금 합계", "cash", N0), ("DSCR (SPC 기준)", "dscr", X2)]:
    put(s, f"B{r}", l)
    for t in range(0, 6):
        if t or k in ("tl1", "cash"): put(s, f"{L(6 + t)}{r}", f"=Debt!{yc(t)}{pos[k]}", f, al="right")
    r += 1
r += 1; sec(s, r, "시트 안내"); r += 1
for a_, b_ in [("Assumptions", "모든 입력값"), ("Sources_Uses, Cash_Access", "세 시점의 EV, 자금 조달, 현금 이전 가능성"), ("Debt, Returns, Value_Creation", "선택 시나리오의 상환, 회수, 수익 원인"), ("Sensitivity, Max_Bid", "민감도와 가격 상한"), ("Screening, Historical, Sources, Raw_Data", "비교기업, 과거 실적, 출처, 공시 원자료"), ("Operating_Model, NWC, CAPEX_DA, Fin_Statements", "추정과 재무제표"), ("Case_Engine, Solver", "내부 계산. Solver는 숨김 처리 (시트 탭에서 숨기기 취소로 확인)")]: put(s, f"B{r}", a_); put(s, f"E{r}", b_, c="666666"); r += 1
r += 1
for c, t in ((BLUE, "파란 글씨: 직접 입력한 값"), (INK, "검은 글씨: 같은 시트의 수식"), (GREEN, "초록 글씨: 다른 시트를 참조하는 수식")): put(s, f"B{r}", t, c=c); r += 1
widths(s, {"B": 42, "C": 16, "D": 13, "E": 38, **{L(i): 15 for i in range(6, 12)}}); MAP["SM"] = SM

MAP.update(XOV=XOV, AS=AS, OP=OP, NW=NW, CX=CX, SU=SU, ENG={str(k): v for k, v in ENG_R.items()}, IC={k: ic(k) for k in IN + CL}, XC={k: xc(k) for k in XF}, EC={k: [ec(k, t) for t in range(1, 8)] for k in FD}, NS=NS, SN0=SN0, ACC0=ACC0, DR=DR, C0=[c0(i) for i in range(1, NS + 1)], E=[E1, E2, E3], DRN=len(DL["rows"]), CATS=[row[0] for row in CA["cases"]])
for ws in wb:
    ws.sheet_properties.tabColor = {"Summary": BUR, "Assumptions": "0000FF"}.get(ws.title, GRY if ws.title in ("Case_Engine", "Solver", "Raw_Data", "Sources", "Operating_Model", "NWC", "CAPEX_DA", "Fin_Statements", "Checks") else INK)
    ws.page_setup.orientation = "landscape"; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0; ws.sheet_properties.pageSetUpPr.fitToPage = True
for n in ("Case_Engine", "Solver"):
    for t in range(1, 8):
        for i in range(NF): WS[n].column_dimensions[L(Y0 + (t - 1) * NF + i)].outlineLevel = 1
WS["Solver"].sheet_state = "hidden"
wb.calculation.fullCalcOnLoad = True
wb.save(OUT); (ROOT / "model/cell_map.json").write_text(json.dumps(MAP, ensure_ascii=False, indent=1), encoding="utf-8")
print("저장", OUT.name, "엔진", er - 5, "역산", sr - 5)
