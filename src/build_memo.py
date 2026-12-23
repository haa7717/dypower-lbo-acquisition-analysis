"""투자심의 메모 PDF. 숫자는 results.py를 거쳐 Excel에서 읽는다."""
import re
from weasyprint import HTML
from results import *

OUT = ROOT / "reports/Investment_Committee_Memo.pdf"
INK, BUR, GRY, LGT = "#292929", "#713743", "#8F8A84", "#F3F1EE"
CSS = """
@page { size: A4; margin: 13mm 15.5mm 13mm 15.5mm; @bottom-left { content: "디와이파워 (210540) 투자심의 메모, 공개자료 기반 개인 가상 인수검토"; font: 7pt 'Noto Sans CJK KR'; color: #5E5A56; } @bottom-right { content: counter(page); font: 7pt 'Noto Sans CJK KR'; color: #5E5A56; } }
* { box-sizing: border-box; } body { font: 9.7pt/1.56 'Noto Sans CJK KR'; color: #292929; margin: 0; word-break: keep-all; } svg { display: block; } i { font-style: normal; color: #5E5A56; font-size: 7.4pt; }
.top { display: flex; justify-content: space-between; font-size: 8pt; color: #5E5A56; padding-bottom: 4pt; border-bottom: .6pt solid #292929; }
h1 { font: 700 23pt/1.2 'Noto Serif CJK KR'; margin: 8pt 0 0; } h1 span { font: 400 10pt 'Noto Sans CJK KR'; color: #5E5A56; margin-left: 4pt; }
.lead { font-size: 12pt; font-weight: 700; margin: 3pt 0 7pt; line-height: 1.42; }
.key { display: flex; border-top: 1.4pt solid #713743; border-bottom: .5pt solid #D9D5D1; margin: 0 0 8pt; padding: 5pt 0 6pt; } .key div { flex: 1; padding: 0 8pt; border-left: .5pt solid #D9D5D1; } .key div:first-child { border: 0; padding-left: 0; flex: 1.15; }
.key span { display: block; font-size: 7.8pt; color: #5E5A56; line-height: 1.4; } .key span { white-space: nowrap; } .key b { font-size: 13pt; line-height: 1.3; white-space: nowrap; } .key .m b { color: #713743; }
h2 { font: 700 14pt/1.3 'Noto Serif CJK KR'; color: #713743; margin: 0 0 6pt; padding-bottom: 4pt; border-bottom: .6pt solid #292929; } h2.n { margin-top: 10pt; }
h3 { font-size: 10.2pt; margin: 7pt 0 1.5pt; line-height: 1.42; } h3:first-child { margin-top: 0; } p { margin: 0 0 4pt; }
table { width: 100%; border-collapse: collapse; font-size: 8.7pt; line-height: 1.38; margin: 1.5pt 0; } th { font-weight: 700; padding: 2.3pt 3.2pt; text-align: right; border-top: .8pt solid #292929; border-bottom: .5pt solid #292929; vertical-align: bottom; }
td { padding: 2.1pt 3.2pt; text-align: right; border-bottom: .4pt solid #D9D5D1; vertical-align: top; } .f th:nth-child(5), .f td:nth-child(5) { border-left: .6pt dashed #8F8A84; } th:first-child, td:first-child, .t th, .t td { text-align: left; } tr:last-child td { border-bottom: .8pt solid #292929; } tr.b td { font-weight: 700; } td.r { color: #713743; font-weight: 700; }
.src { font-size: 7pt; color: #5E5A56; line-height: 1.42; margin: 1.5pt 0 5pt; } .cap { font-size: 9pt; font-weight: 700; margin: 5pt 0 2.5pt; } .cap span { font-weight: 400; color: #5E5A56; font-size: 8pt; }
.two { display: flex; gap: 7mm; } .two > div { flex: 1; min-width: 0; } .side { flex: 0 0 56mm !important; } .w th:last-child, .w td:last-child { text-align: left; padding-left: 12pt; } .l2 td:nth-child(2), .l2 th:nth-child(2) { text-align: left; } .page { break-before: page; } .side td { padding: 2.5pt 0; } .side tr:first-child td { border-top: .8pt solid #292929; }
"""


def tbl(head, rows, cls="", bold=(), wid=None):
    c = "".join(f'<col style="width:{w}">' for w in wid) if wid else ""
    h = "<tr>" + "".join(f"<th>{x}</th>" for x in head) + "</tr>" if head else ""
    return f'<table class="{cls}">{c}{h}' + "".join(f'<tr class="{"b" if i in bold else ""}">' + "".join(f"<td>{x}</td>" for x in r) + "</tr>" for i, r in enumerate(rows)) + "</table>"


def waterfall(items, w=672, h=112):
    """items: (이름, 값, 종류) 종류 0=합계, 1=증감"""
    top = max(items[0][1] + sum(max(0, b[1]) for b in items[1:-1]), items[-1][1]); y = lambda a: 18 + (h - 40) * (1 - a / top)
    bw, s, run = w / len(items), "", 0
    for i, (nm, val, k) in enumerate(items):
        a, b = (0, val) if k == 0 else (run, run + val); run = b
        cx = i * bw + bw / 2; col = INK if k == 0 else (GRY if val >= 0 else BUR); hh = max(abs(y(a) - y(b)), .8)
        s += f'<rect x="{cx - bw * .29:.1f}" y="{min(y(a), y(b)):.1f}" width="{bw * .58:.1f}" height="{hh:.1f}" fill="{col}"/>'
        s += f'<text x="{cx:.1f}" y="{min(y(a), y(b)) - 4:.1f}" text-anchor="middle" font-size="9.5" font-weight="700" fill="{INK}">{n(val) if k == 0 else f"{val:+,.0f}" if round(val) else "0"}</text><text x="{cx:.1f}" y="{h - 6}" text-anchor="middle" font-size="9" fill="#5E5A56">{nm}</text>'
        if i < len(items) - 1: s += f'<line x1="{cx + bw * .29:.1f}" x2="{cx + bw * .71:.1f}" y1="{y(b):.1f}" y2="{y(b):.1f}" stroke="{GRY}" stroke-width=".7"/>'
    return f'<svg viewBox="0 0 {w} {h}" width="100%" style="font-family:\'Noto Sans CJK KR\'">{s}<line x1="0" x2="{w}" y1="{h - 22}" y2="{h - 22}" stroke="{GRY}" stroke-width=".8"/></svg>'


offer, px0, tgt = asm("offer"), asm("px0"), asm("target")
rel = misc["rel_sales_9m"] / F["is"]["revenue"][F["is"]["cols"].index("9M26")]
fl = lambda k: n(cond(k) // 100 * 100)
DC = v("Screening", "N7") if W["Screening"]["B7"].value == "대창단조" else None
su_stake = F["bs"]["assoc"][-1] / 1e8
SVC = (asm("cd") + asm("spr"))
rest = vc("v_int") + vc("v_wht") + vc("v_loan") + vc("v_side") + vc("v_disc")
W0 = [("최초 자기자본", su("spe"), 0), ("매출 성장", vc("v_rev"), 1), ("마진 하락", vc("v_mg"), 1), ("배수 변화", vc("v_m"), 1), ("종결 전 현금", vc("v_pre"), 1), ("인수 후 현금", vc("v_op"), 1), ("이자, 원천세", rest, 1), ("거래, 회수비용", vc("v_fee") + vc("v_ex"), 1), ("5년 뒤 회수", ret("x"), 0)]
assert abs(sum(x[1] for x in W0[:-1]) - W0[-1][1]) < .01
assert VERDICT.startswith("인수하지 않음") and CAP <= CAP_IRR < offer, "결론 문장을 다시 써야 함"
fin = [[l] + [f(hist(k, c)) for c in "FGJ"] + [f(op(k2, 1, i)) for i in range(6)] for l, k, k2, f in (("매출", "rev", "rev", n), ("영업이익", "op", "ebit", n), ("EBITDA", "ebitda", "ebitda", n), ("EBITDA 마진", "mg", "mg", p))]
ev3 = [["평가기준일 시장가치", "2026.9 순현금", n(su("evm")), n(hist("ebitda")), x_(su("mm"))], ["가상 종결 시점 인수가", "2027.6 추정 순현금", n(su("evc")), n(op("ebitda", 1, 0)), x_(su("emc"))], ["회수 시점", "별도 입력", n(ret("ev")), n(ret("e")), x_(su("xm"))]]

p1 = f"""<div class="top"><span>투자심의 메모, 건설기계 부품</span><span>2026년 12월 23일, 임민하</span></div><h1>디와이파워 <span>210540 KS, 가상 인수검토</span></h1>
<div class="lead">기준주가 {n(px0)}원에서는 인수하지 않는다. 목표 수익률을 지키는 가격은 {n(CAP_IRR)}원까지다</div>
<div class="key"><div class="m"><span>의견</span><b>인수하지 않음</b></div><div class="m"><span>목표 수익률 상한</span><b>{n(CAP_IRR)}원</b></div><div><span>실질 상한 (개별 제약)</span><b>{n(CAP)}원</b></div><div><span>기준주가 (12/23)</span><b>{n(px0)}원</b></div><div><span>{n(offer)}원 기본 IRR</span><b>{p(ret('irr'))}</b></div><div><span>약세 IRR</span><b>{p(sc(2, 'G'))}</b></div></div>
<div class="two"><div>
<p>지분 100%를 주당 {n(offer)}원, {n(su('eq'))}억원에 사면 5년 IRR은 {p(ret('irr'))}, MOIC는 {ret('mo'):.2f}배다. 심의 기준 {p(tgt, 0)}에 못 미친다. 상장사 공개매수에는 통상 할증이 필요하며, 20% 할증이면 IRR은 {p(lad(4, 'G'))}로 내려간다. 현금 이전 제약이 하나만 발생할 때 견디는 가격은 {n(CAP)}원이며, 제약이 겹치는 경우는 포함하지 않는다.</p>
<h3>1. 저평가의 근거는 순현금이지만 바로 쓸 수 있는 금액은 제한적이다</h3>
<p>9월 말 순현금 {n(su('ncadj'))}억원은 시가총액의 {p(su('ncadj') / su('mc'), 0)}다. 그러나 종결 시점 현금 {n(car('domc') + car('forc'))}억원 가운데 최소 운영현금 {n(car('mind'))}억원과 해외 현금 {n(car('forc'))}억원을 빼면 상환 재원은 {n(car('useU'))}억원이다. 이 역시 배당이나 합병이 가능하다는 법률, 세무 의견을 전제로 한다. <i>[D1]</i></p>
<h3>2. 잉여현금흐름의 절반을 넘는 금액이 관계사 지원에 쓰였다</h3>
<p>2023년부터 올해 9월까지 연결 잉여현금흐름은 {n(tr('con', 'I'))}억원, 같은 기간 DY America에 대한 출자와 대여는 {n(tr('aff', 'I'))}억원이다. 이 지원이 연평균 수준으로 이어지면 목표 수익률 가격은 {fl('lend')}원까지 떨어진다. <i>[D1][D2][D4]</i></p>
<h3>3. 상환은 가능하나 수익률이 목표에 못 미친다</h3>
<p>텀론은 LTM EBITDA {x_(asm('lev'), 1)}인 {n(su('tl'))}억원으로 제한했다. 약세에서도 최소 DSCR {sc(2, 'J'):.2f}배, MOIC {sc(2, 'I'):.2f}배를 지킨다. 차입을 더 늘리면 이전 제한 시 약정을 위반한다.</p>
</div><div class="side">{tbl(None, [["지분 인수대금", n(su('eq')) + "억원"], ["기존 차입금 상환", n(su('u_ref')) + "억원"], ["거래, 금융비용", n(su('u_fee') + su('u_ff')) + "억원"], ["총 필요자금", n(su('u_tot')) + "억원"], ["선순위 텀론", n(su('tl')) + "억원"], ["Sponsor 자기자본", n(su('spe')) + "억원"], ["텀론 금리 (가정)", p(SVC, 2)], ["회수 배수 (별도 입력)", x_(su('xm'), 1)], ["무차입 IRR", p(ret("un"))], ["스트레스 IRR", irr(sc(4, "G"))]], bold=(3,))}
<div class="src">자료: 3분기 분기보고서, 자체 모델. 금융 조건은 확약되지 않은 작성자 가정. 가상 종결일 2027년 6월 30일</div></div></div>
<div class="cap">세 시점의 기업가치 <span>억원, 서로 바꿔 쓰지 않음</span></div>{tbl(["구분", "순현금 기준", "EV", "EBITDA", "EV/EBITDA"], ev3, "l2", wid=("30%", "28%", "14%", "14%", "14%"))}
<div class="src">시장 EV는 비교기업용 EV {n(su('evs'))}억원에 세후 순확정급여부채 {n(su('evsd'))}억원을 더한 거래분석용 값. 대금은 주당 가격이 고정된 공개매수 방식. 9월 이후 쌓이는 현금은 인수자 몫이 되고 종결 전 배당은 기존 주주에게 간다. 종결 순현금 조정 방식이면 증가분 {n(su('dnc'))}억원을 매도자에게 더 지급해야 한다</div>
<div class="cap">자기자본 {n(su('spe'))}억원이 {n(ret('x'))}억원이 되는 과정 <span>기본 시나리오, 억원</span></div>{waterfall(W0)}
<div class="src">자료: 자체 모델. 매출, 마진, 배수는 시장 EV {n(su('evm'))}억원 대비 변화. 종결 EV {n(su('evc'))}억원 대비로는 회수 EV가 {n(vc('ev_b'))}억원 크며, 두 기준의 차이는 종결 전 순현금 증가</div>
<div class="cap">실적과 기본 추정 <span>억원, 추정 연도는 7월~다음 해 6월</span></div>{tbl(["", "2024A", "2025A", "LTM 26.9A", "종결 LTM 27.6E", "1년차", "2년차", "3년차", "4년차", "5년차"], fin, "f", bold=(0, 2))}
<div class="src">자료: 사업보고서, 분기보고서, 자체 추정 [D1][D2]. 미국 매출 1년차 15% 감소, 환율의 판가 반영 시차, 기타비용 정상화를 반영</div>"""

LADR = [1, 2, 3, 4]
ladt = [[f"{n(lad(i, 'B'))}원", p(lad(i, "C"), 0), n(lad(i, "E")), irr(lad(i, "G")), irr(lad(i, "H")), irr(lad(i, "I"))] for i in LADR]
nm = [("base", "현재 확인된 정보"), ("xlow", f"회수 배수 {x_(asm('xlow'), 1)}"), ("xhigh", f"회수 배수 {x_(asm('xhigh'), 1)}"), ("ad", "반덤핑 영향 없음"), ("loan0", "DY America 대여금 회수"), ("both", "위 두 조건 모두 확인"), ("lend", "DY America 지원 지속")]
con = [[l, fl(k), p(cond(k) // 100 * 100 / px0 - 1, 0), irr(cond(k, "M")) if cond(k, "N") == "충족" else "추가자본"] for k, l in nm]
an = ["국내 초과현금, 중국 배당 (기본)", "현금 전액 이전", "국내 현금 절반만 이전", "해외 배당 중단", "합병 지연, 이자 공제 없음", "의견 미확보, 기존 현금 불가"]
ds = lambda q: f"{q:.2f}" if isinstance(q, (int, float)) else str(q)
sh = lambda q: {"추가자본 필요": "추가자본"}.get(q, q)
act = [[an[i - 1], sh(irr(ca(i, "C"))), ds(ca(i, "D")), sh(irr(ca(i, "F"))), ds(ca(i, "G")), sh(ca(i, "I")), n(ca(i, "J")), n(ca(i, "K"))] for i in range(1, 7)]
act.append(["복합: 국내 절반, 해외 배당 중단", sh(irr(cx7("o1", "E"))), ds(cx7("o1", "G")), sh(irr(cx7("o2", "E"))), ds(cx7("o2", "G")), "별도 분석", "", ""])
fxt = [["IRR"] + [p(fxs(i, "F")) for i in range(4)], ["목표 가격 (원)"] + [n(fxs(i, "I") // 100 * 100) for i in range(4)]]
scn = [[A["scenarios"][i - 1], n(sc(i, "D")), n(sc(i, "E")), irr(sc(i, "G")), f"{sc(i, 'I'):.2f}", f"{sc(i, 'J'):.2f}"] for i in (1, 2, 3, 4, 11)]
lv = M["SE"]["lv"]; LV = lambda i, c: v("Sensitivity", f"{c}{lv + 1 + i}")
slv = [[x_(LV(i, "B")), n(LV(i, "C")), irr(LV(i, "D")), ds(LV(i, "G")), ds(LV(i, "K")), n(LV(i, "J"))] for i in (0, 2, 3, 4, 5)]
p2 = f"""<div class="page"></div><h2>가격: 확인된 정보로는 시장가격도 정당화되지 않는다</h2>
<div class="two"><div style="flex:1.1"><div class="cap">인수가격별 5년 IRR <span>종결 EV 억원</span></div>{tbl(["주당 가격", "할증", "종결 EV", "기본", "약세", "스트레스"], ladt, bold=(1,))}<div class="cap">회수 시 해외 현금 할인율 <span>기본 시나리오, 가정 구간</span></div>{tbl([""] + [p(fxs(i, "B"), 0) for i in range(4)], fxt, wid=("40%", "15%", "15%", "15%", "15%"))}</div>
<div><div class="cap">조건별 목표 수익률 가격 <span>원</span></div>{tbl(["조건", "상한", "할증", "약세 IRR"], con, bold=(0,), wid=("48%", "17%", "14%", "21%"))}</div></div>
<div class="src">자료: 자체 모델. 상한은 기본 IRR {p(tgt, 0)}를 만족하는 최고 가격을 역산해 100원 단위로 내린 값이며 같은 가격을 다시 넣어 확인. 대여금 회수는 시장 배수에 그 가치가 전혀 반영되지 않았다고 본 상단이고, 이미 반영됐다면 {fl('loan1')}원. 약세 IRR은 그 가격에 샀을 때의 값. 할인율은 시장에서 확인된 값이 아님</div>
<p>회수 배수는 인수가격과 연결하지 않고 {x_(su('xm'), 1)}로 고정했다. 시장 배수 {x_(su('mm'))}보다 낮지만 종결 인수 배수 {x_(su('emc'))}보다는 높으며, 종결 배수로 낮추면 상한은 {fl('xsame')}원으로 더 내려간다. 회수 시 국내외 현금은 매수자가 전액 인정한다고 가정했다. EV를 현금 전액 차감으로 정의해 최소 운영현금도 더했고, 회수 때만 제외하면 IRR은 {p(mns(1, 'F'))}다.</p>
<h2 class="n">현금 접근: 가격보다 거래 성립을 좌우한다</h2>
<div class="cap">현금 이전 조건별 결과 <span>주당 {n(offer)}원 기준, 상한은 원</span></div>{tbl(["조건", "기본 IRR", "기본<br>DSCR", "약세 IRR", "약세<br>DSCR", "스트레스", "목표 IRR<br>가격", "약정까지<br>지키는 가격"], act, bold=(0,), wid=("29%", "10%", "8%", "10%", "8%", "12%", "11%", "12%"))}
<div class="src">자료: 자체 모델. 상한은 각 조건이 하나만 발생할 때의 값. DSCR은 SPC로 옮길 수 있는 현금흐름 ÷ (현금이자 + 필수 원금상환)의 보유기간 최솟값. 추가자본은 한도대출을 다 써도 자금이 모자라는 경우로 정상 투자안이 아니며 IRR을 표시하지 않음</div>
<p>국내 비중 {p(asm('sd'), 0)}와 해외 배당 60%는 과거 실적을 참고한 가정이다. 기존 현금을 쓸 수 없으면 가격과 관계없이 진행하지 않는다.</p><p><b>복합 제약은 별도 스트레스로 본다.</b> 국내 이전 절반과 해외 배당 중단이 겹치면 {n(CAP)}원에서도 첫해 약정을 위반하고 만기에 기본 {n(cx7('c1', 'I'))}억원, 약세 {n(cx7('c2', 'I'))}억원이 부족하다. 이를 견디는 참고 조건은 텀론 {n(cx7('d'))}억원, 가격 {n(cx7('p'))}원이다.</p>
<div class="two"><div><div class="cap">시나리오별 결과 <span>5년차 억원, 배</span></div>{tbl(["", "매출", "EBITDA", "IRR", "MOIC", "DSCR"], scn, bold=(0,), wid=("32%", "14%", "15%", "14%", "12%", "13%"))}</div>
<div style="flex:1.1"><div class="cap">차입 규모별 상환 능력 <span>억원, 배</span></div>{tbl(["배수", "텀론", "기본<br>IRR", "약세<br>DSCR", "약세, 해외<br>배당 중단", "스트레스<br>추가자본"], slv, bold=(1,), wid=("16%", "12%", "15%", "15%", "22%", "20%"))}</div></div>
<div class="src">자료: 자체 모델. 스트레스(미국 매출 80% 감소)의 DSCR이 높은 것은 첫해 운전자본이 줄기 때문. 약정은 DSCR {asm('c_dscr'):.1f}배, 총차입금 {asm('c_lev'):.1f}배, 순차입금 2.0배, 이자보상 {asm('c_icr'):.1f}배로 가정</div>
<p>텀론을 1.25배로 늘리면 IRR은 {irr(LV(3, 'D'))}가 되지만 해외 배당이 중단된 약세에서 DSCR이 {ds(LV(3, 'K'))}배로 약정에 미달한다. 기본 시나리오의 EBITDA가 {p(rs('cov'), 0)} 줄면 약정 위반, {p(rs('moic'), 0)} 줄면 원금 손실, {p(rs('cure'), 0)} 줄면 추가 자기자본이 발생한다.</p>"""

p3 = f"""<div class="page"></div><h2>위험: 미국 관세와 관계사 거래가 이익의 질을 좌우한다</h2>
<div class="two"><div><h3>미국 반덤핑 조사</h3><p>한국, 중국, 인도 생산분이 모두 대상이고 회사는 한국의 의무답변자로 뽑혔다. ITC는 9월 30일 예비 긍정 결정을 발표했다(연방관보 게재 10월 14일). 상무부 예비판정 기한은 2027년 1월 26일이며 연장될 수 있다. 제소자가 주장한 한국산 마진 73.09~158.74%는 확정 세율이 아니다. 상계관세 조사는 중국, 인도, 멕시코만 대상이고 예비판정 기한은 1월 19일로 연기됐다. 미국 매출은 LTM의 {p(reg('미국', 'H'), 0)}이며, 고객별 영향은 공시되지 않아 가정했다. <i>[D1][U1~U4]</i></p></div>
<div><h3>디와이 계열 의존</h3><p>1~9월 매출의 {p(rel, 0)}가 특수관계자 매출이고 관련 매출채권은 {n(misc['rel_ar'] / 1e8)}억원, 전체의 {p(misc['rel_ar'] / 1e8 / bal('ar'), 0)}다. DY America에는 대여금 원금 {n(misc['loan_dya_principal'] / 1e8)}억원과 지분 33.48%(장부 {n(su_stake)}억원)가 함께 묶여 있다. 두 자산은 성격이 달라 따로 보았고, 회수나 처분을 확인할 수 없어 별도 가치를 더하지 않았다. 디와이 단기대여금 50억원만 종결 전 상환을 전제로 했다. <i>[D1]</i></p></div></div>
<h3>인수 후 가치 개선 (기본 추정에 넣지 않음)</h3>
{tbl(["항목", "근거와 가정", "확인할 자료"], [["운반비", f"매출 대비 2024년 {p(v('Historical', 'H' + str(M['NT']['운반보관비'])))}에서 LTM {p(v('Historical', 'J' + str(M['NT']['운반보관비'])))}로 상승. 3년 안에 0.6%포인트 회복", "운임 계약, 부담 조건별 매출"], ["구매, 공정", "재료비와 불량 비용을 매출의 0.5%포인트 절감", "품목별 원가, 강재 구매 단가"], ["매출채권", f"회전일이 2024년 {n(bal('ard', 'F'))}일에서 9월 말 {n(bal('ard'))}일로 늘어남. 4년 안에 17일 단축", "관계사 결제 조건, 연령 분석"]], "t", wid=("13%", "57%", "30%"))}
<p>모두 실현되면 {n(offer)}원에서 IRR은 {p(sc(5, 'G'))}가 된다. 회사 자료로 확인하기 전에는 가격에 넣지 않는다.</p>
<h2 class="n">실사와 재검토 조건</h2>
{tbl(["구분", "공시로 확인한 사항", "실사에서 확인할 사항"], [
["현금", f"국내 {n(car('dom0'))}억원, 해외 {n(car('for0'))}억원 (사용제한 {n(misc['restricted'] / 1e8)}억원 제외), 별도 이익잉여금 {n(F['separate_3q26']['retained'] / 1e8)}억원", "법정 배당가능이익, 해외 현금의 송금 제한과 세금, 월별 최저 잔액"],
["관계사", f"DY America 유동자산에서 유동부채를 뺀 금액 {n((misc['dya_ca'] - misc['dya_cl']) / 1e8)}억원. 대여금 손실충당금 없음", "만기, 담보, 상환능력, 이전가격, 공급계약 기간"],
["이익의 질", "공시로 확인된 비경상 조정 없음. 조정액 0", "환율과 관세 정산 효과, 판매보증 감소 원인, 월별 손익"],
["투자", f"LTM 유형자산 투자 {n(-hist('cf_capex'))}억원, 상각비 {n(hist('da'))}억원", "미룬 투자, 설비 수명, 가동시간 기준 가동률 140%의 지속성"],
["재무상태표", f"3분기 연결 부채와 자본의 합이 자산보다 {n(F['bs_reported_3q26']['plan_assets'] / 1e8)}억원 많음. 주석 14의 사외적립자산과 같은 금액이라 분석 목적으로 조정. 정정공시는 없음", "표시 차이의 원인을 회사와 감사인에게 확인"],
["법률", "의무공개매수 법안은 9월 28일 법사위를 통과했고 12월 23일까지 본회의 의결 기록 없음 [L1]", "공개매수, 상장폐지, 합병과 배당을 통한 상환, 이자 공제, 원천세의 적법성"]], "t", wid=("11%", "46%", "43%"))}
<div class="two" style="margin-top:6pt"><div><h3>다시 검토할 조건</h3><p>① 상무부 예비판정에서 회사별 마진과 고객 부담이 확인될 것. ② DY America 추가 지원을 멈추고 기존 대여금의 상환 일정을 확정할 것. ③ DY America, DY Japan과 3년 이상 공급계약을 맺을 것. ④ 대상회사 현금으로 상환할 수 있다는 법률, 세무 의견을 받을 것. ①과 ②가 가장 유리하게 확인되면 상한은 {fl('both')}원까지 오른다.</p></div>
<div><h3>조건이 확인돼도 중단하는 경우</h3><p>매도자가 확인된 조건의 상한보다 높은 가격을 요구하는 경우. 미국 매출이 30% 이상 줄 것으로 보이는 경우(약세 기준 목표 수익률 가격 {n(mb(2) // 100 * 100)}원). ④의 의견을 얻지 못하는 경우. 정상화 EBITDA가 최근 5년 최저인 {n(hist('ebitda', 'F'))}억원 아래로 확인되는 경우.</p></div></div>
<p>지분 38.44%를 가진 디와이의 매각 의사는 확인된 바 없다. 두 조건이 모두 확인돼도 할증 여력은 {p(cond('both') // 100 * 100 / px0 - 1, 0)}에 그쳐 성사 가능성은 낮다고 본다. 판매망과 구매 통합 효과를 가격에 넣을 수 있는 전략적 인수자가 더 높은 값을 낼 수 있다.</p>
<h3>디와이파워를 검토한 이유와 모델의 한계</h3><p>건설기계 부품과 산업용 부품 상장사 6곳 가운데 차입 부담이 작고 영업흑자가 이어지며, 관세와 관계사 거래라는 쟁점이 공시로 확인되는 곳이다. 비교기업별 제외 사유는 Screening 시트에 적었다. 취득자산 공정가치 배분은 하지 않았고, 장부 순자산과 인수대금의 차이는 확정된 염가매수차익이 아니라 가상 조정이다. <i>[D6]</i></p>
<div class="src">기준일: 평가와 주가 2026년 12월 23일 (Investing.com 일별 종가, KRX 원자료 미대조), 재무 2026년 9월 30일. 출처: [D1] 3분기 분기보고서, [D2] 2025년 사업보고서, [D4] 2021~2024년 사업보고서, [D6] 비교기업 공시, [U1] 미국 연방관보 2026-18706, [U2] 2026-20988, [U3] 2026-18707, [U4] 2026-21452, [L1] 의안 2221615. 전체 목록은 Excel의 Sources 시트. 실제 매각 절차, 인수금융 확약, 투자위원회 승인과 무관한 개인 프로젝트이며 투자 권유가 아님</div>"""
nw = lambda h: re.sub(r'<p>.*?</p>', lambda m_: re.sub(r'(\d[\d.,]*(?:배|억원|원))', r'<span style="white-space:nowrap">\1</span>', m_[0]), h, flags=re.S)
p1, p2, p3 = nw(p1), nw(p2), nw(p3)
html = f'<html lang="ko"><head><meta charset="utf-8"><title>디와이파워 투자심의 메모</title><meta name="author" content="임민하"><style>{CSS}</style></head><body>{p1}{p2}{p3}</body></html>'
assert "·" not in re.sub(r"<[^>]+>", "", html)
d = HTML(string=html).render(); OUT.parent.mkdir(exist_ok=True); d.write_pdf(OUT); print(OUT.name, len(d.pages), "쪽")
