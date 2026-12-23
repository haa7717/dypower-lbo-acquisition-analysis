"""인수검토 PPT. 표와 차트는 PowerPoint에서 편집할 수 있는 개체이며 숫자는 results.py를 거쳐 Excel에서 읽는다."""
import re
from lxml import etree
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE as CT, XL_LABEL_POSITION as LP, XL_LEGEND_POSITION as LG, XL_TICK_LABEL_POSITION as TL, XL_TICK_MARK as TM
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt
from results import *

OUT = ROOT / "reports/Acquisition_Review.pptx"
INK, BUR, GRY, LGT, TXT, WHT = "292929", "713743", "8F8A84", "F3F1EE", "5E5A56", "FFFFFF"
FN = "맑은 고딕"
C = lambda h: RGBColor.from_string(h)
prs = Presentation(); prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
prs.core_properties.author, prs.core_properties.title = "임민하", "디와이파워 가상 인수검토"
X0, WD = .55, 12.23

# 테마와 레이아웃: 색과 글꼴을 한곳에서 정하고 제목만 있는 레이아웃을 쓴다
mst = prs.slide_master
th = next(r.target_part for r in mst.part.rels.values() if r.reltype.endswith("/theme"))
t = etree.fromstring(th.blob); a_ = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
for k, c in dict(dk1=INK, lt1=WHT, dk2=TXT, lt2=LGT, accent1=BUR, accent2=GRY, accent3=INK, accent4="B8B4AE", accent5="A87C84", accent6="D9D5D1", hlink=BUR, folHlink=GRY).items():
    e = t.find(f".//{a_}clrScheme/{a_}{k}"); [e.remove(z) for z in list(e)]; etree.SubElement(e, a_ + "srgbClr").set("val", c)
for f in t.iter(a_ + "majorFont", a_ + "minorFont"):
    for tag in ("latin", "ea"): f.find(a_ + tag).set("typeface", FN)
th._blob = etree.tostring(t, xml_declaration=True, encoding="UTF-8", standalone=True)
lay = next(l for l in prs.slide_layouts if l.name == "Title Only")
for l in list(prs.slide_layouts):
    if l is not lay and l.name != "Title Only": prs.slide_layouts.remove(l)
for host in (mst, lay):
    for sh in list(host.placeholders):
        ty = sh.placeholder_format.type
        if "TITLE" in str(ty): sh.left, sh.top, sh.width, sh.height = Inches(X0), Inches(.7), Inches(WD), Inches(.6)
        elif "SLIDE_NUMBER" in str(ty): sh.left, sh.top, sh.width, sh.height = Inches(12.08), Inches(7.06), Inches(.7), Inches(.25)
        elif host is lay: sh._element.getparent().remove(sh._element)
        elif "BODY" in str(ty): sh.left, sh.top, sh.width, sh.height = Inches(X0), Inches(1.4), Inches(WD), Inches(5.2)
        else: sh._element.getparent().remove(sh._element)
ts = mst._element.find(".//" + qn("p:titleStyle") + "/" + qn("a:lvl1pPr")); ts.set("algn", "l"); ts.find(qn("a:defRPr")).set("sz", "2200"); ts.find(qn("a:defRPr")).set("b", "1")
for host in (mst, lay):
    for sh in host.placeholders:
        if "TITLE" in str(sh.placeholder_format.type):
            bp = sh.text_frame._txBody.bodyPr; [bp.set(k, "0") for k in ("lIns", "rIns", "tIns", "bIns")]; bp.set("anchor", "t"); [bp.remove(z) for z in list(bp)]

state = dict(n=0)


def run(par, s, sz=12, b=False, c=INK):
    for i, part in enumerate(re.split(r"\*\*", s)):
        if not part: continue
        r = par.add_run(); r.text = part; r.font.size = Pt(sz); r.font.bold = b or i % 2 == 1; r.font.color.rgb = C(c); r._r.get_or_add_rPr().set('lang', 'ko-KR')


def text(s, x, y, w, h, paras, sz=12, c=INK, b=False, al=None, sp=5, anchor=None):
    tb = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h)); f = tb.text_frame; f.word_wrap = True
    f.margin_left = f.margin_right = f.margin_top = f.margin_bottom = 0
    if anchor: f.vertical_anchor = anchor
    for i, q in enumerate([paras] if isinstance(paras, str) else paras):
        par = f.paragraphs[0] if i == 0 else f.add_paragraph(); par.line_spacing = 1.12; par.space_after = Pt(sp)
        if al: par.alignment = al
        run(par, q, sz, b, c)
    return tb


def rule(s, x, y, w, c=INK, pt=.75):
    l = s.shapes.add_connector(1, Inches(x), Inches(y), Inches(x + w), Inches(y)); l.line.color.rgb = C(c); l.line.width = Pt(pt); st_ = l._element.find(qn('p:style')); l._element.remove(st_)


def slide(ttl, sec, src, first=False):
    s = prs.slides.add_slide(lay); state["n"] += 1; s.shapes.title.text = ttl
    text(s, X0, .3, 8, .22, sec, 10, TXT); text(s, 7.78, .3, 5, .22, "2026년 12월 23일" if first else "디와이파워 (210540) 가상 인수검토", 10, TXT, al=PP_ALIGN.RIGHT); rule(s, X0, .54, WD)
    text(s, X0, 7.02, 11.3, .3, "자료: " + src, 9.5, TXT); text(s, 12.08, 7.02, .7, .25, str(state["n"]), 9, TXT, al=PP_ALIGN.RIGHT)
    if first:
        for r in s.shapes.title.text_frame.paragraphs[0].runs: r.font.size = Pt(32)
    return s


def cap(s, x, y, w, a, unit=""):
    tb = text(s, x, y, w, .26, f"**{a}**", 13)
    if unit: run(tb.text_frame.paragraphs[0], "  " + unit, 11, c=TXT)


def border(cell, side, c, w):
    pr = cell._tc.get_or_add_tcPr(); tag = {"t": "a:lnT", "b": "a:lnB", "l": "a:lnL", "r": "a:lnR"}[side]
    ln = etree.SubElement(pr, qn(tag)); ln.set("w", str(int(w * 12700)))
    if w: q = etree.SubElement(etree.SubElement(ln, qn("a:solidFill")), qn("a:srgbClr")); q.set("val", c)
    else: etree.SubElement(ln, qn("a:noFill"))


def table(s, x, y, w, rows, cw, rh=.31, sz=11, left=(0,), bold=(), red=(), head=True):
    g = s.shapes.add_table(len(rows), len(rows[0]), Inches(x), Inches(y), Inches(w), Inches(rh * len(rows))); tb = g.table
    tp = tb._tbl.tblPr; tp.set("firstRow", "1" if head else "0"); tp.set("bandRow", "0"); tp.find(qn("a:tableStyleId")).text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"
    for i, q in enumerate(cw): tb.columns[i].width = Emu(int(Inches(w) * q / sum(cw)))
    for r, row in enumerate(rows):
        tb.rows[r].height = Inches(rh)
        for k, val in enumerate(row):
            c = tb.cell(r, k); c.margin_left = c.margin_right = Inches(.05); c.margin_top = c.margin_bottom = Inches(.025); c.vertical_anchor = MSO_ANCHOR.MIDDLE
            f = c.text_frame; f.word_wrap = True; par = f.paragraphs[0]; par.alignment = PP_ALIGN.LEFT if k in left else PP_ALIGN.RIGHT
            run(par, str(val), sz, (head and r == 0) or r in bold, BUR if (r, k) in red else INK)
            for sd in ("l", "r"): border(c, sd, WHT, 0)
            border(c, "t", INK, 1 if r == 0 else 0); border(c, "b", INK if r == len(rows) - 1 or (r == 0 and head) else "D9D5D1", 1 if r == len(rows) - 1 else .5)
            etree.SubElement(c._tc.get_or_add_tcPr(), qn("a:noFill"))
    return tb


def chart(s, kind, x, y, w, h, cats, series, cols, fmt="#,##0", gap=70, lab=True, legend=False, vmax=None, vmin=None, overlap=None, pts=None, lpos=None):
    d = CategoryChartData(); d.categories = cats
    for nm, vals in series: d.add_series(nm, vals)
    ch = s.shapes.add_chart(kind, Inches(x), Inches(y), Inches(w), Inches(h), d).chart
    ch.font.size = Pt(11); ch.font.name = FN; ch.font.color.rgb = C(TXT); ch.has_title = False; ch.has_legend = legend
    if legend: ch.legend.position = LG.TOP; ch.legend.include_in_layout = False; ch.legend.font.size = Pt(11)
    va, ca = ch.value_axis, ch.category_axis; va.visible = False; va.has_major_gridlines = False
    if vmax is not None: va.maximum_scale = vmax
    if vmin is not None: va.minimum_scale = vmin
    ca.format.line.color.rgb = C(GRY); ca.major_tick_mark = TM.NONE; ca.tick_label_position = TL.LOW; ca.tick_labels.font.size = Pt(11)
    pl = ch.plots[0]; line = kind in (CT.LINE, CT.LINE_MARKERS)
    if not line:
        pl.gap_width = gap
        if overlap is not None: pl.overlap = overlap
    for i, se in enumerate(pl.series):
        if line: se.format.line.color.rgb = C(cols[i]); se.format.line.width = Pt(2.25); se.smooth = False
        elif cols[i] is None: se.format.fill.background()
        else: se.format.fill.solid(); se.format.fill.fore_color.rgb = C(cols[i]); se.invert_if_negative = False
        if lab and (line or cols[i] is not None):
            dl = se.data_labels; dl.show_value = True; dl.number_format = fmt; dl.number_format_is_linked = False; dl.font.size = Pt(11); dl.font.color.rgb = C(INK)
            if lpos: dl.position = lpos
    for i, j, c in pts or []:
        q = pl.series[i].points[j]; q.format.fill.solid(); q.format.fill.fore_color.rgb = C(c)
    return ch


def pt_label(ch, si, j, txt, c=INK, pos=None, b=True):
    dl = ch.plots[0].series[si].points[j].data_label; f = dl.text_frame; f.text = txt; r = f.paragraphs[0].runs[0]; r.font.size = Pt(11); r.font.bold = b; r.font.color.rgb = C(c)
    if pos is not None: dl.position = pos


offer, px0, tgt = asm("offer"), asm("px0"), asm("target"); NM = A["scenarios"]; m1 = misc
eok = lambda k: m1[k] / 1e8
rev9 = F["is"]["revenue"][F["is"]["cols"].index("9M26")] / 1e8
f100 = lambda k: cond(k) // 100 * 100
sh = lambda q: {"추가자본 필요": "추가자본"}.get(q, q)
dsx = lambda q: f"{q:.2f}배" if isinstance(q, (int, float)) else "완제" if q == "차입금 없음" else str(q)
assert VERDICT.startswith("인수하지 않음") and CAP <= CAP_IRR < offer, "결론 문장을 다시 써야 함"


def wf(s, x, y, w, h, items, vmax, bad=()):
    base, up, dn, tot, run_ = [], [], [], [], 0
    for i, (nm_, val) in enumerate(items):
        if i in (0, len(items) - 1): base.append(0); up.append(0); dn.append(0); tot.append(val); run_ = val
        else: base.append(min(run_, run_ + val)); up.append(max(val, 0)); dn.append(max(-val, 0)); tot.append(0); run_ += val
    # 마지막 투명 계열은 막대 위에 값을 적기 위한 자리
    ch = chart(s, CT.COLUMN_STACKED, x, y, w, h, [a for a, _ in items], [("기준", base), ("합계", tot), ("증가", up), ("감소", dn), ("값 표시", [vmax * .13] * len(items))], [None, INK, GRY, BUR, None], lab=False, gap=45, overlap=100, vmin=0, vmax=vmax * 1.1)
    bp = ch.category_axis.tick_labels.font._element.getparent().getparent().getparent().find(qn("a:bodyPr")); bp.set("rot", "0"); bp.set("vert", "horz")
    for i, (nm_, val) in enumerate(items): pt_label(ch, 4, i, n(val) if i in (0, len(items) - 1) else f"{val:+,.0f}" if round(val) else "0", INK, LP.CENTER)
    return ch


# 1 ─ 표지와 결론
s = slide("디와이파워 (210540) 가상 인수검토", "공개자료 기반 개인 프로젝트", "자체 모델, 3분기 분기보고서 [D1]. 실제 매각 절차, 금융 확약, 투자위원회 승인과 무관하며 투자 권유가 아님", first=True)
text(s, X0, 1.52, WD, .35, "작성 기준일 2026년 12월 23일,  재무 기준일 2026년 9월 30일,  작성자 임민하", 14, TXT)
text(s, X0, 2.15, WD, .5, f"기준주가 {n(px0)}원에서는 인수하지 않는다. 목표 수익률을 지키는 가격은 {n(CAP_IRR)}원까지다", 20, INK, True)
ks = [("의견", "인수하지 않음", BUR), ("목표 수익률 상한", f"{n(CAP_IRR)}원", BUR), ("실질 상한 (개별 제약 기준)", f"{n(CAP)}원", BUR), (f"{n(offer)}원 기본 IRR", p(ret("irr")), INK), ("약세 IRR", p(sc(2, "G")), INK), ("목표 IRR", p(tgt, 0), INK)]
rule(s, X0, 2.85, WD, "D9D5D1")
for i, (a, b, c) in enumerate(ks):
    text(s, X0 + i * 2.06, 3.0, 2, .25, a, 11.5, TXT); text(s, X0 + i * 2.06, 3.26, 2, .45, b, 20, c, True)
rule(s, X0, 3.88, WD, "D9D5D1")
text(s, X0, 4.15, 6.9, 2.8, [f"**가격.** 할증이 없어도 IRR이 목표에 못 미친다. 20% 할증이면 {p(lad(4, 'G'))}다.",
 f"**현금.** 종결 시점 현금 {n(car('domc') + car('forc'))}억원 중 상환 재원은 {n(car('useU'))}억원이며 법률, 세무 의견이 전제다. 실질 상한 {n(CAP)}원은 이전 제약이 하나만 발생할 때의 값이다.",
 f"**관계사.** 2023년 이후 잉여현금흐름의 {p(tr('afr', 'I'), 0)}에 해당하는 금액이 DY America에 투입됐다. 계속되면 상한은 {n(f100('lend'))}원이다.",
 f"**재검토.** 반덤핑 영향이 없고 대여금도 회수된다고 확인되면 상한은 최대 {n(f100('both'))}원이다."], 14, sp=9)
table(s, 7.95, 4.1, 4.83, [["억원", f"주당 {n(offer)}원"], ["지분 100% 인수대금", n(su("eq"))], ["종결 시점 EV, 배수", f"{n(su('evc'))}, {x_(su('emc'))}"], ["선순위 텀론, LTM 배수", f"{n(su('tl'))}, {x_(su('lv1'))}"], ["Sponsor 자기자본", n(su("spe"))], ["5년 뒤 회수금액, MOIC", f"{n(ret('x'))}, {ret('mo'):.2f}배"], ["무차입 IRR", p(ret("un"))]], (3, 1.9), .38, 13)

# 2 ─ 대상 선정
PE = json.loads((ROOT / "data/raw/peers.json").read_text(encoding="utf-8"))
s = slide("차입 부담이 작고 쟁점이 공시로 확인되는 디와이파워를 검토 대상으로 정했다", "1. 대상 선정", "각 사 2025년 사업보고서, 2026년 3분기 분기보고서에서 직접 계산 [D6]. 연결 기준, LTM 2026.9, 주가 2026년 12월 23일 종가 [P1], KRX 원자료 미대조")
SR = lambda r, c: v("Screening", f"{c}{M['SR0'] + r}")
why = {"디와이파워": "선정. 관세와 관계사 거래를 가격에 반영해야 함", "진성티이씨": "투자 확대로 잉여현금흐름 적자", "대창단조": "순현금이 커서 차입 인수의 이유가 약함", "케이피에프": "차입 부담이 크고 잉여현금흐름 적자", "와이지-원": "차입 부담이 크고 잉여현금흐름 적자", "삼익THK": "이익 급감으로 상환 여력 부족"}
rows = [["기업", "주요 제품", "시가총액", "EV", "LTM EBITDA", "EV/EBITDA", "차입금과 리스", "현금", "LTM FCF", "판단"]]
for i in range(6): rows.append([SR(i, "B"), SR(i, "D").replace("건설기계 하부주행체 단조품", "하부주행체 단조품"), n(SR(i, "G")), n(SR(i, "K")), n(SR(i, "M")), x_(SR(i, "N"), 1), n(SR(i, "H")), n(SR(i, "J")), n(SR(i, "O")), why[SR(i, "B")]])
cap(s, X0, 1.42, 8, "산업재 상장사 비교", "억원, 배"); table(s, X0, 1.75, WD, rows, (1.15, 1.75, .9, .85, .95, .95, .95, .8, .8, 3.4), .52, 12, left=(0, 1, 9), bold=(1,))
text(s, X0, 5.65, WD, 1.2, [f"**정의.** EBITDA는 영업이익 + 유무형자산과 사용권자산 상각비, EV는 시가총액 + 차입금과 리스 + 비지배지분 - 현금과 유동금융상품. 여섯 회사에 같은 정의를 적용했고 퇴직급여는 모두 제외했다. 거래분석에서는 여기에 디와이파워의 세후 순확정급여부채 {n(su('evsd'))}억원을 더한 조정 EV {n(su('evm'))}억원을 쓴다.", "**한계.** 경기에 민감해 전형적인 LBO 대상은 아니다. 여섯 회사 모두 매각 의사는 확인된 바 없다."], 13, sp=6)

# 3 ─ 사업
s = slide(f"매출의 {p(eok('rel_sales_9m') / rev9, 0)}가 디와이 계열 거래로, 인수 후 판매망 유지가 가치의 전제다", "2. 사업구조", "3분기 분기보고서 [D1], 미국 연방관보 [U1][U2]. 지역은 LTM, 거래처 구분은 2026년 1~9월")
rg = ["아시아", "미국", "국내", "유럽", "기타"]
cap(s, X0, 1.42, 6, "지역별 매출 비중", "LTM 2026.9"); chart(s, CT.BAR_CLUSTERED, X0, 1.68, 5.6, 2.35, rg[::-1], [("비중", [reg(k, "H") for k in rg[::-1]])], [GRY], "0.0%", 45, pts=[(0, 3, BUR)])
gp = [("DY America", eok("dya_sales_9m")), ("DY Japan", eok("dyj_sales_9m")), ("기타 특수관계자", eok("rel_sales_9m") - eok("dya_sales_9m") - eok("dyj_sales_9m")), ("외부 고객", rev9 - eok("rel_sales_9m"))]
cap(s, X0, 4.2, 6, "거래처 구분별 매출", "2026년 1~9월, 억원"); chart(s, CT.BAR_CLUSTERED, X0, 4.46, 5.6, 2.35, [a for a, _ in gp][::-1], [("매출", [b for _, b in gp][::-1])], [GRY], "#,##0", 45, pts=[(0, 3, BUR), (0, 2, BUR), (0, 1, BUR)])
table(s, 6.55, 1.45, 6.23, [["공시로 확인한 사실", "인수 관점의 의미"], ["건설기계용 유압실린더 단일 사업. 창원, 중국, 인도 공장", "추정이 쉽지만 건설기계 경기에 그대로 노출"], ["HD건설기계, 두산밥캣, 캐터필러 등에 납품", "공급 이력은 확인. 계약 기간은 미공개"], ["10% 이상 고객 1곳, 2025년 707억원 (18.5%)", "물량이 줄면 고정비 부담"], [f"DY America 지분 33.48%, 대여금 원금 {n(eok('loan_dya_principal'))}억원", "판매망과 자금이 함께 묶임. 두 자산은 따로 평가"], [f"특수관계자 매출채권 {n(eok('rel_ar'))}억원, 전체의 {p(eok('rel_ar') / bal('ar'), 0)}", "회수 조건 확인 필요"], ["미국 반덤핑 조사의 한국 의무답변자", f"LTM 매출의 {p(reg('미국', 'H'), 0)}가 영향권"]], (1.08, 1), .72, 13, left=(0, 1))

# 4 ─ 과거 실적
s = slide(f"LTM EBITDA {n(hist('ebitda'))}억원은 5년 평균 마진으로 보면 {n(asm('norm'))}억원이다", "3. 과거 실적과 정상화", "사업보고서, 분기보고서 [D1][D2][D3][D4]. 상각비는 유형, 무형, 사용권자산 합계")
yr = ["2021", "2022", "2023", "2024", "2025", "LTM 26.9"]; hc = "CDEFGJ"
cap(s, X0, 1.42, 6, "EBITDA", "억원"); chart(s, CT.COLUMN_CLUSTERED, X0, 1.66, 6.2, 2.75, yr, [("EBITDA", [hist("ebitda", c) for c in hc])], [INK], "#,##0", 65, pts=[(0, 5, BUR)])
table(s, X0, 4.6, 6.2, [["억원"] + yr] + [[l] + [f(hist(k, c)) for c in hc] for l, k, f in (("매출", "rev", n), ("영업이익", "op", n), ("EBITDA 마진", "mg", p), ("잉여현금흐름", "fcf", n), ("투자 ÷ 상각비", "cxd", lambda q: p(q, 0)))], (1.45, 1, 1, 1, 1, 1, 1.1), .38, 12)
cxs = [capex("m", 1, i) + capex("g", 1, i) for i in range(1, 6)]
cap(s, 7.15, 1.42, 5.6, "EBITDA 구분", "억원")
table(s, 7.15, 1.75, 5.63, [["구분", "금액", "마진", "쓰임"], ["LTM", n(hist("ebitda")), p(hist("mg")), "시장 배수, 차입 배수"], ["정상화", n(asm("norm")), p(asm("normm")), "5년 평균 마진 × LTM 매출"], ["종결 LTM 27.6E", n(op("ebitda", 1, 0)), p(op("mg", 1, 0)), "종결 시점 인수 배수"]], (1.5, .7, .75, 2.6), .42, 13, left=(0, 3))
text(s, 7.15, 3.75, 5.63, 3.2, ["**조정액은 0.** 공시로 확인되는 비경상 항목이 없다. 3분기 외환손실은 영업외 항목이다.", f"**투자가 적었다.** LTM 유형자산 투자는 상각비의 {p(hist('cxd'), 0)}다. 추정에서는 연 {n(min(cxs))}억~{n(max(cxs))}억원으로 되돌렸다.", f"**채권이 늘었다.** 회전일이 2024년 {n(bal('ard', 'F'))}일에서 {n(bal('ard'))}일로 늘었다.", f"**재무상태표 표시 차이.** 3분기 연결 부채와 자본의 합이 자산보다 {n(F['bs_reported_3q26']['plan_assets'] / 1e8)}억원 많다. 주석 14의 사외적립자산과 같은 금액이라 분석 목적으로 조정했다. 정정공시는 없다."], 13, sp=7)

# 5 ─ 운영계획
s = slide(f"기본 추정의 5년차 EBITDA는 {n(op('ebitda', 1, 5))}억원으로, LTM {n(hist('ebitda'))}억원을 회복하지 못한다", "4. 인수 후 운영계획", "자체 추정. 추정 연도는 7월~다음 해 6월. 고객별 관세 부담과 생산지별 영향은 공시되지 않아 시나리오로 가정")
ct = ["2024A", "2025A", "LTM 26.9A", "종결 27.6E", "1년차", "2년차", "3년차", "4년차", "5년차"]; ha = [hist("ebitda", c) for c in "FGJ"]
cap(s, X0, 1.42, 6, "시나리오별 EBITDA", "억원"); ch = chart(s, CT.LINE_MARKERS, X0, 1.7, 6.2, 3.0, ct, [(NM[k - 1], ha + [op("ebitda", k, i) for i in range(6)]) for k in (3, 1, 2, 4)], [GRY, INK, BUR, "B8B4AE"], lab=False, legend=True, vmin=0)
for si, k in enumerate((3, 1, 2, 4)): pt_label(ch, si, 8, n(op("ebitda", k, 5)), pos=LP.ABOVE)
table(s, X0, 4.85, 6.2, [["기본, 억원"] + ct[3:]] + [[l] + [f(q(i)) for i in range(6)] for l, f, q in (("매출", n, lambda i: op("rev", 1, i)), ("EBITDA 마진", p, lambda i: op("mg", 1, i)), ("투자", n, lambda i: capex("tot", 1, i)), ("순운전자본 증가", n, lambda i: nwc("d", 1, i)))], (1.6, 1.1, .8, .8, .8, .8, .8), .4, 12)
D_ = A["drivers"]; ff = lambda k, s_, i=1: (D_[k].get(str(s_)) or D_[k]["1"])[i]
table(s, 7.05, 1.45, 5.73, [["1년차 가정", "기본", "약세", "강세", "스트레스"]] + [[l] + [f(ff(k, z, i)) for z in (1, 2, 3, 4)] for l, k, i, f in (("미국 매출", "g_us", 1, lambda q: p(q, 0)), ("아시아 매출", "g_asia", 1, p), ("국내 매출", "g_dom", 1, p), ("환율과 판가 시차", "m_adj", 1, p), ("매출채권 회전일", "ar", 1, lambda q: f"{q:.0f}일"), ("유지보수 투자", "cx_m", 1, lambda q: f"{q:.0f}억원"))], (1.9, 1, 1, 1, 1.1), .4, 13)
text(s, 7.05, 4.55, 5.73, 2.4, ["**미국.** 반덤핑 조사로 첫해 15% 줄고, 2년차는 그대로, 3년차부터 연 2% 는다고 보았다. 실제 세율은 정해지지 않았다.", "**마진.** 원달러가 LTM 평균 약 1,459원에서 1,339원으로 내려, 판가에 반영되는 3년차까지 마진을 깎는다.", "**개선 효과.** 운반비, 구매, 채권 회수 개선은 넣지 않고 별도 시나리오로 두었다."], 13, sp=7)

# 6 ─ 거래구조
s = slide("차입은 SPC가 하고 현금은 대상회사에 있어, 배당이나 합병이 있어야 상환된다", "5. 거래구조와 자금 조달", "자체 모델, 3분기 분기보고서 [D1]. 금융 조건은 확약되지 않은 작성자 가정. 배당, 합병, 이자 공제의 적법성은 전문가 검토가 필요")
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR


def node(x, y, w, h, a, b, fill=None, c=INK):
    q = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h)); st_ = q._element.find(qn("p:style")); q._element.remove(st_)
    if fill: q.fill.solid(); q.fill.fore_color.rgb = C(fill)
    else: q.fill.background()
    q.line.color.rgb = C(fill or INK); q.line.width = Pt(1); f = q.text_frame; f.vertical_anchor = MSO_ANCHOR.MIDDLE; f.word_wrap = True; f.margin_top = f.margin_bottom = Inches(.03)
    par = f.paragraphs[0]; par.alignment = PP_ALIGN.CENTER; run(par, a, 13, True, c)
    if b: par = f.add_paragraph(); par.alignment = PP_ALIGN.CENTER; run(par, b, 11, c=c)


def arrow(x1, y1, x2, y2, c=INK, dash=False):
    l = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2)); l._element.remove(l._element.find(qn("p:style"))); l.line.color.rgb = C(c); l.line.width = Pt(1.75)
    ln = l.line._get_or_add_ln()
    if dash: etree.SubElement(ln, qn("a:prstDash")).set("val", "dash")
    etree.SubElement(ln, qn("a:tailEnd")).set("type", "triangle")


cap(s, X0, 1.42, 7, "거래구조와 현금 흐름", "억원. 실선은 종결일 자금, 점선은 종결 후 현금 이전")
node(.55, 1.85, 2.3, .75, "Sponsor", "재무적 인수자"); node(5.15, 1.85, 2.3, .75, "금융기관", "텀론, 한도대출")
node(2.75, 3.3, 2.5, .8, "인수 SPC", "차입 주체", BUR, WHT); node(.55, 4.75, 1.75, .75, "기존 주주", "디와이 38.44% 등")
node(2.75, 4.75, 2.5, .8, "디와이파워", f"국내 현금 {n(car('domc'))}", INK, WHT); node(2.75, 6.1, 2.5, .72, "해외법인 (중국, 인도)", f"현금 {n(car('forc'))}")
arrow(1.9, 2.6, 3.1, 3.3); arrow(6.1, 2.6, 4.9, 3.3); arrow(2.75, 3.95, 1.5, 4.75)
arrow(3.55, 4.1, 3.55, 4.75); arrow(4.5, 4.75, 4.5, 4.1, BUR, True); arrow(4.5, 6.1, 4.5, 5.55, BUR, True); arrow(5.25, 3.55, 6.6, 2.6, BUR, True)
text(s, .75, 2.78, 1.6, .3, f"자기자본 {n(su('spe'))}", 12, b=True); text(s, 3.95, 2.72, 1.5, .3, f"텀론 {n(su('tl'))}", 12, b=True); text(s, .55, 4.13, 1.6, .3, f"인수대금 {n(su('eq'))}", 12, b=True)
text(s, 2.75, 4.28, .75, .3, "지분 100%", 11, TXT); text(s, 4.62, 4.18, 2.85, .5, [f"배당 또는 합병 후 이전", f"종결 직후 이전 가능 {n(car('useU'))}"], 11.5, BUR, sp=0)
text(s, 6.15, 3.12, 1.4, .3, "이자와 원금", 11.5, BUR); text(s, 4.62, 5.68, 2.9, .3, f"배당 (해외 현금흐름의 60%, 원천세 {p(asm('wht') if 'wht' in M['AS'] else A['cash']['wht'], 0)})", 11.5, BUR)
cap(s, 7.95, 1.42, 4.8, "Sources & Uses", "억원, 종결일")
table(s, 7.95, 1.75, 4.83, [["Uses", "금액", "Sources", "금액"], ["지분 인수대금", n(su("u_eq")), "선순위 텀론", n(su("tl"))], ["기존 차입금 상환", n(su("u_ref")), "한도대출 (미인출)", n(su("rcf"))], ["거래비용", n(su("u_fee")), "Sponsor 자기자본", n(su("spe"))], ["금융 수수료", n(su("u_ff")), "", ""], ["합계", n(su("u_tot")), "합계", n(su("s_tot"))]], (1.6, .75, 1.7, .75), .39, 12, left=(0, 2), bold=(5,))
text(s, 7.95, 4.35, 4.83, 2.6, ["**대금 방식.** 주당 가격이 고정된 공개매수다. 9월 이후 쌓이는 현금은 인수자에게, 종결 전 배당은 기존 주주에게 귀속된다.", "**대상회사 현금은 Sources가 아니다.** SPC가 종결일에 쓸 수 없으므로 종결 후 상환 재원으로만 보았다.", "**지분 100%가 기본안.** 소수주주가 남으면 배당 일부가 밖으로 나가고 합병이 늦어진다."], 13, sp=7)

# 7 ─ 가치평가
s = slide(f"시장 EV {n(su('evm'))}억원, 종결 시점 인수 EV {n(su('evc'))}억원, 회수 EV {n(ret('ev'))}억원은 서로 다른 값이다", "6. 기업가치와 회수 배수", "자체 모델, 각 사 공시 [D6]. 거래사례는 부록. 삼익THK는 이익 급감으로 배수가 의미 없어 차트에서 제외")
cap(s, X0, 1.42, 7, "세 시점의 기업가치", "억원")
table(s, X0, 1.75, WD, [["구분", "EV", "EBITDA", "배수", "순현금 기준과 쓰임"], ["평가기준일 시장가치", n(su("evm")), n(hist("ebitda")), x_(su("mm")), f"2026년 9월 말 순현금 {n(su('ncadj'))}억원. 비교기업용 EV {n(su('evs'))}억원 + 순확정급여부채 {n(su('evsd'))}억원"], ["종결 시점 인수가", n(su("evc")), n(op("ebitda", 1, 0)), x_(su("emc")), f"2027년 6월 말 추정 순현금 {n(su('ncc'))}억원. 9월 이후 증가분 {n(su('dnc'))}억원 포함"], ["회수 시점 (5년차)", n(ret("ev")), n(ret("e")), x_(su("xm")), "인수가격과 연결하지 않은 별도 입력"]], (2, .7, .9, .8, 5.6), .42, 13, left=(0, 4))
cp = [(SR(i, "B"), SR(i, "N")) for i in range(1, 6) if SR(i, "B") != "삼익THK"] + [("디와이파워", SR(0, "N")), ("회수 가정", su("xm"))]; cp.sort(key=lambda q: -q[1])
cap(s, X0, 3.7, 6, "EV/EBITDA 비교", "배"); chart(s, CT.BAR_CLUSTERED, X0, 3.95, 5.8, 2.9, [q[0] for q in cp], [("배수", [q[1] for q in cp])], [GRY], '0.0"배"', 45, pts=[(0, i, BUR) for i, q in enumerate(cp) if "회수" in q[0]] + [(0, i, INK) for i, q in enumerate(cp) if "디와이파워" in q[0]])
cap(s, 6.75, 3.7, 6, "회수 배수를 바꿀 때", f"주당 {n(offer)}원 IRR과 목표 수익률 가격")
g1 = M["SE"]["g1"]; xi = lambda k, z: W["Case_Engine"][f"{M['XC']['irr']}{M['ENG'][str(('xm', k, z))]}"].value
table(s, 6.75, 4.02, 6.03, [["회수 배수", "기본 IRR", "약세 IRR", "목표 수익률 가격"], [f"{x_(asm('xlow'), 1)} (하락)", p(xi("low", 1)), p(xi("low", 2)), f"{n(f100('xlow'))}원"], [f"{x_(su('emc'))} (종결 배수 유지)", p(xi("same", 1)), p(xi("same", 2)), f"{n(f100('xsame'))}원"], [f"{x_(su('xm'), 1)} (기본)", p(ret("irr")), p(sc(2, "G")), f"{n(CAP_IRR)}원"], [f"{x_(asm('xhigh'), 1)} (상승)", p(xi("high", 1)), p(xi("high", 2)), f"{n(f100('xhigh'))}원"]], (2, 1, 1, 1.4), .36, 13, bold=(3,))
text(s, 6.75, 6.0, 6.03, .95, f"기본 회수 배수는 시장 배수 {x_(su('mm'))}보다 조금 낮다. 종결 배수와 비교하면 상승이 들어 있으나, 같은 배수로 낮춰도 결론은 바뀌지 않는다.", 13)

# 8 ─ 현금 접근
s = slide(f"종결 시점 현금 {n(car('domc') + car('forc'))}억원 가운데 상환 재원은 {n(car('useU'))}억원이다", "7. 현금 이전 가능성", "자체 모델, 분기보고서와 사업보고서 [D1][D2][D4]. 이전 비율은 작성자 가정. 추가자본은 한도대출을 다 써도 모자라는 경우로 정상 투자안이 아님")
cw = [("9월 말", car("dom0") + car("for0")), ("영업현금", car("flow") + car("wht9")), ("대여금", car("ldy")), ("배당", car("div")), ("해외분", -car("forc")), ("최소현금", -car("mind")), ("이전 가능", car("useU"))]
assert abs(sum(b for _, b in cw[:-1]) - cw[-1][1]) < .1
cap(s, X0, 1.42, 7, "종결 시점 SPC 이전 가능 현금", "억원. 9월 말 현금에서 시작, 대여금은 디와이 50억원"); wf(s, X0, 1.68, 6.7, 2.65, cw, (car("dom0") + car("for0") + car("flow") + car("ldy")) * 1.05)
cap(s, 7.6, 1.42, 5.2, "잉여현금흐름과 DY America 지원", "억원")
table(s, 7.6, 1.75, 5.18, [["", "2023", "2024", "2025", "9M26", "합계"]] + [[l] + [n(tr(k, c)) for c in "EFGHI"] for l, k in (("연결 잉여현금흐름", "con"), ("국내 (배당 제외)", "dom"), ("중국 법인 배당 수취", "sdv"), ("DY America 출자, 대여", "aff"))], (2.3, .7, .7, .7, .75, .8), .4, 12, left=(0,), bold=(4,))
text(s, 7.6, 3.9, 5.18, .6, f"별도 이익잉여금은 {n(F['separate_3q26']['retained'] / 1e8)}억원으로 이전 예상액보다 크다. 법정 배당가능이익은 따로 확인해야 한다.", 12, TXT)
an = ["기본: 국내 초과현금과 중국 배당 60%", "현금 전액 이전 가능", "국내 현금 절반만 이전", "해외 배당 중단", "합병 지연, 이자 공제 없음", "의견 미확보: 기존 현금 사용 불가"]
cap(s, X0, 4.45, 9, "현금 이전 조건별 결과", f"주당 {n(offer)}원. 가격은 각 조건이 하나만 발생할 때의 값")
table(s, X0, 4.74, WD, [["조건", "기본 IRR", "기본 DSCR", "약세 IRR", "약세 DSCR", "약세 상태", "스트레스 상태", "목표 수익률 가격", "네 조건을 지키는 가격"]] + [[an[i - 1], sh(irr(ca(i, "C"))), dsx(ca(i, "D")), sh(irr(ca(i, "F"))), dsx(ca(i, "G")), sh(ca(i, "H")), sh(ca(i, "I")), f"{n(ca(i, 'J') // 100 * 100)}원", f"{n(ca(i, 'K'))}원"] for i in range(1, 7)] + [["복합: 국내 절반 이전, 해외 배당 중단", sh(irr(cx7("o1", "E"))), dsx(cx7("o1", "G")), sh(irr(cx7("o2", "E"))), dsx(cx7("o2", "G")), sh(cx7("o2", "J")), "별도 분석", "별도 분석", "별도 분석"]], (3.3, .95, 1.05, .95, 1.05, 1.05, 1.2, 1.4, 1.7), .27, 11.5, bold=(1,), red=[(3, 8), (6, 8), (6, 1), (6, 3), (6, 5), (7, 1), (7, 3), (7, 5)])

# 9 ─ 금융
s = slide(f"텀론을 LTM EBITDA {x_(asm('lev'), 1)}로 제한하면 해외 배당이 끊겨도 약세에서 약정을 지킨다", "8. 인수금융과 상환", "자체 모델. 금리는 CD 91일 3.42% [I1]에 가산금리 3.0%포인트를 더한 가정. 약정은 가상 조건. 스트레스에서 현금 이전까지 막히면 약정을 지키지 못함")
yy = ["종결", "1년차", "2년차", "3년차", "4년차", "5년차"]
cap(s, X0, 1.42, 6, "텀론 잔액과 보유 현금, 기본", "억원"); chart(s, CT.COLUMN_CLUSTERED, X0, 1.66, 6.2, 2.7, yy, [("텀론", [debt("tl1", t) for t in range(6)]), ("보유현금", [debt("cash", t) for t in range(6)])], [BUR, GRY], '#,##0;;"0"', 55, legend=True, overlap=-5)
lv = M["SE"]["lv"]; LV = lambda i, c: v("Sensitivity", f"{c}{lv + 1 + i}")
cap(s, X0, 4.45, 6.3, "차입 규모별 상환 능력", "억원. 배당 중단은 약세, 추가자본은 스트레스 기준"); table(s, X0, 4.76, 6.2, [["LTM 배수", "텀론", "기본 IRR", "약세 DSCR", "배당 중단 시", "추가자본"]] + [[x_(LV(i, "B")), n(LV(i, "C")), sh(irr(LV(i, "D"))), dsx(LV(i, "G")), dsx(LV(i, "K")), n(LV(i, "J"))] for i in (0, 2, 3, 4, 5)], (.95, .7, .95, 1.05, 1.5, 1.35), .35, 12, bold=(2,), red=[(i, 4) for i in (3, 4, 5)] + [(5, 3)])
cap(s, 7.1, 1.42, 5.6, "가정한 금융 조건")
table(s, 7.1, 1.75, 5.68, [["항목", "조건"], ["텀론", f"{n(su('tl'))}억원, 금리 {p(asm('cd') + asm('spr'), 2)}, 만기 {asm('mat')}년"], ["상환", f"5%, 10%, 10%, 10%, 만기 잔액. 초과현금의 {p(asm('sweep'), 0)}"], ["한도대출", f"{n(asm('rlim'))}억원 미인출. 만기에 신규 인출 불가"], ["약정", f"총차입금 {asm('c_lev'):.1f}배, 순차입금 {A['cov']['net_lev']:.1f}배 이하"], ["", f"DSCR {asm('c_dscr'):.1f}배, 이자보상 {asm('c_icr'):.1f}배 이상"], ["기존 차입금", "40억원은 종결일에 전액 상환"]], (1.1, 4.4), .38, 13, left=(0, 1))
text(s, 7.1, 4.65, 5.68, 2.3, [f"**규모를 정한 기준.** 약세에서 국내 현금 이전이 절반으로 줄 때 약정을 지키는 최대 금액은 {n(cap_debt('23'))}억원, 해외 배당이 끊길 때는 {n(cap_debt('24'))}억원이다.", f"**복합 제약.** 두 제약이 겹치면 {n(CAP)}원에서도 첫해에 약정을 위반하고 만기에 기본 {n(cx7('c1', 'I'))}억원, 약세 {n(cx7('c2', 'I'))}억원이 부족하다. 견디려면 텀론 {n(cx7('d'))}억원, 이때 목표 수익률 가격은 {n(cx7('p'))}원이다.", "**첫해 상환.** 기본안은 종결 후 1년 안에 텀론을 모두 상환한다.", "**DSCR 기준.** 연결 현금흐름이 아니라 SPC로 옮길 수 있는 현금흐름으로 계산했다."], 13, sp=7)

# 10 ─ 수익
s = slide(f"IRR {p(ret('irr'))}는 인수 후 쌓이는 현금에서 나온다. 회수 EV는 시장 EV보다 작다", "9. 투자수익과 수익 원인", "자체 모델. 펀드 보수와 성과보수 차감 전. 매출, 마진, 배수 순으로 계산해 상호작용 효과는 뒤 항목에 포함")
rest = vc("v_int") + vc("v_wht") + vc("v_loan") + vc("v_side") + vc("v_disc")
wi = [("자기자본", su("spe")), ("매출 성장", vc("v_rev")), ("마진 하락", vc("v_mg")), ("배수 변화", vc("v_m")), ("종결 전", vc("v_pre")), ("인수 후", vc("v_op")), ("이자 등", rest), ("비용", vc("v_fee") + vc("v_ex")), ("회수금액", ret("x"))]
assert abs(sum(b for _, b in wi[:-1]) - wi[-1][1]) < .01
cap(s, X0, 1.42, 9, "자기자본이 회수금액이 되기까지, 5년", "억원. 종결 전과 인수 후는 그 기간에 쌓인 현금"); wf(s, X0, 1.66, 7.6, 2.55, wi, ret("x") * 1.1)
cap(s, 8.5, 1.42, 4.3, "보유기간별 수익률")
table(s, 8.5, 1.75, 4.28, [["", "3년", "5년", "7년"]] + [[l] + [f(ret(k, h)) for h in (3, 5, 7)] for l, k, f in (("회수 EV, 억원", "ev", n), ("회수금액, 억원", "x", n), ("MOIC", "mo", lambda q: f"{q:.2f}배"), ("IRR", "irr", irr), ("무차입 IRR", "un", p))], (1.8, 1, 1, 1), .37, 13, bold=(4,))
cap(s, X0, 4.3, 8, "회수금액 계산", "억원. 비용, 차입금, 리스와 퇴직급여를 먼저 뺀 나머지가 Sponsor 몫")
q0 = ret("ev") + ret("aj") + ret("co"); q1 = ret("ca") + ret("cx"); q2 = ret("tl") + ret("ot"); assert abs(q0 + q1 + q2 + ret("sd") - ret("x")) < .01
table(s, X0, 4.6, 7.6, [["회수 EV", "대여금분", "회수 비용", "국내 현금", "해외 현금", "차입금", "리스 등", "회수금액"], [n(ret(k)) for k in ("ev", "aj", "co", "ca", "cx", "tl", "ot", "x")]], (1, 1, 1, 1, 1, 1, 1, 1), .36, 12, left=())
cap(s, X0, 5.48, 8, "회수 시 해외 현금의 가치 인정", "할인율은 영향을 보기 위한 구간이며 시장 관행이 아님")
table(s, X0, 5.78, 7.6, [["할인율"] + [p(fxs(i, "B"), 0) for i in range(4)], ["기본 IRR / 약세 IRR"] + [f"{p(fxs(i, 'F'))} / {p(fxs(i, 'G'))}" for i in range(4)], ["목표 수익률 가격"] + [f"{n(fxs(i, 'I') // 100 * 100)}원" for i in range(4)]], (1.8, 1.4, 1.4, 1.4, 1.4), .35, 12)
text(s, 8.5, 4.2, 4.28, 2.75, [f"**EV 비교 기준.** 매출, 마진, 배수 항목은 시장 EV {n(su('evm'))}억원과 회수 EV {n(ret('ev'))}억원의 차이다. 종결 인수 EV {n(su('evc'))}억원보다는 {n(vc('ev_b'))}억원 크다. 종결 전 순현금 증가 {n(su('dnc'))}억원이 두 기준의 차이다.", f"**회수 현금.** 국내외 현금을 매수자가 전액 인정한다고 가정했다. EV를 현금 전액 차감으로 정의해 최소 운영현금도 더했고, 회수 때만 빼면 IRR은 {p(mns(1, 'F'))}다.", f"**레버리지 효과**는 {(ret('irr') - ret('un')) * 100:.1f}%포인트다. "], 12.5, sp=5)

# 11 ─ 가격
s = slide(f"할증 없이도 목표 수익률에 못 미치며, 두 조건이 확인돼야 {n(f100('both'))}원까지 오른다", "10. 최대 인수가격", f"자체 모델. 역산 가격을 다시 넣어 IRR {p(tgt, 0)}를 확인한 뒤 100원 단위로 내림. 대여금 회수는 시장 배수에 그 가치가 전혀 반영되지 않았다고 본 상단")
CN = [("xsame", "종결 배수로 회수"), ("base", "현재 확인된 정보"), ("ad", "반덤핑 영향 없음"), ("loan0", "DY America 대여금 회수"), ("both", "두 조건 모두 확인"), ("vcp", "개선 계획 실현")]
bb = [("DY America 지원 지속", f100("lend")), ("기준주가", px0)] + [(l, f100(k)) for k, l in CN]
cap(s, X0, 1.42, 7, "조건별 목표 수익률 가격", f"원, 기본 IRR {p(tgt, 0)}"); L_ = [a for a, _ in bb][::-1]; chart(s, CT.BAR_CLUSTERED, X0, 1.66, 6.3, 3.0, L_, [("가격", [b for _, b in bb][::-1])], [GRY], "#,##0", 38, vmin=0, pts=[(0, L_.index("기준주가"), INK), (0, L_.index("현재 확인된 정보"), BUR)])
cap(s, 7.15, 1.42, 5.6, "인수가격별 5년 IRR")
table(s, 7.15, 1.75, 5.63, [["주당 가격", "할증", "종결 EV", "기본", "약세", "스트레스"]] + [[f"{n(lad(i, 'B'))}원", p(lad(i, "C"), 0), n(lad(i, "E")), irr(lad(i, "G")), irr(lad(i, "H")), irr(lad(i, "I"))] for i in range(1, 6)], (1.3, .8, .9, .9, .9, 1), .42, 13, bold=(2,))
cap(s, X0, 4.82, 7, "시나리오별 최대 주당 가격", "원")
table(s, X0, 5.14, 6.3, [["시나리오", "원금 보전", "IRR 15%", f"IRR {p(tgt, 0)}", "IRR 25%"]] + [[NM[z - 1]] + [n(mb(z, c)) for c in "CDEF"] for z in (1, 2, 4, 11)], (1.7, 1, 1, 1, 1), .35, 12, red=[(1, 3)])
text(s, 7.15, 4.55, 5.63, 2.4, [f"**목표 수익률 상한 {n(CAP_IRR)}원.** 기본 시나리오에서 IRR {p(tgt, 0)}를 만족하는 가격이다. 약세 원금 보전 가격보다 낮아 이 조건이 상한을 정한다.", f"**실질 상한 {n(CAP)}원.** 국내 이전 절반, 해외 배당 중단, 합병 지연 가운데 하나만 발생할 때 수익률, 원금, 약정, 유동성을 모두 지키는 가격이다. 제약이 겹치는 경우는 포함하지 않는다.", "**개선 계획은 별도.** 실사로 확인되기 전에는 가격에 반영하지 않는다."], 13, sp=7)

# 12 ─ 시나리오
s = slide(f"상환 위험보다 수익률 위험이 먼저 온다. 약정은 EBITDA가 {p(rs('cov'), 0)} 줄 때 위반된다", "11. 시나리오와 역스트레스", f"자체 모델. 주당 {n(offer)}원, 5년 보유, 기본 현금 이전 조건. 약정 위반 뒤의 IRR은 대주가 유예한다는 전제의 참고값")
cap(s, X0, 1.42, 6, "시나리오별 결과", "5년차 억원")
table(s, X0, 1.75, 6.5, [["", "매출", "EBITDA", "IRR", "MOIC", "최소 DSCR", "상태"]] + [[NM[i - 1], n(sc(i, "D")), n(sc(i, "E")), irr(sc(i, "G")), f"{sc(i, 'I'):.2f}배", dsx(sc(i, "J")), sh(sc(i, "M"))] for i in (1, 2, 3, 4, 11)], (1.6, .8, .95, .8, .9, 1.1, .8), .37, 12.5, bold=(1,))
im = [("재료비율 +1%p", 7), ("임금상승률 +2%p", 8), ("투자 +30%", 9), ("모든 지역 성장률 -2%p", 6), ("매출채권 +10일", 10), ("반덤핑 영향 없음", 11)]
im = sorted([(a, (sc(k, "G") - sc(1, "G")) * 100) for a, k in im], key=lambda q: -q[1]); cap(s, 7.4, 1.42, 5.4, "가정 하나를 바꿀 때 기본 IRR 변화", "%포인트")
chart(s, CT.BAR_CLUSTERED, 7.4, 1.66, 5.38, 2.4, [a for a, _ in im], [("변화", [b for _, b in im])], [BUR], '+0.0;-0.0', 45, vmin=-6, vmax=4, pts=[(0, i, GRY) for i, q in enumerate(im) if q[1] > 0])
g3 = M["SE"]["g3"]; g = lambda i, c: v("Sensitivity", f"{c}{g3 + 1 + i}"); yl = lambda q: f"{q}년차" if isinstance(q, (int, float)) else q
cap(s, X0, 4.2, 8, "EBITDA 감소율별 약정과 유동성", "전 기간 감소, 억원")
table(s, X0, 4.52, 7.5, [["감소율", "3년차 EBITDA", "최소 DSCR", "첫 약정위반", "추가자본", "IRR", "상태"]] + [[p(g(i, "B"), 0), n(g(i, "C")), dsx(g(i, "D")), yl(g(i, "E")), n(g(i, "H")), sh(irr(g(i, "I"))), sh(g(i, "K"))] for i in (1, 2, 3, 4, 5, 6, 7)], (.75, 1.3, 1.05, 1.15, .95, .95, 1.1), .3, 12, red=[(i, 6) for i in (4, 5, 6, 7)])
text(s, 8.4, 4.25, 4.38, 2.7, [f"**약정 위반** {p(rs('cov'))} 감소, 3년차 {n(rs('cov', 'D'))}억원", f"**원금 손실** {p(rs('moic'))} 감소, {n(rs('moic', 'D'))}억원", f"**추가 자기자본** {p(rs('cure'))} 감소, {n(rs('cure', 'D'))}억원", f"목표 IRR에 필요한 5년차 EBITDA는 {n(rs('min', 'D'))}억원으로 기본 추정보다 {n(rs('min', 'D') - ret('e'))}억원 많다.", f"스트레스는 약정은 지키지만 원금을 조금 잃는다(MOIC {sc(4, 'I'):.2f}배). 현금 이전까지 막히면 약정을 어긴다. DSCR이 높은 것은 첫해 매출이 줄며 운전자본이 풀리기 때문이다."], 13, sp=5)

# 13 ─ 실사
s = slide("관세, DY America 자금, 공급계약, 현금 이전 의견을 확인한 뒤에만 다시 검토한다", "12. 실사와 재검토 조건", "3분기 분기보고서 [D1], 미국 연방관보 [U1][U2][U3], 의안 2221615 [L1], 자체 모델. 상계관세 예비판정 기한은 1월 19일이며 한국은 대상이 아님 [U4]")
table(s, X0, 1.45, WD, [["쟁점", "확인할 자료", "재검토 조건", "중단 기준"], ["미국 관세", "고객별 관세 부담 조건, 생산지별 대미 매출, 회사별 예비 마진", "상무부 예비판정에서 회사 마진 확인", f"미국 매출 30% 이상 감소 예상. 약세 기준 가격 {n(mb(2) // 100 * 100)}원"], ["DY America 자금", "대여금 만기와 담보, 상환능력, 추가 지원 약정", "추가 지원 중단과 상환 일정 확정", f"지원 지속. 목표 수익률 가격 {n(f100('lend'))}원"], ["관계사 판매", "공급계약, 이전가격, 채권 연령", "DY America, DY Japan과 3년 이상 계약", "공급계약을 맺지 못하는 경우"], ["현금 이전", "법정 배당가능이익, 해외 송금, 합병과 이자 공제", "대상회사 현금으로 상환할 수 있다는 법률, 세무 의견", "의견을 얻지 못하는 경우. 이 구조로는 상환 불가"], ["이익의 질", "월별 손익, 환율 효과, 판매보증, 미룬 투자", "실사 EBITDA 확정", f"정상화 EBITDA {n(hist('ebitda', 'F'))}억원 미만"]], (1.2, 3.5, 3.4, 3.6), .52, 12.5, left=(0, 1, 2, 3))
nt = lambda k, c: v("Historical", f"{c}{M['NT'][k]}")
cap(s, X0, 4.85, 6, "일정")
table(s, X0, 5.16, 6.0, [["시점", "내용"], ["2027년 1월 26일", "반덤핑 예비판정 기한 (개시 후 140일, 연장 가능)"], ["2027년 상반기", "실사, 공급계약과 대여금 협의 (가정)"], ["미정", "의무공개매수 법안 본회의 의결 (9월 28일 법사위 통과)"], ["2027년 6월 말", "가상 종결일"]], (1.4, 4), .35, 12.5, left=(0, 1))
cap(s, 6.95, 4.85, 5.8, "인수 후 가치 개선", "조건부 시나리오에만 반영")
table(s, 6.95, 5.16, 5.83, [["항목", "근거", "목표"], ["운반비", f"매출 대비 {p(nt('운반보관비', 'H'))}에서 {p(nt('운반보관비', 'J'))}로 상승", "3년차 0.6%p"], ["구매, 공정", "재료비율 59%", "3년차 0.5%p"], ["매출채권", f"회전일 {n(bal('ard', 'F'))}일에서 {n(bal('ard'))}일로 증가", "4년차 17일"]], (1.1, 3, 1.2), .35, 12.5, left=(0, 1, 2))
text(s, 6.95, 6.62, 5.83, .3, f"모두 실현되면 {n(offer)}원에서 IRR {p(sc(5, 'G'))}", 12.5, TXT)

# 14 ─ 부록
s = slide("부록. 민감도와 참고 거래사례", "부록", "자체 모델, Regal Rexnord [R1], Barnes 위임장 [R2], 스맥 투자설명서 [R3], Korea M&A Info [R4]")
cap(s, X0, 1.42, 6, "인수가격과 회수 배수", "기본 5년 IRR"); g2 = M["SE"]["g2"]
table(s, X0, 1.75, 5.95, [["주당 가격"] + [x_(v("Sensitivity", f"{c}{g1}"), 1) for c in "DEFGH"]] + [[f"{n(v('Sensitivity', f'B{g1 + 1 + i}'))}원"] + [irr(v("Sensitivity", f"{c}{g1 + 1 + i}")) for c in "DEFGH"] for i in range(5)], (1.4, 1, 1, 1, 1, 1), .36, 12.5, bold=(3,))
cap(s, 6.85, 1.42, 6, "텀론 규모와 금리", "기본 5년 IRR")
table(s, 6.85, 1.75, 5.93, [["LTM 배수"] + [p(v("Sensitivity", f"{c}{g2}")) for c in "DEFGH"]] + [[x_(v("Sensitivity", f"C{g2 + 1 + i}"))] + [irr(v("Sensitivity", f"{c}{g2 + 1 + i}")) for c in "DEFGH"] for i in range(5)], (1.2, 1, 1, 1, 1, 1), .36, 12.5, bold=(3,))
cap(s, X0, 4.15, 8, "참고 거래사례", "국내 산업재 거래는 EBITDA 배수를 원문으로 확인하지 못해 회수 배수에 쓰지 않음")
table(s, X0, 4.47, WD, [["대상 (인수자, 시점)", "규모", "EV/EBITDA", "비고"], ["Altra (Regal Rexnord, 2022)", "49.5억 달러", "13.6배", "전략적 인수. 시너지 반영 시 9.5배"], ["Barnes (Apollo, 2024)", "주당 47.5달러", "미확인", "직전 종가 대비 할증 약 22%. 미국 항공, 산업재"], ["미국 산업재 7건 중앙값", "-", "12.9배", "Barnes 위임장의 골드만삭스 분석. 대형 거래"], ["위아공작기계 (스맥 등, 2025)", "3,400억원", "미확인", "인수금융 비중 약 29%"], ["이화다이아몬드 (IMM PE, 2026)", "65%, 약 4,000억원", "미확인", "2차 자료"]], (3, 1.8, 1.1, 5.2), .39, 12.5, left=(0, 3))

for s in prs.slides:
    for sh in s.shapes:
        tx = sh.text_frame.text if sh.has_text_frame else "".join(c.text for r in sh.table.rows for c in r.cells) if sh.has_table else ""
        assert "·" not in tx, tx
        assert sh.left >= 0 and sh.left + sh.width <= prs.slide_width, (s.shapes.title.text, sh.name)
prs.save(OUT)
# PDF: LibreOffice는 한글과 숫자 사이에 간격을 자동으로 넣으므로 중간 파일에서 이 설정만 끈다
import shutil, subprocess, tempfile, zipfile
from pathlib import Path
with tempfile.TemporaryDirectory() as d:
    so = lambda f, to: subprocess.run([shutil.which("soffice"), f"-env:UserInstallation=file://{d}/p", "--headless", "--convert-to", to, "--outdir", d, str(f)], check=True, capture_output=True, timeout=300)
    so(OUT, "odp"); src, dst = Path(d) / f"{OUT.stem}.odp", Path(d) / "o" / f"{OUT.stem}.odp"; dst.parent.mkdir()
    with zipfile.ZipFile(src) as zi, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zo:
        for it in zi.infolist():
            b = zi.read(it)
            if it.filename in ("content.xml", "styles.xml"):
                q = b.decode(); q = re.sub(r' style:text-autospace="[^"]*"', "", q); b = q.replace("<style:paragraph-properties", '<style:paragraph-properties style:text-autospace="none"').encode()
            zo.writestr(it, b)
    so(dst, "pdf"); shutil.copy(Path(d) / f"{OUT.stem}.pdf", OUT.with_suffix(".pdf"))
print(OUT.name, len(prs.slides), "장")
