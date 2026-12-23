"""모델 구조, Python 대조, 결과물 간 수치 일치를 확인한다."""
import subprocess
import sys
from pathlib import Path
import openpyxl
import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))
import model as m
import results as R
import verify

A, F = m.load()


@pytest.fixture(scope="module")
def pages():
    t = lambda f: "".join(subprocess.run(["pdftotext", "-layout", str(ROOT / "reports" / f), "-"], capture_output=True, text=True, check=True).stdout.split())
    from pptx import Presentation
    ppt = ""
    for s in Presentation(ROOT / "reports/Acquisition_Review.pptx").slides:
        for sh in s.shapes:
            if sh.has_text_frame: ppt += sh.text_frame.text
            if sh.has_table: ppt += "".join(c.text for r in sh.table.rows for c in r.cells)
    return {"메모": t("Investment_Committee_Memo.pdf"), "PPT PDF": t("Acquisition_Review.pdf"), "PPT": "".join(ppt.split())}


def test_no_error_cells():
    for ws in R.W:
        for row in ws.iter_rows():
            for c in row:
                assert not (isinstance(c.value, str) and c.value.startswith("#")), (ws.title, c.coordinate)


def test_all_checks_pass():
    assert R.v("Checks", f"E{R.M['CK'][2]}") == "모두 통과"


def test_no_hardcoded_results():
    """결과 시트의 숫자는 수식이어야 한다. 파란 글씨만 직접 입력."""
    wb = openpyxl.load_workbook(ROOT / "model/LBO_Financial_Model.xlsx")
    for n in ["Summary", "Sources_Uses", "Cash_Access", "Operating_Model", "NWC", "CAPEX_DA", "Debt", "Fin_Statements", "Returns", "Value_Creation", "Max_Bid", "Sensitivity"]:
        for row in wb[n].iter_rows():
            for c in row:
                if isinstance(c.value, (int, float)):
                    assert c.font.color.rgb[-6:] == "0000FF", (n, c.coordinate, c.value)


@pytest.mark.parametrize("name", ["기본 입력", "차입 2.0배, LTV 70%", "국내 현금 절반만 이전, 최소현금 2개월"])
def test_excel_matches_python(name):
    r = verify.compare(name)
    assert r["max_diff"] < 1e-4 and r["max_price_diff"] < 5 and r["checks"] == "모두 통과"


@pytest.mark.parametrize("s", [1, 2, 4, 11])
def test_max_price_reproduces_target(s):
    px = m.max_price(A, F, .2, s)
    assert abs(m.lbo(A, F, s, price=px)["irr"] - .2) < 1e-4
    assert m.lbo(A, F, s, price=px + 50)["irr"] < .2


@pytest.mark.parametrize("s", [1, 2, 4])
@pytest.mark.parametrize("acc", range(1, 7))
def test_price_search_is_monotonic(s, acc):
    """가격이 오를 때 회수배율은 낮아지고, 목표 수익률과 약정 충족은 참에서 거짓으로 많아야 한 번 바뀐다."""
    P = m.operate(A, F, s)
    rs = [m.lbo(A, F, s, price=p, acc=acc, ops=P) for p in range(1000, 30001, 250)]
    x = [r["moic"] for r in rs if r["cure"] < 1e-6]
    assert all(b < a + 1e-9 for a, b in zip(x, x[1:]))
    for f in (lambda r: m.ok_irr(r, .2), m.ok_cov):
        ok = [f(r) for r in rs]
        assert sum(a != b for a, b in zip(ok, ok[1:])) <= 1 and not (not ok[0] and any(ok))


def test_effective_cap_meets_all_conditions():
    for acc in range(1, 6):
        b, w = m.lbo(A, F, 1, price=R.CAP, acc=acc), m.lbo(A, F, 2, price=R.CAP, acc=acc)
        assert m.ok_irr(b, .2) and m.ok_irr(w, 0) and m.ok_cov(b) and m.ok_cov(w)
    assert not all(m.ok_irr(m.lbo(A, F, 1, price=R.CAP + 100, acc=a), .2) for a in range(1, 6))


def test_combined_restriction_is_separate_stress():
    """국내 이전 절반과 해외 배당 중단이 겹치면 실질 상한에서도 성립하지 않고, 참고 텀론과 가격에서는 조건을 지킨다."""
    for s in (1, 2):
        r = m.lbo(A, F, s, price=R.CAP, acc=7)
        assert r["cure"] > 0 and r["breach"] == 1 and abs(r["cure"] - R.cx7(f"c{s}", "I")) < .01
        assert m.ok_cov(m.lbo(A, F, s, price=R.cx7("p"), debt=R.cx7("d"), acc=7))
    assert m.ok_irr(m.lbo(A, F, 1, price=R.cx7("p"), debt=R.cx7("d"), acc=7), .2)


def test_exit_cash_discount_applies_once():
    """할인은 회수 시 남은 해외 현금에만 적용되고 보유 중 상환과 약정에는 영향을 주지 않는다."""
    a, b = m.lbo(A, F), m.lbo(A, F, fxd=.5)
    x = a["rows"][4]["X"] * (1 - A["cash"]["wht"])
    assert abs(a["exit_eq"] - b["exit_eq"] - x / 2) < 1e-6 and a["mind"] == b["mind"] and a["rows"] == b["rows"]


def test_exit_multiple_is_independent_of_price():
    assert m.lbo(A, F, price=8000)["exit_ev"] == m.lbo(A, F, price=15000)["exit_ev"]


def test_direction():
    base = m.lbo(A, F)["irr"]
    assert m.lbo(A, F, price=A["deal"]["offer"] * 1.1)["irr"] < base
    assert m.lbo(A, F, rate=.09)["irr"] < base
    assert m.lbo(A, F, shock=.1)["irr"] < base


def test_default_has_no_irr():
    r = m.lbo(A, F, shock=.7)
    assert r["cure"] > 0 and r["irr"] is None


def test_deliverables_agree(pages):
    keys = [f"{R.n(R.CAP_IRR)}원", f"{R.n(R.CAP)}원", "인수하지않", R.p(R.ret("irr")), f"{R.ret('mo'):.2f}", R.p(R.sc(2, "G")), R.n(R.su("eq")), R.n(R.su("evc")), R.n(R.su("evm")), R.n(R.su("tl")), R.n(R.su("spe")), R.n(R.ret("x")), R.n(R.car("useU")), f"{R.n(R.cond('both') // 100 * 100)}원", f"{R.n(R.cond('lend') // 100 * 100)}원", R.n(R.cap_debt("23"))]
    for doc, t in pages.items():
        for k in keys:
            assert k in t, (doc, k)
        assert "·" not in t, doc
        assert "조건부추진" not in t, doc
        for k in (R.n(R.cx7("d")) + "억원", R.n(R.cx7("p")) + "원", R.p(R.fxs(2, "F")), R.n(R.fxs(2, "I") // 100 * 100)):
            assert k in t, (doc, k)


def test_readme_agrees():
    t = (ROOT / "README.md").read_text(encoding="utf-8")
    for k in [f"{R.n(R.CAP_IRR)}원", f"{R.n(R.CAP)}원", R.p(R.ret("irr")), f"{R.ret('mo'):.2f}배", R.n(R.su("evc")) + "억원", R.n(R.su("tl")) + "억원", R.n(R.su("spe")) + "억원", R.n(R.cx7("d")) + "억원", R.n(R.cx7("p")) + "원", R.p(R.fxs(2, "F"))]:
        assert k in t, k
