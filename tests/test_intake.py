"""Tax bills, insurance quotes and loan quotes (oyu/intake.py) and the "Quotes and Bills" tab (oyu/intake_tab.py).

Expected values come from scripts/make_intake_samples.py (tests/fixtures/intake/expected.json), not from the reader.
"""

from __future__ import annotations

import io
import json
from pathlib import Path

import pytest
from openpyxl import load_workbook

from oyu.intake import read_document
from oyu.intake_tab import DOC_SHEET, TARGETS
from oyu.pdf import PdfError
from oyu.pipeline import process, to_workbook

try:
    from test_workbook import AS_OF, needs_lo, recalculated
except ImportError:  # pragma: no cover
    from tests.test_workbook import AS_OF, needs_lo, recalculated

FIX = Path(__file__).parent / "fixtures" / "intake"
EXP = json.loads((FIX / "expected.json").read_text())
SAMPLES = Path(__file__).parent.parent / "samples"
FILES = [("larkspur-tax-bill.pdf", "tax"), ("larkspur-insurance-quote.pdf", "insurance"), ("larkspur-loan-quote.pdf", "loan"),
         ("larkspur-floating-term-sheet.pdf", "loan")]


def read(name, kind):
    return read_document((FIX / name).read_bytes(), name, kind)


@pytest.mark.parametrize("name,kind", FILES)
def test_reads_every_labeled_value(name, kind):
    doc = read(name, kind)
    got = {k: f.value for k, f in doc.facts.items()}
    assert set(got) == set(EXP[name])
    for k, v in EXP[name].items():
        assert got[k] == (pytest.approx(v) if isinstance(v, (int, float)) else v), k
    assert all(f.ref.startswith(f"{name} p1 L") for f in doc.facts.values())
    assert not [f for f in doc.flags if f.severity == "warning"]


def test_floating_rate_is_never_read_as_a_fixed_rate():
    doc = read("larkspur-floating-term-sheet.pdf", "loan")
    assert "rate" not in doc.facts
    assert doc.facts["spread"].note == "275 bps / 10,000"
    assert doc.facts["term_years"].note == "36 months / 12"
    assert any("floating" in f.message and f.severity == "info" for f in doc.flags)


def test_two_totals_are_left_blank_with_a_warning():
    doc = read("tax-bill-conflict.pdf", "tax")
    assert "total_tax" not in doc.facts
    w = [f.message for f in doc.flags if f.severity == "warning"]
    assert len(w) == 1 and "$116,914.97" in w[0] and "$118,200" in w[0]


def test_wrong_kind_and_scanned_pdf():
    doc = read("larkspur-insurance-quote.pdf", "loan")  # nothing on an insurance quote looks like loan terms
    assert doc.facts == {} and any("Found nothing" in f.message for f in doc.flags)
    with pytest.raises(PdfError):
        read_document((Path(__file__).parent / "fixtures" / "pdf" / "image-only.pdf").read_bytes(), "scan.pdf", "tax")
    with pytest.raises(ValueError):
        read_document(b"", "x.pdf", "appraisal")


def _report():
    s = SAMPLES
    return process(rent_roll=((s / "larkspur-flats-rent-roll.xlsx").read_bytes(), "rr.xlsx"),
                   t12=((s / "larkspur-flats-t12.xlsx").read_bytes(), "t12.xlsx"), as_of=AS_OF,
                   docs=[((FIX / n).read_bytes(), n, k) for n, k in FILES])


def test_targets_point_at_the_right_input_rows():
    """Every 'Goes in' cell is the row whose label the tab names, so a moved row breaks this test, not the user."""
    wb = load_workbook(io.BytesIO(to_workbook(_report())))
    for key, (sheet, row, label, _, _) in TARGETS.items():
        assert wb[sheet].cell(row=row, column=1).value == label, key


def test_pipeline_flags_and_nothing_typed_in():
    rep = _report()
    assert len(rep.docs) == 4 and [i[0] for i in rep.inputs[-4:]] == ["Property tax bill", "Insurance quote", "Loan quote", "Loan quote"]
    msgs = [f.message for f in rep.flags if f.source == "docs"]
    assert any("tax bill's total ($116,914.97)" in m and "vs the T-12 real estate taxes" in m for m in msgs)
    assert any("insurance quote's premium ($41,250)" in m for m in msgs)
    wb = load_workbook(io.BytesIO(to_workbook(rep)))
    qu = wb["Quick Underwrite"]
    for row in (7, 8, 9, 11, 12, 15, 40, 41, 42):
        assert qu.cell(row=row, column=2).value in (None, ""), row  # inputs stay blank: the user decides
    assert wb.sheetnames.index(DOC_SHEET) == wb.sheetnames.index("Operating Build") + 1


@needs_lo
def test_matches_column_after_the_user_types():
    """Type the loan quote's amount and a different rate: the tab says yes for one, no for the other."""
    wb = load_workbook(io.BytesIO(to_workbook(_report(), cached_values=False)))
    wb["Quick Underwrite"]["B7"] = EXP["larkspur-loan-quote.pdf"]["loan_amount"]
    wb["Quick Underwrite"]["B8"] = 0.0625
    buf = io.BytesIO()
    wb.save(buf)
    ws = recalculated(buf.getvalue())[DOC_SHEET]
    rows: dict = {}
    for r in range(1, ws.max_row + 1):  # first match: the fixed-rate quote comes before the floating term sheet
        rows.setdefault(ws.cell(row=r, column=1).value, r)
    la, rate, prem = rows["Loan amount"], rows["Interest rate (fixed)"], rows["Annual premium"]
    assert ws.cell(row=la, column=6).value == "yes"
    assert ws.cell(row=rate, column=5).value == pytest.approx(0.0625) and ws.cell(row=rate, column=6).value == "no"
    assert ws.cell(row=prem, column=6).value == "not typed yet"


def test_web_page_takes_the_three_documents():
    """Self-host page: the three fields are on the form, and /api/review and /process read them (in memory)."""
    from fastapi.testclient import TestClient

    from oyu.web import app

    c = TestClient(app)
    page = c.get("/").text
    for name in ("tax_bill", "insurance_quote", "loan_quote"):
        assert f'name="{name}"' in page
    files = {"rent_roll": ("rr.xlsx", (SAMPLES / "larkspur-flats-rent-roll.xlsx").read_bytes()),
             "t12": ("t12.xlsx", (SAMPLES / "larkspur-flats-t12.xlsx").read_bytes()),
             "tax_bill": ("tax.pdf", (FIX / "larkspur-tax-bill.pdf").read_bytes()),
             "insurance_quote": ("ins.pdf", (FIX / "larkspur-insurance-quote.pdf").read_bytes()),
             "loan_quote": ("loan.pdf", (FIX / "larkspur-loan-quote.pdf").read_bytes())}
    r = c.post("/api/review", files=files)
    assert r.status_code == 200  # its notes are info only, so the review screen shows none; the tab has them
    r = c.post("/process", files=files)
    assert r.status_code == 200
    ws = load_workbook(io.BytesIO(r.content))[DOC_SHEET]
    vals = {ws.cell(row=i, column=1).value: ws.cell(row=i, column=2).value for i in range(1, ws.max_row + 1)}
    assert vals["Loan amount"] == EXP["larkspur-loan-quote.pdf"]["loan_amount"]
    files["loan_quote"] = ("loan.docx", b"not a pdf")
    r = c.post("/api/review", files=files)
    assert r.status_code == 422 and "loan quote" in r.json()["detail"]


def test_hosted_page_has_no_document_fields():
    from oyu.web import render_page

    page = render_page(report=False)
    assert 'name="tax_bill"' not in page and 'name="om"' not in page
