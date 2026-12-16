"""PDF rent rolls and T-12s (text-based PDFs, the kind a property-management system prints).

The PDFs come from scripts/make_pdf_samples.py and hold the same synthetic data as Larkspur Flats (samples/)
and Juniper Court (tests/fixtures/edge/), so the right answers are the ones in those folders' expected.json,
computed from the data by make_samples.py / make_edge_samples.py, never from the parser."""

from __future__ import annotations

import io
import json
from datetime import date
from pathlib import Path

import pytest

from oyu.pdf import PdfError, read_pdf
from oyu.pipeline import process, to_workbook

ROOT = Path(__file__).resolve().parent.parent
PDF = ROOT / "tests" / "fixtures" / "pdf"
LARK = json.loads((ROOT / "samples" / "expected.json").read_text())
JUN = json.loads((ROOT / "tests" / "fixtures" / "edge" / "expected.json").read_text())
AS_OF = date(2026, 11, 30)


def load(name: str) -> tuple[bytes, str]:
    return (PDF / name).read_bytes(), name


def _pdf(lines: list[list[tuple[float, str]]], size: float = 8.0) -> bytes:
    """A one-page PDF: each line is a list of (x, text), drawn top-down."""
    from reportlab.pdfgen.canvas import Canvas

    buf = io.BytesIO()
    c = Canvas(buf, invariant=1)
    c.setFont("Helvetica", size)
    for i, line in enumerate(lines):
        for x, t in line:
            c.drawString(x, 750 - i * 14, t)
    c.showPage()
    c.save()
    return buf.getvalue()


# ---------- Larkspur Flats, printed ----------

def test_larkspur_rent_roll_pdf_matches_expected():
    report = process(rent_roll=load("larkspur-rent-roll.pdf"), as_of=AS_OF)
    e = LARK["rent_roll"]
    r = report.rent_roll.result
    assert r.metric("Total units") == e["total_units"]
    assert r.metric("Occupied units") == e["occupied"]
    assert r.metric("Vacant units") == e["vacant"]
    assert r.metric("Non-revenue units (model/down)") == e["non_revenue"]
    assert r.metric("Market rent, all units (monthly)") == pytest.approx(e["market_rent_monthly"])
    assert r.metric("In-place rent, occupied units (monthly)") == pytest.approx(e["inplace_rent_occupied"])
    assert r.metric("Loss-to-lease (monthly)") == pytest.approx(e["loss_to_lease_monthly"])
    assert r.metric("Total rentable sq ft") == pytest.approx(e["total_sqft"])
    mtm = next(x["Leases"] for x in report.rent_roll.expirations if x["Period"].startswith("Expired"))
    assert mtm == e["expired_mtm"]
    assert not [f for f in report.flags if f.severity in ("error", "warning")]
    assert any("Total market rent ties" in f.message for f in report.flags)


def test_larkspur_t12_pdf_matches_expected():
    report = process(t12=load("larkspur-t12.pdf"))
    e = LARK["t12"]
    r = report.t12.result
    assert r.metric("Total income (T-12)") == pytest.approx(e["total_income"], abs=0.01)
    assert r.metric("Total operating expenses (T-12)") == pytest.approx(e["total_expenses"], abs=0.01)
    assert r.metric("NOI (T-12)") == pytest.approx(e["noi"], abs=0.01)
    assert r.metric("NOI (T-3 annualized)") == pytest.approx(e["noi_t3"], abs=0.01)
    assert r.metric("Below-NOI items (T-12)") == pytest.approx(e["below_line"], abs=0.01)
    assert len(report.t12.items) == e["line_items"]
    by_cat: dict[str, float] = {}
    for it in report.t12.items:
        by_cat[it.category] = by_cat.get(it.category, 0) + it.total
    for cat, total in e["categories"].items():
        assert by_cat.get(cat, 0) == pytest.approx(total, abs=0.01), cat
    assert not [f for f in report.flags if f.severity in ("error", "warning")]
    assert any("NOI ties" in f.message for f in report.flags)


def test_both_pdfs_reconcile_like_the_excel_files():
    pdf = process(rent_roll=load("larkspur-rent-roll.pdf"), t12=load("larkspur-t12.pdf"), as_of=AS_OF)
    xl = process(rent_roll=((ROOT / "samples" / "larkspur-flats-rent-roll.xlsx").read_bytes(), "rr.xlsx"),
                 t12=((ROOT / "samples" / "larkspur-flats-t12.xlsx").read_bytes(), "t12.xlsx"), as_of=AS_OF)
    assert [(s, m.name, m.value) for s, m in pdf.metrics] == [(s, m.name, m.value) for s, m in xl.metrics]
    to_workbook(pdf)  # the workbook builds from a PDF-sourced report


def test_refs_point_at_page_and_line():
    report = process(rent_roll=load("larkspur-rent-roll.pdf"), as_of=AS_OF)
    last = report.rent_roll.units[-1]  # unit 148 is on page 2
    assert last.unit == "148"
    assert last.row_ref.startswith("larkspur-rent-roll.pdf p2!")
    assert last.refs and all(ref.startswith("larkspur-rent-roll.pdf p2!") for ref in last.refs.values())


def test_page_furniture_is_dropped():
    grid = read_pdf(*load("larkspur-rent-roll.pdf"))
    texts = [" ".join(c.text for c in row).strip() for row in grid]
    assert not any("Page " in t for t in texts)
    assert sum(t.startswith("Unit Unit Type") for t in texts) == 1  # header printed on both pages, kept once
    assert sum("Larkspur Flats" in t for t in texts) == 1


# ---------- Juniper Court, printed ----------

@pytest.mark.parametrize("name", ["juniper-subtotals.pdf", "juniper-future-residents.pdf"])
def test_juniper_pdfs_match_expected(name):
    report = process(rent_roll=load(name), as_of=AS_OF)
    rr = report.rent_roll
    r = rr.result
    assert r.metric("Total units") == JUN["total_units"]
    assert r.metric("Occupied units") == JUN["occupied"]
    assert r.metric("Vacant units") == JUN["vacant"]
    assert r.metric("Non-revenue units (model/down)") == JUN["non_revenue"]
    assert r.metric("Market rent, all units (monthly)") == pytest.approx(JUN["market_rent_monthly"], abs=0.01)
    assert r.metric("In-place rent, occupied units (monthly)") == pytest.approx(JUN["inplace_rent_occupied"], abs=0.01)
    assert r.metric("Loss-to-lease (monthly)") == pytest.approx(JUN["loss_to_lease_monthly"], abs=0.01)
    assert r.metric("Total rentable sq ft") == pytest.approx(JUN["total_sqft"], abs=0.01)
    assert [u.unit for u in rr.units] == JUN["units"]
    assert sum(u.month_to_month for u in rr.units) == JUN["month_to_month"]
    assert not [f for f in report.flags if f.severity in ("error", "warning")]


def test_two_line_pdf_header_does_not_repeat_a_label():
    """'Market' over 'Rent', then 'Rent' alone: Market Rent and Rent, not Market Rent twice."""
    report = process(rent_roll=load("juniper-subtotals.pdf"), as_of=AS_OF)
    msg = next(f.message for f in report.flags if "Header spans two rows" in f.message)
    assert "Market Rent, Rent, Lease From, Lease To" in msg


# ---------- what the reader refuses or flags ----------

def test_scanned_pdf_is_refused_not_guessed():
    """Shapes and no words: refused, with or without OCR (with it, OCR finds no words to read)."""
    with pytest.raises(PdfError, match="scan"):
        process(rent_roll=load("image-only.pdf"), as_of=AS_OF)


def test_not_a_pdf_is_refused():
    with pytest.raises(ValueError):
        process(rent_roll=(b"this is not a pdf", "rr.pdf"), as_of=AS_OF)


HEADER = [(40, "Unit"), (100, "Status"), (180, "Market Rent"), (260, "Rent")]
ROWS = [[(40, f"{100 + i}"), (100, "Occupied"), (180, "1,000.00"), (260, "950.00")] for i in range(3)]


def test_numbers_run_together_are_flagged_not_read():
    """A stray number printed right after another one reads as one piece of text: flagged, never a number."""
    odd = [(40, "103"), (100, "Occupied"), (180, "1,000.00"), (213, "75.00"), (260, "950.00")]
    grid = read_pdf(_pdf([HEADER] + ROWS + [odd]), "odd.pdf")
    assert any(sev == "warning" and "so close together" in msg for sev, msg, _ in grid.notes)
    joined = [c for row in grid for c in row if c.text == "1,000.00 75.00"]
    assert joined and joined[0].number is None


def test_value_outside_every_column_is_flagged():
    odd = [(40, "103"), (100, "Occupied"), (180, "1,000.00"), (225, "75.00"), (260, "950.00")]
    grid = read_pdf(_pdf([HEADER] + ROWS + [odd]), "odd.pdf")
    assert any(sev == "warning" and "lines up with nothing else" in msg and "'75'" in msg for sev, msg, _ in grid.notes)


WIDE_HEADER = [(40, "Unit"), (100, "Status"), (140, "Resident"), (220, "Market Rent"), (280, "Rent")]


def _wide_rows(n: int) -> list:
    return [[(40, f"{100 + i}"), (100, "Occupied"), (140, f"Resident {i:03d}"), (220, "1,000.00"), (280, "950.00")] for i in range(n)]


def test_two_pieces_in_one_column_are_joined_and_flagged():
    odd = [(40, "125"), (100, "Occupied"), (140, "Res"), (170, "X"), (220, "1,000.00"), (280, "950.00")]
    grid = read_pdf(_pdf([WIDE_HEADER] + _wide_rows(25) + [odd], size=7.0), "gap.pdf")
    assert any(sev == "warning" and "same column" in msg for sev, msg, _ in grid.notes)
    assert grid[-1][2].text == "Res X"


def test_overprinted_text_is_flagged_and_the_missing_rent_too():
    """A long name printed over the market rent: the line is flagged, and the unit's missing market rent is flagged."""
    odd = [(40, "125"), (100, "Occupied"), (140, "A Resident With A Long Name"), (220, "1,000.00"), (280, "950.00")]
    data = _pdf([WIDE_HEADER] + _wide_rows(25) + [odd], size=7.0)
    report = process(rent_roll=(data, "over.pdf"), as_of=AS_OF)
    assert any(f.severity == "warning" and "printed on top of other text" in f.message for f in report.flags)
    assert any(f.severity == "warning" and "Unit 125: market rent missing" in f.message for f in report.flags)


def test_pdf_notes_reach_the_report_flags():
    report = process(rent_roll=load("juniper-future-residents.pdf"), as_of=AS_OF)
    assert any(f.severity == "info" and "Read from a PDF" in f.message and f.source == "rent_roll" for f in report.flags)


# ---------- web app ----------

def test_web_reads_a_pdf_and_explains_a_scan():
    from fastapi.testclient import TestClient

    from oyu.web import app

    c = TestClient(app)
    r = c.post("/api/review", files={"t12": ("larkspur-t12.pdf", load("larkspur-t12.pdf")[0], "application/pdf")})
    assert r.status_code == 200
    assert len(r.json()["lines"]) == LARK["t12"]["line_items"]
    r = c.post("/api/review", files={"rent_roll": ("scan.pdf", load("image-only.pdf")[0], "application/pdf")})
    assert r.status_code == 422 and "no text" in r.text
