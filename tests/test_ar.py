"""A/R aging reader (oyu/ar.py) and the "AR Aging" tab (oyu/ar_tab.py).

Expected values come from the generators (scripts/make_ar_samples.py -> tests/fixtures/ar/expected.json and
scripts/make_deal_package.py -> samples/wrenfield-commons/expected.json), never from the reader.
"""

from __future__ import annotations

import io
import json
from pathlib import Path

import pytest
from openpyxl import load_workbook

from oyu.ar import read_ar
from oyu.ar_tab import AR_SHEET, FIRST
from oyu.pdf import PdfError
from oyu.pipeline import process, to_workbook
from oyu.workbook import build

try:
    from test_workbook import needs_lo, recalculated
except ImportError:  # pragma: no cover
    from tests.test_workbook import needs_lo, recalculated

FIX = Path(__file__).parent / "fixtures" / "ar"
EXP = json.loads((FIX / "expected.json").read_text())
WREN = Path(__file__).parent.parent / "samples" / "wrenfield-commons"
WEXP = json.loads((WREN / "expected.json").read_text())["ar_aging"]
SHAPES = ["cedarline-delinquency.csv", "cedarline-aging-sections.xlsx"]


def read(path: Path):
    return read_ar(path.read_bytes(), path.name)


def metric(ag, name):
    return next(m.value for m in ag.metrics if m.name == name)


def wren(ext: str):
    return (WREN / f"wrenfield-commons-{ext}").read_bytes(), f"wrenfield-commons-{ext}"


@pytest.mark.parametrize("name", SHAPES)
def test_each_layout_reads_every_resident_and_bucket(name):
    ag = read(FIX / name)
    assert len(ag.residents) == EXP["residents"]
    assert (len(ag.current), len(ag.past)) == (EXP["current"], EXP["past"])
    assert [metric(ag, f"A/R {b} days") for b in ("0-30", "31-60", "61-90", "Over 90")] == pytest.approx(EXP["all"]["buckets"])
    assert metric(ag, "Prepaid / credits") == pytest.approx(EXP["all"]["prepaid"])
    assert metric(ag, "A/R net") == pytest.approx(EXP["all"]["net"])
    assert metric(ag, "A/R owed, current residents") == pytest.approx(EXP["current_totals"]["owed"])
    assert metric(ag, "A/R owed, past residents") == pytest.approx(EXP["past_totals"]["owed"])
    assert metric(ag, "A/R over 60 days, current residents") == pytest.approx(EXP["over_60_current"])
    assert metric(ag, "Residents with a balance owed") == EXP["all"]["owing"]
    assert {r.unit: r.net for r in ag.residents} == pytest.approx(EXP["by_unit_net"])
    assert str(ag.as_of[0]) == EXP["as_of"]
    assert not [f for f in ag.flags if f.severity != "info"], ag.flags


def test_over_90_split_columns_are_added_together():
    """91-120 and Over 120 are two columns on the sections file; both are over 90."""
    ag = read(FIX / "cedarline-aging-sections.xlsx")
    gus = next(r for r in ag.residents if r.unit == "A-110")
    assert gus.buckets[3] == pytest.approx(1820.00 + 2405.60) and gus.past


def test_negative_balance_without_a_prepaid_column_is_a_credit():
    ag = read(FIX / "cedarline-delinquency.csv")
    clara = next(r for r in ag.residents if r.unit == "B-207")
    assert clara.owed == 0 and clara.prepay == pytest.approx(-1495.00)


def test_a_total_that_does_not_tie_is_an_error_and_nothing_is_fixed():
    ag = read(FIX / "cedarline-aging-broken.xlsx")
    errors = [f for f in ag.flags if f.severity == "error"]
    assert len(errors) == 2  # the Current Residents subtotal and the grand total
    # the resident keeps the number printed on their own line
    unit, delta = EXP["broken"]["unit"], EXP["broken"]["delta"]
    r = next(r for r in ag.residents if r.unit == unit)
    assert r.net == pytest.approx(EXP["by_unit_net"][unit] + delta)


@pytest.mark.parametrize("ext", ["ar-aging.xlsx", "ar-aging.pdf"])
def test_wrenfield_detail_report_ties_in_excel_and_pdf(ext):
    """Resident line, one row per charge code, 'Total <unit>' line; sections; a page footer mid-resident (PDF)."""
    ag = read_ar(*wren(ext))
    assert len(ag.current) == WEXP["residents_current_with_balance"]
    assert len(ag.past) == WEXP["residents_former"]
    assert [metric(ag, f"A/R {b} days") for b in ("0-30", "31-60", "61-90", "Over 90")] == pytest.approx(WEXP["buckets_all"])
    assert metric(ag, "Prepaid / credits") == pytest.approx(WEXP["prepaid_all"])
    assert metric(ag, "A/R net") == pytest.approx(WEXP["grand_total_net"])
    assert metric(ag, "A/R owed, past residents") == pytest.approx(WEXP["former_total"])
    assert round(sum(r.net for r in ag.current), 2) == pytest.approx(WEXP["current_net_balance"])
    assert not [f for f in ag.flags if f.severity != "info"], ag.flags
    assert sum("ties to the residents above it" in f.message for f in ag.flags) == 3


@pytest.mark.parametrize("ext", ["xlsx", "pdf"])
def test_every_current_balance_matches_the_rent_roll(ext):
    rep = process(rent_roll=wren(f"rent-roll.{ext}"), t12=wren(f"t12.{ext}"), ar=wren(f"ar-aging.{ext}"))
    ar_flags = [f for f in rep.flags if f.source == "ar"]
    assert not [f for f in ar_flags if f.severity != "info"], ar_flags
    assert metric(rep.ar, "A/R balances matching the rent roll") == WEXP["residents_current_with_balance"]
    assert any("Expect most of the past-resident balance to be written off" in f.message for f in ar_flags)
    assert rep.inputs[-1][0] == "A/R aging"


def test_a_balance_that_differs_from_the_rent_roll_is_a_warning(tmp_path):
    wb = load_workbook(WREN / "wrenfield-commons-ar-aging.xlsx")
    ws = wb.active
    row = next(r for r in ws.iter_rows() if r[4].value and str(r[4].value).startswith("Total ") and r[11].value and r[11].value > 0)
    unit = row[4].value.split()[1]
    row[11].value = row[11].value + 25  # the net balance column on that resident's total line
    row[5].value, row[6].value = row[5].value + 25, row[6].value + 25
    buf = io.BytesIO()
    wb.save(buf)
    rep = process(rent_roll=wren("rent-roll.xlsx"), ar=(buf.getvalue(), "changed.xlsx"))
    warn = [f for f in rep.flags if f.source == "ar" and f.severity == "warning"]
    assert any(f"Unit {unit}: the A/R aging says" in f.message for f in warn), warn
    assert metric(rep.ar, "A/R balances matching the rent roll") == WEXP["residents_current_with_balance"] - 1


def test_not_an_aging_report_is_refused_plainly():
    with pytest.raises(ValueError, match="doesn't look like an A/R aging report"):
        read_ar(*wren("rent-roll.xlsx"))


def test_scanned_aging_is_refused_without_ocr(monkeypatch):
    """No OCR on the computer: a scan is refused. With it, tests/test_ocr.py reads the scan."""
    from oyu import ocr

    monkeypatch.setattr(ocr, "missing", lambda: "Tesseract isn't installed")
    data = (WREN / "wrenfield-commons-ar-aging-scanned.pdf").read_bytes()
    with pytest.raises(PdfError):
        read_ar(data, "scan.pdf")


def test_tab_shows_each_resident_and_a_live_summary():
    rep = process(rent_roll=wren("rent-roll.xlsx"), t12=wren("t12.xlsx"), ar=wren("ar-aging.xlsx"))
    wb = load_workbook(io.BytesIO(to_workbook(rep)))
    assert AR_SHEET in wb.sheetnames
    ws = wb[AR_SHEET]
    assert ws.cell(row=14, column=1).value == "Net" and ws.cell(row=14, column=4).value.startswith("=SUM(")
    units = [ws.cell(row=r, column=1).value for r in range(FIRST, FIRST + len(rep.ar.residents))]
    assert units == [r.unit for r in rep.ar.residents]
    matches = [ws.cell(row=r, column=14).value for r in range(FIRST, FIRST + len(rep.ar.residents))]
    assert all(str(m).startswith("=IF(") for m in matches[:len(rep.ar.current)])
    flags = load_workbook(io.BytesIO(to_workbook(rep)))["Flags"]
    assert any(flags.cell(row=r, column=2).value == "A/R aging" for r in range(2, flags.max_row + 1))


@needs_lo
def test_ar_tab_formulas_recalculate_to_the_stored_numbers():
    rep = process(rent_roll=wren("rent-roll.xlsx"), t12=wren("t12.xlsx"), ar=wren("ar-aging.xlsx"))
    book = build(rep)
    wb = recalculated(book.save(with_cache=False))
    wrong = []
    for ref, want in book.cache[AR_SHEET].items():
        got = wb[AR_SHEET][ref].value
        if isinstance(want, (int, float)) and isinstance(got, (int, float)) and abs(want - got) <= 1e-6 * max(1.0, abs(want)):
            continue
        if want in ("", None) and got in ("", None):
            continue
        if want != got:
            wrong.append((ref, want, got))
    assert len(book.cache[AR_SHEET]) > 100
    assert not wrong, wrong[:10]
    ws = wb[AR_SHEET]
    assert ws["D14"].value == pytest.approx(WEXP["grand_total_net"])
    assert ws["B14"].value == pytest.approx(WEXP["current_net_balance"])
    assert ws["B17"].value == f"{WEXP['residents_current_with_balance']} of {WEXP['residents_current_with_balance']}"


def test_cli_and_web_take_an_ar_file(tmp_path):
    from fastapi.testclient import TestClient

    from oyu.cli import main
    from oyu.web import app, render_page

    out = tmp_path / "out.xlsx"
    rr, ar = tmp_path / "rr.xlsx", tmp_path / "ar.csv"
    rr.write_bytes(wren("rent-roll.xlsx")[0])
    ar.write_bytes((FIX / "cedarline-delinquency.csv").read_bytes())
    main([str(rr), "--ar", str(ar), "--out", str(out)])
    assert AR_SHEET in load_workbook(out).sheetnames

    c = TestClient(app)
    assert 'name="ar"' in c.get("/").text
    assert 'name="ar"' not in render_page(report=False)  # hidden on the hosted page with the other documents
    files = {"rent_roll": ("rr.xlsx", wren("rent-roll.xlsx")[0]), "ar": ("ar.pdf", wren("ar-aging.pdf")[0])}
    r = c.post("/process", files=files)
    assert r.status_code == 200
    assert AR_SHEET in load_workbook(io.BytesIO(r.content)).sheetnames
