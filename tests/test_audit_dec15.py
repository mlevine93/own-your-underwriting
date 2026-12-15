"""Fixes from the Dec 15 outside audit, each reproduced before it was fixed.

1. CSV files failed on the in-browser page: Pyodide hands Python a memoryview, and the CSV reader called .decode() on it.
2. A damaged .xlsx raised a raw BadZipFile (a 500 in the web app, a traceback line on the browser page).
3. A loan with no interest rate made the Pro Forma treat the debt as free: debt service 0, levered IRR overstated.
4. A run with errors (for example a rent roll vs T-12 gap past 3x tolerance) now puts a red note on every summary tab.

Expected values come from samples/expected.json and tests/fixtures/pms/expected.json, or are worked by hand here.
"""

from __future__ import annotations

import io
import json
from pathlib import Path

import pytest
from openpyxl import load_workbook

from oyu.browser import run as browser_run
from oyu.pipeline import process, to_workbook

try:
    from test_pro_forma import irr, larkspur
    from test_workbook import needs_lo, recalculated
except ImportError:  # pragma: no cover
    from tests.test_pro_forma import irr, larkspur
    from tests.test_workbook import needs_lo, recalculated

ROOT = Path(__file__).parent.parent
S = ROOT / "samples"
PMS = ROOT / "tests" / "fixtures" / "pms"
EXPECTED = json.loads((S / "expected.json").read_text())
PMS_EXPECTED = json.loads((PMS / "expected.json").read_text())


# ---------- 1. CSV through the browser entry point ----------

def test_csv_t12_reads_from_a_memoryview_like_the_browser_sends():
    data = memoryview((S / "larkspur-flats-t12.csv").read_bytes())
    out, xlsx = browser_run(None, (data, "larkspur-flats-t12.csv"))
    d = json.loads(out)
    assert "error" not in d
    total = next(s["value"] for s in d["summary"] if s["name"] == "Total income (T-12)")
    assert total == pytest.approx(EXPECTED["t12"]["total_income"], abs=0.005)
    assert xlsx


def test_csv_rent_roll_reads_from_a_memoryview():
    data = memoryview((PMS / "entrata-rent-roll.csv").read_bytes())
    d = json.loads(browser_run((data, "entrata-rent-roll.csv"), None)[0])
    units = next(s["value"] for s in d["summary"] if s["name"] == "Total units")
    assert units == PMS_EXPECTED["rent_rolls"]["entrata-rent-roll.csv"]["total_units"]


# ---------- 2. Damaged files get a plain message ----------

def test_damaged_xlsx_is_a_plain_error_not_a_crash():
    with pytest.raises(ValueError, match="couldn't be opened as an Excel"):
        process(rent_roll=(b"not a spreadsheet", "broken.xlsx"))
    out, xlsx = browser_run((b"not a spreadsheet", "broken.xlsx"), None)
    assert "couldn't be opened as an Excel" in json.loads(out)["error"] and xlsx is None


def test_web_app_answers_a_damaged_xlsx_with_422():
    from fastapi.testclient import TestClient

    from oyu.web import app

    r = TestClient(app).post("/api/review", files={"rent_roll": ("broken.xlsx", b"not a spreadsheet", "application/octet-stream")})
    assert r.status_code == 422
    assert "couldn't be opened as an Excel" in r.json()["detail"]


# ---------- 3. Levered returns need a rate ----------

def _pro_forma(price, loan, rate, amort, exit_cap):
    wb = load_workbook(io.BytesIO(to_workbook(larkspur(), cached_values=False)))
    qu, pf = wb["Quick Underwrite"], wb["Pro Forma"]
    for r, v in zip((6, 7, 8, 9), (price, loan, rate, amort)):
        qu.cell(row=r, column=2, value=v)
    pf["B8"] = exit_cap
    buf = io.BytesIO()
    wb.save(buf)
    out = recalculated(buf.getvalue())
    return out["Pro Forma"], out["Deal Summary"]


@needs_lo
def test_loan_without_a_rate_leaves_levered_returns_blank():
    price, loan, cap = 10_000_000, 6_500_000, 0.055
    pf, ds = _pro_forma(price, loan, None, 30, cap)
    for ref in ("B31", "B33", "B34", "B35", "B76", "B77"):  # levered year 0, IRR, multiple, cash-on-cash, downside IRR/multiple
        assert pf[ref].value in (None, ""), ref
    assert "type the interest rate" in pf["B29"].value
    # Unlevered returns don't depend on the loan, so they still show: flat NOI (no growth typed), sale at NOI / exit cap.
    noi = EXPECTED["t12"]["total_income"] - EXPECTED["t12"]["total_expenses"]
    assert pf["B32"].value == pytest.approx(irr([-price, noi, noi, noi, noi, noi + noi / cap]), abs=1e-6)
    # And the Deal Summary, which links to these cells, shows blanks rather than a made-up return.
    levered = [r for r in range(1, ds.max_row + 1) if ds.cell(row=r, column=1).value == "Levered IRR"]
    assert levered and all(ds.cell(row=r, column=2).value in (None, "") for r in levered)


@needs_lo
def test_loan_covering_the_whole_price_leaves_levered_returns_blank():
    pf, _ = _pro_forma(10_000_000, 10_000_000, 0.06, 30, 0.055)
    assert pf["B33"].value in (None, "")
    assert "no equity" in pf["B29"].value


@needs_lo
def test_normal_financing_still_gives_levered_returns():
    pf, _ = _pro_forma(10_000_000, 6_500_000, 0.06, 30, 0.055)
    assert isinstance(pf["B33"].value, float)
    assert pf["B29"].value in (None, "")


# ---------- 4. Errors are loud on every summary tab ----------

SUMMARY_TABS = ("Summary", "Deal Summary", "Quick Underwrite", "Pro Forma", "Unit Mix", "Lease Expirations", "Operating Statement", "Reconciliation")


def test_errors_put_a_red_note_on_every_summary_tab():
    rep = process(rent_roll=((PMS / "entrata-rent-roll.csv").read_bytes(), "entrata-rent-roll.csv"),
                  t12=((PMS / "entrata-t12.csv").read_bytes(), "entrata-t12.csv"))
    assert rep.errors, "this pair's rent roll vs T-12 gap is past 3x tolerance, an error by design"
    wb = load_workbook(io.BytesIO(to_workbook(rep)))
    for tab in SUMMARY_TABS:
        note = wb[tab]["A4"]
        assert note.value.startswith(f"{len(rep.errors)} error(s)"), tab
        assert note.font.color.rgb.endswith("B91C1C"), tab


def test_no_errors_no_red_note():
    rep = larkspur()
    assert not rep.errors
    wb = load_workbook(io.BytesIO(to_workbook(rep)))
    for tab in SUMMARY_TABS:
        assert wb[tab]["A4"].value is None, tab
