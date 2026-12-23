"""Core accuracy tests. The expected numbers come from scripts/make_samples.py, computed from the
sample data directly, never from the parser."""

from __future__ import annotations

import io
import json
from datetime import date
from pathlib import Path

import pytest
from openpyxl import load_workbook

from oyu.coa import classify
from oyu.pipeline import process, to_workbook
from oyu.readers import Cell, parse_date, parse_number
from oyu.rentroll import parse_rent_roll
from oyu.t12 import parse_t12

SAMPLES = Path(__file__).resolve().parent.parent / "samples"
EXPECTED = json.loads((SAMPLES / "expected.json").read_text())
AS_OF = date.fromisoformat(EXPECTED["as_of"])


def load(name: str) -> tuple[bytes, str]:
    return (SAMPLES / name).read_bytes(), name


def grid(rows: list[list]) -> list[list[Cell]]:
    from oyu.readers import _normalize

    return [[Cell(_normalize(v), f"Test!{chr(65 + c)}{r + 1}") for c, v in enumerate(row)] for r, row in enumerate(rows)]


# ---------- readers ----------

@pytest.mark.parametrize("raw,expected", [
    ("1,234.50", 1234.5), ("$(1,200)", -1200.0), ("(45)", -45.0), ("-45", -45.0), (12, 12.0),
    ("5%", 0.05), ("$ 2,000", 2000.0), ("abc", None), ("", None), ("1.2.3", None), (True, None),
    ("1,455.00-", -1455.0), ("\u22121,455.00", -1455.0), ("1\u00a0030\u00a0624.00", 1030624.0),
    ("1\u202f030\u202f624", 1030624.0), ("-", None), ("1,455.00 CR", None), ("12-31-2026", None),
])
def test_parse_number(raw, expected):
    assert parse_number(raw) == expected


def _restyle_t12_csv(fmt) -> bytes:
    """Rewrite every number in the sample T-12 CSV with fmt(value) to mimic other export styles."""
    import csv
    import re

    src = (SAMPLES / "larkspur-flats-t12.csv").read_text()
    out = io.StringIO()
    w = csv.writer(out)
    for row in csv.reader(io.StringIO(src)):
        w.writerow(row[:1] + [fmt(float(c)) if re.fullmatch(r"-?\d+(\.\d+)?", c) else c for c in row[1:]])
    return out.getvalue().encode("utf-8")


@pytest.mark.parametrize("style", [
    lambda v: f"{abs(v):,.2f}" + ("-" if v < 0 else ""),  # trailing minus
    lambda v: ("\u2212" if v < 0 else "") + f"{abs(v):,.2f}",  # Unicode minus sign
    lambda v: ("-" if v < 0 else "") + f"{abs(v):,.2f}".replace(",", "\u00a0"),  # no-break space thousands
])
def test_t12_export_number_styles_still_tie(style):
    report = process(t12=(_restyle_t12_csv(style), "t12.csv"))
    r = report.t12.result
    assert r.metric("NOI (T-12)") == pytest.approx(EXPECTED["t12"]["noi"])
    assert r.metric("Total income (T-12)") == pytest.approx(EXPECTED["t12"]["total_income"])
    assert not [f for f in report.flags if f.severity == "error"]


def test_t12_unreadable_numbers_are_flagged_not_dropped():
    # "CR"/"DR" signs depend on the account, so the parser must not guess them: it flags each line.
    style = lambda v: f"{abs(v):,.2f}" + (" CR" if v < 0 else "")  # noqa: E731
    report = process(t12=(_restyle_t12_csv(style), "t12.csv"))
    unreadable = [f for f in report.flags if f.severity == "error" and "couldn't be read as numbers" in f.message]
    assert unreadable
    assert any("Loss to Lease" in f.message and "1,455.00 CR" in f.message for f in unreadable)
    assert all(f.ref for f in unreadable)


@pytest.mark.parametrize("raw,expected", [
    ("2027-03-28 00:00:00", date(2027, 3, 28)), ("2027-03-28T00:00:00", date(2027, 3, 28)),
    ("3/28/2027 12:00:00 AM", date(2027, 3, 28)), ("03/28/2027 00:00", date(2027, 3, 28)),
    ("TBD", None),
])
def test_parse_date_with_times(raw, expected):
    assert parse_date(raw) == expected


def _rent_roll_csv(date_fmt) -> bytes:
    """The sample rent roll as CSV, with every lease date written by date_fmt(datetime)."""
    import csv
    from datetime import datetime

    ws = load_workbook(SAMPLES / "larkspur-flats-rent-roll.xlsx").worksheets[0]
    out = io.StringIO()
    w = csv.writer(out)
    for row in ws.iter_rows(values_only=True):
        w.writerow(["" if v is None else date_fmt(v) if isinstance(v, datetime) else v for v in row])
    return out.getvalue().encode("utf-8")


def _excel_serial(d) -> int:
    from datetime import datetime

    return (d - datetime(1899, 12, 30)).days


@pytest.mark.parametrize("date_fmt", [
    _excel_serial,  # dates saved as Excel day numbers
    lambda d: d.strftime("%Y-%m-%d %H:%M:%S"),  # date-time text
    lambda d: f"{d.month}/{d.day}/{d.year} 12:00:00 AM",
])
def test_rent_roll_lease_date_styles_keep_expirations(date_fmt):
    report = process(rent_roll=(_rent_roll_csv(date_fmt), "rr.csv"), as_of=AS_OF)
    exp = {e["Period"]: e["Leases"] for e in report.rent_roll.expirations}
    assert exp["Expired / month-to-month"] == EXPECTED["rent_roll"]["expired_mtm"]
    assert "No lease end date" not in exp
    assert sum(exp.values()) == EXPECTED["rent_roll"]["occupied"]


def test_rent_roll_excel_date_numbers_are_flagged():
    report = process(rent_roll=(_rent_roll_csv(_excel_serial), "rr.csv"), as_of=AS_OF)
    info = [f for f in report.flags if "Excel date numbers" in f.message]
    assert {f.message.split("'")[1] for f in info} == {"lease start", "lease end"}
    assert all(f.severity == "info" and f.ref for f in info)


def test_rent_roll_unreadable_lease_end_is_flagged():
    report = process(rent_roll=(_rent_roll_csv(lambda d: "TBD"), "rr.csv"), as_of=AS_OF)
    warn = [f for f in report.flags if "couldn't be read as dates" in f.message]
    assert len(warn) == 1 and warn[0].message.startswith(f"{EXPECTED['rent_roll']['occupied']} lease end value(s)")


# ---------- rent roll ----------

def test_rent_roll_matches_expected():
    report = process(rent_roll=load("larkspur-flats-rent-roll.xlsx"), as_of=AS_OF)
    e = EXPECTED["rent_roll"]
    rr = report.rent_roll
    r = rr.result
    assert r.metric("Total units") == e["total_units"]
    assert r.metric("Occupied units") == e["occupied"]
    assert r.metric("Vacant units") == e["vacant"]
    assert r.metric("Non-revenue units (model/down)") == e["non_revenue"]
    assert r.metric("Market rent, all units (monthly)") == pytest.approx(e["market_rent_monthly"])
    assert r.metric("In-place rent, occupied units (monthly)") == pytest.approx(e["inplace_rent_occupied"])
    assert r.metric("Loss-to-lease (monthly)") == pytest.approx(e["loss_to_lease_monthly"])
    assert r.metric("Total rentable sq ft") == pytest.approx(e["total_sqft"])
    assert r.metric("Physical occupancy") == pytest.approx(e["occupied"] / e["total_units"])
    mtm = next(x["Leases"] for x in rr.expirations if x["Period"].startswith("Expired"))
    assert mtm == e["expired_mtm"]
    assert sum(x["Units"] for x in rr.unit_mix) == e["total_units"]
    assert not report.errors


def test_rent_roll_header_found_below_title_rows_and_total_row_ties():
    report = process(rent_roll=load("larkspur-flats-rent-roll.xlsx"), as_of=AS_OF)
    assert any(f.message.startswith("Total market rent ties to the file's total row") for f in report.flags)


def test_duplicate_unit_is_an_error_not_a_merge():
    g = grid([["Unit", "Market Rent", "Lease Rent", "Status"], ["101", 1000, 950, "Occupied"], ["101", 1000, 950, "Occupied"]])
    rr = parse_rent_roll(g, as_of=AS_OF)
    assert len(rr.units) == 1
    assert any(f.severity == "error" and "more than once" in f.message for f in rr.result.flags)


def test_unrecognized_status_is_flagged_and_not_counted_occupied():
    g = grid([["Unit", "Market Rent", "Lease Rent", "Status"], ["101", 1000, 950, "Occupied"], ["102", 1000, 900, "Pending XYZ"]])
    rr = parse_rent_roll(g, as_of=AS_OF)
    assert rr.result.metric("Occupied units") == 1
    assert any("not recognized" in f.message for f in rr.result.flags)


def test_market_rent_column_not_confused_with_rent():
    g = grid([["Unit", "Rent", "Market Rent", "Status"], ["101", 950, 1000, "Occupied"]])
    rr = parse_rent_roll(g, as_of=AS_OF)
    assert rr.units[0].market_rent == 1000 and rr.units[0].rent == 950


def test_total_row_mismatch_is_an_error():
    g = grid([["Unit", "Market Rent", "Lease Rent", "Status"], ["101", 1000, 950, "Occupied"], ["Total", 1500, None, None]])
    rr = parse_rent_roll(g, as_of=AS_OF)
    assert any(f.severity == "error" and "doesn't match" in f.message for f in rr.result.flags)


def test_missing_header_raises_clear_error():
    with pytest.raises(ValueError, match="header row"):
        parse_rent_roll(grid([["a", "b"], [1, 2]]), as_of=AS_OF)


# ---------- T-12 ----------

@pytest.mark.parametrize("name", ["larkspur-flats-t12.xlsx", "larkspur-flats-t12.csv"])
def test_t12_matches_expected(name):
    report = process(t12=load(name))
    e = EXPECTED["t12"]
    r = report.t12.result
    assert r.metric("Total income (T-12)") == pytest.approx(e["total_income"], abs=0.01)
    assert r.metric("Total operating expenses (T-12)") == pytest.approx(e["total_expenses"], abs=0.01)
    assert r.metric("NOI (T-12)") == pytest.approx(e["noi"], abs=0.01)
    assert r.metric("NOI (T-3 annualized)") == pytest.approx(e["noi_t3"], abs=0.01)
    assert r.metric("Total income (T-3 annualized)") == pytest.approx(e["income_t3"], abs=0.01)
    assert r.metric("Total operating expenses (T-3 annualized)") == pytest.approx(e["expenses_t3"], abs=0.01)
    assert r.metric("Below-NOI items (T-12)") == pytest.approx(e["below_line"], abs=0.01)
    assert len(report.t12.items) == e["line_items"]
    assert not report.errors
    assert any("NOI ties" in f.message for f in report.flags)


def test_every_sample_line_maps_to_the_right_category():
    import importlib.util

    spec = importlib.util.spec_from_file_location("ms", SAMPLES.parent / "scripts" / "make_samples.py")
    ms = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(ms)
    report = process(t12=load("larkspur-flats-t12.xlsx"))
    for it in report.t12.items:
        assert it.category == ms.EXPECTED_CATEGORY[it.label], it.label
    by_cat: dict[str, float] = {}
    for it in report.t12.items:
        by_cat[it.category] = by_cat.get(it.category, 0) + it.total
    for k, v in EXPECTED["t12"]["categories"].items():
        assert by_cat[k] == pytest.approx(v, abs=0.01), k


MONTHS = ["Jan 2026", "Feb 2026", "Mar 2026", "Apr 2026", "May 2026", "Jun 2026", "Jul 2026", "Aug 2026", "Sep 2026", "Oct 2026", "Nov 2026", "Dec 2026"]


def _t12(lines: list[tuple[str, float]], noi: float | None = None, total_override: dict | None = None) -> list[list]:
    rows = [["Description"] + MONTHS + ["Total"], ["Income"]]
    for label, v in lines:
        if label == "Expenses":
            rows.append(["Expenses"])
            continue
        tot = (total_override or {}).get(label, v * 12)
        rows.append([label] + [v] * 12 + [tot])
    if noi is not None:
        rows.append(["Net Operating Income"] + [noi / 12] * 12 + [noi])
    return rows


def test_unmapped_line_is_flagged_and_still_counted_so_noi_ties():
    rows = _t12([("Rental Income", 1000), ("Expenses", 0), ("Repairs", 100), ("Mystery Widget Charge", 50)], noi=(1000 - 150) * 12)
    t = parse_t12(grid(rows))
    assert any(f.severity == "warning" and "Mystery Widget Charge" in f.message for f in t.result.flags)
    assert t.result.metric("NOI (T-12)") == pytest.approx(850 * 12)
    assert any("NOI ties" in f.message for f in t.result.flags)


def test_line_total_mismatch_is_an_error():
    rows = _t12([("Rental Income", 1000), ("Expenses", 0), ("Repairs", 100)], total_override={"Repairs": 999})
    t = parse_t12(grid(rows))
    assert any(f.severity == "error" and "Repairs" in f.message and "sum to" in f.message for f in t.result.flags)


def test_noi_that_does_not_tie_is_an_error():
    rows = _t12([("Rental Income", 1000), ("Expenses", 0), ("Repairs", 100)], noi=5)
    t = parse_t12(grid(rows))
    assert any(f.severity == "error" and "NOI doesn't tie" in f.message for f in t.result.flags)


def test_capex_and_debt_service_stay_below_noi():
    rows = _t12([("Rental Income", 1000), ("Expenses", 0), ("Repairs", 100), ("Capital Improvements", 300), ("Debt Service", 400)])
    t = parse_t12(grid(rows))
    assert t.result.metric("NOI (T-12)") == pytest.approx(900 * 12)
    assert t.result.metric("Below-NOI items (T-12)") == pytest.approx(700 * 12)


def test_more_than_12_months_uses_the_last_12():
    months = [f"{m} 2025" for m in ["Jan", "Feb", "Mar"]] + MONTHS
    rows = [["Description"] + months, ["Income"], ["Rental Income"] + [1] * 3 + [10] * 12]
    t = parse_t12(grid(rows))
    assert t.result.metric("Total income (T-12)") == pytest.approx(120)


@pytest.mark.parametrize("label,section,expected", [
    ("Carpet Cleaning", "expense", "turnover"),
    ("Pet Rent", "income", "other_income"),
    ("Payroll Taxes", "expense", "payroll"),
    ("Employee Health Insurance", "expense", "payroll"),
    ("Property Insurance", "expense", "insurance"),
    ("Office Supplies", "expense", "general_admin"),
    ("Replacement Reserves", "expense", "below_line"),
    ("Management Fee", None, None),  # ambiguous without a section: flagged, never guessed
])
def test_classification_edge_cases(label, section, expected):
    assert classify(label, section)[0] == expected


# ---------- output ----------

def test_workbook_has_every_tab_and_traces_numbers():
    report = process(rent_roll=load("larkspur-flats-rent-roll.xlsx"), t12=load("larkspur-flats-t12.xlsx"), as_of=AS_OF)
    wb = load_workbook(io.BytesIO(to_workbook(report)))
    assert wb.sheetnames == ["Summary", "Deal Summary", "Offer Price", "Quick Underwrite", "Pro Forma", "Monthly Cash Flow", "Operating Build", "Unit Mix", "Rent Roll Analytics", "Rent Roll (clean)", "Lease Expirations", "Operating Statement", "T-12 (mapped)", "Reconciliation", "Flags", "Sources", "Model Link"]
    src = wb["Sources"]
    n = len(report.metrics)
    assert all(src.cell(row=r, column=3).value for r in range(2, n + 2))
    # Then the input files, each with a SHA-256 fingerprint of its exact bytes (the files themselves aren't kept).
    assert src.cell(row=n + 3, column=1).value == "Input files"
    import hashlib
    for i, name in enumerate(("larkspur-flats-rent-roll.xlsx", "larkspur-flats-t12.xlsx"), start=1):
        assert src.cell(row=n + 3 + i, column=2).value == name
        assert src.cell(row=n + 3 + i, column=3).value == hashlib.sha256(load(name)[0]).hexdigest()
    # Then every warning threshold in use, each marked "source" (cited lender rule) or "default" (ours, adjustable).
    from oyu.thresholds import THRESHOLDS
    assert src.cell(row=n + 7, column=1).value == "Warning thresholds"
    for i, t in enumerate(THRESHOLDS, start=1):
        assert src.cell(row=n + 7 + i, column=1).value == t.basis
        assert src.cell(row=n + 7 + i, column=2).value.startswith(t.key + " = ")
    assert src.max_row == n + 7 + len(THRESHOLDS)
    mapped = wb["T-12 (mapped)"]
    assert mapped.cell(row=2, column=19).value.startswith("T12!")  # source row ref


def test_web_upload_returns_workbook():
    from fastapi.testclient import TestClient

    from oyu.web import app

    c = TestClient(app)
    assert c.get("/health").json()["ok"] is True
    data, name = load("larkspur-flats-t12.xlsx")
    r = c.post("/process", files={"t12": (name, data)})
    assert r.status_code == 200
    assert r.headers["content-type"].startswith("application/vnd.openxmlformats")
    bad = c.post("/process", files={"t12": ("notes.csv", b"hello,world\n1,2\n")})
    assert bad.status_code == 422


def test_sample_t3_differs_from_t12():
    """Guard the sample itself: if T-3 x 4 equals the T-12, the T-3 test can't catch a wrong-months bug."""
    e = EXPECTED["t12"]
    assert abs(e["noi_t3"] - e["noi"]) > 1000


# ---------- rent roll shapes (Dec 2026 fixes) ----------

@pytest.mark.parametrize("raw,expected", [
    ("Notice-Unrented", "occupied"), ("Notice-Rented", "occupied"), ("Occupied-NTV", "occupied"),
    ("Occupied - Notice", "occupied"), ("Vacant-Rented", "vacant"), ("Vacant-Unrented", "vacant"),
    ("Vacant - Pre-leased", "vacant"), ("Vacant-Leased", "vacant"), ("Unrented", "vacant"),
    ("Admin/Down", "non_revenue"), ("Model", "non_revenue"), ("Current", "occupied"), ("Pending", "unknown"),
])
def test_compound_statuses_first_word_decides(raw, expected):
    from oyu.rentroll import _status

    assert _status(raw) == expected


def test_two_row_merged_header_reads_market_and_lease_rent():
    # "Rent" is a merged group cell over Market and Lease; "Lease" over Start and End.
    g = grid([
        ["Unit", "SqFt", "Status", "Rent", None, "Lease", None],
        [None, None, None, "Market", "Lease", "Start", "End"],
        ["101", 700, "Occupied", 1500, 1450, "01/01/2026", "12/31/2026"],
        ["102", 700, "Vacant", 1500, 0, None, None],
    ])
    rr = parse_rent_roll(g, as_of=date(2026, 11, 30))
    assert rr.result.metric("Market rent, all units (monthly)") == 3000
    assert rr.result.metric("In-place rent, occupied units (monthly)") == 1450
    assert rr.result.metric("Total units") == 2
    assert rr.units[0].lease_end == date(2026, 12, 31)
    assert any("two rows" in f.message for f in rr.result.flags)


def test_group_heading_row_is_not_a_unit():
    g = grid([
        ["Unit", "Status", "Market Rent", "Rent"],
        ["-> Example Property - 1 Example Way", None, None, None],
        ["101", "Current", 1500, 1450],
        ["102", "Notice-Unrented", 1500, 1500],
    ])
    rr = parse_rent_roll(g, as_of=date(2026, 11, 30))
    assert rr.result.metric("Total units") == 2
    assert rr.result.metric("Occupied units") == 2
    assert rr.result.metric("In-place rent, occupied units (monthly)") == 2950
    assert any("heading row" in f.message for f in rr.result.flags)


def test_multi_line_charges_roll_up_per_unit():
    g = grid([
        ["Unit", "Unit", "Resident", "Market", "Charge", "Amount"],
        [None, "Sq Ft", None, "Rent", "Code", None],
        ["101", 700, "t0000001", 1500, "rent", 1450],
        [None, None, None, None, "pet", 35],
        [None, None, None, None, "park", 50],
        ["102", 700, "VACANT", 1500, None, None],
        ["103", 700, "MODEL", 1500, None, None],
        ["104", 900, "t0000002", 1800, "rent", 1800],
        ["Future Residents/Applicants", None, None, None, None, None],
        ["102", 700, "t0000003", 1500, "rent", 1500],
        ["Summary Groups", None, None, None, None, None],
        ["Occupied Units", None, None, None, None, 2],
    ])
    rr = parse_rent_roll(g, as_of=date(2026, 11, 30))
    m = rr.result.metric
    assert m("Total units") == 4
    assert m("Occupied units") == 2
    assert m("Vacant units") == 1
    assert m("Non-revenue units (model/down)") == 1
    assert m("In-place rent, occupied units (monthly)") == 1450 + 1800
    assert rr.units[0].other_charges == 85
    assert [c for c, _, _ in rr.units[0].charges] == ["rent", "pet", "park"]
    assert not [f for f in rr.result.flags if f.severity == "error"]


# ---------- T-12 shapes (Dec 2026 fixes) ----------

M12 = ["Jan 2026", "Feb 2026", "Mar 2026", "Apr 2026", "May 2026", "Jun 2026", "Jul 2026", "Aug 2026", "Sep 2026", "Oct 2026", "Nov 2026", "Dec 2026"]
M24 = ["Jan 2025", "Feb 2025", "Mar 2025", "Apr 2025", "May 2025", "Jun 2025", "Jul 2025", "Aug 2025", "Sep 2025", "Oct 2025", "Nov 2025", "Dec 2025"] + M12


def test_t12_less_heading_flips_positive_losses():
    g = grid([
        ["Account"] + M12 + ["Total"],
        ["Rental Income"],
        ["Gross Potential Rent"] + [1000] * 12 + [12000],
        ["Less: Rental Losses"],
        ["Vacancy Loss"] + [100] * 12 + [1200],
        ["Concessions"] + [-10] * 12 + [-120],  # already negative: left alone
        ["Other Income"],
        ["Late Fees"] + [5] * 12 + [60],
        ["Total Income"] + [895] * 12 + [10740],
        ["Operating Expenses"],
        ["Payroll"] + [300] * 12 + [3600],
        ["Total Operating Expenses"] + [300] * 12 + [3600],
    ])
    t = parse_t12(g)
    assert t.result.metric("Total income (T-12)") == 12000 - 1200 - 120 + 60
    assert t.result.metric("NOI (T-12)") == 12000 - 1200 - 120 + 60 - 3600
    vac = next(i for i in t.items if i.label == "Vacancy Loss")
    assert vac.total == -1200 and vac.category == "vacancy"
    assert not [f for f in t.result.flags if f.severity == "error"]
    assert any("Less:" in f.message for f in t.result.flags)


def test_t12_without_section_headers_uses_total_income_row():
    g = grid([
        ["Account Name"] + M12,
        ["Gross Potential Rent"] + [1000] * 12,
        ["Utility Reimbursement"] + [50] * 12,  # 'utilit' is also an expense keyword
        ["Total Revenue"] + [1050] * 12,
        ["Water/Sewer Utilities"] + [80] * 12,
        ["Total Expenses"] + [80] * 12,
        ["Net Operating Income"] + [970] * 12,
    ])
    t = parse_t12(g)
    cats = {i.label: i.category for i in t.items}
    assert cats == {"Gross Potential Rent": "gpr", "Utility Reimbursement": "other_income", "Water/Sewer Utilities": "utilities"}
    assert t.result.metric("NOI (T-12)") == 970 * 12
    assert any("NOI ties" in f.message for f in t.result.flags)


def test_t12_24_month_total_column_is_ignored():
    g = grid([
        ["Account Name"] + M24 + ["Total"],
        ["Income"],
        ["Gross Potential Rent"] + [900] * 12 + [1000] * 12 + [22800],
        ["Total Income"] + [900] * 12 + [1000] * 12 + [22800],
        ["Expense"],
        ["Payroll"] + [250] * 12 + [300] * 12 + [6600],
        ["Total Operating Expenses"] + [250] * 12 + [300] * 12 + [6600],
    ])
    t = parse_t12(g)
    assert t.result.metric("Total income (T-12)") == 12000
    assert t.result.metric("Total operating expenses (T-12)") == 3600
    assert not [f for f in t.result.flags if f.severity == "error"]
    assert any("isn't used" in f.message for f in t.result.flags)


def test_t12_13_month_file_keeps_a_trailing_12_total():
    g = grid([
        ["Account Name", "Dec 2025"] + M12 + ["12 Mo Total"],
        ["Income"],
        ["Gross Potential Rent", 500] + [1000] * 12 + [12000],
        ["Total Income", 500] + [1000] * 12 + [12000],
    ])
    t = parse_t12(g)
    assert t.result.metric("Total income (T-12)") == 12000
    assert not any("isn't used" in f.message for f in t.result.flags)
    assert any("Total income ties" in f.message for f in t.result.flags)


# ---------- rent roll vs T-12 reconciliation ----------

def test_reconciliation_matches_sample():
    report = process(rent_roll=load("larkspur-flats-rent-roll.xlsx"), t12=load("larkspur-flats-t12.xlsx"), as_of=AS_OF)
    e = EXPECTED["reconciliation"]
    by = {c.name.split(":")[0]: c for c in report.checks}
    assert len(report.checks) == 5
    gpr = [c for c in report.checks if c.name.startswith("Gross potential rent")]
    assert gpr[0].difference == pytest.approx(e["gpr_annual_diff"], abs=1e-9)
    assert gpr[1].difference == pytest.approx(e["gpr_last_month_diff"], abs=1e-9)
    assert by["Vacancy"].rent_roll == pytest.approx(e["vacancy_rent_roll_pct"], abs=1e-9)
    assert by["Vacancy"].t12 == pytest.approx(e["vacancy_t12_pct"], abs=1e-9)
    assert by["Non-revenue units"].rent_roll == pytest.approx(e["non_revenue_rent_roll_pct"], abs=1e-9)
    assert by["Non-revenue units"].t12 == pytest.approx(e["non_revenue_t12_pct"], abs=1e-9)
    net = by["Net rental income"]
    assert net.rent_roll == pytest.approx(e["net_rent_rent_roll"], abs=0.01)
    assert net.t12 == pytest.approx(e["net_rent_t12_last_month"], abs=0.01)
    assert net.difference == pytest.approx(e["net_rent_diff"], abs=1e-9)
    # The sample's last T-12 month runs 5.6% above the rent roll (more than 5%): a CHECK. GPR last month is
    # exactly 5.0% off: passes, but it's past 80% of the 5% tolerance, so it's CLOSE.
    assert net.result == "check"
    assert gpr[1].result == "close"
    assert all(c.result == "ok" for c in report.checks if c not in (net, gpr[1]))
    wb = load_workbook(io.BytesIO(to_workbook(report)))
    assert "Reconciliation" in wb.sheetnames


def test_reconciliation_flags_vacancy_gap():
    # Rent roll: 4 units at 1,000, 2 vacant (50% of market rent). T-12 last month: vacancy loss 400 on GPR 4,000 (10%).
    rr = grid([
        ["Unit", "Status", "Market Rent", "Rent"],
        ["1", "Occupied", 1000, 1000], ["2", "Occupied", 1000, 1000],
        ["3", "Vacant", 1000, 0], ["4", "Vacant", 1000, 0],
    ])
    t = grid([
        ["Account"] + M12,
        ["Income"],
        ["Gross Potential Rent"] + [4000] * 12,
        ["Vacancy Loss"] + [-400] * 12,
        ["Total Income"] + [3600] * 12,
    ])
    from oyu.reconcile import reconcile

    checks, flags = reconcile(parse_rent_roll(rr, as_of=date(2026, 12, 31)), parse_t12(t))
    vac = next(c for c in checks if c.name.startswith("Vacancy"))
    assert vac.rent_roll == pytest.approx(0.5)
    assert vac.t12 == pytest.approx(0.1)
    assert vac.result == "check"
    # 50% vs 10% is 40 points, more than 3x the 5-point tolerance: an error, not just a warning
    assert any("Vacancy loss" in f.message and f.severity == "error" and "3x the tolerance" in f.message for f in flags)
    gpr = [c for c in checks if c.name.startswith("Gross potential rent")]
    assert all(c.result == "ok" for c in gpr)


def test_reconciliation_moderate_gap_stays_a_warning():
    # Rent roll: 4 units at 1,000, 1 vacant (25%). T-12 last month: vacancy 10%. Gap 15 points = exactly 3x the tolerance:
    # a warning (only a gap OVER 3x is an error).
    rr = grid([
        ["Unit", "Status", "Market Rent", "Rent"],
        ["1", "Occupied", 1000, 1000], ["2", "Occupied", 1000, 1000],
        ["3", "Occupied", 1000, 1000], ["4", "Vacant", 1000, 0],
    ])
    t = grid([
        ["Account"] + M12,
        ["Income"],
        ["Gross Potential Rent"] + [4000] * 12,
        ["Vacancy Loss"] + [-400] * 12,
        ["Total Income"] + [3600] * 12,
    ])
    from oyu.reconcile import reconcile

    checks, flags = reconcile(parse_rent_roll(rr, as_of=date(2026, 12, 31)), parse_t12(t))
    vac = next(c for c in checks if c.name.startswith("Vacancy"))
    assert (vac.rent_roll, vac.t12, vac.result) == (pytest.approx(0.25), pytest.approx(0.1), "check")
    vflags = [f for f in flags if "Vacancy loss" in f.message]
    assert vflags and all(f.severity == "warning" for f in vflags)


# ---------- editable chart of accounts ----------

def test_default_mapping_round_trips_through_csv():
    from oyu.coa import DEFAULT_MAPPING, load_mapping

    m = load_mapping(DEFAULT_MAPPING.to_csv())
    assert m.income_rules == [(k, [p for p in pats]) for k, pats in DEFAULT_MAPPING.income_rules]
    assert m.expense_rules == DEFAULT_MAPPING.expense_rules
    assert m.below_line == DEFAULT_MAPPING.below_line
    # Same results on the sample as the built-in rules
    a = process(t12=load("larkspur-flats-t12.xlsx"))
    b = process(t12=load("larkspur-flats-t12.xlsx"), mapping=m)
    assert [i.category for i in a.t12.items] == [i.category for i in b.t12.items]


def test_mapping_file_line_and_account_overrides():
    from oyu.coa import load_mapping

    m = load_mapping("type,match,category\nline,Pest Control,repairs\naccount,5000,general_admin\n", "test.csv")
    report = process(t12=load("larkspur-flats-t12.xlsx"), mapping=m)
    cats = {i.label: (i.category, i.reason) for i in report.t12.items}
    assert cats["Pest Control"][0] == "repairs" and "test.csv" in cats["Pest Control"][1]
    assert cats["Payroll"][0] == "general_admin" and "account 5000" in cats["Payroll"][1]
    assert cats["Landscaping"][0] == "contract_services"  # built-in keywords still apply
    # NOI doesn't change: both moves are expense to expense
    assert report.t12.result.metric("NOI (T-12)") == pytest.approx(EXPECTED["t12"]["noi"], abs=0.01)


def test_mapping_file_keywords_replace_built_ins():
    from oyu.coa import load_mapping

    m = load_mapping("type,match,category\nkeyword,rent,gpr\nkeyword,payroll,payroll\nbelow_line,capital,below_line\n")
    assert m.income_rules == [("gpr", ["rent"])]
    assert m.classify("Landscaping", "expense")[0] == "unmapped_expense"
    assert m.classify("Payroll Taxes", "expense")[0] == "payroll"
    assert m.classify("Capital Expenditures", "expense")[0] == "below_line"


@pytest.mark.parametrize("text,msg", [
    ("a,b,c\n", "first row"),
    ("type,match,category\nfoo,x,gpr\n", "row 2: type"),
    ("type,match,category\nline,x,rent\n", "unknown category 'rent'"),
    ("type,match,category\nline,,gpr\n", "blank"),
])
def test_bad_mapping_file_says_which_row(text, msg):
    from oyu.coa import load_mapping

    with pytest.raises(ValueError, match=msg):
        load_mapping(text)


def test_cli_exports_and_uses_mapping(tmp_path):
    from oyu.cli import main

    out = tmp_path / "mapping.csv"
    assert main(["--export-mapping", str(out)]) == 0
    text = out.read_text()
    assert text.startswith("type,match,category") and "keyword,payroll,payroll" in text
    out.write_text("type,match,category\nline,Pest Control,repairs\n" + text.split("\n", 1)[1])
    wb_path = tmp_path / "u.xlsx"
    assert main(["--t12", str(SAMPLES / "larkspur-flats-t12.xlsx"), "--mapping", str(out), "--out", str(wb_path)]) == 0
    mapped = load_workbook(wb_path)["T-12 (mapped)"]
    row = next(r for r in mapped.iter_rows(values_only=True) if r[0] == "Pest Control")
    assert row[2] == "Repairs & maintenance"


# ---------- web review step ----------

def _odd_t12_csv() -> bytes:
    months = ",".join(M12)
    rows = [f"Account,{months},Total", "Income",
            "Gross Potential Rent," + ",".join(["1000"] * 12) + ",12000",
            "Kiosk Revenue," + ",".join(["10"] * 12) + ",120",
            "Total Income," + ",".join(["1010"] * 12) + ",12120",
            "Expenses",
            "Payroll," + ",".join(["300"] * 12) + ",3600",
            "Total Operating Expenses," + ",".join(["300"] * 12) + ",3600"]
    return ("\n".join(rows) + "\n").encode()


def test_web_review_remap_and_export():
    from fastapi.testclient import TestClient

    from oyu.web import app

    c = TestClient(app)
    files = {"t12": ("t12.csv", _odd_t12_csv(), "text/csv")}
    r = c.post("/api/review", files=files)
    assert r.status_code == 200
    d = r.json()
    kiosk = next(line for line in d["lines"] if line["label"] == "Kiosk Revenue")
    assert kiosk["needs_review"] and kiosk["category"] == "unmapped_income"
    assert not next(line for line in d["lines"] if line["label"] == "Payroll")["needs_review"]
    assert any(f["severity"] == "warning" and "Kiosk Revenue" in f["message"] for f in d["flags"])

    ov = {"overrides": '{"Kiosk Revenue": "other_income"}'}
    d2 = c.post("/api/review", files=files, data=ov).json()
    kiosk2 = next(line for line in d2["lines"] if line["label"] == "Kiosk Revenue")
    assert kiosk2["category"] == "other_income" and not kiosk2["needs_review"]
    assert not any("Kiosk Revenue" in f["message"] for f in d2["flags"])

    wb = load_workbook(io.BytesIO(c.post("/process", files=files, data=ov).content))
    row = next(r for r in wb["T-12 (mapped)"].iter_rows(values_only=True) if r[0] == "Kiosk Revenue")
    assert row[2] == "Other income"

    csv_text = c.post("/api/mapping", data=ov).text
    assert csv_text.startswith("type,match,category") and "line,kiosk revenue,other_income" in csv_text
    # The downloaded mapping file maps the line on the next upload, with no overrides
    d3 = c.post("/api/review", files={**files, "mapping": ("m.csv", csv_text.encode(), "text/csv")}).json()
    assert next(line for line in d3["lines"] if line["label"] == "Kiosk Revenue")["category"] == "other_income"


def test_web_review_rejects_bad_override():
    from fastapi.testclient import TestClient

    from oyu.web import app

    r = TestClient(app).post("/api/review", files={"t12": ("t12.csv", _odd_t12_csv(), "text/csv")}, data={"overrides": '{"Payroll": "nonsense"}'})
    assert r.status_code == 422 and "Unknown category" in r.json()["detail"]


# ---------- sample deal name ----------

def test_sample_deal_is_larkspur_flats():
    # The sample was renamed from "Maple Court", which the tieout repo also uses for its sample.
    names = sorted(p.name for p in SAMPLES.iterdir() if p.suffix in {".xlsx", ".csv"})
    assert names == ["larkspur-flats-rent-roll.xlsx", "larkspur-flats-t12.csv", "larkspur-flats-t12.xlsx"]
    for name in ("larkspur-flats-rent-roll.xlsx", "larkspur-flats-t12.xlsx"):
        ws = load_workbook(SAMPLES / name).active
        assert ws["A1"].value == "Larkspur Flats (sample data)"


@pytest.mark.parametrize("severities, expected", [
    ([], "0 errors, 0 warnings"),
    (["warning"], "0 errors, 1 warning"),
    (["error", "warning", "warning", "info"], "1 error, 2 warnings"),
    (["error", "error"], "2 errors, 0 warnings"),
])
def test_flag_summary_wording(severities, expected):
    from oyu.model import Flag
    from oyu.pipeline import Report
    r = Report(rent_roll=None, t12=None, flags=[Flag(s, "t12", "x") for s in severities], metrics=[])
    assert r.flag_summary == expected


def test_cli_says_one_warning_on_the_sample(tmp_path, capsys):
    # README promises "0 errors, 1 warning" on the sample: the designed 5.6% net rent gap.
    from oyu.cli import main
    out = tmp_path / "u.xlsx"
    assert main([str(SAMPLES / "larkspur-flats-rent-roll.xlsx"), str(SAMPLES / "larkspur-flats-t12.xlsx"), "--out", str(out)]) == 0
    assert "(0 errors, 1 warning)" in capsys.readouterr().out


def test_count_words_singular_and_plural():
    from oyu.pipeline import count_words
    assert count_words(1, 0) == "1 error, 0 warnings"
    assert count_words(2, 1) == "2 errors, 1 warning"
