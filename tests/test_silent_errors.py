"""Cases from the Dec 8, 2026 product audit where the tool gave a wrong number with no flag.

Every expected number is worked out by hand from the small synthetic files built here (or from
samples/expected.json), never from running the parser."""

from __future__ import annotations

import io
import json
from datetime import date
from pathlib import Path

import pytest
from openpyxl import load_workbook

from oyu.coa import DEFAULT_MAPPING, load_mapping
from oyu.pipeline import process, to_workbook
from oyu.readers import Cell, _normalize, read_path_sheets
from oyu.rentroll import _status, find_as_of, parse_rent_roll, pick_sheet
from oyu.t12 import parse_t12
from oyu.web import review_payload

SAMPLES = Path(__file__).resolve().parent.parent / "samples"
EXPECTED = json.loads((SAMPLES / "expected.json").read_text())
MONTHS = [f"{m} 2026" for m in "Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec".split()]


def grid(rows: list[list]) -> list[list[Cell]]:
    return [[Cell(_normalize(v), f"Test!{chr(65 + c)}{r + 1}") for c, v in enumerate(row)] for r, row in enumerate(rows)]


def t12_rows(headers: list[str], lines: list[tuple[str, list[float]]]) -> list[list]:
    """A T-12 with an Income and an Expenses section; lines are (label, 12 values in the header's order)."""
    rows: list[list] = [["Line item"] + headers]
    for label, vals in lines:
        rows.append([label] + (vals if vals else [None] * len(headers)))
    return rows


# ---------- A1: months printed newest first ----------

def _reversed_t12(headers: list[str]) -> list[list]:
    # Built in Jan..Dec order, then reversed so the file prints Dec first.
    repairs = [1000.0] * 11 + [4000.0]  # December spike
    lines = [
        ("Income", []),
        ("Gross Potential Rent", [10000.0] * 12),
        ("Vacancy Loss", [-500.0] * 12),
        ("Expenses", []),
        ("Repairs & Maintenance", repairs),
        ("Real Estate Taxes", [2000.0] * 12),
    ]
    return t12_rows(headers[::-1], [(lab, v[::-1]) for lab, v in lines])


@pytest.mark.parametrize("headers", [MONTHS, [m[:3] for m in MONTHS]], ids=["with-years", "no-years"])
def test_newest_first_months_are_read_oldest_to_newest(headers):
    t = parse_t12(grid(_reversed_t12(headers)))
    # T-12 expenses: repairs 11 x 1,000 + 4,000 = 15,000; taxes 12 x 2,000 = 24,000 -> 39,000.
    assert t.result.metric("Total operating expenses (T-12)") == 39000.0
    # T-3 = Oct, Nov, Dec: repairs 1,000 + 1,000 + 4,000 = 6,000; taxes 6,000 -> 12,000 x 4 = 48,000.
    assert t.result.metric("Total operating expenses (T-3 annualized)") == 48000.0
    # Income is flat: 9,500 a month -> 114,000 either way.
    assert t.result.metric("Total income (T-3 annualized)") == 114000.0
    assert t.month_labels[0] == headers[0] and t.month_labels[-1] == headers[-1]
    assert any("newest month first" in f.message for f in t.result.flags)


def test_oldest_first_months_get_no_order_note():
    lines = [("Income", []), ("Gross Potential Rent", [10000.0] * 12), ("Expenses", []), ("Repairs", [1000.0] * 12)]
    t = parse_t12(grid(t12_rows(MONTHS, lines)))
    assert not any("month columns run" in f.message for f in t.result.flags)


# ---------- A2: statuses that deny occupancy ----------

@pytest.mark.parametrize("raw,expected", [
    ("Not Occupied", "vacant"), ("Non-Occupied", "vacant"), ("Not Leased", "vacant"), ("Pre-Leased", "vacant"),
    ("Preleased", "vacant"), ("Occupied", "occupied"), ("Notice-Unrented", "occupied"), ("Notice Not Rented", "occupied"),
    ("Vacant-Rented", "vacant"), ("Non Revenue", "non_revenue"), ("Unoccupied", "vacant"),
])
def test_status_words(raw, expected):
    assert _status(raw) == expected


def test_not_occupied_and_preleased_units_are_not_counted_occupied():
    rows = [["Unit", "Unit Type", "Sq Ft", "Status", "Market Rent", "Lease Rent"]]
    for unit, status, rent in [("101", "Occupied", 1450), ("102", "Not Occupied", None), ("103", "Pre-Leased", None),
                               ("104", "Occupied", 1450), ("105", "Vacant", None)]:
        rows.append([unit, "1x1", 700, status, 1500, rent])
    rr = parse_rent_roll(grid(rows), as_of=date(2026, 11, 30))
    # Two of the five units have someone living in them.
    assert rr.result.metric("Occupied units") == 2
    assert rr.result.metric("Vacant units") == 3
    assert rr.result.metric("Physical occupancy") == pytest.approx(2 / 5)


# ---------- A3 and A4: line items that went to the wrong place ----------

@pytest.mark.parametrize("label,section,expected", [
    ("Reserved Parking", "income", "other_income"),
    ("Reserved Parking Income", "income", "other_income"),
    ("Replacement Reserves", "expense", "below_line"),
    ("Reserves", "expense", "below_line"),
    ("Property Management Salaries", "expense", "payroll"),
    ("Management Fee", "expense", "management_fee"),
    ("Sales Tax", "expense", "general_admin"),
    ("Franchise Tax", "expense", "general_admin"),
    ("Real Estate Taxes", "expense", "taxes"),
    ("Payroll Taxes", "expense", "payroll"),
    ("Water Heater Replacement", "expense", "repairs"),
    ("Security Deposit Interest", "expense", "unmapped_expense"),
    ("Security Patrol", "expense", "contract_services"),
    ("Vehicle Gas & Mileage", "expense", "general_admin"),
    ("Gas", "expense", "utilities"),
    ("Common Area Cleaning", "expense", "contract_services"),
    ("Carpet Cleaning", "expense", "turnover"),
    ("Rental Revenue", "income", "gpr"),
    ("Housing Assistance Payments", "income", "gpr"),
    ("Section 8 Rent", "income", "gpr"),
])
def test_mapping_false_friends(label, section, expected):
    assert DEFAULT_MAPPING.classify(label, section)[0] == expected


def test_reserved_parking_stays_in_noi_with_a_user_mapping_file():
    m = load_mapping("type,match,category\nbelow_line,reserve,below_line\nkeyword,parking,other_income\n")
    assert m.classify("Reserved Parking", "income")[0] == "other_income"
    assert m.classify("Replacement Reserve", "expense")[0] == "below_line"


# ---------- A5: the rent roll's own as-of date ----------

def test_sample_rent_roll_as_of_date_is_read_from_the_file():
    report = process(rent_roll=((SAMPLES / "larkspur-flats-rent-roll.xlsx").read_bytes(), "larkspur-flats-rent-roll.xlsx"))
    rr = report.rent_roll
    assert rr.as_of == date.fromisoformat(EXPECTED["as_of"])  # "Rent Roll as of 11/30/2026", row 2
    assert (rr.expirations[0]["Period"], rr.expirations[0]["Leases"]) == ("Expired / month-to-month", EXPECTED["rent_roll"]["expired_mtm"])
    assert rr.expirations[1]["Period"] == "2026-11"
    ws = load_workbook(io.BytesIO(to_workbook(report)))["Summary"]
    assert ws["A6"].value == "Rent roll as of" and ws["B6"].value.date().isoformat() == "2026-11-30"
    assert review_payload(report)["summary"][0] == {"name": "Rent roll as of", "value": None, "text": "2026-11-30"}


def test_entered_date_wins_but_a_different_printed_date_is_flagged():
    g = pick_sheet(read_path_sheets(SAMPLES / "larkspur-flats-rent-roll.xlsx"))
    rr = parse_rent_roll(g, as_of=date(2026, 12, 31))
    assert rr.as_of == date(2026, 12, 31)
    assert any(f.severity == "warning" and "2026-11-30" in f.message for f in rr.result.flags)


def test_no_date_anywhere_warns_that_today_is_used():
    rows = [["Unit", "Status", "Market Rent", "Lease Rent", "Lease To"], ["101", "Occupied", 1500, 1450, "1/31/2027"]]
    rr = parse_rent_roll(grid(rows))
    assert rr.as_of == date.today()
    assert any(f.severity == "warning" and "No 'as of' date" in f.message for f in rr.result.flags)


@pytest.mark.parametrize("title_rows", [
    [["Rent Roll as of 11/30/2026"]],
    [["As Of = 11/30/2026"]],
    [["As of Date: November 30, 2026"]],
    [["Rent Roll - November 30, 2026"]],
    [["As of:", "11/30/2026"]],
    [["As of"], [date(2026, 11, 30)]],
])
def test_as_of_title_styles(title_rows):
    g = grid(title_rows + [["Unit", "Status", "Market Rent"]])
    assert find_as_of(g, len(title_rows))[0] == date(2026, 11, 30)


# ---------- A6: T-3 on lines paid in lumps ----------

def test_lumpy_line_is_flagged_for_t3():
    lines = [
        ("Income", []),
        ("Gross Potential Rent", [10000.0] * 12),
        ("Expenses", []),
        ("Repairs", [1000.0] * 12),
        ("Property Insurance", [0.0] * 11 + [12000.0]),  # paid once, in December
    ]
    t = parse_t12(grid(t12_rows(MONTHS, lines)))
    # Insurance: T-12 12,000; last 3 months x 4 = 48,000.
    msgs = [f.message for f in t.result.flags if f.severity == "warning"]
    assert any("'Property Insurance'" in m and "48,000" in m and "12,000" in m for m in msgs)
    assert not any("'Repairs'" in m for m in msgs)
