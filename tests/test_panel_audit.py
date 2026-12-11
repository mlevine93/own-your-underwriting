"""Fixes and additions from the Dec 2026 expert panel audit (/mnt/project-files/audit/expert-panel-audit-2026-12-11.md).

Every file here is made up in the test. Expected numbers are worked out by hand from the rows written below
(shown in the comments), never by running the parser."""

from __future__ import annotations

import io
import json
from datetime import date
from pathlib import Path

import pytest
from openpyxl import load_workbook

from oyu.cli import main as cli
from oyu.pipeline import process, to_workbook
from oyu.rentroll import RECENT

ROOT = Path(__file__).resolve().parent.parent
SAMPLES = ROOT / "samples"
EXPECTED = json.loads((SAMPLES / "expected.json").read_text())
M = ["Jan 2026", "Feb 2026", "Mar 2026", "Apr 2026", "May 2026", "Jun 2026", "Jul 2026", "Aug 2026", "Sep 2026", "Oct 2026", "Nov 2026", "Dec 2026"]


def csv(rows: list[list]) -> bytes:
    return "\n".join(",".join("" if c is None else str(c) for c in r) for r in rows).encode()


def larkspur():
    return process(rent_roll=((SAMPLES / "larkspur-flats-rent-roll.xlsx").read_bytes(), "larkspur-flats-rent-roll.xlsx"),
                   t12=((SAMPLES / "larkspur-flats-t12.xlsx").read_bytes(), "larkspur-flats-t12.xlsx"))


# ---------- T-12 shapes ----------

def test_lines_printed_under_noi_stay_below_noi_without_a_header():
    # Income 10,000/mo, repairs 2,000/mo, NOI 8,000/mo (96,000). Under the NOI row, no section header:
    # a roof repair (5,000 in Dec), a loan payment (1,000/mo) and a Net Cash Flow subtotal.
    rows = [["Account"] + M + ["Total"], ["Income"], ["Rental Income"] + [10000] * 12 + [120000],
            ["Total Income"] + [10000] * 12 + [120000], ["Expenses"], ["Repairs"] + [2000] * 12 + [24000],
            ["Total Operating Expenses"] + [2000] * 12 + [24000], ["Net Operating Income"] + [8000] * 12 + [96000],
            ["Roof Repair"] + [0] * 11 + [5000, 5000], ["Loan Payment"] + [1000] * 12 + [12000], ["Net Cash Flow"] + [7000] * 11 + [2000, 79000]]
    r = process(t12=(csv(rows), "t12.csv"))
    assert r.t12.result.metric("NOI (T-12)") == 96000
    assert r.t12.result.metric("Total operating expenses (T-12)") == 24000
    assert r.t12.result.metric("Below-NOI items (T-12)") == 17000  # 5,000 roof + 12,000 loan
    cats = {i.label: i.category for i in r.t12.items}
    assert cats == {"Rental Income": "gpr", "Repairs": "repairs", "Roof Repair": "below_line", "Loan Payment": "below_line"}
    assert not r.errors


def test_actual_vs_budget_columns_read_the_actuals():
    # Actual 10,000 rent and 2,000 repairs every month; budget columns say 11,000 and 1,500 and are left out.
    hdr = ["Account"]
    for m in M:
        hdr += [f"{m} Actual", f"{m} Budget", f"{m} Var"]
    rows = [hdr, ["Income"], ["Rental Income"] + [10000, 11000, -1000] * 12, ["Expenses"], ["Repairs"] + [2000, 1500, 500] * 12]
    r = process(t12=(csv(rows), "t12.csv"))
    assert r.t12.result.metric("Total income (T-12)") == 120000
    assert r.t12.result.metric("NOI (T-12)") == 96000
    assert r.t12.month_labels[0] == "Jan 2026 Actual"
    assert any("left out 24 budget/variance column(s)" in f.message for f in r.flags)


def test_a_two_month_statement_says_why_it_isnt_read():
    # 3 to 11 months are read as a labeled partial statement (tests/test_partial_t12.py); 1-2 months are refused.
    rows = [["Account"] + M[:2] + ["Total"], ["Rental Income"] + [10000] * 2 + [20000]]
    with pytest.raises(ValueError, match="Found only 2 month column"):
        process(t12=(csv(rows), "t12.csv"))


# ---------- rent roll shapes and metrics ----------

AS_OF = date(2026, 11, 30)
RR = [
    ["Rent Roll as of 11/30/2026"],
    ["Bldg", "Unit", "Floorplan", "SqFt", "Market Rent", "Lease Rent", "Status", "Lease Start", "Lease End", "Balance"],
    [1, 101, "1x1", 700, 1500, 1450, "Occupied", "2026-10-01", "2027-09-30", 0],
    [1, 102, "1x1", 700, 1500, 1400, "Notice-Unrented", "2025-01-01", "2026-12-31", 250],
    [1, 103, "1x1", 700, 1500, 1500, "Notice-Rented", "2026-09-15", "2026-12-15", 0],
    [2, 101, "1x1", 700, 1500, None, "Vacant-Rented", None, None, 0],
    [2, 102, "2x2", 1000, 1900, 1850, "Eviction", "2025-06-01", "2026-05-31", 3200],
    [2, 103, "2x2", 1000, 1900, None, "Vacant-Unrented", None, None, 0],
    [2, 104, "2x2", 1000, 1900, 1900, "Occupied", "2024-01-01", "MTM", -100],
]


def rr_report():
    return process(rent_roll=(csv(RR), "rr.csv"))


def test_units_numbered_per_building_are_all_counted():
    r = rr_report()
    assert [u.unit for u in r.rent_roll.units] == ["1-101", "1-102", "1-103", "2-101", "2-102", "2-103", "2-104"]
    assert not r.errors  # before: 101, 102, 103 counted once and the rest dropped as duplicates


def test_leasing_metrics_by_hand():
    m = rr_report().rent_roll.result.metric
    # Occupied: 1-101, 1-102, 1-103, 2-102, 2-104 = 5. Vacant: 2-101, 2-103 = 2. Total 7.
    assert m("Occupied units") == 5 and m("Vacant units") == 2
    assert m("Units on notice, not re-leased") == 1  # 1-102
    assert m("Units on notice, re-leased") == 1  # 1-103
    assert m("Vacant units, pre-leased") == 1  # 2-101
    assert m("Units in eviction") == 1  # 2-102
    assert m("Leased %") == pytest.approx((5 - 1 + 1) / 7)
    assert m("Exposure %") == pytest.approx((2 - 1 + 1) / 7)
    assert m("Month-to-month leases") == 1  # 2-104
    assert m("Leases past their end date (holdover)") == 1  # 2-102 ended 2026-05-31
    assert m("Average market rent per sq ft") == pytest.approx((1500 * 4 + 1900 * 3) / (700 * 4 + 1000 * 3))
    assert m("Average in-place rent per sq ft (occupied)") == pytest.approx((1450 + 1400 + 1500 + 1850 + 1900) / (700 * 3 + 1000 * 2))
    # Leases starting after 2026-09-01: 1-101 (1,450) and 1-103 (1,500).
    assert m(RECENT["count"]) == 2
    assert m(RECENT["avg"]) == pytest.approx(1475)
    assert m(RECENT["vs_market"]) == pytest.approx(2950 / 3000 - 1)
    assert m(RECENT["vs_others"]) == pytest.approx(1475 / ((1400 + 1850 + 1900) / 3) - 1)
    assert m("Units with a balance owed") == 2 and m("Balances owed (total)") == 3450
    assert m("Prepaid / credit balances (total)") == -100
    assert m("Units owing more than one month's rent") == 1  # 2-102 owes 3,200 on 1,850 rent


def test_eviction_is_a_warning():
    r = rr_report()
    assert any(f.severity == "warning" and "in eviction: 2-102" in f.message for f in r.flags)


def test_no_notice_words_means_no_leased_pct():
    rows = [["Unit", "Market Rent", "Rent", "Status"], ["1", 1000, 1000, "Occupied"], ["2", 1000, None, "Vacant"]]
    r = process(rent_roll=(csv(rows), "rr.csv"))
    names = [mm.name for _, mm in r.metrics]
    assert "Leased %" not in names and "Exposure %" not in names
    assert any("box score" in f.message for f in r.flags)


def test_larkspur_notice_units_and_rent_per_sqft():
    m = larkspur().rent_roll.result.metric
    e = EXPECTED["rent_roll"]
    assert m("Units on notice, not re-leased") == e["on_notice"]
    assert m("Leased %") == pytest.approx((e["occupied"] - e["on_notice"]) / e["total_units"])
    assert m("Average market rent per sq ft") == pytest.approx(e["market_rent_per_sqft"])


def test_windows_csv_text_is_not_garbled():
    data = "Unit,Floorplan,Market Rent,Rent,Status\n101,Studio – A,1000,1000,Occupied\n102,Studio – A,1000,950,Occupied\n".encode("cp1252")
    r = process(rent_roll=(data, "rr.csv"))
    assert r.rent_roll.units[0].floorplan == "Studio – A"


# ---------- command line ----------

def test_cli_takes_plain_file_names_and_prints_plain_errors(tmp_path, capsys):
    out = tmp_path / "u.xlsx"
    assert cli([str(SAMPLES / "larkspur-flats-rent-roll.xlsx"), str(SAMPLES / "larkspur-flats-t12.xlsx"), "--out", str(out)]) == 0
    assert out.exists()
    assert cli([str(tmp_path / "missing-rent-roll.csv")]) == 2
    err = capsys.readouterr().err
    assert err.startswith("oyu: ") and "Traceback" not in err


# ---------- workbook ----------

def test_operating_statement_has_net_rental_income():
    wb = load_workbook(io.BytesIO(to_workbook(larkspur())), data_only=True)
    ws = wb["Operating Statement"]
    row = next(r for r in ws.iter_rows(min_row=6) if r[0].value == "Net rental income")
    c = EXPECTED["t12"]["categories"]
    nri = c["gpr"] + c["loss_to_lease"] + c["vacancy"] + c["concessions"] + c["bad_debt"] + c["non_revenue_units"]
    assert row[14].value == pytest.approx(nri)  # T-12 column
    total = next(r for r in ws.iter_rows(min_row=6) if r[0].value == "Total income")
    assert total[14].value == pytest.approx(EXPECTED["t12"]["total_income"])  # not double counted with the subtotal


def test_new_summary_metrics_are_formulas():
    data = to_workbook(rr_report())
    ws = load_workbook(io.BytesIO(data))["Summary"]
    f = {r[1].value: r[2].value for r in ws.iter_rows(min_row=12) if r[1].value}
    for name in ("Leased %", "Exposure %", "Units in eviction", "Month-to-month leases", "Leases past their end date (holdover)",
                 "Average market rent per sq ft", RECENT["count"], RECENT["vs_others"], "Balances owed (total)"):
        assert str(f[name]).startswith("="), name


try:
    from test_workbook import needs_lo, recalculated
except ImportError:  # pragma: no cover
    from tests.test_workbook import needs_lo, recalculated


@needs_lo
def test_new_formulas_recalculate_to_the_hand_numbers():
    rep = rr_report()
    wb = recalculated(to_workbook(rep, cached_values=False))
    got = {r[1].value: r[2].value for r in wb["Summary"].iter_rows(min_row=12) if r[1].value}
    assert got["Leased %"] == pytest.approx(5 / 7)
    assert got["Exposure %"] == pytest.approx(2 / 7)
    assert got["Leases past their end date (holdover)"] == 1
    assert got[RECENT["count"]] == 2
    assert got[RECENT["vs_others"]] == pytest.approx(1475 / ((1400 + 1850 + 1900) / 3) - 1)
    assert got["Units owing more than one month's rent"] == 1
    for _, mm in rep.metrics:  # and every other metric on the Summary lands on what the parser computed
        if isinstance(mm.value, (int, float)):
            assert got[mm.name] == pytest.approx(mm.value), mm.name


@needs_lo
def test_quick_underwrite_with_inputs():
    from openpyxl import load_workbook as lw

    wb = lw(io.BytesIO(to_workbook(larkspur(), cached_values=False)))
    ws = wb["Quick Underwrite"]
    price, loan, rate, amort, fee, taxes, ins, reserve = 10_000_000, 6_500_000, 0.06, 30, 0.03, 150_000, 45_000, 300
    for r, v in zip(range(6, 14), (price, loan, rate, amort, fee, taxes, ins, reserve)):
        ws.cell(row=r, column=2, value=v)
    buf = io.BytesIO()
    wb.save(buf)
    out = recalculated(buf.getvalue())["Quick Underwrite"]
    t, c = EXPECTED["t12"], EXPECTED["t12"]["categories"]
    opex = t["total_expenses"] + (fee * t["total_income"] - c["management_fee"]) + (taxes - c["taxes"]) + (ins - c["insurance"])
    noi = t["total_income"] - opex
    ncf = noi - reserve * EXPECTED["rent_roll"]["total_units"]
    i = rate / 12
    debt = loan * i / (1 - (1 + i) ** -(amort * 12)) * 12
    col = {out.cell(row=r, column=1).value: out.cell(row=r, column=2).value for r in range(17, 36)}
    assert col["Underwritten NOI"] == pytest.approx(noi, abs=0.01)
    assert col["Net cash flow before debt service"] == pytest.approx(ncf, abs=0.01)
    assert col["Cap rate on price"] == pytest.approx(noi / price)
    assert col["Debt yield"] == pytest.approx(noi / loan)
    assert col["Annual debt service"] == pytest.approx(debt, abs=0.01)
    assert col["DSCR (net cash flow / debt service)"] == pytest.approx(ncf / debt)
    assert col["Price per unit"] == pytest.approx(price / EXPECTED["rent_roll"]["total_units"])


def test_quick_underwrite_assumes_nothing_when_blank():
    ws = load_workbook(io.BytesIO(to_workbook(larkspur())), data_only=True)["Quick Underwrite"]
    assert all(ws.cell(row=r, column=2).value is None for r in range(6, 14))  # every input blank
    col = {ws.cell(row=r, column=1).value: ws.cell(row=r, column=2).value for r in range(17, 36)}
    assert col["Underwritten NOI"] == pytest.approx(EXPECTED["t12"]["noi"])
    assert col["Cap rate on price"] in ("", None)


# ---------- review screen ----------

def test_review_screen_shows_passed_checks():
    from fastapi.testclient import TestClient

    from oyu.web import app

    files = {"rent_roll": ("rr.xlsx", (SAMPLES / "larkspur-flats-rent-roll.xlsx").read_bytes()),
             "t12": ("t12.xlsx", (SAMPLES / "larkspur-flats-t12.xlsx").read_bytes())}
    d = TestClient(app).post("/api/review", files=files).json()
    names = {c["name"]: c["result"] for c in d["checks"]}
    assert names["T-12: NOI"] == "OK"
    assert names["T-12: Total income"] == "OK"
    assert any(n.startswith("Net rental income") and r == "CHECK" for n, r in names.items())
    assert not any("oyu --export-mapping" in f["message"] for f in d["flags"])
