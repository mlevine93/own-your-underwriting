"""Wrenfield Commons: the full made-up deal package in samples/wrenfield-commons (scripts/make_deal_package.py).

216 units, rent roll with one row per charge, owner's 12-month statement, A/R aging, broker OM, printed PDFs and
scanned copies. Expected values come from expected.json, which the generator writes from its own data.

Also covers the reader fixes this package exposed:
  - PDF: a data row that reads the same as a row on page 1 ("rubs 78.00") was dropped as a repeated header;
  - rent roll: an "As Of = 11/30/2026" title right above the header was merged into a two-row header;
  - rent roll: an A/R aging report uploaded as the rent roll now gets an error instead of a made-up unit count;
  - T-12: model/office units, washer/dryer rental, bulk internet, internet listing services, resident retention
    and "Electric - Common Area" now map;
  - OM: "Units Renovated to Date 62" isn't the unit count, and a "Per Unit" column's numbers no longer overwrite
    the Year 1 Pro Forma column.
"""

from __future__ import annotations

import json
from datetime import date
from pathlib import Path

import pytest
from openpyxl import load_workbook

from oyu.coa import classify
from oyu.om import read_om
from oyu.pdf import PdfError
from oyu.pipeline import process
from oyu.readers import read_path
from oyu.rentroll import parse_rent_roll
from oyu.t12 import parse_t12

D = Path(__file__).resolve().parent.parent / "samples" / "wrenfield-commons"
E = json.loads((D / "expected.json").read_text())
AS_OF = date.fromisoformat(E["as_of"])
RR, T, OM, AR = E["rent_roll"], E["t12"], E["om"], E["ar_aging"]


def f(name: str) -> Path:
    return D / f"wrenfield-commons-{name}"


def b(name: str) -> tuple[bytes, str]:
    return f(name).read_bytes(), f"wrenfield-commons-{name}"


@pytest.mark.parametrize("ext", ["xlsx", "pdf"])
def test_rent_roll(ext):
    rr = parse_rent_roll(read_path(f(f"rent-roll.{ext}")), as_of=AS_OF)
    r = rr.result
    assert r.metric("Total units") == RR["total_units"]
    assert r.metric("Occupied units") == RR["occupied"]
    assert r.metric("Vacant units") == RR["vacant"]
    assert r.metric("Non-revenue units (model/down)") == RR["non_revenue"]
    assert r.metric("Market rent, all units (monthly)") == pytest.approx(RR["market_rent_monthly"], abs=0.01)
    assert r.metric("In-place rent, occupied units (monthly)") == pytest.approx(RR["inplace_rent_occupied"], abs=0.01)
    # No rent column here (rent is a charge code), so the Sources basis names the charge column, never "None" (QA pass, Dec 16).
    basis = next(m.basis for m in r.metrics if m.name == "In-place rent, occupied units (monthly)")
    assert "None" not in basis and "rent charges" in basis
    assert r.metric("Total rentable sq ft") == pytest.approx(RR["total_sqft"])
    assert r.metric("Units with a concession (occupied)") == RR["concession_units"]
    assert r.metric("Concessions, occupied units (monthly)") == pytest.approx(RR["concessions_monthly"], abs=0.01)
    assert r.metric("Other monthly charges, occupied units") == pytest.approx(RR["other_charges_occupied"], abs=0.01)
    assert r.metric("Balances owed (total)") == pytest.approx(RR["balance_owed"], abs=0.01)
    assert r.metric("Prepaid / credit balances (total)") == pytest.approx(RR["balance_prepaid"], abs=0.01)
    assert r.metric("Units on notice, not re-leased") + r.metric("Units on notice, re-leased") == RR["notice"]
    assert r.metric("Vacant units, pre-leased") == RR["vacant_leased"]
    assert r.metric("Leases past their end date (holdover)") + r.metric("Month-to-month leases") == RR["leases_past_end"]
    assert sum(u.finish == "Renovated" for u in rr.units) == RR["renovated_units"]
    assert not [x for x in r.flags if x.severity == "error"]
    assert any(f"{RR['future_residents_rows']} future resident" in x.message for x in r.flags)


def test_pdf_rent_roll_reads_its_own_as_of_date():
    """The centered 'As Of = 11/30/2026' title sits right above the header; it's the date, not half of the header."""
    r = parse_rent_roll(read_path(f("rent-roll.pdf"))).result
    assert not any("No 'as of' date" in x.message for x in r.flags)
    assert not any("Header spans two rows" in x.message for x in r.flags)
    assert r.metric("Leases past their end date (holdover)") + r.metric("Month-to-month leases") == RR["leases_past_end"]


def test_pdf_keeps_charge_rows_that_repeat_page_one():
    """'rubs 78.00' near the top of page 2 reads exactly like a row on page 1. It's data, not a repeated header."""
    grid = read_path(f("rent-roll.pdf"))
    rows = [[c.text for c in row if c.text] for row in grid]
    on_later_pages = [r for row, r in zip(grid, rows) if r[:1] == ["rubs"] and row[0].ref.split("!")[0].split(" p")[-1] != "1"]
    assert len(on_later_pages) > 100


@pytest.mark.parametrize("ext", ["xlsx", "pdf"])
def test_t12(ext):
    t = parse_t12(read_path(f(f"t12.{ext}")))
    r = t.result
    assert r.metric("Total income (T-12)") == pytest.approx(T["total_income"], abs=0.01)
    assert r.metric("Total operating expenses (T-12)") == pytest.approx(T["total_expenses"], abs=0.01)
    assert r.metric("NOI (T-12)") == pytest.approx(T["noi"], abs=0.01)
    assert r.metric("NOI (T-3 annualized)") == pytest.approx(T["noi_t3_annualized"], abs=0.01)
    assert r.metric("Below-NOI items (T-12)") == pytest.approx(T["below_line"], abs=0.01)
    assert {i.label: i.category for i in t.items} == T["lines"]
    msgs = " ".join(x.message for x in r.flags)
    for one_time in ("Insurance Claim Proceeds", "Storm Damage Repairs"):
        assert f"'{one_time}': last 3 months x 4 = 0" in msgs
    assert "'Insurance Claim Proceeds' didn't match any rule" in msgs
    assert not [x for x in r.flags if x.severity == "error"]


def test_package_reconciles_and_broker_gaps_are_flagged():
    rep = process(rent_roll=b("rent-roll.xlsx"), t12=b("t12.xlsx"), om=b("om.pdf"))
    assert not rep.errors
    assert {c.result for c in rep.checks} <= {"ok", "close"}
    gpr_month = next(c for c in rep.checks if c.name.startswith("Gross potential rent: Nov 2026"))
    assert gpr_month.t12 == pytest.approx(T["gpr_last_month"]) == pytest.approx(RR["market_rent_monthly"])
    msgs = [x.message for x in rep.flags]
    gap = OM["broker_vs_actual"]["noi_gap"]
    assert any("T-12 Adjusted NOI" in m and f"{gap:+,.0f}" in m for m in msgs)
    assert any(f"{OM['facts']['occupancy']:.1%} occupancy" in m and "92.6% physical occupancy" in m for m in msgs)
    assert not any("different values for units" in m for m in msgs)


def test_om_facts_and_columns():
    om = read_om(*b("om.pdf"))
    assert om.pages == OM["pages"]
    assert {k: v.value for k, v in om.facts.items()} == pytest.approx(OM["facts"])
    assert om.columns == ["T-12 Adjusted", "Year 1 Pro Forma"]  # the Per Unit column is skipped, not read as pro forma
    for key, want in OM["t12_adjusted"].items():
        assert om.lines[key].values["T-12 Adjusted"][0] == pytest.approx(want, abs=1)
    for key, want in OM["year1_pro_forma"].items():
        assert om.lines[key].values["Year 1 Pro Forma"][0] == pytest.approx(want, abs=1)
    assert not [x for x in om.flags if x.severity != "info"]


@pytest.mark.parametrize("ext", ["xlsx", "pdf"])
def test_ar_aging_in_the_rent_roll_slot_is_an_error(ext):
    rep = process(rent_roll=b(f"ar-aging.{ext}"))
    assert any("receivables / delinquency report" in x.message for x in rep.errors)


def test_ar_aging_ties_to_the_rent_roll():
    """The A/R file itself: each current resident's net balance is that unit's rent roll balance (fixture integrity)."""
    ws = load_workbook(f("ar-aging.xlsx"), data_only=True).active
    rows = list(ws.iter_rows(values_only=True))
    cur = next(i for i, r in enumerate(rows) if r[4] == "Total Current")
    unit_totals = [r for r in rows[:cur] if isinstance(r[4], str) and r[4].startswith("Total ") and r[4] != "Total Current"]
    assert len(unit_totals) == AR["residents_current_with_balance"]
    assert sum(r[11] for r in unit_totals) == pytest.approx(AR["current_net_balance"], abs=0.01)
    assert AR["current_net_balance"] == pytest.approx(RR["balance_owed"] + RR["balance_prepaid"], abs=0.01)
    grand = next(r for r in rows if r[4] == "Grand Total")
    assert list(grand[6:10]) == pytest.approx(AR["buckets_all"], abs=0.01)
    assert grand[11] == pytest.approx(AR["grand_total_net"], abs=0.01)


@pytest.mark.parametrize("name", ["rent-roll-scanned.pdf", "t12-scanned.pdf", "ar-aging-scanned.pdf"])
def test_scanned_copies_are_refused_without_ocr(name, monkeypatch):
    """Without OCR on the computer a scan is refused, never guessed at. With it, tests/test_ocr.py reads them."""
    from oyu import ocr

    if not f(name).exists():
        pytest.skip("scanned copies need pdftoppm to build")
    monkeypatch.setattr(ocr, "missing", lambda: "Tesseract isn't installed")
    with pytest.raises(PdfError, match="scan"):
        read_path(f(name))


@pytest.mark.parametrize("label, section, want", [
    ("Model / Office Unit", "income", "non_revenue_units"),
    ("Washer/Dryer Rental", "income", "other_income"),
    ("Bulk Internet Service", "expense", "utilities"),
    ("Internet Listing Services", "expense", "marketing"),
    ("Resident Retention & Events", "expense", "marketing"),
    ("Electric - Common Area", "expense", "utilities"),
    ("Common Area Cleaning", "expense", "contract_services"),
    ("Telephone & Office Internet", "expense", "general_admin"),
])
def test_new_chart_of_accounts_rules(label, section, want):
    assert classify(label, section)[0] == want
