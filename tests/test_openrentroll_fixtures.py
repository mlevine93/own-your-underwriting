"""Our parser against the OpenRentRoll test files (synthetic; expected values written from a spec, not parser output)."""

import json
from datetime import date
from pathlib import Path

import pytest

from oyu.readers import read_path
from oyu.rentroll import parse_rent_roll

FIX = Path(__file__).parent / "fixtures" / "openrentroll"
AS_OF = date(2026, 11, 30)
CASES = sorted(p.name.removesuffix(".expected.json") for p in FIX.glob("*.expected.json"))


def _metric(r, name, default=None):
    try:
        return r.metric(name)
    except KeyError:
        return default


@pytest.mark.parametrize("name", CASES)
def test_openrentroll_summary(name):
    e = json.loads((FIX / f"{name}.expected.json").read_text(encoding="utf-8"))
    s = e["summary"]
    rr = parse_rent_roll(read_path(FIX / name), as_of=AS_OF)
    r = rr.result
    assert r.metric("Total units") == s["unit_count"]
    assert r.metric("Occupied units") == s["occupied"]
    assert r.metric("Vacant units") == s["vacant"]
    assert _metric(r, "Non-revenue units (model/down)", 0) == s["model"] + s["down"] + s["employee"]
    assert r.metric("Market rent, all units (monthly)") == pytest.approx(s["total_market_rent"], abs=0.01)
    assert r.metric("In-place rent, occupied units (monthly)") == pytest.approx(s["total_in_place_rent"], abs=0.01)
    assert r.metric("Loss-to-lease (monthly)") == pytest.approx(s["loss_to_lease"], abs=0.01)
    assert [u.unit for u in rr.units] == [u["unit_number"] for u in e["units"]]
    assert not [f for f in r.flags if f.severity in ("error", "warning")]


def test_cover_page_is_skipped():
    rr = parse_rent_roll(read_path(FIX / "orchard-terrace.xlsx"), as_of=AS_OF)
    assert rr.units[0].row_ref.startswith("Rent Roll!")


def test_future_rows_and_month_to_month():
    # As of Dec 2025 no dated lease has ended yet, so the only month-to-month lease is the MTM one.
    rr = parse_rent_roll(read_path(FIX / "yardi-future-and-mtm.xlsx"), as_of=date(2025, 12, 1))
    infos = [f.message for f in rr.result.flags if f.severity == "info"]
    assert sum("future resident or applicant" in m for m in infos) == 2
    assert [u.unit for u in rr.units if u.month_to_month] == ["502"]
    mtm = next(x for x in rr.expirations if x["Period"] == "Expired / month-to-month")
    assert mtm["Leases"] == 1
    assert not any(x["Period"] == "No lease end date" for x in rr.expirations)


# ---------- edge cases from the second-opinion review ----------

def _grid(rows):
    from oyu.readers import Cell, _normalize

    return [[Cell(_normalize(v), f"Test!{chr(65 + c)}{r + 1}") for c, v in enumerate(row)] for r, row in enumerate(rows)]


def test_cover_with_a_three_cell_row_is_still_skipped(tmp_path):
    from openpyxl import Workbook

    wb = Workbook()
    cover = wb.active
    cover.title = "Cover"
    cover.append(["Example Apartments", "Report date 11/30/2026", "Prepared by staff"])
    rr_ws = wb.create_sheet("Rent Roll")
    rr_ws.append(["Unit", "Status", "Market Rent", "Rent"])
    rr_ws.append(["101", "Occupied", 1500, 1450])
    rr_ws.append(["102", "Vacant", 1500, 0])
    rr_ws.append(["103", "Occupied", 1500, 1500])
    path = tmp_path / "rr.xlsx"
    wb.save(path)
    rr = parse_rent_roll(read_path(path), as_of=AS_OF)
    assert rr.result.metric("Total units") == 3


def test_vacant_pending_move_in_is_still_a_unit():
    g = _grid([
        ["Unit", "Status", "Market Rent", "Rent"],
        ["101", "Occupied", 1500, 1450],
        ["102", "Vacant - Pending Move In", 1500, 0],
    ])
    rr = parse_rent_roll(g, as_of=AS_OF)
    assert rr.result.metric("Total units") == 2
    assert rr.result.metric("Vacant units") == 1


def test_applicant_charges_do_not_land_on_the_unit_above():
    g = _grid([
        ["Unit", "Status", "Market Rent", "Charge Code", "Amount"],
        ["101", "Occupied", 1500, "rent", 1450],
        [None, None, None, "pet", 35],
        ["101", "Applicant", 1550, "rent", 1550],
        [None, None, None, "rent", 1550],
        ["102", "Occupied", 1500, "rent", 1500],
    ])
    rr = parse_rent_roll(g, as_of=AS_OF)
    assert rr.result.metric("Total units") == 2
    assert rr.result.metric("In-place rent, occupied units (monthly)") == 2950


def test_subtotal_in_a_later_column_is_not_a_unit():
    g = _grid([
        ["Building", "Unit", "Status", "Market Rent", "Rent"],
        ["Building A", "101", "Occupied", 1500, 1450],
        ["Building A", "102", "Occupied", 1500, 1500],
        ["Building A", "1BR Subtotal", None, 3000, 2950],
        ["Grand Total", None, None, 3000, 2950],
    ])
    rr = parse_rent_roll(g, as_of=AS_OF)
    assert rr.result.metric("Total units") == 2
    assert rr.result.metric("Market rent, all units (monthly)") == 3000


def test_grand_total_in_the_unit_column_still_ties_out():
    g = _grid([
        ["Unit", "Status", "Market Rent", "Rent"],
        ["101", "Occupied", 1500, 1450],
        ["102", "Occupied", 1500, 1500],
        ["Grand Total", None, 3100, 2950],
    ])
    rr = parse_rent_roll(g, as_of=AS_OF)
    assert any(f.severity == "error" and "market rent" in f.message for f in rr.result.flags)


def test_blank_unit_applicant_line_charges_are_not_added():
    g = _grid([
        ["Unit", "Status", "Market Rent", "Charge Code", "Amount"],
        ["101", "Occupied", 1500, "rent", 1450],
        [None, "Applicant", None, "rent", 1550],
        [None, None, None, "pet", 35],
        ["102", "Occupied", 1500, "rent", 1500],
    ])
    rr = parse_rent_roll(g, as_of=AS_OF)
    assert rr.result.metric("In-place rent, occupied units (monthly)") == 2950
    assert rr.units[0].other_charges == 0
