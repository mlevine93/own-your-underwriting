"""Export shapes that used to fool the rent roll parser: a cover sheet, subtotal rows, future residents.

The Juniper Court files come from scripts/make_edge_samples.py; expected.json is computed from that
script's data, never from the parser."""

import io
import json
from datetime import date
from pathlib import Path

import pytest

from oyu.pipeline import process
from oyu.readers import Cell, _normalize, read_path_sheets
from oyu.rentroll import parse_rent_roll, pick_sheet

FIX = Path(__file__).parent / "fixtures" / "edge"
E = json.loads((FIX / "expected.json").read_text(encoding="utf-8"))
AS_OF = date(2026, 11, 30)


def _grid(rows):
    return [[Cell(_normalize(v), f"Test!{chr(65 + c)}{r + 1}") for c, v in enumerate(row)] for r, row in enumerate(rows)]


def _parse(name, as_of=AS_OF):
    return parse_rent_roll(pick_sheet(read_path_sheets(FIX / name)), as_of=as_of)


@pytest.mark.parametrize("name", E["files"])
def test_juniper_numbers(name):
    rr = _parse(name)
    r = rr.result
    assert r.metric("Total units") == E["total_units"]
    assert r.metric("Occupied units") == E["occupied"]
    assert r.metric("Vacant units") == E["vacant"]
    assert r.metric("Non-revenue units (model/down)") == E["non_revenue"]
    assert r.metric("Market rent, all units (monthly)") == pytest.approx(E["market_rent_monthly"], abs=0.01)
    assert r.metric("In-place rent, occupied units (monthly)") == pytest.approx(E["inplace_rent_occupied"], abs=0.01)
    assert r.metric("Loss-to-lease (monthly)") == pytest.approx(E["loss_to_lease_monthly"], abs=0.01)
    assert r.metric("Total rentable sq ft") == pytest.approx(E["total_sqft"], abs=0.01)
    assert [u.unit for u in rr.units] == E["units"]
    assert sum(u.month_to_month for u in rr.units) == E["month_to_month"]
    assert not [f for f in r.flags if f.severity in ("error", "warning")]


def test_cover_sheet_is_skipped_through_the_pipeline():
    data = (FIX / "juniper-cover-page.xlsx").read_bytes()
    report = process(rent_roll=(data, "juniper-cover-page.xlsx"), as_of=AS_OF)
    assert not report.errors
    rr = _parse("juniper-cover-page.xlsx")
    assert rr.units[0].row_ref.startswith("Units!")


def test_subtotals_recap_and_grand_total_all_tie_out():
    msgs = [f.message for f in _parse("juniper-subtotals.xlsx").result.flags]
    for label in ("Unit count", "Occupied units", "Vacant units", "Total market rent", "Total in-place rent"):
        assert any(m.startswith(f"{label} ties to the file's recap above the header") for m in msgs), label
    assert any(m.startswith("Total market rent ties to the file's total row") for m in msgs)
    assert any(m.startswith("Total in-place rent ties to the file's total row") for m in msgs)


def test_future_rows_are_noted_not_counted():
    infos = [f.message for f in _parse("juniper-future-residents.csv").result.flags if f.severity == "info"]
    assert sum("future resident or applicant" in m for m in infos) == E["future_rows"]


def test_month_to_month_leases_go_in_the_month_to_month_bucket():
    # As of Dec 2025 no dated lease in the file has ended yet, so the bucket holds only the MTM leases.
    rr = _parse("juniper-future-residents.csv", as_of=date(2025, 12, 1))
    bucket = next(x for x in rr.expirations if x["Period"] == "Expired / month-to-month")
    assert bucket["Leases"] == E["month_to_month"]
    assert not any(x["Period"] == "No lease end date" for x in rr.expirations)


# ---------- tie-out and status words ----------

def test_recap_count_that_disagrees_is_an_error():
    g = _grid([
        ["Total Units", 3, "Occupied Units", 2],
        ["Unit", "Status", "Market Rent", "Rent"],
        ["101", "Occupied", 1500, 1450],
        ["102", "Vacant", 1500, 0],
    ])
    flags = parse_rent_roll(g, as_of=AS_OF).result.flags
    errors = [f.message for f in flags if f.severity == "error"]
    assert any(m.startswith("File's unit count 3") for m in errors)
    assert any(m.startswith("File's occupied units 2") for m in errors)


def test_total_row_in_place_rent_that_disagrees_is_an_error():
    g = _grid([
        ["Unit", "Status", "Market Rent", "Rent"],
        ["101", "Occupied", 1500, 1450],
        ["102", "Occupied", 1500, 1500],
        ["Total", None, 3000, 3100],
    ])
    errors = [f.message for f in parse_rent_roll(g, as_of=AS_OF).result.flags if f.severity == "error"]
    assert errors == ["File's total in-place rent 3,100.00 (total row) doesn't match the unit rows: 2,950.00."]


def test_recap_with_the_number_in_the_label_cell():
    g = _grid([
        ["Total Units: 2"],
        ["Unit", "Status", "Market Rent", "Rent"],
        ["101", "Occupied", 1500, 1450],
        ["102", "Vacant", 1500, 0],
    ])
    msgs = [f.message for f in parse_rent_roll(g, as_of=AS_OF).result.flags]
    assert any(m.startswith("Unit count ties to the file's recap") for m in msgs)


@pytest.mark.parametrize("raw,expected", [
    ("Offline", "non_revenue"), ("Rehab", "non_revenue"), ("Staff", "non_revenue"), ("M", "non_revenue"),
    ("Make Ready", "vacant"), ("Empty", "vacant"), ("Unoccupied", "vacant"), ("C", "occupied"),
    ("Vacant - Pending Move In", "vacant"), ("Occupied-NTV", "occupied"), ("Future", "unknown"),
])
def test_status_words(raw, expected):
    from oyu.rentroll import _status

    assert _status(raw) == expected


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
    rr = parse_rent_roll(pick_sheet(read_path_sheets(path)), as_of=AS_OF)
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


# ---------- second-opinion review, round 3 ----------

def test_property_summary_sheet_in_front_is_skipped(tmp_path):
    from openpyxl import Workbook

    wb = Workbook()
    summ = wb.active
    summ.title = "Summary"
    summ.append(["Unit Count", "Market Rent", "Actual Rent"])
    summ.append([2, 3000, 2950])
    ws = wb.create_sheet("Rent Roll")
    ws.append(["Unit", "Status", "Market Rent", "Rent"])
    ws.append(["101", "Occupied", 1500, 1450])
    ws.append(["102", "Occupied", 1500, 1500])
    path = tmp_path / "rr.xlsx"
    wb.save(path)
    rr = parse_rent_roll(pick_sheet(read_path_sheets(path)), as_of=AS_OF)
    assert [u.unit for u in rr.units] == ["101", "102"]


def test_inline_recap_count_right_above_the_header_is_checked():
    g = _grid([
        ["Total Units 3"],
        ["Unit", "Status", "Market Rent", "Rent"],
        ["101", "Occupied", 1500, 1450],
        ["102", "Vacant", 1500, 0],
    ])
    errors = [f.message for f in parse_rent_roll(g, as_of=AS_OF).result.flags if f.severity == "error"]
    assert any(m.startswith("File's unit count 3") for m in errors)


def test_recap_money_with_dollar_sign_and_cents():
    g = _grid([
        ["Total Rent: $2,500.00"],
        [],
        ["Unit", "Status", "Market Rent", "Rent"],
        ["101", "Occupied", 1500, 1450],
        ["102", "Occupied", 1500, 1500],
    ])
    errors = [f.message for f in parse_rent_roll(g, as_of=AS_OF).result.flags if f.severity == "error"]
    assert errors == ["File's total in-place rent 2,500.00 (recap above the header) doesn't match the unit rows: 2,950.00."]


def test_recap_percent_is_not_a_count():
    g = _grid([
        ["Occupied", "50%"],
        [],
        ["Unit", "Status", "Market Rent", "Rent"],
        ["101", "Occupied", 1500, 1450],
        ["102", "Vacant", 1500, 0],
    ])
    flags = parse_rent_roll(g, as_of=AS_OF).result.flags
    assert not [f for f in flags if f.severity == "error"]


def test_average_row_is_not_a_total():
    g = _grid([
        ["Unit", "Status", "Market Rent", "Rent"],
        ["101", "Occupied", 1500, 1450],
        ["102", "Occupied", 1500, 1500],
        ["Average", None, 1500, 1475],
        ["Total", None, 3000, 2950],
    ])
    flags = parse_rent_roll(g, as_of=AS_OF).result.flags
    assert not [f for f in flags if f.severity == "error"]


def test_notice_not_ready_stays_occupied():
    from oyu.rentroll import _status

    assert _status("Notice - Not Ready") == "occupied"
    assert _status("Vacant - Not Ready") == "vacant"


def test_short_t12_after_a_cover_sheet_is_found():
    from openpyxl import Workbook
    from oyu.readers import read_grid

    wb = Workbook()
    wb.active.append(["Cover", "Prepared", "2026"])
    ws = wb.create_sheet("T12")
    ws.append(["Account", "Jan", "Feb", "Mar"])
    for name in ("Rent", "Repairs", "Utilities"):
        ws.append([name, 1, 2, 3])
    buf = io.BytesIO()
    wb.save(buf)
    assert read_grid(buf.getvalue(), "t12.xlsx")[0][0].ref.startswith("T12!")


# ---------- second-opinion review, round 4 ----------

def test_sheet_of_only_applicants_is_not_the_rent_roll(tmp_path):
    from openpyxl import Workbook

    wb = Workbook()
    apps = wb.active
    apps.title = "Applicants"
    apps.append(["Unit", "Status", "Market Rent", "Rent"])
    apps.append(["101", "Applicant", 1500, 1500])
    apps.append(["102", "Applicant", 1500, 1500])
    ws = wb.create_sheet("Rent Roll")
    ws.append(["Unit", "Status", "Market Rent", "Rent"])
    ws.append(["101", "Occupied", 1500, 1450])
    ws.append(["102", "Occupied", 1500, 1500])
    path = tmp_path / "rr.xlsx"
    wb.save(path)
    rr = parse_rent_roll(pick_sheet(read_path_sheets(path)), as_of=AS_OF)
    assert rr.result.metric("Occupied units") == 2


def test_inline_recap_row_is_not_read_as_a_header():
    g = _grid([
        ["Example Apartments"],
        ["Unit Count: 2", "Market Rent: $3,000", "Actual Rent: $2,800"],
        [],
        ["Unit", "Market Rent", "Actual Rent"],
        ["101", 1500, 1450],
        ["102", 1500, 1500],
    ])
    rr = parse_rent_roll(g, as_of=AS_OF)
    assert [u.unit for u in rr.units] == ["101", "102"]
    errors = [f.message for f in rr.result.flags if f.severity == "error"]
    assert any(m.startswith("File's total in-place rent 2,800.00") for m in errors)


def test_bare_occupied_percent_is_not_a_count():
    g = _grid([
        ["Occupied", "100%"],
        [],
        ["Unit", "Status", "Market Rent", "Rent"],
        ["101", "Occupied", 1500, 1450],
        ["102", "Occupied", 1500, 1500],
    ])
    assert not [f for f in parse_rent_roll(g, as_of=AS_OF).result.flags if f.severity == "error"]


@pytest.mark.parametrize("label", ["Property Total", "Report Total"])
def test_property_total_in_the_unit_column_is_checked(label):
    g = _grid([
        ["Unit", "Status", "Market Rent", "Rent"],
        ["101", "Occupied", 1500, 1450],
        ["102", "Occupied", 1500, 1500],
        [label, None, 3100, 2950],
    ])
    errors = [f.message for f in parse_rent_roll(g, as_of=AS_OF).result.flags if f.severity == "error"]
    assert any(m.startswith("File's total market rent 3,100.00") for m in errors)


def test_building_total_is_not_a_property_total():
    g = _grid([
        ["Unit", "Status", "Market Rent", "Rent"],
        ["101", "Occupied", 1500, 1450],
        ["Total Building A", None, 1500, 1450],
        ["201", "Occupied", 1500, 1500],
        ["Total Building B", None, 1500, 1500],
        ["Grand Total", None, 3000, 2950],
    ])
    rr = parse_rent_roll(g, as_of=AS_OF)
    assert rr.result.metric("Total units") == 2
    assert not [f for f in rr.result.flags if f.severity == "error"]


def test_recap_market_rent_without_a_market_column_is_not_compared():
    g = _grid([
        ["Total Market Rent", 3000],
        [],
        ["Unit", "Status", "Rent", "Sq Ft"],
        ["101", "Occupied", 1450, 700],
        ["102", "Occupied", 1500, 700],
    ])
    assert not [f for f in parse_rent_roll(g, as_of=AS_OF).result.flags if f.severity == "error"]


def test_title_row_right_on_top_of_a_charge_row_header_is_not_merged_in():
    # Before the fix, "Rent Roll with Lease Charges" was glued onto every header, so every column held
    # the word "Rent", the charge format was missed, and both units silently read as vacant with no rent.
    rr = parse_rent_roll(_grid([
        ["Rent Roll with Lease Charges"],
        ["Unit", "Resident", "Market Rent", "Charge Code", "Amount"],
        ["1", "Resident A", 1000, "rent", 950],
        [None, None, None, "pet", 25],
        ["2", "VACANT", 1000, None, None],
    ]))
    assert rr.columns == {"unit": "Unit", "tenant": "Resident", "market_rent": "Market Rent", "charge_code": "Charge Code", "charge_amount": "Amount"}
    assert [(u.status, u.rent) for u in rr.units] == [("occupied", 950), ("vacant", None)]
    assert rr.units[0].other_charges == 25
    assert not any("two rows" in f.message for f in rr.result.flags)


def test_blank_row_above_header_is_not_a_second_header_line():
    rr = parse_rent_roll(_grid([
        ["Juniper Court (synthetic)"],
        [None],
        ["Unit", "Status", "Market Rent", "Rent"],
        ["1", "Occupied", 1000, 950],
        ["2", "Vacant", 1000, None],
    ]))
    assert not any("two rows" in f.message for f in rr.result.flags)
    assert rr.result.metric("In-place rent, occupied units (monthly)") == 950


def test_unreadable_numbers_on_the_rent_roll_are_errors_not_blanks():
    rr = parse_rent_roll(_grid([
        ["Unit", "Sq Ft", "Status", "Market Rent", "Rent"],
        ["1", "7S0", "Occupied", "1,2OO", 950],
        ["2", 700, "Occupied", 1000, "9S0"],
        ["3", 700, "Vacant", 1000, None],
    ]))
    errs = {f.ref: f.message for f in rr.result.flags if f.severity == "error"}
    assert set(errs) == {"Test!B2", "Test!D2", "Test!E3"}
    assert "sq ft '7S0'" in errs["Test!B2"] and "market rent '1,2OO'" in errs["Test!D2"] and "in-place rent '9S0'" in errs["Test!E3"]
    # One clear message per bad cell, not a second "missing" or "blank" warning on top.
    assert not any(f.severity == "warning" and f.ref in errs for f in rr.result.flags)


def test_unreadable_charge_amount_is_an_error():
    rr = parse_rent_roll(_grid([
        ["Unit", "Resident", "Market Rent", "Charge Code", "Amount"],
        ["1", "Resident A", 1000, "rent", "95O"],
        [None, None, None, "pet", "2S"],
        ["2", "Resident B", 1000, "rent", 975],
    ]))
    errs = [f.ref for f in rr.result.flags if f.severity == "error" and "charge amount" in f.message]
    assert errs == ["Test!E2", "Test!E3"]
