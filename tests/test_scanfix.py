"""Scan clean-up (oyu/scanfix.py): misread numbers on a scanned report are corrected only where the report's own
printed totals leave exactly one value, and that value is one character from what's on the page. Everything else
stays as read and stays flagged.

Synthetic grids here use numbers we typed in (expected values come from the grids, never from the parser). The rough
Wrenfield scans are checked against the owner's Excel files (test_wrenfield.py checks those against expected.json).
"""

from __future__ import annotations

import json
import os
import re
from datetime import date
from pathlib import Path

import pytest

from oyu import ocr, scanfix
from oyu.pdf import PdfGrid, read_pdf
from oyu.readers import Cell, read_sheets
from oyu.rentroll import _scan_plan_key, parse_rent_roll, pick_sheet
from oyu.t12 import parse_t12

ROOT = Path(__file__).resolve().parent.parent
WREN = ROOT / "samples" / "wrenfield-commons"
WE = json.loads((WREN / "expected.json").read_text())
AS_OF = date(2026, 11, 30)
MONTHS = [f"{m} 2026" for m in ("Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec")]
needs_ocr = pytest.mark.skipif(ocr.missing() is not None, reason=f"OCR not available here: {ocr.missing()}")

# Three income lines, each the same every month, and their TOTAL row; then one expense line and NOI.
LINES = {"Rental Income": 10000.0, "Parking Income": 1234.56, "Laundry Income": 250.0}
EXPENSE = 3000.0


def _t12(misreads: dict[tuple[str, int], object], scanned: bool = True) -> PdfGrid:
    """misreads: (line, month index 0-11 or 12 for Total) -> the value as OCR read it (float or text)."""
    rows: list[list] = [["", *MONTHS, "Total"], ["INCOME", *[None] * 13]]
    for label, v in LINES.items():
        rows.append([label, *[v] * 12, v * 12])
    inc = sum(LINES.values())
    rows.append(["TOTAL INCOME", *[inc] * 12, inc * 12])
    rows += [["EXPENSES", *[None] * 13], ["Repairs", *[EXPENSE] * 12, EXPENSE * 12], ["TOTAL EXPENSES", *[EXPENSE] * 12, EXPENSE * 12]]
    rows.append(["NET OPERATING INCOME", *[inc - EXPENSE] * 12, (inc - EXPENSE) * 12])
    for (label, k), v in misreads.items():
        r = next(i for i, row in enumerate(rows) if row[0] == label)
        rows[r][1 + k] = v
    g = PdfGrid([[Cell(v, f"t.pdf p1!{chr(65 + j)}{i + 1}") for j, v in enumerate(r)] for i, r in enumerate(rows)])
    g.scanned = scanned
    g.tie_tolerance = 0.005 if scanned else 1.0
    return g


def _line(t, label):
    return next(i for i in t.items if i.label == label)


def test_one_misread_digit_is_fixed_where_its_line_and_column_both_prove_it():
    t = parse_t12(_t12({("Parking Income", 4): 1284.56}))  # May 1,234.56 read with an 8 for the 3
    assert _line(t, "Parking Income").months == [1234.56] * 12
    w = [f for f in t.result.flags if "'Parking Income': misread on the scan" in f.message]
    assert len(w) == 1 and w[0].severity == "warning" and "F4 read as '1284.56' is 1,234.56" in w[0].message
    assert not [f for f in t.result.flags if f.severity == "error"]
    assert any(f.message.startswith("Scan clean-up: 1 misread number(s) on 1 line(s)") for f in t.result.flags)


def test_a_typed_file_is_never_changed():
    t = parse_t12(_t12({("Parking Income", 4): 1284.56}, scanned=False))
    assert _line(t, "Parking Income").months[4] == 1284.56
    assert not [f for f in t.result.flags if "misread on the scan" in f.message]


def test_a_misread_total_column_is_fixed_from_its_months():
    t = parse_t12(_t12({("Laundry Income", 12): 3080.0}))  # 3,000 read as 3,080
    assert _line(t, "Laundry Income").file_total == 3000.0


def test_two_misreads_that_could_swap_places_are_left_alone():
    # Jan Rental and Feb Laundry both read 50 high: the four crossing cells all fit, so nothing is changed.
    t = parse_t12(_t12({("Rental Income", 0): 10050.0, ("Laundry Income", 1): 300.0}))
    assert _line(t, "Rental Income").months[0] == 10050.0 and _line(t, "Laundry Income").months[1] == 300.0
    assert not [f for f in t.result.flags if "misread on the scan" in f.message]
    assert [f for f in t.result.flags if f.severity == "error"]


def test_a_one_digit_gap_matched_by_chance_is_not_used():
    # Parking Jan reads 30 cents high and Laundry Aug 30 cents high too, while Rental Jan (+30) and Laundry Mar (+50)
    # are off as well. Parking's line (off 0.30) and the Aug column (off 0.30) then "cross" at Parking Aug, which was
    # read right. Changing it to 1,234.26 would tie both, but the section still wouldn't tie, so nothing is changed.
    t = parse_t12(_t12({("Parking Income", 0): 1234.86, ("Rental Income", 0): 10030.0,
                        ("Laundry Income", 2): 300.0, ("Laundry Income", 7): 250.3}))
    assert _line(t, "Parking Income").months == [1234.86] + [1234.56] * 11
    assert _line(t, "Laundry Income").months[7] == 250.3
    assert not [f for f in t.result.flags if "misread on the scan" in f.message]
    assert [f for f in t.result.flags if f.severity == "error"]


def test_a_value_far_from_the_page_is_not_used():
    # The totals say May Parking is 1,234.56, but the page shows 9,876.54: not a misread digit, so left as read.
    t = parse_t12(_t12({("Parking Income", 4): 9876.54}))
    assert _line(t, "Parking Income").months[4] == 9876.54
    assert [f for f in t.result.flags if f.severity == "error"]


def test_an_unreadable_cell_takes_the_only_reading_that_ties():
    t = parse_t12(_t12({("Parking Income", 6): "1.234.S6"}))  # periods for the comma, S for the 5
    assert _line(t, "Parking Income").months[6] == 1234.56


def _second_looks(g: PdfGrid, looks: dict[tuple[str, int], list[str]]) -> PdfGrid:
    """Stand in for OCR's second looks (oyu/ocr.py read_again): (line, month index) -> what each look read."""
    by_ref = {}
    for (label, k), texts in looks.items():
        r = next(i for i, row in enumerate(g) if row[0].value == label)
        by_ref[g[r][1 + k].ref] = texts
    asked = []
    g.read_again = lambda refs: asked.extend(refs) or {ref: by_ref[ref] for ref in refs if ref in by_ref}
    g.asked = asked
    return g


def test_a_second_look_that_reads_the_page_right_is_used_where_the_totals_then_tie():
    # May Parking 1,234.56 read as 1,284.86: two characters off, too far for the totals alone. A second look reads
    # the printed 1,234.56, and with it both the line and the TOTAL INCOME column tie.
    g = _second_looks(_t12({("Parking Income", 4): 1284.86}), {("Parking Income", 4): ["1,284.86", "1.234.56", ""]})
    t = parse_t12(g)
    assert _line(t, "Parking Income").months[4] == 1234.56
    assert not [f for f in t.result.flags if f.severity == "error"]
    assert any("read as '1284.86' is 1,234.56 (read again)" in f.message for f in t.result.flags)


def test_a_second_look_that_doesnt_make_the_totals_tie_is_not_used():
    g = _second_looks(_t12({("Parking Income", 4): 1284.86}), {("Parking Income", 4): ["1,294.56", "1.284.86"]})
    t = parse_t12(g)
    assert _line(t, "Parking Income").months[4] == 1284.86
    assert [f for f in t.result.flags if f.severity == "error"]


def test_a_second_look_that_would_break_a_column_that_tied_is_not_used():
    # May is misread and nothing reads it right. June's second look (1,184.26) would make the Parking line tie, but
    # June's column ties as printed, so that reading is wrong: left alone, and May stays an error.
    g = _second_looks(_t12({("Parking Income", 4): 1284.86}), {("Parking Income", 5): ["1,184.26"]})
    t = parse_t12(g)
    assert _line(t, "Parking Income").months[4] == 1284.86
    assert _line(t, "Parking Income").months[5] == 1234.56
    assert [f for f in t.result.flags if f.severity == "error"]


def test_second_looks_are_asked_only_for_lines_and_columns_that_dont_add_up():
    g = _second_looks(_t12({("Parking Income", 4): 1284.86}), {})
    parse_t12(g)
    # Parking Income is row 4 of the grid and May is column F: only that line and that column are read again.
    assert g.asked and all(ref.endswith("!F4") or ref.split("!")[1][1:] == "4" or ref.split("!")[1][0] == "F" for ref in g.asked)
    g2 = _second_looks(_t12({}), {})
    parse_t12(g2)
    assert g2.asked == []  # everything ties: OCR isn't asked again


def test_a_text_pdf_has_no_second_looks():
    assert PdfGrid([[Cell(1.0, "t.pdf p1!A1")]]).read_again(["t.pdf p1!A1"]) == {}


@needs_ocr
def test_ocr_looks_again_at_the_same_spot_on_the_page(rough_t12):
    # Every number-like OCR cell keeps where it sits on its page, so a second look reads the same printed number.
    ref, (page, box) = next((r, pb) for r, pb in rough_t12.ocr_boxes.items() if pb[0] == 0)
    cell = next(c for row in rough_t12 for c in row if c.ref == ref)
    looks = rough_t12.read_again([ref])[ref]
    assert len(looks) == len(ocr.LOOKS)
    assert any(scanfix.page_digits(t) and scanfix.page_digits(t)[:3] == scanfix.page_digits(cell.text)[:3] for t in looks), (cell.text, looks)


def test_shaped_value_reads_only_numbers_printed_in_the_report_shape():
    assert scanfix.shaped_value("2.133.08") == 2133.08
    assert scanfix.shaped_value("$50.00") == 550.0  # a rough 5 read as $
    assert scanfix.shaped_value("§,713.27") == 5713.27
    assert scanfix.shaped_value("(1,250.00)") == -1250.0
    for text in ("366568", "2.278.586", "2,2700", "", "12/02/2026"):
        assert scanfix.shaped_value(text) is None, text


def test_looks_like_compares_digits_after_look_alikes():
    assert scanfix.looks_like("§,713.27", 5713.27)
    assert scanfix.looks_like("50", 550.0)  # a dropped digit
    assert scanfix.looks_like("2,224.176", 2224.76)  # an extra digit: one edit
    assert not scanfix.looks_like("9,999.99", 1234.56)


# ---------- rent roll unit numbers ----------

def _seq(units: list[str]) -> list[tuple[str, str]]:
    return [(f"r.pdf p1!A{i + 2}", u) for i, u in enumerate(units)]


def _block(start: int, n: int) -> list[str]:
    return [str(start + i) for i in range(n)]


def test_a_dropped_building_digit_is_put_back_from_the_order():
    units = _block(5101, 8) + _block(5201, 8) + _block(5301, 8)
    units[1], units[9], units[10] = "102", "§202", "203"  # 5102, 5202, 5203 as the scan shows them
    out = scanfix.renumber_units(_seq(units))
    assert {v: k for k, v in out.values()} == {"102": "5102", "§202": "5202", "203": "5203"}


def test_a_duplicate_unit_number_takes_the_missing_one():
    units = _block(1201, 24)
    units[4] = "1206"  # 1205 misread as 1206: now 1206 twice
    out = scanfix.renumber_units(_seq(units))
    assert list(out.values()) == [("1205", "1206")]
    assert next(iter(out)) == "r.pdf p1!A6"


def test_two_numberings_tied_on_changes_take_the_ending_other_floors_use():
    # Floors 2101-2108, 2201-2208, 2301-2308. 2107 read as '2207' and 2201 read as '2203' (so 2203 shows twice).
    # '2203' after 2108 could be 2200 or 2201 (one digit each); no unit ends in 00, so it's 2201.
    units = _block(2101, 8) + _block(2201, 8) + _block(2301, 8)
    units[6], units[8] = "2207", "2203"
    out = scanfix.renumber_units(_seq(units))
    assert sorted(out.values()) == [("2107", "2207"), ("2201", "2203")]


def test_a_unit_number_two_digits_off_is_left_for_the_order_check():
    units = _block(6301, 24)
    units[5] = "66"  # 6306 lost two digits
    assert scanfix.renumber_units(_seq(units)) == {}


def test_no_renumbering_when_two_numbers_fit():
    units = _block(101, 24)
    units[10] = "1"  # between 110 and 112, but "1" can't be any 3-digit number within one digit
    del units[11]  # and now 111 and 112 are both missing next to it
    assert scanfix.renumber_units(_seq(units)) == {}


def test_no_renumbering_on_an_unsorted_rent_roll():
    units = _block(101, 24)
    units = units[12:] + units[:12]
    units[3] = "11"
    assert scanfix.renumber_units(_seq(units)) == {}


def _rr(units: list[tuple[str, float, list[tuple[str, object]], object]], scanned: bool = True, plan: str = "A1 Classic") -> PdfGrid:
    """A rent roll with lease charges: (unit, market, [(code, amount as read)], Total line as read)."""
    rows: list[list] = [["Unit", "Floorplan", "Unit Status", "Market Rent", "Charge Code", "Amount"]]
    for unit, mkt, charges, total in units:
        (c0, a0), rest = charges[0], charges[1:]
        rows.append([unit, plan, "Occupied", mkt, c0, a0])
        rows += [[None, None, None, None, c, a] for c, a in rest]
        rows.append([None, None, None, None, "Total", total])
    g = PdfGrid([[Cell(v, f"r.pdf p1!{chr(65 + j)}{i + 1}") for j, v in enumerate(r)] for i, r in enumerate(rows)])
    g.scanned = scanned
    g.tie_tolerance = 0.005 if scanned else 1.0
    return g


def _units(n: int = 24) -> list:
    return [(str(101 + i), 1000.0, [("rent", 1000.0), ("rubs", 60.0)], 1060.0) for i in range(n)]


def test_a_charge_one_digit_off_its_total_line_is_fixed():
    us = _units()
    us[3] = ("104", 1000.0, [("rent", 1000.0), ("rubs", 6.0)], 1060.0)  # rubs 60 read as 6
    rr = parse_rent_roll(_rr(us))
    u = next(u for u in rr.units if u.unit == "104")
    assert [a for _c, a, _r in u.charges] == [1000.0, 60.0]
    assert any("Unit 104 rubs read as '6' is 60.00" in f.message and f.severity == "warning" for f in rr.result.flags)
    assert not [f for f in rr.result.flags if f.severity == "error" and "Unit 104" in f.message]


def test_a_charge_gap_two_cells_could_explain_stays_an_error():
    us = _units()
    us[3] = ("104", 1000.0, [("rent", 1000.0), ("rubs", 65.0)], 1060.0)  # rubs 65 -> 60, or Total 1060 -> 1065
    rr = parse_rent_roll(_rr(us))
    u = next(u for u in rr.units if u.unit == "104")
    assert [a for _c, a, _r in u.charges] == [1000.0, 65.0]
    assert any(f.severity == "error" and f.message.startswith("Unit 104: its charges add up to 1,065.00") for f in rr.result.flags)


def test_a_second_look_settles_a_charge_gap_two_cells_could_explain():
    # rubs 60 read as 65: one character from 60, but the Total (1,060 -> 1,065) is too, so the totals alone can't
    # say which. A second look at the rubs cell reads 60.00, and that alone makes the unit tie.
    us = _units()
    us[3] = ("104", 1000.0, [("rent", 1000.0), ("rubs", 65.0)], 1060.0)
    g = _rr(us)
    rubs_ref = next(row[5].ref for row in g if row[4].value == "rubs" and row[5].value == 65.0)
    g.read_again = lambda refs: {rubs_ref: ["65.00", "60.00", ""]} if rubs_ref in refs else {}
    rr = parse_rent_roll(g)
    u = next(u for u in rr.units if u.unit == "104")
    assert [a for _c, a, _r in u.charges] == [1000.0, 60.0]
    assert any("Unit 104 rubs (read again) read as '65' is 60.00" in f.message for f in rr.result.flags)
    assert not [f for f in rr.result.flags if f.severity == "error" and "Unit 104" in f.message]


def test_a_second_look_that_could_fix_a_charge_two_ways_is_not_used():
    us = _units()
    us[3] = ("104", 1000.0, [("rent", 1000.0), ("rubs", 65.0)], 1060.0)
    g = _rr(us)
    r = next(i for i, row in enumerate(g) if row[5].value == 65.0)  # unit 104's rubs; its Total line is the next row
    refs = {65.0: g[r][5].ref, 1060.0: g[r + 1][5].ref}
    g.read_again = lambda asked: {refs[65.0]: ["60.00"], refs[1060.0]: ["1,065.00"]}  # either one ties: ambiguous
    rr = parse_rent_roll(g)
    assert [a for _c, a, _r in next(u for u in rr.units if u.unit == "104").charges] == [1000.0, 65.0]
    assert any(f.severity == "error" and f.message.startswith("Unit 104: its charges add up to 1,065.00") for f in rr.result.flags)


def test_a_status_with_scanner_dirt_run_into_it_is_read():
    from oyu.rentroll import _status_near

    assert _status_near("486Occupred") == ("occupied", "occupied")
    assert _status_near("§=6Vacamt") == ("vacant", "vacant")
    assert _status_near("486") == ("unknown", None)


def test_a_blank_status_whose_word_ran_into_the_cell_before_it_is_read_on_a_scan():
    # The scan ran sq ft and status together: '980 §«=6— Occupied' in Sq Ft, nothing under Unit Status.
    rows = [["Unit", "Floorplan", "Sq Ft", "Unit Status", "Market Rent", "Rent"]]
    rows += [[str(101 + i), "A1", 735.0, "Occupied", 1000.0, 1000.0] for i in range(20)]
    rows.append(["121", "A1", "980 §«=6— Occupied", None, 1000.0, 1000.0])
    g = PdfGrid([[Cell(v, f"r.pdf p1!{chr(65 + j)}{i + 1}") for j, v in enumerate(r)] for i, r in enumerate(rows)])
    g.scanned, g.tie_tolerance = True, 0.005
    rr = parse_rent_roll(g)
    assert next(u for u in rr.units if u.unit == "121").status == "occupied"
    assert any(f.severity == "warning" and "Unit 121: the status column is blank on the scan" in f.message for f in rr.result.flags)
    g.scanned = False  # a typed file is read as printed: a blank status isn't taken from the next cell
    assert next(u for u in parse_rent_roll(g).units if u.unit == "121").status == "unknown"


def test_a_market_rent_no_other_unit_of_its_floorplan_shows_is_flagged_on_a_scan():
    us = _units()
    us[7] = ("108", 3000.0, [("rent", 1000.0), ("rubs", 60.0)], 1060.0)  # 1,000 read as 3,000
    rr = parse_rent_roll(_rr(us))
    w = [f for f in rr.result.flags if "match no other unit of the same floorplan" in f.message]
    assert len(w) == 1 and "Unit 108 3,000 (A1 Classic: others show 1,000)" in w[0].message
    assert next(u for u in rr.units if u.unit == "108").market_rent == 3000.0  # flagged, not changed
    assert not [f for f in parse_rent_roll(_rr(us, scanned=False)).result.flags if "same floorplan" in f.message]


def test_floorplan_names_misread_on_a_scan_group_together():
    assert len({_scan_plan_key(p) for p in ("C1 Classic", "Ci Classic", "Cl Classx", "Cli Classic")}) == 1
    assert len({_scan_plan_key(p) for p in ("B1 Reno", "81 Reno", "61 Reno", "Bi Reno")}) == 1
    assert _scan_plan_key("B1 Reno") != _scan_plan_key("B2 Reno") != _scan_plan_key("B1 Classic")


# ---------- the rough Wrenfield scans ----------

@pytest.fixture(scope="module")
def rough_t12():
    return read_pdf((WREN / "wrenfield-commons-t12-scanned.pdf").read_bytes(), "wrenfield-commons-t12-scanned.pdf")


@pytest.fixture(scope="module")
def rough_rr():
    return read_pdf((WREN / "wrenfield-commons-rent-roll-scanned.pdf").read_bytes(), "wrenfield-commons-rent-roll-scanned.pdf")


def _cells(t) -> list[float]:
    return [v for i in t.items for v in [*i.months, i.file_total if i.file_total is not None else i.total]]


@needs_ocr
def test_rough_t12_scan_fixes_change_nothing_that_was_right(rough_t12, monkeypatch):
    truth = _cells(parse_t12(next(read_sheets((WREN / "wrenfield-commons-t12.xlsx").read_bytes(), "t12.xlsx"))))
    fixed = parse_t12(rough_t12)
    with monkeypatch.context() as m:
        m.setattr(scanfix, "repair_t12", lambda *a, **k: [])
        as_read = parse_t12(rough_t12)
    before, after = _cells(as_read), _cells(fixed)
    assert len(before) == len(after) == len(truth) == 82 * 13
    right_before = {k for k, (a, b) in enumerate(zip(before, truth)) if abs(a - b) < 0.005}
    right_after = {k for k, (a, b) in enumerate(zip(after, truth)) if abs(a - b) < 0.005}
    assert right_before <= right_after  # no cell that was read right was changed
    changed = {k for k, (a, b) in enumerate(zip(before, after)) if abs(a - b) >= 0.005}
    assert changed <= right_after  # every changed cell is now the owner's number
    # Every line still not the owner's numbers carries an error that names it: nothing wrong is left unflagged.
    errors = [f.message for f in fixed.result.flags if f.severity == "error"]
    for n, item in enumerate(fixed.items):
        if any(k not in right_after for k in range(13 * n, 13 * n + 13)):
            assert any(item.label in m for m in errors), item.label
    noi = fixed.result.metric("NOI (T-12)")
    noi_close = abs(noi - WE["t12"]["noi"]) <= 0.02 * WE["t12"]["noi"]  # read as is, it was 82% off
    assert noi_close or any(m.startswith("NOI doesn't tie") for m in errors), noi
    # How much the clean-up can fix depends on how this Tesseract build reads the rough scan. Ubuntu 24.04's 5.3.4,
    # with OCR's second looks (a faint 5 read as '§' or '$', or dropped: '550.00' as '50'), gets every one of the 82
    # lines right and NOI to the cent (before second looks: 21 lines wrong, NOI about 1% low). Other builds (Windows
    # 5.0-5.5.3, Ubuntu 26.04's 5.5.0) read it differently; whatever they leave wrong stays an error (above).
    assert len(changed) >= 18, len(changed)
    if os.environ.get("OYU_OCR_REFERENCE"):
        wrong = sorted({fixed.items[k // 13].label for k in set(range(len(truth))) - right_after})
        assert len(changed) >= 30 and noi_close, (len(changed), noi, wrong)
        if _tesseract_version().startswith("5.3."):
            assert not wrong, wrong  # every cell of every line is the owner's number
            assert round(noi, 2) == WE["t12"]["noi"], noi


def _tesseract_version() -> str:
    import subprocess

    out = subprocess.run([ocr.tesseract_path(), "--version"], capture_output=True, text=True)
    m = re.search(r"tesseract v?(\d+\.\d+\.\d+)", out.stdout + out.stderr)
    return m.group(1) if m else ""


@needs_ocr
def test_rough_rent_roll_scan_renumbers_and_fixes_only_to_the_owners_numbers(rough_rr):
    xl = parse_rent_roll(pick_sheet(read_sheets((WREN / "wrenfield-commons-rent-roll.xlsx").read_bytes(), "rr.xlsx")), as_of=AS_OF)
    want = {u.unit: u for u in xl.units}
    rr = parse_rent_roll(rough_rr, as_of=AS_OF)
    # Tesseract builds read this rough scan a little differently (5.3 vs 5.5), so this checks what must hold on any
    # of them: every unit is there, a renumbered unit is the owner's unit, a unit still misnamed is named in an order
    # error, and every charge the clean-up changed is the owner's amount.
    assert len(rr.units) == WE["rent_roll"]["total_units"] == 216
    assert not [f for f in rr.result.flags if "appears more than once" in f.message]  # no unit dropped as a repeat
    renum = next(f for f in rr.result.flags if "unit number(s) were misread out of the report's order" in f.message)
    assert int(re.search(r"On this scan, (\d+) unit number", renum.message).group(1)) >= 16
    for new in re.findall(r"read as Unit (\S+?)[,.]", renum.message):
        assert new in want, new
    got = {u.unit for u in rr.units}
    assert len(got & set(want)) >= 214
    errors = " ".join(f.message for f in rr.result.flags if f.severity == "error")
    for u in got - set(want):  # '66' for 6306 is two digits off, so it stays misnamed and the order check names it
        assert f"before Unit {u} " in errors or f"Unit {u} comes before" in errors, u
    fixes = next(f for f in rr.result.flags if "charge(s) were misread and corrected" in f.message)
    fixed = re.findall(r"Unit (\S+) \S+(?: \(read again\))? read as", fixes.message)
    # How many charges get fixed depends on the Tesseract build: Ubuntu's 5.3.4 (Linux CI, OYU_OCR_REFERENCE=1)
    # fixes 4; the build on an ARM Windows PC fixed 3 (Dec 21). Any build must fix at least one, and only to the
    # owner's amounts (checked below).
    assert fixed
    if os.environ.get("OYU_OCR_REFERENCE"):
        assert len(fixed) >= 4, fixed
    # Every unit whose rent still differs from the owner's is named in an error (its charges miss its Total line).
    for u in rr.units:
        if u.unit in want and abs((u.rent or 0) - (want[u.unit].rent or 0)) >= 0.005:
            assert f"Unit {u.unit}:" in errors, u.unit
    if os.environ.get("OYU_OCR_REFERENCE") and _tesseract_version().startswith("5.3."):
        # With second looks at the charges (a faint 5 read as 8: petrent 35 as 38) and status words run into dirt or
        # into the next column ('486Occupred', '980 §«=6— Occupied'): 200 occupied units, in-place rent off by one
        # unit's misread $10 (7202, an error). Before: 198 occupied, about 1% low.
        m = {x.name: x.value for x in rr.result.metrics}
        assert m["Occupied units"] == WE["rent_roll"]["occupied"]
        assert abs(m["In-place rent, occupied units (monthly)"] - WE["rent_roll"]["inplace_rent_occupied"]) <= 20
    # Where the charge and the Total line could each be one character off (65.06 / 1,547.00), it stays an error.
    for unit in fixed:
        u = next(x for x in rr.units if x.unit == unit)
        assert sorted(a for _c, a, _r in u.charges) == sorted(a for _c, a, _r in want[unit].charges), unit
    # Every market rent that differs from the owner's file is named in the floorplan warning, unless it reads as
    # another rent that floorplan really has (B1 Reno is 1,810 or 1,820): then no unit check can see it, and the
    # file's total market rent not tying is the error that says the column holds a misread.
    odd = next(f.message for f in rr.result.flags if "same floorplan" in f.message)
    plan_rents = {}
    for w in want.values():
        plan_rents.setdefault(w.floorplan, set()).add(w.market_rent)
    total_error = any(f.severity == "error" and "total market rent" in f.message for f in rr.result.flags)
    for u in rr.units:
        w = want.get(u.unit)
        if w and u.market_rent is not None and u.market_rent != w.market_rent:
            named = f"Unit {u.unit} " in odd or f" {u.unit}," in odd or f" {u.unit}." in odd
            assert named or (u.market_rent in plan_rents[w.floorplan] and total_error), u.unit


# ---------- A/R aging ----------

AR_HEAD = ["Unit", "Resident", "Name", "Status", "Charge Code", "Total Unpaid", "0-30", "31-60", "61-90", "Over 90", "Prepaid", "Net Bal"]


def _ar(units: list[tuple[str, str, list[list]]], scanned: bool = True) -> PdfGrid:
    """units: (unit on the resident line, unit on its Total line, charge rows [code, total, b0, b1, b2, b3, prepaid, net]).
    The Total lines and the section / grand totals are the true sums (`_AR_TRUE` charge rows), so misreads show as gaps."""
    rows: list[list] = [AR_HEAD, ["Current Residents"] + [None] * 11]
    sec = [0.0] * 7
    for (line_unit, total_unit, charges), true in zip(units, _AR_TRUE):
        rows.append([line_unit, "t0001", "Doe, Pat", "Current"] + [None] * 8)
        rows += [[None] * 4 + ch for ch in charges]
        tot = [round(sum(ch[k] for ch in true), 2) for k in range(1, 8)]
        rows.append([None] * 4 + [f"Total {total_unit}", *tot])
        sec = [round(a + b, 2) for a, b in zip(sec, tot)]
    rows.append([None] * 4 + ["Total Current", *sec])
    rows.append([None] * 4 + ["Grand Total", *sec])
    g = PdfGrid([[Cell(v, f"a.pdf p1!{chr(65 + j)}{i + 1}") for j, v in enumerate(r)] for i, r in enumerate(rows)])
    g.scanned = scanned
    g.tie_tolerance = 0.005 if scanned else 1.0
    return g


_AR_TRUE = [
    [["rent", 1200.0, 1200.0, 0.0, 0.0, 0.0, 0.0, 1200.0], ["rubs", 78.0, 78.0, 0.0, 0.0, 0.0, 0.0, 78.0]],
    [["rent", 2400.0, 1200.0, 1200.0, 0.0, 0.0, 0.0, 2400.0], ["latefee", 75.0, 0.0, 75.0, 0.0, 0.0, 0.0, 75.0]],
    [["rent", 1350.0, 0.0, 0.0, 0.0, 1350.0, 0.0, 1350.0], ["damages", 512.5, 0.0, 0.0, 0.0, 512.5, 0.0, 512.5]],
]


def _ar_units(**changes) -> list:
    units = [("5101", "5101", [list(c) for c in _AR_TRUE[0]]), ("5102", "5102", [list(c) for c in _AR_TRUE[1]]),
             ("5103", "5103", [list(c) for c in _AR_TRUE[2]])]
    for k, v in changes.items():
        units[int(k[1:])] = v
    return units


def test_ar_scan_misread_bucket_is_fixed_from_the_row_and_the_unit_total():
    from oyu.ar import read_aging

    bad = [list(c) for c in _AR_TRUE[2]]
    bad[1][5] = 812.5  # damages over-90 512.50 read with an 8 for the 5
    ag = read_aging(_ar(_ar_units(u2=("5103", "5103", bad))), "a.pdf")
    assert ag.residents[2].buckets == [0.0, 0.0, 0.0, 1862.5]
    assert any("read as '812.5' is 512.50" in f.message and f.severity == "warning" for f in ag.flags)
    assert not [f for f in ag.flags if f.severity == "error"]
    typed = read_aging(_ar(_ar_units(u2=("5103", "5103", bad)), scanned=False), "a.pdf")  # a typed file is never changed
    assert not [f for f in typed.flags if "misread on the scan" in f.message]


def test_ar_scan_unit_number_read_two_ways():
    from oyu.ar import read_aging

    ag = read_aging(_ar(_ar_units(u1=("102", "5102", [list(c) for c in _AR_TRUE[1]]),
                                  u2=("5103", "5108", [list(c) for c in _AR_TRUE[2]]))), "a.pdf")
    assert [r.unit for r in ag.residents] == ["5101", "5102", "5103"]  # 102 -> 5102 (shaped like the others); 5103 kept
    msgs = " ".join(f.message for f in ag.flags)
    assert "Unit 5102 ('102' / '5102')" in msgs and "'5103' / '5108'" in msgs
    assert not [f for f in ag.flags if f.severity == "error"]  # both total lines are this unit's, so every total ties


@needs_ocr
def test_rough_ar_scan_ties_to_the_owners_totals():
    from oyu.ar import read_ar

    want = WE["ar_aging"]
    ag = read_ar((WREN / "wrenfield-commons-ar-aging-scanned.pdf").read_bytes(), "wrenfield-commons-ar-aging-scanned.pdf")
    assert [round(sum(r.buckets[k] for r in ag.residents), 2) for k in range(4)] == want["buckets_all"]
    assert round(sum(r.prepay for r in ag.residents), 2) == want["prepaid_all"]
    assert round(sum(r.net for r in ag.current), 2) == want["current_net_balance"]
    assert round(sum(r.net for r in ag.past), 2) == want["former_total"]
    assert (len(ag.current), len(ag.past)) == (want["residents_current_with_balance"], want["residents_former"])
    assert any(f.message.startswith("'Grand Total' ties") for f in ag.flags)
    assert any("'7206' / '7306'" in f.message for f in ag.flags)  # the one unit number it can't settle is named
