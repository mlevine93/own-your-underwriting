"""Scanned (picture-only) PDF rent rolls and T-12s, read with OCR on this computer (oyu/ocr.py + oyu/pdf.py).

Two kinds of scan:
  - tests/fixtures/scan/: "office scans" (200 dpi, a little crooked, a few specks) of our own text PDFs, built by
    scripts/make_scan_samples.py. The answers are the ones already written for the source files (samples/expected.json,
    samples/wrenfield-commons/expected.json), from the generators' data, never from the parser.
  - samples/wrenfield-commons/*-scanned.pdf: rough scans (110 dpi, blurred, speckled). OCR misreads plenty there; the
    test is that no wrong number gets through without a flag.

The rule under test: never a silent wrong number. Every T-12 line whose months differ from the source data carries an
error; a misread rent or market rent shows up in a tie-out error; a value OCR can't read cleanly is left as text.
Tests that run OCR are skipped where Tesseract isn't installed (CI installs it).
"""

from __future__ import annotations

import json
from datetime import date
from pathlib import Path

import pytest

from oyu import ocr
from oyu.pdf import PdfError, PdfGrid, _ocr_formats, _shape, read_pdf
from oyu.pipeline import process
from oyu.readers import Cell, read_path
from oyu.rentroll import _status_near, parse_rent_roll, pick_sheet
from oyu.readers import read_sheets
from oyu.t12 import parse_t12

ROOT = Path(__file__).resolve().parent.parent
SCAN = ROOT / "tests" / "fixtures" / "scan"
WREN = ROOT / "samples" / "wrenfield-commons"
LARK = json.loads((ROOT / "samples" / "expected.json").read_text())
WE = json.loads((WREN / "expected.json").read_text())
AS_OF = date(2026, 11, 30)

needs_ocr = pytest.mark.skipif(ocr.missing() is not None, reason=f"OCR not available here: {ocr.missing()}")


def load(path: Path) -> tuple[bytes, str]:
    return path.read_bytes(), path.name


def errors_about(flags, label: str, refs: list[str]) -> list:
    return [f for f in flags if f.severity == "error" and (f"'{label}'" in f.message or f.ref in refs)]


# ---------- office scans: read right ----------

@needs_ocr
def test_larkspur_rent_roll_scan_matches_expected():
    report = process(rent_roll=load(SCAN / "larkspur-rent-roll-scan.pdf"), as_of=AS_OF)
    e = LARK["rent_roll"]
    r = report.rent_roll.result
    assert r.metric("Total units") == e["total_units"]
    assert r.metric("Occupied units") == e["occupied"]
    assert r.metric("Vacant units") == e["vacant"]
    assert r.metric("Non-revenue units (model/down)") == e["non_revenue"]
    assert r.metric("Market rent, all units (monthly)") == pytest.approx(e["market_rent_monthly"], abs=0.005)
    assert r.metric("In-place rent, occupied units (monthly)") == pytest.approx(e["inplace_rent_occupied"], abs=0.005)
    assert r.metric("Loss-to-lease (monthly)") == pytest.approx(e["loss_to_lease_monthly"], abs=0.005)
    assert r.metric("Total rentable sq ft") == pytest.approx(e["total_sqft"])
    assert not [f for f in report.flags if f.severity == "error"]
    assert any("Total market rent ties" in f.message for f in report.flags)
    note = next(f for f in report.flags if "scanned picture" in f.message)
    assert note.severity == "warning" and "nothing was sent anywhere" in note.message
    assert "compare them with the scan" in note.message  # says plainly what no total checks


@needs_ocr
def test_larkspur_t12_scan_matches_expected():
    report = process(t12=load(SCAN / "larkspur-t12-scan.pdf"))
    e = LARK["t12"]
    r = report.t12.result
    assert r.metric("Total income (T-12)") == pytest.approx(e["total_income"], abs=0.005)
    assert r.metric("Total operating expenses (T-12)") == pytest.approx(e["total_expenses"], abs=0.005)
    assert r.metric("NOI (T-12)") == pytest.approx(e["noi"], abs=0.005)
    assert r.metric("NOI (T-3 annualized)") == pytest.approx(e["noi_t3"], abs=0.005)
    assert len(report.t12.items) == e["line_items"]
    by_cat: dict[str, float] = {}
    for it in report.t12.items:
        by_cat[it.category] = by_cat.get(it.category, 0) + it.total
    for cat, total in e["categories"].items():
        assert by_cat.get(cat, 0) == pytest.approx(total, abs=0.005), cat
    assert not [f for f in report.flags if f.severity == "error"]
    assert any("NOI ties" in f.message for f in report.flags)


def _wrenfield_lines() -> dict[str, list[float]]:
    """Each Wrenfield T-12 line's 12 months from the owner's Excel file (test_wrenfield.py checks that file against
    expected.json)."""
    t = parse_t12(next(read_sheets(*load(WREN / "wrenfield-commons-t12.xlsx"))))
    return {i.label: i.months for i in t.items}


def _no_silent_t12_misses(grid) -> tuple[int, int]:
    """(lines read exactly, lines wrong but flagged). Fails on any wrong line without an error flag."""
    truth = _wrenfield_lines()
    tt = parse_t12(grid)
    assert tt.n_months == 12
    exact = flagged = 0
    for k, it in enumerate(tt.items):
        want = truth.get(it.label) or list(truth.values())[k]  # a misread label: compare by position
        if all(abs(a - b) < 0.005 for a, b in zip(it.months, want)):
            exact += 1
            continue
        assert errors_about(tt.result.flags, it.label, [it.row_ref, it.total_ref, *it.month_refs]), f"silent wrong line: {it.label}"
        flagged += 1
    noi = tt.result.metric("NOI (T-12)")
    if abs(noi - WE["t12"]["noi"]) >= 0.005:
        assert any(f.severity == "error" and f.message.startswith("NOI doesn't tie") for f in tt.result.flags)
    return exact, flagged


@needs_ocr
def test_wrenfield_t12_office_scan_no_silent_misses():
    grid = read_pdf(*load(SCAN / "wrenfield-t12-scan.pdf"))
    exact, flagged = _no_silent_t12_misses(grid)
    assert exact >= 76, (exact, flagged)  # 82 lines; a floor, so a worse reader shows up here


# ---------- rough scans: wrong numbers are flagged, never silent ----------

@needs_ocr
def test_wrenfield_rough_t12_scan_no_silent_misses():
    grid = read_pdf(*load(WREN / "wrenfield-commons-t12-scanned.pdf"))
    assert grid.scanned and grid.tie_tolerance < 0.01
    exact, flagged = _no_silent_t12_misses(grid)
    assert exact >= 30, (exact, flagged)


@needs_ocr
def test_wrenfield_rough_rent_roll_scan_flags_what_it_misreads():
    grid = read_pdf(*load(WREN / "wrenfield-commons-rent-roll-scanned.pdf"))
    rr = parse_rent_roll(grid, as_of=AS_OF)
    # Per-unit answers aren't in expected.json; the Excel copy is (test_wrenfield.py checks it against expected.json).
    xl = parse_rent_roll(pick_sheet(read_sheets(*load(WREN / "wrenfield-commons-rent-roll.xlsx"))), as_of=AS_OF)
    want = {u.unit: u for u in xl.units}
    errors = [f.message for f in rr.result.flags if f.severity == "error"]
    total_rent_error = any("total market rent" in m for m in errors)
    for u in rr.units:
        w = want.get(u.unit)
        if w is None:
            continue  # a misread unit number: no data to compare
        if u.rent != w.rent:
            # in-place rent comes from the charge rows, tied to each unit's printed Total line
            assert any(f"Unit {u.unit}:" in m or f"Unit {u.unit} " in m or f" {u.unit}," in m or m.endswith(f" {u.unit}. Check each one.") for m in errors), u.unit
        if u.market_rent != w.market_rent:
            assert total_rent_error  # tied to the file's total row
    assert rr.result.metric("Market rent, all units (monthly)") == pytest.approx(WE["rent_roll"]["market_rent_monthly"], abs=0.005) or total_rent_error


@needs_ocr
def test_wrenfield_rough_ar_scan_ties_or_says_it_does_not():
    """The A/R reader ties every unit, section and grand total; on a rough scan the misreads surface there as errors."""
    from oyu.ar import read_ar

    ar = read_ar(*load(WREN / "wrenfield-commons-ar-aging-scanned.pdf"))
    errors = [f for f in ar.flags if f.severity == "error"]
    assert errors and any("Total" in f.message or "total line" in f.message for f in errors)
    assert any("scanned picture" in f.message for f in ar.flags)


# ---------- the pieces ----------

def test_well_formed_numbers():
    for ok in ("1,234.56", "(820.00)", "-45.00", "735", "11/30/2026", "4000-0000", "12.5%"):
        assert ocr.well_formed(ok), ok
    for bad in ("$,597.93", "13.073.06", "1,23,4.00", "§,597.93", "4.5000O"):
        assert not ocr.well_formed(bad), bad


def test_numberish_only_for_values():
    assert ocr._numberish("(8,451.12)") and ocr._numberish("§,597.93") and ocr._numberish("S,597.93")
    assert not ocr._numberish("1x1") and not ocr._numberish("A1") and not ocr._numberish("Unit 104")


def _col(values: list[str], ocr_flag: bool = True) -> tuple[PdfGrid, list]:
    grid = PdfGrid([[Cell(v, f"s.pdf p1!C{i + 1}")] for i, v in enumerate(values)])
    cells = [(i, 0, v, False) for i, v in enumerate(values)]
    return grid, cells


def test_comma_misread_as_period_is_repunctuated_from_the_column_format():
    """In a column printed 1,234.56, '22.100.00' is 22,100.00: the digits as read, the punctuation the column's."""
    vals = [f"{n},{n:03d}.00" for n in range(1, 12)] + ["22.100.00", "(1876.87)"]
    grid, cells = _col(vals)
    grid[11][0] = Cell("22.100.00", grid[11][0].ref)
    fixed, bad = _ocr_formats(grid, [(r, c, t, t == "22.100.00") for r, c, t, _ in cells])
    assert grid[11][0].value == 22100.00 and grid[12][0].value == -1876.87
    assert len(fixed) == 2 and not bad


def test_a_value_that_does_not_fit_its_column_is_left_as_text():
    vals = [f"{n},{n:03d}.00" for n in range(1, 21)] + ["13,436,168", "4.50000"]
    grid, cells = _col(vals)
    fixed, bad = _ocr_formats(grid, cells)
    assert [t for _, t in bad] == ["13,436,168", "4.50000"]
    assert grid[20][0].number is None and grid[21][0].number is None


def test_square_feet_with_a_period_for_a_comma():
    """'1.260' in a whole-number column is 1,260 square feet, not 1.26."""
    vals = [str(700 + i) for i in range(10)] + ["1.260"]
    grid, cells = _col(vals)
    fixed, bad = _ocr_formats(grid, cells)
    assert grid[10][0].value == 1260.0 and fixed and not bad
    assert _shape("1.260") == (True, 3)


def test_status_near_spelling():
    assert _status_near("Occupred") == ("occupied", "occupied")
    assert _status_near("Vacamt-Unrented")[0] == "vacant"
    assert _status_near("Zebra") == ("unknown", None)


def test_rent_roll_charge_total_line_is_tied_out():
    """One row per lease charge with a 'Total' line per unit: a misread charge is an error on that unit."""
    rows = [["Unit", "Status", "Market Rent", "Charge Code", "Amount"],
            ["101", "Occupied", "1,000.00", "rent", "950.00"], ["", "", "", "rubs", "50.00"], ["", "", "", "Total", "1,000.00"],
            ["102", "Occupied", "1,000.00", "rent", "980.00"], ["", "", "", "rubs", "50.00"], ["", "", "", "Total", "1,000.00"]]
    grid = [[Cell(_v(v), f"x!{chr(65 + j)}{i + 1}") for j, v in enumerate(r)] for i, r in enumerate(rows)]
    rr = parse_rent_roll(grid)
    bad = [f for f in rr.result.flags if f.severity == "error" and "Total line" in f.message]
    assert len(bad) == 1 and "Unit 102" in bad[0].message and "1,030.00" in bad[0].message


def _v(v: str):
    from oyu.readers import _normalize

    return _normalize(v) if v else None


def test_scan_tolerance_is_to_the_cent():
    """On a scan a $1 gap is a misread digit, not rounding: '3,326.00' for '3,325.00' must not tie."""
    hdr = ["Account Name"] + [f"{m} 2026" for m in ("Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec")] + ["Total"]
    row = ["Application Fees"] + ["100.00"] * 11 + ["101.00", "1,200.00"]
    grid = PdfGrid([[Cell(_v(v), f"t!{j}{i}") for j, v in enumerate(r)] for i, r in enumerate([hdr, row])])
    assert not [f for f in parse_t12(grid).result.flags if "sum to" in f.message]  # a text PDF: within $1
    grid.tie_tolerance = 0.005
    assert [f for f in parse_t12(grid).result.flags if f.severity == "error" and "sum to" in f.message]


def test_no_ocr_means_a_clear_refusal(monkeypatch):
    monkeypatch.setattr(ocr, "missing", lambda: "Tesseract (the free OCR program) isn't installed on this computer (see docs/SCANNED.md)")
    with pytest.raises(PdfError, match="Tesseract"):
        read_path(WREN / "wrenfield-commons-t12-scanned.pdf")


def test_browser_page_says_scans_need_the_installed_app(monkeypatch):
    monkeypatch.setattr(ocr.sys, "platform", "emscripten")
    assert "installed app" in ocr.missing()


def test_tesseract_path_from_env(monkeypatch, tmp_path):
    exe = tmp_path / "tesseract.exe"
    exe.write_text("")
    monkeypatch.setenv("OYU_TESSERACT", str(exe))
    assert ocr.tesseract_path() == str(exe)
    monkeypatch.setenv("OYU_TESSERACT", str(tmp_path / "missing.exe"))
    assert ocr.tesseract_path() is None


def test_windows_app_uses_its_bundled_tesseract(monkeypatch, tmp_path):
    """The Windows app ships Tesseract in a 'tesseract' folder next to its exe (packaging/windows/build.py)."""
    app = tmp_path / "OwnYourUnderwriting"
    (app / "tesseract" / "tessdata").mkdir(parents=True)
    (app / "tesseract" / "tesseract.exe").write_text("")
    monkeypatch.delenv("OYU_TESSERACT", raising=False)
    monkeypatch.setattr(ocr.sys, "frozen", True, raising=False)
    monkeypatch.setattr(ocr.sys, "executable", str(app / "OwnYourUnderwriting.exe"))
    assert ocr.bundled_dir() == str(app / "tesseract")
    assert ocr.tesseract_path() == str(app / "tesseract" / "tesseract.exe")

    seen = {}

    class Done:
        returncode, stdout, stderr = 0, b"ok", b""

    def fake_run(cmd, **kw):
        seen.update(cmd=cmd, env=kw["env"])
        return Done()

    monkeypatch.setattr(ocr.subprocess, "run", fake_run)
    from PIL import Image
    assert ocr._run(Image.new("L", (4, 4), 255), ["--psm", "6"]) == "ok"
    assert seen["cmd"][0] == str(app / "tesseract" / "tesseract.exe")
    assert seen["env"]["TESSDATA_PREFIX"] == str(app / "tesseract" / "tessdata")


def test_bundled_tesseract_only_inside_the_windows_app(monkeypatch, tmp_path):
    monkeypatch.setattr(ocr.sys, "frozen", False, raising=False)
    assert ocr.bundled_dir() is None
    monkeypatch.setattr(ocr.sys, "frozen", True, raising=False)
    monkeypatch.setattr(ocr.sys, "executable", str(tmp_path / "OwnYourUnderwriting.exe"))  # no tesseract folder
    assert ocr.bundled_dir() is None
