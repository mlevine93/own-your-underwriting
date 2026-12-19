"""Template fill, part two: the whole rent roll and T-12 into a firm's own model, a map drafted from its labels,
and a map kept inside the template.

Templates are made-up firm models in four layouts (scripts/make_template_samples.py, tests/fixtures/templates/);
their hand-written maps are in that folder's expected.json. Expected numbers come from samples/expected.json
(Larkspur Flats) and samples/wrenfield-commons/expected.json, never from running the parser."""

from __future__ import annotations

import io
import json
import zipfile
from pathlib import Path

import pytest
from openpyxl import load_workbook

from oyu.cli import main as cli
from oyu.fill import MapEntry, deal_values, fill_template, load_fill_map, map_to_csv
from oyu.fill_suggest import suggest_map
from oyu.pipeline import process

try:
    from test_partial_t12 import six
    from test_workbook import needs_lo, recalculated
except ImportError:  # pragma: no cover
    from tests.test_partial_t12 import six
    from tests.test_workbook import needs_lo, recalculated

ROOT = Path(__file__).resolve().parent.parent
TPL = ROOT / "tests" / "fixtures" / "templates"
TE = json.loads((TPL / "expected.json").read_text())
LE = json.loads((ROOT / "samples" / "expected.json").read_text())
WDIR = ROOT / "samples" / "wrenfield-commons"
WE = json.loads((WDIR / "expected.json").read_text())
A, B, C, D = "firm-a-inputs-and-tabs.xlsx", "firm-b-one-page.xlsx", "firm-c-monthly.xlsx", "firm-d-map-sheet.xlsx"


def tpl(name: str) -> bytes:
    return (TPL / name).read_bytes()


def expected_map(name: str) -> list[MapEntry]:
    return [MapEntry(*e) for e in TE[name]["map"]]


def cell(wb, ref: str):
    sheet, c = ref.split("!")
    return wb[sheet][c].value


@pytest.fixture(scope="module")
def larkspur():
    s = ROOT / "samples"
    r = process(rent_roll=((s / "larkspur-flats-rent-roll.xlsx").read_bytes(), "rr.xlsx"), t12=((s / "larkspur-flats-t12.xlsx").read_bytes(), "t12.xlsx"))
    return deal_values(r)


@pytest.fixture(scope="module")
def wrenfield():
    r = process(rent_roll=((WDIR / "wrenfield-commons-rent-roll.xlsx").read_bytes(), "rr.xlsx"),
                t12=((WDIR / "wrenfield-commons-t12.xlsx").read_bytes(), "t12.xlsx"))
    return deal_values(r)


# ---------- the map helper ----------

@pytest.mark.parametrize("name", [A, B, C])
def test_drafted_map_matches_the_hand_written_one(name):
    got = {(s.sheet, s.cell, s.key, s.rows) for s in suggest_map(tpl(name))}
    assert got == {tuple(e) for e in TE[name]["map"]}


def test_draft_never_proposes_a_formula_cell_or_the_firms_own_columns():
    wb = load_workbook(io.BytesIO(tpl(B)))
    for s in suggest_map(tpl(B)):
        v = wb[s.sheet][s.cell].value
        assert not (isinstance(v, str) and v.startswith("="))
        assert not s.cell.startswith("E")  # the Pro Forma column is the firm's assumptions
    keys = [s.key for s in suggest_map(tpl(A))]
    assert len(keys) == len(set(keys))


def test_draft_marks_judgment_calls():
    sugg = {s.key: s for s in suggest_map(tpl(A))}
    assert sugg["t12.label"].check and "check it's enough" in sugg["t12.label"].why  # no total row under the T-12 block
    assert not sugg["rr.unit"].check and "total" in sugg["rr.unit"].why  # stops above the Total row
    assert not sugg["t12_payroll"].check and "T-12" in sugg["t12_payroll"].why


# ---------- firm A: inputs, a rent roll block, a T-12 line drop, a formula summary ----------

def test_rent_roll_and_t12_tables_land_row_by_row(larkspur):
    res = fill_template(tpl(A), larkspur, expected_map(A))
    assert not [p for p in res.problems if p[0] == "error"]
    wb = load_workbook(io.BytesIO(res.data))
    rr = wb["Rent Roll"]
    units = [rr.cell(r, 1).value for r in range(4, 404)]
    filled = [u for u in units if u is not None]
    assert len(filled) == LE["rent_roll"]["total_units"]
    assert filled == units[: len(filled)]  # one unit per row from the top, no gaps
    assert not any(str(u).startswith("OLD-") for u in units)  # the last deal's units are gone
    assert rr["C404"].value == "=SUM(C4:C403)"  # the firm's total row is untouched
    assert sum(rr.cell(r, 3).value or 0 for r in range(4, 404)) == LE["rent_roll"]["total_sqft"]
    assert sum(rr.cell(r, 4).value or 0 for r in range(4, 404)) == pytest.approx(LE["rent_roll"]["market_rent_monthly"])
    occ = [rr.cell(r, 5).value for r in range(4, 404) if rr.cell(r, 6).value == "Occupied"]
    assert len(occ) == LE["rent_roll"]["occupied"] and sum(occ) == pytest.approx(LE["rent_roll"]["inplace_rent_occupied"])
    drop = wb["T12 Drop"]
    lines = [drop.cell(r, 1).value for r in range(3, 203) if drop.cell(r, 1).value]
    assert len(lines) == LE["t12"]["line_items"]
    payroll = sum(sum(drop.cell(r, c).value or 0 for c in range(3, 15)) for r in range(3, 203) if drop.cell(r, 2).value == "Payroll")
    assert payroll == pytest.approx(LE["t12"]["categories"]["payroll"])
    assert drop["O3"].value == "=SUM(C3:N3)"  # the firm's own total formulas stay
    inputs = wb["Inputs"]
    assert inputs["D6"].value == LE["rent_roll"]["total_units"]
    assert inputs["D14"].value == pytest.approx(LE["t12"]["categories"]["payroll"])
    assert inputs["D22"].value == pytest.approx(LE["t12"]["noi"])
    assert inputs["D20"].value == "=SUM(D14:D19)" and inputs["F14"].value == "=D14*1.03"


@needs_lo
def test_the_firms_own_summary_recalculates_to_the_right_numbers(larkspur):
    wb = recalculated(fill_template(tpl(A), larkspur, expected_map(A)).data)
    s = TE[A]["summary"]
    assert cell(wb, s["units"]) == LE["rent_roll"]["total_units"]
    assert cell(wb, s["occupied"]) == LE["rent_roll"]["occupied"]
    assert cell(wb, s["market"]) == pytest.approx(LE["rent_roll"]["market_rent_monthly"])
    assert cell(wb, s["inplace"]) == pytest.approx(LE["rent_roll"]["inplace_rent_occupied"])
    assert cell(wb, s["payroll"]) == pytest.approx(LE["t12"]["categories"]["payroll"])
    assert cell(wb, s["income"]) == pytest.approx(LE["t12"]["total_income"])
    assert cell(wb, s["expenses"]) == pytest.approx(LE["t12"]["total_expenses"])
    assert cell(wb, s["noi"]) == pytest.approx(LE["t12"]["noi"])


@needs_lo
def test_wrenfield_216_units_fill_the_same_template(wrenfield):
    res = fill_template(tpl(A), wrenfield, expected_map(A))
    wb = recalculated(res.data)
    s = TE[A]["summary"]
    assert cell(wb, s["units"]) == WE["rent_roll"]["total_units"]
    assert cell(wb, s["market"]) == pytest.approx(WE["rent_roll"]["market_rent_monthly"])
    assert cell(wb, s["inplace"]) == pytest.approx(WE["rent_roll"]["inplace_rent_occupied"])
    # The insurance claim has no category until the analyst picks one (ANSWER_KEY.md), so a model that adds up by
    # category leaves it out. The fill says so, naming the line, instead of letting the total be quietly short.
    claim = WE["t12"]["one_time_items"]["Insurance Claim Proceeds"]
    assert any(sev == "warning" and "Insurance Claim Proceeds" in m and "no category" in m for sev, m in res.problems)
    assert cell(wb, s["income"]) == pytest.approx(WE["t12"]["total_income"] - claim)
    assert cell(wb, s["expenses"]) == pytest.approx(WE["t12"]["total_expenses"])
    assert cell(wb, s["noi"]) == pytest.approx(WE["t12"]["noi"] - claim)


def test_a_deal_too_big_for_the_block_is_refused_not_cut_short(wrenfield):
    small = [MapEntry(e.sheet, e.cell, e.key, 200 if e.key.startswith("rr.") else e.rows) for e in expected_map(A)]
    res = fill_template(tpl(A), wrenfield, small)
    errors = [m for sev, m in res.problems if sev == "error"]
    assert len(errors) == 1 and "216 units" in errors[0] and "200 rows" in errors[0]
    rr = load_workbook(io.BytesIO(res.data))["Rent Roll"]
    assert rr["A4"].value == "OLD-001"  # nothing from the rent roll was written: the block is as it was
    assert not [w for w in res.written if w[2].startswith("rr.")]
    assert [w for w in res.written if w[2].startswith("t12.")]  # the T-12 still went in


def test_nothing_outside_the_mapped_cells_changes(larkspur):
    src = tpl(A)
    res = fill_template(src, larkspur, expected_map(A))
    before, after = load_workbook(io.BytesIO(src)), load_workbook(io.BytesIO(res.data))
    mapped = {(s, c) for s, c, _k, _v in res.written} | {(s, c) for s, c, _k in res.cleared}
    for ws in before.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if (ws.title, c.coordinate) not in mapped:
                    assert after[ws.title][c.coordinate].value == c.value, f"{ws.title}!{c.coordinate}"
    a, b = zipfile.ZipFile(io.BytesIO(src)), zipfile.ZipFile(io.BytesIO(res.data))
    assert a.namelist() == b.namelist()
    for name in a.namelist():
        if "worksheets/sheet" not in name and name not in ("xl/workbook.xml", "xl/styles.xml"):
            assert a.read(name) == b.read(name), name  # chart, defined names, everything else: byte for byte
    assert b"PurchasePrice" in b.read("xl/workbook.xml")
    assert b"<dataValidation" in b.read("xl/worksheets/sheet1.xml")


# ---------- firm B: one page, T12 / T3 Ann. / Pro Forma columns ----------

@needs_lo
def test_one_page_model_from_the_drafted_map(larkspur):
    res = fill_template(tpl(B), larkspur, [s.entry for s in suggest_map(tpl(B))])
    wb = recalculated(res.data)
    e = TE[B]
    assert cell(wb, e["egi_t12"]) == pytest.approx(LE["t12"]["total_income"])
    assert cell(wb, e["opex_t12"]) == pytest.approx(LE["t12"]["total_expenses"])
    assert cell(wb, e["noi_t12"]) == pytest.approx(LE["t12"]["noi"])
    assert cell(wb, e["noi_t3"]) == pytest.approx(LE["t12"]["noi_t3"])
    assert wb["Model"]["B4"].value == LE["rent_roll"]["total_units"]


# ---------- firm C: category by month ----------

def test_monthly_rows_land_across(larkspur):
    res = fill_template(tpl(C), larkspur, expected_map(C))
    ws = load_workbook(io.BytesIO(res.data))["Historicals"]
    r = TE[C]["payroll_row"]
    assert ws["B5"].value == "Dec 2025" and ws["M5"].value == "Nov 2026"  # the statement's own months, oldest first
    assert sum(ws.cell(r, c).value for c in range(2, 14)) == pytest.approx(LE["t12"]["categories"]["payroll"])
    assert ws[f"N{r}"].value == f"=SUM(B{r}:M{r})"


@needs_lo
def test_monthly_history_recalculates(larkspur):
    wb = recalculated(fill_template(tpl(C), larkspur, expected_map(C)).data)
    e = TE[C]
    assert cell(wb, e["noi_t12"]) == pytest.approx(LE["t12"]["noi"])
    assert cell(wb, e["value"]) == pytest.approx(LE["t12"]["noi"] / 0.055)


def test_monthly_totals_add_up_to_the_statement(larkspur):
    assert sum(larkspur["t12m.total_income"]) == pytest.approx(LE["t12"]["total_income"])
    assert sum(larkspur["t12m.total_opex"]) == pytest.approx(LE["t12"]["total_expenses"])
    assert sum(larkspur["t12m.noi"]) == pytest.approx(LE["t12"]["noi"])


def test_a_six_month_statement_empties_the_other_months_and_says_so():
    v = deal_values(six())
    res = fill_template(tpl(C), v, expected_map(C))
    ws = load_workbook(io.BytesIO(res.data))["Historicals"]
    r = TE[C]["payroll_row"]
    assert all(ws.cell(r, c).value is None for c in range(8, 14))  # months 7-12: empty, never a guess
    assert any(sev == "warning" and "6 months, not 12" in m for sev, m in res.problems)


# ---------- firm D: the map lives in the template ----------

@needs_lo
def test_a_template_with_its_own_map_sheet_needs_no_map(larkspur):
    res = fill_template(tpl(D), larkspur)
    wb = recalculated(res.data)
    assert wb["Deal"]["B2"].value == LE["rent_roll"]["total_units"]
    assert wb["Deal"]["B3"].value == pytest.approx(LE["t12"]["noi"])
    assert cell(wb, TE[D]["occupied_rent"]) == pytest.approx(LE["rent_roll"]["inplace_rent_occupied"])
    assert wb["OYU Map"]["C2"].value == "property_name"  # the map sheet travels with the file, unchanged


# ---------- conflicts ----------

def test_a_formula_inside_a_block_is_kept_and_is_an_error(larkspur):
    from openpyxl import Workbook

    wb = Workbook()
    ws = wb.active
    ws.title = "RR"
    ws["B10"] = "=1+1"
    buf = io.BytesIO()
    wb.save(buf)
    res = fill_template(buf.getvalue(), larkspur, load_fill_map("sheet,cell,key,rows\nRR,A2,rr.unit,60\nRR,B2,rr.rent,60\n"))
    out = load_workbook(io.BytesIO(res.data))["RR"]
    assert out["B10"].value == "=1+1"
    assert any(sev == "error" and "B10" in m and "rr.rent" in m for sev, m in res.problems)
    assert out["A49"].value is not None and out["A50"].value is None  # every unit still in, 48 rows from row 2


def test_merged_cells_and_overlapping_maps(larkspur):
    from openpyxl import Workbook

    wb = Workbook()
    ws = wb.active
    ws.title = "In"
    ws.merge_cells("B2:C2")
    buf = io.BytesIO()
    wb.save(buf)
    res = fill_template(buf.getvalue(), larkspur, load_fill_map("sheet,cell,key\nIn,C2,units\nIn,B2,t12_noi\n"))
    why = {c: w for _s, c, _k, w in res.skipped}
    assert "merged cells B2:C2" in why["C2"] and ("In", "B2", "t12_noi", pytest.approx(LE["t12"]["noi"])) in res.written
    with pytest.raises(ValueError, match="Two rows of the map write In!A5"):
        fill_template(buf.getvalue(), larkspur, load_fill_map("sheet,cell,key,rows\nIn,A2,rr.unit,10\nIn,A5,units,\n"))


def test_map_rows_are_checked():
    with pytest.raises(ValueError, match="row 2: rr.unit fills one row per unit"):
        load_fill_map("sheet,cell,key\nRR,A2,rr.unit\n")
    with pytest.raises(ValueError, match="rows only goes with"):
        load_fill_map("sheet,cell,key,rows\nIn,D6,units,5\n")
    with pytest.raises(ValueError, match="whole number"):
        load_fill_map("sheet,cell,key,rows\nRR,A2,rr.unit,lots\n")
    m = load_fill_map("sheet,cell,key,rows,why\nRR,A2,rr.unit,50,from the header\nIn,D6,units,,\n")
    assert m == [MapEntry("RR", "A2", "rr.unit", 50), MapEntry("In", "D6", "units", None)]
    assert load_fill_map(map_to_csv(m)) == m


def test_no_resident_names_in_the_rent_roll_keys(larkspur):
    assert not [k for k in larkspur if k.startswith("rr.") and ("tenant" in k or "resident" in k or "name" in k)]


# ---------- CLI and web ----------

def test_cli_suggest_then_fill(tmp_path):
    t = tmp_path / "our model.xlsx"
    t.write_bytes(tpl(A))
    assert cli(["--suggest-map", str(t)]) == 0
    draft = tmp_path / "our model map (draft).csv"
    assert draft.exists() and "rr.unit" in draft.read_text() and "why" in draft.read_text().splitlines()[0]
    s = ROOT / "samples"
    assert cli([str(s / "larkspur-flats-rent-roll.xlsx"), str(s / "larkspur-flats-t12.xlsx"), "--fill", str(t), "--fill-map", str(draft)]) == 0
    out = load_workbook(tmp_path / "our model (filled).xlsx")
    assert out["Inputs"]["D6"].value == LE["rent_roll"]["total_units"]
    assert t.read_bytes() == tpl(A)


def test_web_suggest_and_fill_with_tables():
    from fastapi.testclient import TestClient

    from oyu.web import app

    c = TestClient(app)
    r = c.post("/api/fill/suggest", files={"template": (A, tpl(A))})
    assert r.status_code == 200
    body = r.json()
    assert {(x["sheet"], x["cell"], x["key"], x["rows"]) for x in body["suggestions"]} == {tuple(e) for e in TE[A]["map"]}
    unit = next(x for x in body["suggestions"] if x["key"] == "rr.unit")
    assert unit["what"] == "Unit"
    s = ROOT / "samples"
    files = {"rent_roll": ("rr.xlsx", (s / "larkspur-flats-rent-roll.xlsx").read_bytes()), "t12": ("t12.xlsx", (s / "larkspur-flats-t12.xlsx").read_bytes()),
             "template": (A, tpl(A)), "fill_map": ("map.csv", body["csv"].encode())}
    r = c.post("/api/fill", files=files)
    assert r.status_code == 200
    info = json.loads(r.headers["X-OYU-Fill"])
    assert info["cleared"] > 0 and not [p for p in info["problems"] if p["severity"] == "error"]
    assert load_workbook(io.BytesIO(r.content))["Rent Roll"]["A4"].value is not None
    assert c.post("/api/fill/suggest", files={"template": ("old.xls", b"x")}).status_code == 422
