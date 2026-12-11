"""`oyu fill`: our numbers go into a copy of the user's own template, and nothing else in it changes.

The template is made up here (openpyxl), with a chart, data validation, a formula sheet and a note sheet.
Expected numbers come from samples/expected.json."""

from __future__ import annotations

import io
import json
import zipfile
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

from oyu.cli import main as cli
from oyu.fill import fill_template, link_values, load_fill_map
from oyu.pipeline import process

try:
    from test_workbook import needs_lo, recalculated
except ImportError:  # pragma: no cover
    from tests.test_workbook import needs_lo, recalculated

ROOT = Path(__file__).resolve().parent.parent
SAMPLES = ROOT / "samples"
E = json.loads((SAMPLES / "expected.json").read_text())
RR, T12 = SAMPLES / "larkspur-flats-rent-roll.xlsx", SAMPLES / "larkspur-flats-t12.xlsx"
MAP = """sheet,cell,key
Deal Inputs,D6,property_name
Deal Inputs,D7,rent_roll_as_of
Deal Inputs,D12,units
Deal Inputs,D20,t12_noi
Deal Inputs,D21,t3a_noi
Deal Inputs,D30,subsidized_units
Deal Inputs,F12,t12_total_income
Deal Inputs,D40,not_a_key
Deal Inputs,D25,t12_taxes
"""


def template(names: bool = False) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Deal Inputs"
    ws["B6"], ws["B12"], ws["B20"] = "Property", "Units", "NOI"
    ws["D12"] = 999  # a stale number from the last deal: gets replaced
    ws["D25"] = "=1000*12"  # a formula where the map points: must be skipped
    ws["D12"].number_format = "#,##0"
    dv = DataValidation(type="whole", operator="greaterThan", formula1="0")
    ws.add_data_validation(dv)
    dv.add("D12")
    model = wb.create_sheet("Model")
    model["A2"], model["B2"] = "NOI per unit", "='Deal Inputs'!D20/'Deal Inputs'!D12"
    model["A3"], model["B3"] = "Value at a 5.5% cap", "='Deal Inputs'!D20/0.055"
    for r, v in enumerate([10, 20, 30], start=5):
        model.cell(row=r, column=1, value=v)
    chart = BarChart()
    chart.add_data(Reference(model, min_col=1, min_row=5, max_row=7))
    model.add_chart(chart, "D5")
    notes = wb.create_sheet("Notes")
    notes["A1"] = "Our firm's notes stay exactly as they are."
    if names:
        for key, cell in (("units", "$D$12"), ("t12_noi", "$D$20")):
            wb.defined_names[f"oyu_{key}"] = DefinedName(f"oyu_{key}", attr_text=f"'Deal Inputs'!{cell}")
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


@pytest.fixture(scope="module")
def values():
    return link_values(process(rent_roll=(RR.read_bytes(), RR.name), t12=(T12.read_bytes(), T12.name)))


def test_mapped_cells_get_the_numbers(values):
    res = fill_template(template(), values, load_fill_map(MAP))
    ws = load_workbook(io.BytesIO(res.data))["Deal Inputs"]
    assert ws["D6"].value == "Larkspur Flats (sample data)"
    assert ws["D7"].value.date().isoformat() == E["as_of"]
    assert ws["D7"].is_date  # shown as a date, not 46356
    assert ws["D12"].value == E["rent_roll"]["total_units"]  # replaced the stale 999
    assert ws["D12"].number_format == "#,##0"  # the template's own format kept
    assert ws["D20"].value == pytest.approx(E["t12"]["noi"])
    assert ws["D21"].value == pytest.approx(E["t12"]["noi_t3"])
    assert ws["F12"].value == pytest.approx(E["t12"]["total_income"])  # a cell in an existing row, right of D12


def test_formulas_blanks_and_unknown_keys_are_skipped_and_reported(values):
    res = fill_template(template(), values, load_fill_map(MAP))
    ws = load_workbook(io.BytesIO(res.data))["Deal Inputs"]
    assert ws["D25"].value == "=1000*12"  # formula left alone
    assert ws["D30"].value is None  # no subsidized units in this deal: left blank, not 0
    why = {c: w for _, c, _, w in res.skipped}
    assert "formula" in why["D25"] and "blank for this deal" in why["D30"] and "unknown key" in why["D40"]
    assert len(res.written) == 6


def test_overwrite_formulas_when_asked(values):
    res = fill_template(template(), values, load_fill_map(MAP), overwrite_formulas=True)
    assert load_workbook(io.BytesIO(res.data))["Deal Inputs"]["D25"].value == pytest.approx(E["t12"]["categories"]["taxes"])


def test_nothing_else_in_the_file_changes(values):
    src = template()
    res = fill_template(src, values, load_fill_map(MAP))
    a, b = zipfile.ZipFile(io.BytesIO(src)), zipfile.ZipFile(io.BytesIO(res.data))
    assert a.namelist() == b.namelist()
    inputs = "xl/worksheets/sheet1.xml"
    for name in a.namelist():
        if name not in (inputs, "xl/workbook.xml", "xl/styles.xml"):
            assert a.read(name) == b.read(name), name  # chart, other sheets: byte for byte
    # Styles: the as-of date went into a cell with no date format, so one date format is appended. Nothing existing moves.
    import re
    xfs = lambda x: re.findall(rb"<xf\b[^>]*?(?:/>|>.*?</xf>)", re.search(rb"<cellXfs\b.*?</cellXfs>", x, re.S).group(0), re.S)  # noqa: E731
    old_xfs, new_xfs = xfs(a.read("xl/styles.xml")), xfs(b.read("xl/styles.xml"))
    assert new_xfs[: len(old_xfs)] == old_xfs and len(new_xfs) == len(old_xfs) + 1
    strip = lambda x: re.sub(rb"<cellXfs\b.*?</cellXfs>", b"", x, flags=re.S)  # noqa: E731
    assert strip(a.read("xl/styles.xml")) == strip(b.read("xl/styles.xml"))
    assert b'fullCalcOnLoad="1"' in b.read("xl/workbook.xml")  # Excel recalculates the template's formulas on open
    assert b"<dataValidation" in b.read(inputs)  # the input sheet's validation is still there


def test_a_macro_part_is_carried_over_unchanged(values):
    src = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(template())) as z, zipfile.ZipFile(src, "w") as w:
        for info in z.infolist():
            w.writestr(info, z.read(info.filename))
        w.writestr("xl/vbaProject.bin", b"\x00stand-in for a macro project\x00")
    res = fill_template(src.getvalue(), values, load_fill_map(MAP))
    assert zipfile.ZipFile(io.BytesIO(res.data)).read("xl/vbaProject.bin") == b"\x00stand-in for a macro project\x00"


def test_names_in_the_template_need_no_map(values):
    res = fill_template(template(names=True), values)
    ws = load_workbook(io.BytesIO(res.data))["Deal Inputs"]
    assert ws["D12"].value == E["rent_roll"]["total_units"]
    assert ws["D20"].value == pytest.approx(E["t12"]["noi"])
    assert len(res.written) == 2


def test_no_map_and_no_names_is_a_plain_error(values):
    with pytest.raises(ValueError, match="No fill map given"):
        fill_template(template(), values)


def test_bad_map_rows_name_the_row():
    with pytest.raises(ValueError, match="row 2"):
        load_fill_map("sheet,cell,key\nInputs,D6:D7,units\n")


@needs_lo
def test_the_templates_own_formulas_use_the_new_inputs(values):
    res = fill_template(template(), values, load_fill_map(MAP))
    model = recalculated(res.data)["Model"]
    assert model["B2"].value == pytest.approx(E["t12"]["noi"] / E["rent_roll"]["total_units"])
    assert model["B3"].value == pytest.approx(E["t12"]["noi"] / 0.055)


def test_cli_fill(tmp_path):
    t = tmp_path / "my-model.xlsx"
    t.write_bytes(template())
    before = t.read_bytes()
    m = tmp_path / "map.csv"
    m.write_text(MAP)
    assert cli([str(RR), str(T12), "--fill", str(t), "--fill-map", str(m)]) == 0
    out = tmp_path / "my-model (filled).xlsx"
    assert load_workbook(out)["Deal Inputs"]["D12"].value == E["rent_roll"]["total_units"]
    assert t.read_bytes() == before  # template untouched
    assert cli([str(RR), "--fill", str(t), "--fill-map", str(m), "--out", str(t)]) == 2  # never overwrite the template


def test_web_fill_in_memory():
    from fastapi.testclient import TestClient

    from oyu.web import app

    files = {"rent_roll": (RR.name, RR.read_bytes()), "t12": (T12.name, T12.read_bytes()),
             "template": ("my-model.xlsx", template()), "fill_map": ("map.csv", MAP.encode())}
    r = TestClient(app).post("/api/fill", files=files)
    assert r.status_code == 200
    assert load_workbook(io.BytesIO(r.content))["Deal Inputs"]["D20"].value == pytest.approx(E["t12"]["noi"])
    info = json.loads(r.headers["X-OYU-Fill"])
    assert info["written"] == 6 and len(info["skipped"]) == 3
    bad = TestClient(app).post("/api/fill", files={"t12": (T12.name, T12.read_bytes()), "template": ("old.xls", b"x")})
    assert bad.status_code == 422
