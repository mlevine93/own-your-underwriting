"""Rules-only offering memo reader (oyu/om.py) and the Broker vs Actual tab (oyu/om_tab.py).

Expected values come from tests/fixtures/om/expected.json (written by scripts/make_om_samples.py from the numbers it
prints) and samples/expected.json, never from running the reader.
"""

from __future__ import annotations

import io
import json
from pathlib import Path

import pytest
from openpyxl import load_workbook

from oyu.om import read_om
from oyu.pdf import PdfError
from oyu.pipeline import process, to_workbook

try:
    from test_workbook import needs_lo, recalculated
except ImportError:  # pragma: no cover
    from tests.test_workbook import needs_lo, recalculated

ROOT = Path(__file__).parent.parent
OM_DIR = ROOT / "tests" / "fixtures" / "om"
EXP = json.loads((OM_DIR / "expected.json").read_text())
LF = EXP["larkspur-flats-om.pdf"]
SAMPLE = json.loads((ROOT / "samples" / "expected.json").read_text())
T12_NOI = SAMPLE["t12"]["total_income"] - SAMPLE["t12"]["total_expenses"]


def om_file(name: str = "larkspur-flats-om.pdf") -> tuple[bytes, str]:
    return (OM_DIR / name).read_bytes(), name


def larkspur(om=None):
    s = ROOT / "samples"
    return process(rent_roll=((s / "larkspur-flats-rent-roll.xlsx").read_bytes(), "larkspur-flats-rent-roll.xlsx"),
                   t12=((s / "larkspur-flats-t12.xlsx").read_bytes(), "larkspur-flats-t12.xlsx"), om=om)


# ---------- reading the OM ----------

def test_reads_every_labeled_fact_with_page_and_line():
    om = read_om(*om_file())
    assert om.pages == LF["pages"]
    assert set(om.facts) == set(LF["facts"])
    for key, want in LF["facts"].items():
        f = om.facts[key]
        assert f.value == pytest.approx(want), key
        assert f.ref.startswith("larkspur-flats-om.pdf p2 L"), key  # the overview page
        assert any(ch.isdigit() for ch in f.quote)


def test_narrative_numbers_are_not_facts():
    om = read_om(*om_file())
    # "48-unit", "12 interiors in 2019", "95% of market" sit in sentences, not on labeled lines.
    assert om.facts["year_built"].value == 1998
    assert om.facts["occupancy"].value == pytest.approx(0.917)
    assert all(f.quote.split()[0][0].isupper() and not f.quote.startswith("Larkspur") for f in om.facts.values())


def test_reads_broker_financials_by_column():
    om = read_om(*om_file())
    assert om.columns == LF["columns"]
    assert om.actual_column() == "T-12 (as reported)"
    for key, by_col in LF["lines"].items():
        got = om.lines[key].values
        for col, want in by_col.items():
            assert got[col][0] == want, (key, col)
            assert got[col][1].startswith("larkspur-flats-om.pdf p3 L")
    assert not [f for f in om.flags if f.severity != "info"]  # this OM foots and has no conflicts


def test_conflicting_price_is_left_blank_and_flagged():
    om = read_om(*om_file("conflict.pdf"))
    assert "price" not in om.facts
    a, b = EXP["conflict.pdf"]["price_conflict"]
    w = [f.message for f in om.flags if "different values for asking price" in f.message]
    assert w and f"${a:,.0f}" in w[0] and f"${b:,.0f}" in w[0]


def test_column_that_does_not_foot_is_flagged():
    om = read_om(*om_file("conflict.pdf"))
    off = EXP["conflict.pdf"]["pro_forma_noi_off_by"]
    y1 = LF["lines"]
    printed = y1["noi"]["Year 1 Pro Forma"] + off
    w = [f for f in om.flags if "doesn't foot" in f.message]
    assert len(w) == 1 and "Year 1 Pro Forma" in w[0].message and f"{printed:,.0f}" in w[0].message


def test_scanned_om_is_refused():
    with pytest.raises(PdfError):
        read_om((ROOT / "tests" / "fixtures" / "pdf" / "image-only.pdf").read_bytes(), "scan.pdf")


# ---------- compared with your files ----------

def test_gaps_against_your_files_are_warnings():
    rep = larkspur(om_file())
    msgs = [f.message for f in rep.flags if f.source == "om" and f.severity == "warning"]
    broker_noi = LF["lines"]["noi"]["T-12 (as reported)"]
    gap = broker_noi - T12_NOI
    assert any(f"{broker_noi:,.0f}" in m and f"{gap:+,.0f}" in m for m in msgs)
    occ = SAMPLE["rent_roll"]["occupied"] / SAMPLE["rent_roll"]["total_units"]
    assert any(f"{LF['facts']['occupancy']:.1%}" in m and f"{occ:.1%}" in m for m in msgs)
    assert not any("units; the rent roll lists" in m for m in msgs)  # 48 = 48
    assert rep.inputs[-1][0] == "Offering memo"
    # Broker numbers never change ours.
    assert rep.t12.result.metric("NOI (T-12)") == pytest.approx(T12_NOI)


def test_no_om_no_tab():
    assert "Broker vs Actual" not in load_workbook(io.BytesIO(to_workbook(larkspur()))).sheetnames


def _rows(ws) -> dict[str, tuple]:
    return {r[0]: r for r in ws.iter_rows(min_row=8, values_only=True) if isinstance(r[0], str)}


def test_broker_tab_values_and_refs():
    wb = load_workbook(io.BytesIO(to_workbook(larkspur(om_file()))), data_only=True)
    assert wb.sheetnames.index("Broker vs Actual") < wb.sheetnames.index("Unit Mix")
    rows = _rows(wb["Broker vs Actual"])
    assert rows["Asking price"][1] == LF["facts"]["price"]
    assert rows["Units"][1:3] == (LF["facts"]["units"], SAMPLE["rent_roll"]["total_units"])
    assert rows["Asking price"][4].endswith("p2 L6")
    noi = rows["Net operating income"]
    assert noi[1] == LF["lines"]["noi"]["T-12 (as reported)"] and noi[2] == LF["lines"]["noi"]["Year 1 Pro Forma"]
    assert noi[3] == pytest.approx(T12_NOI) and noi[4] == pytest.approx(noi[1] - T12_NOI)
    exp = rows["Total operating expenses"]
    assert exp[3] == pytest.approx(SAMPLE["t12"]["total_expenses"])
    cap = next(v for k, v in rows.items() if k.startswith("Cap rate on asking price"))
    assert cap[2] == pytest.approx(T12_NOI / LF["facts"]["price"])


@needs_lo
def test_broker_tab_formulas_recalculate():
    wb = recalculated(to_workbook(larkspur(om_file()), cached_values=False))
    rows = _rows(wb["Broker vs Actual"])
    noi = rows["Net operating income"]
    assert noi[3] == pytest.approx(T12_NOI) and noi[4] == pytest.approx(LF["lines"]["noi"]["T-12 (as reported)"] - T12_NOI)
    occ = SAMPLE["rent_roll"]["occupied"] / SAMPLE["rent_roll"]["total_units"]
    assert rows["Occupancy"][2] == pytest.approx(occ) and rows["Occupancy"][3] == pytest.approx(LF["facts"]["occupancy"] - occ)
    cap = next(v for k, v in rows.items() if k.startswith("Cap rate on asking price"))
    assert cap[2] == pytest.approx(T12_NOI / LF["facts"]["price"])


def test_conflict_shows_blank_price_with_a_note():
    wb = load_workbook(io.BytesIO(to_workbook(larkspur(om_file("conflict.pdf")))), data_only=True)
    rows = _rows(wb["Broker vs Actual"])
    assert rows["Asking price"][1] is None and "Two different values" in rows["Asking price"][4]
    flags = [r for r in wb["Flags"].iter_rows(min_row=2, values_only=True) if r[1] == "Offering memo"]
    assert any("doesn't foot" in r[2] for r in flags)


# ---------- memo, deck, CLI, web ----------

def test_memo_and_deck_show_broker_vs_actual():
    from pptx import Presentation

    from oyu.deck import to_pptx
    from oyu.report import Model, build_memo, to_markdown

    data = to_workbook(larkspur(om_file()))
    m = Model(data, "x.xlsx")
    memo = build_memo(m)
    md = to_markdown(memo)
    assert "## Broker vs actual" in md and "| Asking price | 10,250,000 |" in md
    wb = load_workbook(io.BytesIO(data), data_only=True)
    for f in memo.figs:  # every figure is the value of the cell it names
        if f.ref:
            s, c = f.ref.split("!")
            assert f.value == wb[s][c].value, f.ref
    prs = Presentation(io.BytesIO(to_pptx(m)))
    assert len(prs.slides) == 10
    assert "Broker vs actual" in {sh.text_frame.text for sh in prs.slides[4].shapes if sh.has_text_frame}


def test_cli_om(tmp_path):
    from oyu.cli import main

    out = tmp_path / "u.xlsx"
    s = ROOT / "samples"
    main([str(s / "larkspur-flats-rent-roll.xlsx"), str(s / "larkspur-flats-t12.xlsx"), "--om", str(OM_DIR / "larkspur-flats-om.pdf"), "--out", str(out)])
    assert "Broker vs Actual" in load_workbook(out).sheetnames


def test_web_review_with_om():
    from fastapi.testclient import TestClient

    from oyu.web import app

    c = TestClient(app)
    assert 'name="om"' in c.get("/").text
    s = ROOT / "samples"
    files = {"rent_roll": ("rr.xlsx", (s / "larkspur-flats-rent-roll.xlsx").read_bytes()),
             "t12": ("t12.xlsx", (s / "larkspur-flats-t12.xlsx").read_bytes()),
             "om": ("om.pdf", (OM_DIR / "larkspur-flats-om.pdf").read_bytes())}
    r = c.post("/api/review", files=files)
    assert r.status_code == 200
    assert any(f["file"] == "Offering memo" for f in r.json()["flags"])
    r = c.post("/process", files=files)
    assert r.status_code == 200 and "Broker vs Actual" in load_workbook(io.BytesIO(r.content)).sheetnames
    files["om"] = ("om.docx", b"not a pdf")
    assert c.post("/api/review", files=files).status_code == 422
