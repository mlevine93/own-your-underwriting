"""IC memo (Markdown, Word) and deck (PowerPoint) from a finished workbook: oyu/report.py, oyu/deck.py.

Expected numbers come from samples/expected.json and the inputs typed in the test, worked by hand. The memo must never
show a number that isn't in the workbook: every figure is checked against the cell it names.
"""

from __future__ import annotations

import io
import json
import re
import zipfile
from pathlib import Path

import pytest
from openpyxl import load_workbook

from oyu.pipeline import process, to_workbook
from oyu.report import (
    DASH,
    Model,
    NotRecalculated,
    build_memo,
    deal_figs,
    fmt_value,
    load_model,
    recalculate,
    to_docx,
    to_markdown,
)

try:
    from test_workbook import needs_lo
except ImportError:  # pragma: no cover
    from tests.test_workbook import needs_lo

ROOT = Path(__file__).parent.parent
EXPECTED = json.loads((ROOT / "samples" / "expected.json").read_text())
T12 = EXPECTED["t12"]
RR = EXPECTED["rent_roll"]


def larkspur_book(cached_values: bool = True) -> bytes:
    s = ROOT / "samples"
    rep = process(rent_roll=((s / "larkspur-flats-rent-roll.xlsx").read_bytes(), "larkspur-flats-rent-roll.xlsx"),
                  t12=((s / "larkspur-flats-t12.xlsx").read_bytes(), "larkspur-flats-t12.xlsx"))
    return to_workbook(rep, cached_values=cached_values)


PRICE, LOAN, TARGET = 10_000_000, 6_500_000, 0.0525


def filled_book() -> bytes:
    """The sample workbook with a price, a loan and a target cap typed in, saved without results (like openpyxl does)."""
    wb = load_workbook(io.BytesIO(larkspur_book(cached_values=False)))
    wb["Quick Underwrite"]["B6"] = PRICE
    wb["Quick Underwrite"]["B7"] = LOAN
    wb["Deal Summary"]["B6"] = TARGET
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def assert_traceable(data: bytes, memo) -> None:
    """Every figure the memo prints is the saved value of the cell it names."""
    wb = load_workbook(io.BytesIO(data), data_only=True)
    assert memo.figs
    for f in memo.figs:
        if not f.ref:
            continue
        sheet, cell = f.ref.split("!")
        v = wb[sheet][cell].value
        assert f.value == v, f"{f.label}: memo has {f.value!r}, {f.ref} holds {v!r}"


# ---------- formatting ----------

def test_number_formats_match_the_workbook():
    assert fmt_value(None) == DASH and fmt_value("") == DASH
    assert fmt_value(487916.18, '#,##0_);(#,##0);"-"_)', dollars=True) == "$487,916"
    assert fmt_value(-18060, '#,##0_);(#,##0);"-"_)') == "(18,060)"
    assert fmt_value(0, '#,##0_);(#,##0);"-"_)') == "-"
    assert fmt_value(0, '#,##0_);\\(#,##0\\);\\-_)') == "-"  # the same format after LibreOffice saves it
    assert fmt_value(0.0525, "0.00%") == "5.25%"
    assert fmt_value(0.8958, '0.0%_);(0.0%);"-"_)') == "89.6%"
    assert fmt_value(-0.14, '0.0%_);(0.0%);"-"_)') == "(14.0%)"
    assert fmt_value(1.234, '0.00"x"') == "1.23x"
    assert fmt_value(0.0444, "+0.0%;-0.0%;0.0%") == "+4.4%"


# ---------- blank inputs: numbers from the files only ----------

def test_blank_model_shows_file_numbers_and_dashes_for_inputs():
    data = larkspur_book()
    m = Model(data, "larkspur.xlsx")
    d = deal_figs(m)
    assert d["units"].value == RR["total_units"]
    assert d["noi_t12"].value == pytest.approx(T12["total_income"] - T12["total_expenses"])
    for k in ("price", "price_unit", "cap_t12", "loan", "ltv", "irr_lev", "em", "dn_irr"):
        assert d[k].blank and d[k].text == DASH, k  # nothing typed, nothing assumed
    memo = build_memo(m)
    assert_traceable(data, memo)
    md = to_markdown(memo)
    assert md.startswith("# Larkspur Flats (sample data)")
    assert f"| Purchase price | {DASH} | Deal Summary!B17 |" in md
    noi = round(T12["total_income"] - T12["total_expenses"])
    assert f"| NOI (T-12) | ${noi:,} |" in md
    assert "Rent roll as of: 2026-11-30" in md


def test_refs_point_at_the_labeled_row():
    data = larkspur_book()
    wb = load_workbook(io.BytesIO(data), data_only=True)
    d = deal_figs(Model(data, "x.xlsx"))
    # Found by label, not by a fixed row: the cell to the left of each ref carries the label.
    for key, label in (("price", "Price"), ("loan", "Loan"), ("irr_lev", "Levered IRR"), ("dn_irr", "Levered IRR"),
                       ("noi_uw", "Underwritten NOI"), ("binding", "Binding limit")):
        sheet, cell = d[key].ref.split("!")
        row = int(re.sub(r"[A-Z]", "", cell))
        assert wb[sheet].cell(row=row, column=1).value == label, key
    assert d["irr_lev"].ref != d["dn_irr"].ref  # base case and downside are different rows


def test_missing_label_prints_a_dash_not_a_guess():
    data = larkspur_book()
    m = Model(data, "x.xlsx")
    f = m.find("Deal Summary", "A row that does not exist")
    assert f.value is None and f.ref == "" and f.source == "not in this workbook"


def test_placeholders_and_no_market_data():
    md = to_markdown(build_memo(Model(larkspur_book(), "x.xlsx")))
    for head in ("## Recommendation", "## Investment thesis", "## Market and comps", "## Risks and items to review"):
        assert head in md
    assert "No market data was pulled for this model, and the tool never estimates it." in md
    # The sample's one warning (net rent vs rent roll) is listed for review.
    assert "Warning: Net rental income in Nov 2026" in md


# ---------- saved results ----------

def test_workbook_without_saved_results_is_refused():
    with pytest.raises(NotRecalculated, match="Open it in Excel"):
        load_model(filled_book(), "filled.xlsx", recalc=False)


def test_not_our_workbook_is_refused():
    from openpyxl import Workbook

    buf = io.BytesIO()
    Workbook().save(buf)
    with pytest.raises(ValueError, match="doesn't look like an Own Your Underwriting workbook"):
        Model(buf.getvalue(), "other.xlsx")
    with pytest.raises(ValueError, match="isn't a readable .xlsx"):
        Model(b"not a zip", "broken.xlsx")


@needs_lo
def test_filled_model_by_hand():
    data = recalculate(filled_book())
    assert data is not None
    m = load_model(data, "filled.xlsx", recalc=False)
    d = deal_figs(m)
    noi = T12["total_income"] - T12["total_expenses"]  # no tax/insurance/fee changes typed, so underwritten NOI = T-12 NOI
    assert d["price"].value == PRICE and d["price"].text == "$10,000,000"
    assert d["price_unit"].value == pytest.approx(PRICE / RR["total_units"])
    assert d["cap_t12"].value == pytest.approx(noi / PRICE)
    assert d["cap_t12"].text == f"{noi / PRICE * 100:.2f}%"
    assert d["ltv"].value == pytest.approx(LOAN / PRICE)
    assert d["debt_yield"].value == pytest.approx(noi / LOAN)
    assert d["value_target"].value == pytest.approx(noi / TARGET)
    assert d["price_less_value"].value == pytest.approx(PRICE - noi / TARGET)
    assert d["irr_lev"].blank  # no rate and no exit cap typed: no returns
    memo = build_memo(m)
    assert_traceable(data, memo)
    assert "| Purchase price | $10,000,000 | Deal Summary!B17 |" in to_markdown(memo)


@needs_lo
def test_load_model_recalculates_when_it_can():
    m = load_model(filled_book(), "filled.xlsx")  # no saved results: recalculated in LibreOffice
    assert deal_figs(m)["price"].value == PRICE


# ---------- Word and PowerPoint ----------

def test_docx_has_the_numbers_and_their_cells():
    from docx import Document

    memo = build_memo(Model(larkspur_book(), "x.xlsx"))
    doc = Document(io.BytesIO(to_docx(memo)))
    text = "\n".join(p.text for p in doc.paragraphs)
    cells = "\n".join(c.text for t in doc.tables for row in t.rows for c in row.cells)
    assert "Larkspur Flats (sample data)" in text
    noi = round(T12["total_income"] - T12["total_expenses"])
    assert f"${noi:,}" in cells and "Summary!C53" in cells
    assert "Deal Summary!B17" in cells


def _xml(data: bytes) -> dict[str, str]:
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        return {n: z.read(n).decode("utf-8", "replace") for n in z.namelist() if n.endswith(".xml")}


def test_deck_slides_numbers_and_no_shadows():
    from pptx import Presentation

    from oyu.deck import to_pptx

    data = to_pptx(Model(larkspur_book(), "larkspur.xlsx"))
    prs = Presentation(io.BytesIO(data))
    texts = [{sh.text_frame.text for sh in s.shapes if sh.has_text_frame} for s in prs.slides]
    assert len(prs.slides) == 10  # incl. "Rent roll analytics" after the rent roll slide
    for i, title in ((1, "Deal at a glance"), (3, "Rent roll analytics"), (5, "5-year pro forma"), (9, "Where every number comes from")):
        assert title in texts[i]
    all_text = " ".join(sh.text_frame.text for s in prs.slides for sh in s.shapes if sh.has_text_frame)
    noi = round(T12["total_income"] - T12["total_expenses"])
    assert f"${noi:,}" in all_text
    assert "Deal Summary!B17" in all_text  # the sources slide names the cells
    # DESIGN.md: no shadows of any kind. No theme style refs on slide shapes and no shadow effects anywhere on slides.
    for name, xml in _xml(data).items():
        if name.startswith("ppt/slides/slide"):
            assert "<p:style>" not in xml, name
            assert "outerShdw" not in xml and "innerShdw" not in xml and "prstShdw" not in xml, name


def test_web_report_endpoint():
    from fastapi.testclient import TestClient

    from oyu.web import app

    c = TestClient(app)
    assert "Make an IC memo and deck" in c.get("/").text
    data = larkspur_book()
    r = c.post("/api/report", files={"model": ("larkspur.xlsx", data)}, data={"kind": "md"})
    assert r.status_code == 200 and r.text.startswith("# Larkspur Flats")
    r = c.post("/api/report", files={"model": ("larkspur.xlsx", data)}, data={"kind": "deck"})
    assert r.status_code == 200 and r.content[:2] == b"PK"
    r = c.post("/api/report", files={"model": ("filled.xlsx", filled_book())}, data={"kind": "memo"})
    assert r.status_code == 422 and "Open it in Excel" in r.json()["detail"]
    r = c.post("/api/report", files={"model": ("notes.txt", b"hi")}, data={"kind": "md"})
    assert r.status_code == 422


@needs_lo
def test_hold_period_trims_the_pro_forma_and_shows_in_memo_and_deck():
    """A 7-year hold typed on Pro Forma B12: the memo and deck show years 1-7 only (flows after the sale are 0),
    and the hold and year-1 breakeven occupancy are printed with their Deal Summary cells."""
    from pptx import Presentation

    from oyu.deck import to_pptx
    from oyu.report import pro_forma_table

    wb = load_workbook(io.BytesIO(filled_book()))
    wb["Pro Forma"]["B12"] = 7
    buf = io.BytesIO()
    wb.save(buf)
    data = recalculate(buf.getvalue())
    m = Model(data, "hold7.xlsx")
    d = deal_figs(m)
    assert d["hold"].value == 7 and d["hold"].ref.startswith("Deal Summary!B")
    assert d["breakeven"].ref.startswith("Deal Summary!B") and isinstance(d["breakeven"].value, float)
    pf = pro_forma_table(m)
    assert pf.header[1:] == [f"Year {i}" for i in range(1, 8)]
    memo = build_memo(m)
    assert_traceable(data, memo)
    md = to_markdown(memo)
    assert "| Hold period (years) | 7 |" in md and "Breakeven occupancy, year 1" in md
    assert "Year 8" not in md
    prs = Presentation(io.BytesIO(to_pptx(m)))
    titles = [{sh.text_frame.text for sh in s.shapes if sh.has_text_frame} for s in prs.slides]
    assert "7-year pro forma" in titles[5]


@needs_lo
def test_waterfall_and_exit_cap_slide():
    """With an LP share typed, the memo and deck show the LP/GP returns from the Deal Summary; with an exit cap step,
    the sensitivity gets its own slide. Without them (other tests) neither appears."""
    from pptx import Presentation

    from oyu.deck import to_pptx
    from oyu.workbook import WF

    wb = load_workbook(io.BytesIO(filled_book()))
    qu, pf = wb["Quick Underwrite"], wb["Pro Forma"]
    qu["B8"], qu["B9"] = 0.06, 30
    for cell, v in (("B6", 0.03), ("B7", 0.025), ("B8", 0.055), ("B51", 0.0025)):
        pf[cell] = v
    pf.cell(row=WF + 1, column=2, value=0.9)
    pf.cell(row=WF + 2, column=2, value=0.08)
    pf.cell(row=WF + 3, column=2, value=0.2)
    buf = io.BytesIO()
    wb.save(buf)
    data = recalculate(buf.getvalue())
    m = Model(data, "wf.xlsx")
    d = deal_figs(m)
    for k in ("lp_irr", "lp_em", "gp_irr", "gp_promote"):
        assert d[k].ref.startswith("Deal Summary!B") and isinstance(d[k].value, (int, float)), k
    memo = build_memo(m)
    assert_traceable(data, memo)
    md = to_markdown(memo)
    assert "| LP IRR |" in md and "| GP promote earned |" in md
    prs = Presentation(io.BytesIO(to_pptx(m)))
    texts = [{sh.text_frame.text for sh in s.shapes if sh.has_text_frame} for s in prs.slides]
    assert len(prs.slides) == 11 and "Sensitivity" in texts[7]
    cells = " ".join(c.text_frame.text for s in prs.slides for sh in s.shapes if sh.has_table
                     for row in sh.table.rows for c in row.cells)
    assert "LP IRR" in cells and "GP IRR" in cells


def test_waterfall_left_out_when_not_typed():
    md = to_markdown(build_memo(Model(larkspur_book(), "x.xlsx")))
    assert "LP IRR" not in md


@needs_lo
def test_two_way_grid_and_value_add_rows():
    """Price and exit cap steps typed: the memo and the deck's sensitivity slide carry the 5x5 grids, each cell with its
    own Pro Forma ref; the middle cell is the base case levered IRR. Value-add rows show only when one has a value."""
    from pptx import Presentation

    from oyu.deck import to_pptx
    from oyu.report import two_way_tables

    wb = load_workbook(io.BytesIO(filled_book()))
    qu, pf = wb["Quick Underwrite"], wb["Pro Forma"]
    qu["B8"], qu["B9"] = 0.06, 30
    for cell, v in (("B6", 0.03), ("B7", 0.025), ("B8", 0.055), ("B179", 250_000), ("B180", 0.0025)):
        pf[cell] = v
    buf = io.BytesIO()
    wb.save(buf)
    data = recalculate(buf.getvalue())
    m = Model(data, "grid.xlsx")
    irr, em = two_way_tables(m)
    assert [r[0].value for r in irr.rows] == [PRICE - 500_000 + 250_000 * i for i in range(5)]
    assert irr.header[1:] == ["5.00%", "5.25%", "5.50%", "5.75%", "6.00%"]
    mid = irr.rows[2][3]
    assert mid.value == pytest.approx(deal_figs(m)["irr_lev"].value) and mid.ref.startswith("Pro Forma!")
    assert em.rows[2][3].value == pytest.approx(deal_figs(m)["em"].value)
    memo = build_memo(m)
    assert_traceable(data, memo)
    md = to_markdown(memo)
    assert "Levered IRR by price and exit cap" in md
    assert "Renovation premium" not in md  # both value-add rows blank in this workbook
    prs = Presentation(io.BytesIO(to_pptx(m)))
    texts = [{sh.text_frame.text for sh in s.shapes if sh.has_text_frame} for s in prs.slides]
    assert "Sensitivity" in texts[7] and "Equity multiple by price and exit cap" in texts[7]


def test_deck_unit_mix_table_stays_above_the_footer():
    """Wrenfield has 10 floorplans: the unit mix table on "Property and rent roll" must end above the footer line
    (7.0"), not run over it (QA pass, Dec 16). Row count from samples/wrenfield-commons/ANSWER_KEY.md: 5 floorplans,
    each Classic or Reno = 10 rows plus the total row."""
    from pptx import Presentation
    from pptx.util import Inches

    from oyu.deck import to_pptx

    w = ROOT / "samples" / "wrenfield-commons"
    rep = process(rent_roll=((w / "wrenfield-commons-rent-roll.xlsx").read_bytes(), "wrenfield-commons-rent-roll.xlsx"),
                  t12=((w / "wrenfield-commons-t12.xlsx").read_bytes(), "wrenfield-commons-t12.xlsx"))
    prs = Presentation(io.BytesIO(to_pptx(Model(to_workbook(rep), "wrenfield.xlsx"))))
    slide = next(s for s in prs.slides if any(sh.has_text_frame and sh.text_frame.text == "Property and rent roll" for sh in s.shapes))
    tables = [sh for sh in slide.shapes if sh.has_table]
    assert len(tables) == 1 and len(tables[0].table.rows) == 12  # header + 10 floorplans + total
    t = tables[0]
    # The header wraps to two lines, so give it 1.5 rows when checking the bottom edge.
    bottom = t.top + sum(r.height for r in t.table.rows) + t.table.rows[1].height // 2
    assert bottom <= Inches(6.9)
