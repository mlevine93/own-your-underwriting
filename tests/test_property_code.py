"""Dec 16 QA leftovers: the Yardi property code in the printed name, and deck NOI bar labels wrapping.

Wrenfield prints "Wrenfield Commons (wrnfld)"; the name we show (review, workbook title, download name, saved deal,
memo and deck) is "Wrenfield Commons" (samples/wrenfield-commons/expected.json "property"). The printed text and
its cell stay on the Summary tab, so nothing is hidden. Names that merely end in brackets are kept as printed.
"""

from __future__ import annotations

import io
import json
import zipfile
from pathlib import Path

import pytest
from openpyxl import load_workbook

from oyu.header import display_name, split_code
from oyu.pipeline import process, to_workbook

ROOT = Path(__file__).parent.parent
WREN = ROOT / "samples" / "wrenfield-commons"
EXP = json.loads((WREN / "expected.json").read_text())


@pytest.mark.parametrize("printed, shown, code", [
    ("Wrenfield Commons (wrnfld)", "Wrenfield Commons", "wrnfld"),
    ("Larkspur Flats (sample data)", "Larkspur Flats (sample data)", None),  # two words: part of the name
    ("Oak Ridge (Phase II)", "Oak Ridge (Phase II)", None),  # capitals: part of the name
    ("Oak Ridge (2)", "Oak Ridge (2)", None),  # no letters: kept
    ("(abc)", "(abc)", None),  # nothing left but the code: kept
    ("Birch Hollow (bh01) ", "Birch Hollow", "bh01"),
    ("Juniper Court", "Juniper Court", None),
    (None, None, None),
])
def test_split_code(printed, shown, code):
    assert split_code(printed) == (shown, code)
    assert display_name(printed) == shown


def test_wrenfield_workbook_shows_the_name_and_says_where_it_came_from():
    rr = WREN / "wrenfield-commons-rent-roll.xlsx"
    printed = load_workbook(rr).active["A1"].value
    assert printed == EXP["property"] + " (wrnfld)"
    rep = process(rent_roll=(rr.read_bytes(), rr.name))
    wb = load_workbook(io.BytesIO(to_workbook(rep)))
    su = wb["Summary"]
    assert su["B5"].value == EXP["property"]
    row5 = " ".join(str(c.value) for c in su[5] if c.value)
    assert "!A1" in row5 and printed in row5 and "'wrnfld'" in row5


def test_deck_bar_labels_stay_on_one_line():
    try:
        from test_report import filled_book
    except ImportError:  # pragma: no cover
        from tests.test_report import filled_book
    from oyu.deck import to_pptx
    from oyu.report import Model, recalculate

    data = recalculate(filled_book())
    if data is None:
        pytest.skip("needs LibreOffice")
    deck = to_pptx(Model(data, "w.xlsx"))
    z = zipfile.ZipFile(io.BytesIO(deck))
    charts = [n for n in z.namelist() if n.startswith("ppt/charts/chart")]
    assert charts
    xml = z.read(charts[0]).decode()
    assert '<c:dLbls>' in xml and 'wrap="none"' in xml
