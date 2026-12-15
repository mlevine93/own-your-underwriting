"""Sources and uses on the Pro Forma tab (rows 83-103): total uses, equity, and the year-0 cash flows they set.

Expected values are worked out here from the inputs typed in each test, never by reading the parser's output.
Recalculated in LibreOffice.
"""

from __future__ import annotations

import io
from pathlib import Path

import pytest
from openpyxl import load_workbook

from oyu.pipeline import process, to_workbook
from oyu.workbook import SU

try:
    from test_workbook import needs_lo, recalculated
except ImportError:  # pragma: no cover
    from tests.test_workbook import needs_lo, recalculated

ROOT = Path(__file__).parent.parent
UNITS = 48  # Larkspur Flats, samples/expected.json


def larkspur():
    s = ROOT / "samples"
    return process(rent_roll=((s / "larkspur-flats-rent-roll.xlsx").read_bytes(), "larkspur-flats-rent-roll.xlsx"),
                   t12=((s / "larkspur-flats-t12.xlsx").read_bytes(), "larkspur-flats-t12.xlsx"))


def test_blank_without_a_price():
    ws = load_workbook(io.BytesIO(to_workbook(larkspur())), data_only=True)["Pro Forma"]
    assert ws.cell(row=SU, column=1).value.startswith("Sources and uses")
    for r in (SU + 13, SU + 16, SU + 17):
        assert ws.cell(row=r, column=2).value in (None, "")


def _run(qu_vals, pf_vals):
    wb = load_workbook(io.BytesIO(to_workbook(larkspur(), cached_values=False)))
    for r, v in qu_vals.items():
        wb["Quick Underwrite"].cell(row=r, column=2, value=v)
    for r, v in pf_vals.items():
        wb["Pro Forma"].cell(row=r, column=2, value=v)
    buf = io.BytesIO()
    wb.save(buf)
    return recalculated(buf.getvalue())


@needs_lo
def test_sources_and_uses_by_hand():
    price, loan, closing, fee, other, capex, reserves = 10_000_000, 6_500_000, 150_000, 0.01, 40_000, 250_000, 100_000
    out = _run({6: price, 7: loan, 8: 0.06, 9: 30}, {10: closing, SU + 1: fee, SU + 2: other, SU + 3: capex, SU + 4: reserves, 6: 0.03, 7: 0.025, 8: 0.055})
    pf, ds = out["Pro Forma"], out["Deal Summary"]
    uses = price + closing + loan * fee + other + capex + reserves  # 10,555,000
    equity = uses - loan  # 4,055,000
    assert pf.cell(row=SU + 9, column=2).value == pytest.approx(loan * fee)
    assert pf.cell(row=SU + 13, column=2).value == pytest.approx(uses)
    assert pf.cell(row=SU + 17, column=2).value == pytest.approx(equity)
    assert pf.cell(row=SU + 18, column=2).value == pytest.approx(uses)
    assert pf.cell(row=SU + 17, column=3).value == pytest.approx(equity / uses)
    assert pf.cell(row=SU + 13, column=4).value == pytest.approx(uses / UNITS)
    assert pf["B31"].value == pytest.approx(-equity)  # levered year 0
    assert pf["B30"].value == pytest.approx(-(price + closing + capex + reserves))  # unlevered: no financing costs
    labels = {ds.cell(row=r, column=1).value: ds.cell(row=r, column=2).value for r in range(1, ds.max_row + 1)}
    assert labels["Total uses"] == pytest.approx(uses)
    assert labels["Equity required"] == pytest.approx(equity)
    assert labels["Equity % of total uses"] == pytest.approx(equity / uses)


@needs_lo
def test_price_and_loan_only_matches_the_old_equity():
    price, loan, closing = 10_000_000, 6_500_000, 150_000
    out = _run({6: price, 7: loan, 8: 0.06, 9: 30}, {10: closing})
    pf = out["Pro Forma"]
    assert pf["B31"].value == pytest.approx(-(price + closing - loan))
    assert pf["B30"].value == pytest.approx(-(price + closing))
