"""Breakeven occupancy on the Pro Forma (rows 131-137) and the Deal Summary year-1 line.

Expected values are worked out from the Larkspur sample's expected.json and the inputs typed here. Recalculated in
LibreOffice.
"""

from __future__ import annotations

import io
import json
from pathlib import Path

import pytest
from openpyxl import load_workbook

from oyu.pipeline import process, to_workbook
from oyu.workbook import BE

try:
    from test_workbook import needs_lo, recalculated
except ImportError:  # pragma: no cover
    from tests.test_workbook import needs_lo, recalculated

ROOT = Path(__file__).parent.parent
EXPECTED = json.loads((ROOT / "samples" / "expected.json").read_text())
CAT = EXPECTED["t12"]["categories"]


def larkspur():
    s = ROOT / "samples"
    return process(rent_roll=((s / "larkspur-flats-rent-roll.xlsx").read_bytes(), "larkspur-flats-rent-roll.xlsx"),
                   t12=((s / "larkspur-flats-t12.xlsx").read_bytes(), "larkspur-flats-t12.xlsx"))


def label_value(ws, label):
    return next(ws.cell(row=r, column=2).value for r in range(1, ws.max_row + 1) if ws.cell(row=r, column=1).value == label)


def test_no_loan_is_expenses_over_potential_income():
    wb = load_workbook(io.BytesIO(to_workbook(larkspur())), data_only=True)
    pot = CAT["gpr"] + CAT["other_income"]
    be = EXPECTED["t12"]["total_expenses"] / pot
    assert [wb["Pro Forma"].cell(row=BE + 4, column=c).value for c in range(3, 8)] == pytest.approx([be] * 5)
    assert label_value(wb["Deal Summary"], "Breakeven occupancy, year 1") == pytest.approx(be)


@needs_lo
def test_with_a_loan_by_hand():
    loan, rate = 6_500_000, 0.06  # interest-only (no amortization typed)
    wb = load_workbook(io.BytesIO(to_workbook(larkspur(), cached_values=False)))
    for r, v in ((6, 10_000_000), (7, loan), (8, rate)):
        wb["Quick Underwrite"].cell(row=r, column=2, value=v)
    wb["Pro Forma"]["B6"], wb["Pro Forma"]["B7"] = 0.03, 0.025
    buf = io.BytesIO()
    wb.save(buf)
    out = recalculated(buf.getvalue())
    pot = [(CAT["gpr"] + CAT["other_income"]) * 1.03 ** n for n in range(5)]
    cost = [EXPECTED["t12"]["total_expenses"] * 1.025 ** n + loan * rate for n in range(5)]
    got = [out["Pro Forma"].cell(row=BE + 4, column=c).value for c in range(3, 8)]
    assert got == pytest.approx([c / p for c, p in zip(cost, pot)])
    assert label_value(out["Deal Summary"], "Breakeven occupancy, year 1") == pytest.approx(cost[0] / pot[0])
