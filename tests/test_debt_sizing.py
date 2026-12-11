"""Debt sizing on the Quick Underwrite tab: max loan by LTV, DSCR and debt yield, the lowest, and which one binds.

Expected values are worked out here from the Larkspur sample's expected.json and the lender limits typed in the test,
with plain Python, never by reading the parser's output. Recalculated in LibreOffice.
"""

from __future__ import annotations

import io
import json
from pathlib import Path

import pytest
from openpyxl import load_workbook

from oyu.pipeline import process, to_workbook

try:
    from test_workbook import needs_lo, recalculated
except ImportError:  # pragma: no cover
    from tests.test_workbook import needs_lo, recalculated

ROOT = Path(__file__).parent.parent
EXPECTED = json.loads((ROOT / "samples" / "expected.json").read_text())
T = EXPECTED["t12"]
UNITS = EXPECTED["rent_roll"]["total_units"]


def larkspur():
    s = ROOT / "samples"
    return process(rent_roll=((s / "larkspur-flats-rent-roll.xlsx").read_bytes(), "larkspur-flats-rent-roll.xlsx"),
                   t12=((s / "larkspur-flats-t12.xlsx").read_bytes(), "larkspur-flats-t12.xlsx"))


def run(qu_inputs: dict[int, float]):
    wb = load_workbook(io.BytesIO(to_workbook(larkspur(), cached_values=False)))
    ws = wb["Quick Underwrite"]
    for r, v in qu_inputs.items():
        ws.cell(row=r, column=2, value=v)
    buf = io.BytesIO()
    wb.save(buf)
    return recalculated(buf.getvalue())["Quick Underwrite"]


def amort_loan(debt_service: float, rate: float, years: int) -> float:
    i, n = rate / 12, years * 12
    return debt_service / 12 * (1 - (1 + i) ** -n) / i


def test_blank_limits_assume_nothing():
    ws = load_workbook(io.BytesIO(to_workbook(larkspur())), data_only=True)["Quick Underwrite"]
    assert ws.cell(row=39, column=1).value.startswith("Debt sizing")
    for r in range(40, 49):
        for c in (2, 3):
            assert ws.cell(row=r, column=c).value in (None, "")


@needs_lo
def test_all_three_limits_by_hand():
    price, loan, rate, amort, reserve = 10_000_000, 6_500_000, 0.06, 30, 300
    ltv, dscr, dy = 0.65, 1.25, 0.08
    out = run({6: price, 7: loan, 8: rate, 9: amort, 13: reserve, 40: ltv, 41: dscr, 42: dy})
    for col, income in (("B", T["total_income"]), ("C", T["income_t3"])):  # income_t3 is already x4
        noi = income - T["total_expenses"]
        ncf = noi - reserve * UNITS
        by = {"LTV": ltv * price, "DSCR": amort_loan(ncf / dscr, rate, amort), "Debt yield": noi / dy}
        assert out[f"{col}43"].value == pytest.approx(by["LTV"], abs=0.01)
        assert out[f"{col}44"].value == pytest.approx(by["DSCR"], abs=0.01)
        assert out[f"{col}45"].value == pytest.approx(by["Debt yield"], abs=0.01)
        binding = min(by, key=by.get)
        assert out[f"{col}46"].value == pytest.approx(by[binding], abs=0.01)
        assert out[f"{col}47"].value == binding
        assert out[f"{col}48"].value == pytest.approx(loan - by[binding], abs=0.01)


@needs_lo
def test_one_limit_interest_only():
    """Only a DSCR limit, no amortization (interest-only): the other limits are skipped, not treated as zero."""
    rate, dscr = 0.055, 1.30
    out = run({8: rate, 41: dscr})
    noi = T["total_income"] - T["total_expenses"]  # no reserves typed, so net cash flow = NOI
    expected = noi / dscr / rate
    assert out["B43"].value in (None, "") and out["B45"].value in (None, "")
    assert out["B44"].value == pytest.approx(expected, abs=0.01)
    assert out["B46"].value == pytest.approx(expected, abs=0.01)
    assert out["B47"].value == "DSCR"
    assert out["B48"].value in (None, "")  # no loan typed
