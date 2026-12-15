"""Debt schedule on the Pro Forma tab (rows 106-128): interest-only years, floating rate with a cap, refinance.

Expected values are worked out here with plain loan math from the inputs typed in each test, never by reading the
parser's output. Recalculated in LibreOffice.
"""

from __future__ import annotations

import io
from pathlib import Path

import pytest
from openpyxl import load_workbook

from oyu.pipeline import process, to_workbook
from oyu.workbook import DB

try:
    from test_workbook import needs_lo, recalculated
except ImportError:  # pragma: no cover
    from tests.test_workbook import needs_lo, recalculated

ROOT = Path(__file__).parent.parent
DS, END, NET = DB + 15, DB + 18, DB + 22


def larkspur():
    s = ROOT / "samples"
    return process(rent_roll=((s / "larkspur-flats-rent-roll.xlsx").read_bytes(), "larkspur-flats-rent-roll.xlsx"),
                   t12=((s / "larkspur-flats-t12.xlsx").read_bytes(), "larkspur-flats-t12.xlsx"))


def pmt(bal: float, rate: float, months: int) -> float:
    i = rate / 12
    return bal * i / (1 - (1 + i) ** -months)


def after(bal: float, rate: float, pay: float, months: int) -> float:
    i = rate / 12
    return bal * (1 + i) ** months - pay * ((1 + i) ** months - 1) / i


def run(qu: dict, pf: dict, idx: list | None = None):
    wb = load_workbook(io.BytesIO(to_workbook(larkspur(), cached_values=False)))
    for r, v in qu.items():
        wb["Quick Underwrite"].cell(row=r, column=2, value=v)
    for r, v in pf.items():
        wb["Pro Forma"].cell(row=r, column=2, value=v)
    for i, v in enumerate(idx or []):
        wb["Pro Forma"].cell(row=DB + 3, column=3 + i, value=v)
    buf = io.BytesIO()
    wb.save(buf)
    return recalculated(buf.getvalue())


def yrs(ws, r):
    return [ws.cell(row=r, column=c).value for c in range(3, 8)]


LOAN, RATE = 6_500_000, 0.06
BASE_QU = {6: 10_000_000, 7: LOAN, 8: RATE}
BASE_PF = {6: 0.03, 7: 0.025, 8: 0.055}


def test_blank_without_a_loan():
    ws = load_workbook(io.BytesIO(to_workbook(larkspur())), data_only=True)["Pro Forma"]
    assert ws.cell(row=DB, column=1).value.startswith("Debt schedule")
    assert yrs(ws, DS) == [0.0] * 5 and yrs(ws, NET) == [0.0] * 5


@needs_lo
def test_interest_only_then_amortizing():
    out = run({**BASE_QU, 9: 30}, {**BASE_PF, DB + 1: 2})
    pf, qu = out["Pro Forma"], out["Quick Underwrite"]
    io_ds = LOAN * RATE
    p = pmt(LOAN, RATE, 360)
    assert yrs(pf, DS) == pytest.approx([io_ds, io_ds, p * 12, p * 12, p * 12], abs=0.01)
    bal = after(LOAN, RATE, p, 36)
    assert pf.cell(row=END, column=7).value == pytest.approx(bal, abs=0.01)
    assert pf["G26"].value == pytest.approx(-bal, abs=0.01)
    assert yrs(pf, 20) == pytest.approx(yrs(pf, DS))
    assert qu["B33"].value == pytest.approx(io_ds)


@needs_lo
def test_floating_rate_with_a_cap():
    idx = [0.045, 0.05, 0.055, 0.04, 0.035]
    spread, strike = 0.025, 0.05
    out = run(BASE_QU, {**BASE_PF, DB + 2: spread, DB + 4: strike}, idx)
    pf = out["Pro Forma"]
    rates = [min(x, strike) + spread for x in idx]  # 7.0, 7.5, 7.5, 6.5, 6.0
    assert yrs(pf, DB + 13) == pytest.approx(rates)
    assert yrs(pf, DS) == pytest.approx([LOAN * r for r in rates], abs=0.01)  # interest-only: no amortization typed
    assert pf.cell(row=END, column=7).value == pytest.approx(LOAN, abs=0.01)


@needs_lo
def test_refinance_at_end_of_year_3():
    new, new_rate, cost = 8_000_000, 0.055, 0.01
    out = run({**BASE_QU, 9: 30}, {**BASE_PF, DB + 5: 3, DB + 6: new, DB + 7: new_rate, DB + 8: 30, DB + 9: cost})
    pf, ds = out["Pro Forma"], out["Deal Summary"]
    p1, p2 = pmt(LOAN, RATE, 360), pmt(new, new_rate, 360)
    bal3 = after(LOAN, RATE, p1, 36)
    assert yrs(pf, DS) == pytest.approx([p1 * 12] * 3 + [p2 * 12] * 2, abs=0.01)
    net = new - bal3 - new * cost
    assert yrs(pf, NET) == pytest.approx([0, 0, net, 0, 0], abs=0.01)
    assert pf["G26"].value == pytest.approx(-after(new, new_rate, p2, 24), abs=0.01)
    assert pf["E31"].value == pytest.approx(pf["E21"].value + net, abs=0.01)  # proceeds in the levered flow
    labels = {ds.cell(row=r, column=1).value: ds.cell(row=r, column=2).value for r in range(1, ds.max_row + 1)}
    assert labels["Refinance at the end of year"] == 3
    assert labels["Net refinance proceeds"] == pytest.approx(net, abs=0.01)
