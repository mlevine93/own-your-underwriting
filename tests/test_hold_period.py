"""Hold period (Pro Forma B12, blank = 5): 10-year cash flow, sale at the end of the hold on the next year's NOI.

Expected values are worked out from the Larkspur sample's expected.json and the inputs typed here, with plain loan
math, never by reading the parser's output. Recalculated in LibreOffice.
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


def irr(flows: list[float]) -> float:
    lo, hi = -0.99, 1.0
    npv = lambda r: sum(f / (1 + r) ** i for i, f in enumerate(flows))  # noqa: E731
    for _ in range(200):
        mid = (lo + hi) / 2
        lo, hi = (mid, hi) if npv(mid) > 0 else (lo, mid)
    return (lo + hi) / 2


def test_blank_hold_is_five_years():
    wb = load_workbook(io.BytesIO(to_workbook(larkspur())), data_only=True)
    assert wb["Pro Forma"]["C12"].value == 5
    ds = wb["Deal Summary"]
    labels = {ds.cell(row=r, column=1).value: ds.cell(row=r, column=2).value for r in range(1, ds.max_row + 1)}
    assert labels["Hold period (years)"] == 5
    assert [wb["Pro Forma"].cell(row=13, column=c).value for c in (3, 12, 13)] == ["Year 1", "Year 10", "Year 11 (exit NOI)"]


def run(hold, extra_pf=None):
    price, loan, rate, amort = 10_000_000, 6_500_000, 0.06, 30
    g_inc, g_exp, cap, sell = 0.03, 0.025, 0.055, 0.02
    wb = load_workbook(io.BytesIO(to_workbook(larkspur(), cached_values=False)))
    for r, v in ((6, price), (7, loan), (8, rate), (9, amort)):
        wb["Quick Underwrite"].cell(row=r, column=2, value=v)
    for r, v in {6: g_inc, 7: g_exp, 8: cap, 9: sell, 12: hold, 51: 0.0025, **(extra_pf or {})}.items():
        wb["Pro Forma"].cell(row=r, column=2, value=v)
    buf = io.BytesIO()
    wb.save(buf)
    out = recalculated(buf.getvalue())
    inc = [T["total_income"] * (1 + g_inc) ** n for n in range(11)]
    exp = [T["total_expenses"] * (1 + g_exp) ** n for n in range(11)]
    noi = [a - b for a, b in zip(inc, exp)]
    i = rate / 12
    pmt = loan * i / (1 - (1 + i) ** -(amort * 12))
    n = min(10, int(hold)) if hold else 5
    bal = loan * (1 + i) ** (12 * n) - pmt * ((1 + i) ** (12 * n) - 1) / i
    sale = noi[n] / cap
    lev = [-(price - loan)] + [noi[y] - pmt * 12 for y in range(n)]
    lev[-1] += sale * (1 - sell) - bal
    return out, dict(n=n, sale=sale, bal=bal, lev=lev + [0.0] * (10 - n))


@needs_lo
@pytest.mark.parametrize("hold", [3, 7, 10])
def test_hold_by_hand(hold):
    out, h = run(hold)
    pf, ds = out["Pro Forma"], out["Deal Summary"]
    assert pf["C12"].value == h["n"]
    assert pf["B24"].value == pytest.approx(h["sale"], abs=0.01)
    assert pf["B26"].value == pytest.approx(-h["bal"], abs=0.01)
    assert [pf.cell(row=31, column=c).value for c in range(2, 13)] == pytest.approx(h["lev"], abs=0.01)
    assert pf["B33"].value == pytest.approx(irr(h["lev"]), abs=1e-6)
    assert pf["B34"].value == pytest.approx(sum(h["lev"][1:]) / -h["lev"][0])
    assert pf["M55"].value == pytest.approx(pf["B33"].value)  # exit cap sensitivity, middle row
    assert pf["B76"].value == pytest.approx(pf["B33"].value)  # downside with no shocks = base
    labels = {ds.cell(row=r, column=1).value: ds.cell(row=r, column=2).value for r in range(1, ds.max_row + 1)}
    assert labels["Hold period (years)"] == h["n"]
    assert labels["Sale price at exit"] == pytest.approx(h["sale"], abs=0.01)


@needs_lo
def test_refinance_at_or_after_the_sale_is_ignored():
    out, h = run(3, {107 + 4: 3, 107 + 5: 8_000_000, 107 + 6: 0.055})  # refinance at the end of year 3 = the sale year
    pf = out["Pro Forma"]
    assert [pf.cell(row=128, column=c).value for c in range(3, 13)] == pytest.approx([0.0] * 10)
    assert pf["B26"].value == pytest.approx(-h["bal"], abs=0.01)
