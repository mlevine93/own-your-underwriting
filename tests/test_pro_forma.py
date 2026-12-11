"""5-year pro forma tab: growth, a sale at the end of year 5, IRR. Recalculated in LibreOffice.

Expected values are worked out here from the Larkspur sample's expected.json (income, expenses) and the inputs typed
in the test, with plain Python, never by reading the parser's output.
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


def test_blank_inputs_assume_nothing():
    ws = load_workbook(io.BytesIO(to_workbook(larkspur())), data_only=True)["Pro Forma"]
    t = EXPECTED["t12"]
    noi = t["total_income"] - t["total_expenses"]
    assert [ws.cell(row=16, column=c).value for c in range(3, 9)] == pytest.approx([noi] * 6)  # flat: no growth assumed
    for r in (24, 27, 32, 33, 34, 35):  # no price, no exit cap: no sale and no returns
        assert ws.cell(row=r, column=7 if r < 30 else 2).value in (None, "")


@needs_lo
def test_pro_forma_by_hand():
    wb = load_workbook(io.BytesIO(to_workbook(larkspur(), cached_values=False)))
    qu, pf = wb["Quick Underwrite"], wb["Pro Forma"]
    price, loan, rate, amort, reserve = 10_000_000, 6_500_000, 0.06, 30, 300
    for r, v in zip((6, 7, 8, 9, 13), (price, loan, rate, amort, reserve)):
        qu.cell(row=r, column=2, value=v)
    g_inc, g_exp, exit_cap, sell, closing = 0.03, 0.025, 0.055, 0.02, 150_000
    capex = [100_000, 50_000, 0, 0, 25_000]
    for r, v in zip((6, 7, 8, 9, 10), (g_inc, g_exp, exit_cap, sell, closing)):
        pf.cell(row=r, column=2, value=v)
    for i, v in enumerate(capex):
        pf.cell(row=11, column=2 + i, value=v)
    buf = io.BytesIO()
    wb.save(buf)
    out = recalculated(buf.getvalue())["Pro Forma"]

    t = EXPECTED["t12"]
    units = EXPECTED["rent_roll"]["total_units"]
    inc = [t["total_income"] * (1 + g_inc) ** n for n in range(6)]
    exp = [t["total_expenses"] * (1 + g_exp) ** n for n in range(6)]
    noi = [a - b for a, b in zip(inc, exp)]
    i = rate / 12
    pmt = loan * i / (1 - (1 + i) ** -(amort * 12))
    debt = pmt * 12
    balance = loan * (1 + i) ** 60 - pmt * ((1 + i) ** 60 - 1) / i
    cf_before = [noi[n] - reserve * units - capex[n] for n in range(5)]
    cf_after = [c - debt for c in cf_before]
    sale = noi[5] / exit_cap
    net_sale = sale - sale * sell - balance
    unlev = [-(price + closing)] + cf_before[:4] + [cf_before[4] + sale - sale * sell]
    lev = [-(price + closing - loan)] + cf_after[:4] + [cf_after[4] + net_sale]

    assert [out.cell(row=16, column=c).value for c in range(3, 9)] == pytest.approx(noi, abs=0.01)
    assert out["G24"].value == pytest.approx(sale, abs=0.01)
    assert out["G26"].value == pytest.approx(-balance, abs=0.01)
    assert out["G27"].value == pytest.approx(net_sale, abs=0.01)
    assert [out.cell(row=31, column=c).value for c in range(2, 8)] == pytest.approx(lev, abs=0.01)
    assert out["B32"].value == pytest.approx(irr(unlev), abs=1e-6)
    assert out["B33"].value == pytest.approx(irr(lev), abs=1e-6)
    assert out["B34"].value == pytest.approx(sum(lev[1:]) / -lev[0])
    assert out["B35"].value == pytest.approx(cf_after[0] / -lev[0])
