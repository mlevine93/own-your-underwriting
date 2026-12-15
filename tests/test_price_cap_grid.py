"""Two-way sensitivity on the Pro Forma: levered IRR and equity multiple at five prices x five exit caps.

Expected values are worked by hand from the Larkspur sample's expected.json and the inputs typed here (same deal as
test_exit_cap_sensitivity_by_hand): interest-only loan, income growth only, five-year hold. A price step adds that much
equity at year 0 (the loan and closing costs stay as typed); an exit cap step re-prices only the sale. Recalculated in
LibreOffice.
"""

from __future__ import annotations

import io

import pytest
from openpyxl import load_workbook

from oyu.pipeline import to_workbook
from oyu.workbook import GR, GR_EM, GR_FLOW, GR_IRR

try:
    from test_pro_forma import EXPECTED, irr, larkspur
    from test_workbook import needs_lo, recalculated
except ImportError:  # pragma: no cover
    from tests.test_pro_forma import EXPECTED, irr, larkspur
    from tests.test_workbook import needs_lo, recalculated

STEPS = (-2, -1, 0, 1, 2)


def test_blank_steps_show_no_grid():
    ws = load_workbook(io.BytesIO(to_workbook(larkspur())), data_only=True)["Pro Forma"]
    assert ws.cell(row=GR, column=1).value.startswith("Sensitivity: price x exit cap")
    for r in list(range(GR_IRR, GR_IRR + 5)) + list(range(GR_EM, GR_EM + 5)):
        assert all(ws.cell(row=r, column=c).value in (None, "") for c in range(1, 7)), r
    assert ws.cell(row=GR_FLOW, column=2).value in (None, "")


def _deal(price_step=250_000, cap_step=0.0025):
    wb = load_workbook(io.BytesIO(to_workbook(larkspur(), cached_values=False)))
    qu, pf = wb["Quick Underwrite"], wb["Pro Forma"]
    for r, v in zip((6, 7, 8), (9_000_000, 5_400_000, 0.065)):
        qu.cell(row=r, column=2, value=v)
    for r, v in zip((6, 8, 9), (0.03, 0.06, 0.015)):
        pf.cell(row=r, column=2, value=v)
    if price_step is not None:
        pf.cell(row=GR + 1, column=2, value=price_step)
    pf.cell(row=GR + 2, column=2, value=cap_step)
    buf = io.BytesIO()
    wb.save(buf)
    return recalculated(buf.getvalue())["Pro Forma"]


@needs_lo
def test_grid_by_hand():
    out = _deal()
    price, loan, rate, g, exit_cap, sell = 9_000_000, 5_400_000, 0.065, 0.03, 0.06, 0.015
    t = EXPECTED["t12"]
    noi = [t["total_income"] * (1 + g) ** n - t["total_expenses"] for n in range(6)]  # expenses flat
    cf = [n - loan * rate for n in noi[:5]]
    for i, kp in enumerate(STEPS):
        p = price + kp * 250_000
        assert out.cell(row=GR_IRR + i, column=1).value == pytest.approx(p)
        for j, kc in enumerate(STEPS):
            cap = exit_cap + kc * 0.0025
            assert out.cell(row=GR_IRR - 1, column=2 + j).value == pytest.approx(cap)
            lev = [-(p - loan)] + cf[:4] + [cf[4] + noi[5] / cap * (1 - sell) - loan]
            r = GR_FLOW + 5 * i + j
            assert [out.cell(row=r, column=c).value for c in range(2, 8)] == pytest.approx(lev, abs=0.01)
            assert out.cell(row=GR_IRR + i, column=2 + j).value == pytest.approx(irr(lev), abs=1e-6)
            assert out.cell(row=GR_EM + i, column=2 + j).value == pytest.approx(sum(lev[1:]) / -lev[0])
    assert out.cell(row=GR_IRR + 2, column=4).value == pytest.approx(out["B33"].value)  # middle = headline levered IRR
    corner = [out.cell(row=GR_IRR + i, column=2 + i).value for i in range(5)]
    assert corner == sorted(corner, reverse=True)  # cheaper price and lower exit cap = higher IRR


@needs_lo
def test_one_blank_step_means_no_grid():
    out = _deal(price_step=None)
    assert all(out.cell(row=GR_IRR + 2, column=c).value in (None, "") for c in range(1, 7))
