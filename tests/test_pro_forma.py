"""Pro forma tab: growth, a sale at the end of the hold (blank = 5 years), IRR. Recalculated in LibreOffice.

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
    assert out["B24"].value == pytest.approx(sale, abs=0.01)
    assert out["B26"].value == pytest.approx(-balance, abs=0.01)
    assert out["B27"].value == pytest.approx(net_sale, abs=0.01)
    assert [out.cell(row=31, column=c).value for c in range(2, 8)] == pytest.approx(lev, abs=0.01)
    assert out["B32"].value == pytest.approx(irr(unlev), abs=1e-6)
    assert out["B33"].value == pytest.approx(irr(lev), abs=1e-6)
    assert out["B34"].value == pytest.approx(sum(lev[1:]) / -lev[0])
    assert out["B35"].value == pytest.approx(cf_after[0] / -lev[0])


def test_blank_renovations_add_nothing():
    ws = load_workbook(io.BytesIO(to_workbook(larkspur())), data_only=True)["Pro Forma"]
    assert ws["A39"].value.startswith("Value-add renovations")
    for r in (44, 45, 46):
        assert [ws.cell(row=r, column=c).value for c in range(3, 8)] == pytest.approx([0.0] * 5)
    assert ws["B47"].value == "OK"


@needs_lo
def test_renovations_by_hand():
    """Units renovated, cost and premium worked by hand: cost goes to capital spending, premium to income, and the
    year-6 NOI behind the sale carries every renovated unit for the full year."""
    wb = load_workbook(io.BytesIO(to_workbook(larkspur(), cached_values=False)))
    qu, pf = wb["Quick Underwrite"], wb["Pro Forma"]
    price, loan, rate, amort = 10_000_000, 6_500_000, 0.06, 30
    for r, v in zip((6, 7, 8, 9), (price, loan, rate, amort)):
        qu.cell(row=r, column=2, value=v)
    g_inc, g_exp, exit_cap = 0.03, 0.025, 0.055
    for r, v in zip((6, 7, 8), (g_inc, g_exp, exit_cap)):
        pf.cell(row=r, column=2, value=v)
    capex = [20_000, 0, 0, 0, 0]
    pf.cell(row=11, column=2, value=capex[0])
    did = [12, 12, 12, 0, 0]
    cost, prem, months = 9_000, 175, 6
    for i, v in enumerate(did):
        pf.cell(row=40, column=2 + i, value=v)
    for r, v in zip((41, 42, 43), (cost, prem, months)):
        pf.cell(row=r, column=2, value=v)
    buf = io.BytesIO()
    wb.save(buf)
    out = recalculated(buf.getvalue())["Pro Forma"]

    t = EXPECTED["t12"]
    did6 = did + [0]
    prev = [sum(did6[:n]) for n in range(6)]
    add = [prem * (prev[n] * 12 + did6[n] * months) for n in range(6)]
    inc = [t["total_income"] * (1 + g_inc) ** n + add[n] for n in range(6)]
    exp = [t["total_expenses"] * (1 + g_exp) ** n for n in range(6)]
    noi = [a - b for a, b in zip(inc, exp)]
    spend = [capex[n] + did[n] * cost for n in range(5)]

    assert [out.cell(row=44, column=c).value for c in range(3, 9)] == pytest.approx([prev[n] + did6[n] for n in range(6)])
    assert [out.cell(row=46, column=c).value for c in range(3, 9)] == pytest.approx(add, abs=0.01)
    assert [out.cell(row=14, column=c).value for c in range(3, 9)] == pytest.approx(inc, abs=0.01)
    assert [out.cell(row=16, column=c).value for c in range(3, 9)] == pytest.approx(noi, abs=0.01)
    assert [out.cell(row=18, column=c).value for c in range(3, 8)] == pytest.approx(spend, abs=0.01)
    assert out["B24"].value == pytest.approx(noi[5] / exit_cap, abs=0.01)
    assert out["B47"].value == "OK"  # 36 of 48 units


@needs_lo
def test_more_renovations_than_units_is_called_out():
    wb = load_workbook(io.BytesIO(to_workbook(larkspur(), cached_values=False)))
    for i in range(5):
        wb["Pro Forma"].cell(row=40, column=2 + i, value=10)  # 50 > the sample's units
    buf = io.BytesIO()
    wb.save(buf)
    assert EXPECTED["rent_roll"]["total_units"] < 50
    assert recalculated(buf.getvalue())["Pro Forma"]["B47"].value == "More units renovated than the rent roll has"


def test_blank_step_shows_no_sensitivity():
    ws = load_workbook(io.BytesIO(to_workbook(larkspur())), data_only=True)["Pro Forma"]
    assert ws["A50"].value.startswith("Exit cap sensitivity")
    for r in range(53, 58):
        assert all(ws.cell(row=r, column=c).value in (None, "") for c in range(1, 10))


@needs_lo
def test_exit_cap_sensitivity_by_hand():
    wb = load_workbook(io.BytesIO(to_workbook(larkspur(), cached_values=False)))
    qu, pf = wb["Quick Underwrite"], wb["Pro Forma"]
    price, loan, rate = 9_000_000, 5_400_000, 0.065  # interest-only: amortization left blank
    for r, v in zip((6, 7, 8), (price, loan, rate)):
        qu.cell(row=r, column=2, value=v)
    g_inc, exit_cap, sell, step = 0.03, 0.06, 0.015, 0.0025
    for r, v in zip((6, 8, 9), (g_inc, exit_cap, sell)):
        pf.cell(row=r, column=2, value=v)
    pf.cell(row=51, column=2, value=step)
    buf = io.BytesIO()
    wb.save(buf)
    out = recalculated(buf.getvalue())["Pro Forma"]

    t = EXPECTED["t12"]
    noi = [t["total_income"] * (1 + g_inc) ** n - t["total_expenses"] for n in range(6)]  # expenses flat
    cf = [n - loan * rate for n in noi[:5]]
    for i, k in enumerate((-2, -1, 0, 1, 2)):
        r = 53 + i
        cap = exit_cap + k * step
        sale = noi[5] / cap
        lev = [-(price - loan)] + cf[:4] + [cf[4] + sale * (1 - sell) - loan]
        assert out[f"A{r}"].value == pytest.approx(cap)
        assert [out.cell(row=r, column=c).value for c in range(2, 8)] == pytest.approx(lev, abs=0.01)
        assert [out.cell(row=r, column=c).value for c in range(8, 13)] == pytest.approx([0] * 5)  # years 6-10: after the sale
        assert out[f"M{r}"].value == pytest.approx(irr(lev), abs=1e-6)  # IRR and multiple sit after the 10 year columns
        assert out[f"N{r}"].value == pytest.approx(sum(lev[1:]) / -lev[0])
    assert out["M55"].value == pytest.approx(out["B33"].value)  # middle row = the headline levered IRR
    assert out["M53"].value > out["M55"].value > out["M57"].value  # lower exit cap, higher IRR


def _deal(pf_extra: dict[int, float]):
    wb = load_workbook(io.BytesIO(to_workbook(larkspur(), cached_values=False)))
    qu, pf = wb["Quick Underwrite"], wb["Pro Forma"]
    for r, v in zip((6, 7, 8, 9, 13), (10_000_000, 6_500_000, 0.06, 30, 300)):
        qu.cell(row=r, column=2, value=v)
    for r, v in {6: 0.03, 7: 0.025, 8: 0.055, 9: 0.02, **pf_extra}.items():
        pf.cell(row=r, column=2, value=v)
    buf = io.BytesIO()
    wb.save(buf)
    return recalculated(buf.getvalue())["Pro Forma"]


def test_blank_downside_shows_no_returns():
    ws = load_workbook(io.BytesIO(to_workbook(larkspur())), data_only=True)["Pro Forma"]
    assert ws["A60"].value.startswith("Downside case")
    for r in (76, 77, 78):
        assert ws.cell(row=r, column=2).value in (None, "")


@needs_lo
def test_blank_shocks_equal_the_base_case():
    out = _deal({})
    assert [out.cell(row=70, column=c).value for c in range(3, 9)] == pytest.approx([out.cell(row=16, column=c).value for c in range(3, 9)])
    assert out["B76"].value == pytest.approx(out["B33"].value)
    assert out["C76"].value == pytest.approx(out["B33"].value)
    assert out["B77"].value == pytest.approx(out["B34"].value)


@needs_lo
def test_downside_by_hand():
    loss, dg, de, dcap = 0.05, -0.01, 0.01, 0.005
    out = _deal({61: loss, 62: dg, 63: de, 64: dcap})
    t = EXPECTED["t12"]
    units = EXPECTED["rent_roll"]["total_units"]
    price, loan, rate, amort, reserve = 10_000_000, 6_500_000, 0.06, 30, 300
    inc = [t["total_income"] * (1 + 0.03 + dg) ** n * (1 - loss) for n in range(6)]
    exp = [t["total_expenses"] * (1 + 0.025 + de) ** n for n in range(6)]
    noi = [a - b for a, b in zip(inc, exp)]
    i = rate / 12
    pmt = loan * i / (1 - (1 + i) ** -(amort * 12))
    debt = pmt * 12
    balance = loan * (1 + i) ** 60 - pmt * ((1 + i) ** 60 - 1) / i
    cf = [noi[n] - reserve * units - debt for n in range(5)]
    sale = noi[5] / (0.055 + dcap)
    lev = [-(price - loan)] + cf[:4] + [cf[4] + sale * (1 - 0.02) - balance]
    dscr = [(noi[n] - reserve * units) / debt for n in range(5)]

    assert [out.cell(row=68, column=c).value for c in range(3, 9)] == pytest.approx(inc, abs=0.01)
    assert [out.cell(row=70, column=c).value for c in range(3, 9)] == pytest.approx(noi, abs=0.01)
    assert [out.cell(row=73, column=c).value for c in range(2, 8)] == pytest.approx(lev, abs=0.01)
    assert out["B76"].value == pytest.approx(irr(lev), abs=1e-6)
    assert out["B77"].value == pytest.approx(sum(lev[1:]) / -lev[0])
    assert out["B78"].value == pytest.approx(min(dscr))
    assert out["B76"].value < out["C76"].value  # the downside is worse than the base case
