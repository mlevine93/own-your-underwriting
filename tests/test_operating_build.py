"""Operating Build tab (revenue and expenses line by line, years 1-6) and the tax reassessment on Quick Underwrite.

Expected values are worked out here from the Larkspur sample's expected.json and the inputs typed in each test, with
plain Python, never by reading the parser's output. Recalculated in LibreOffice.
"""

from __future__ import annotations

import io
import json
from pathlib import Path

import pytest
from openpyxl import load_workbook

from oyu.pipeline import process, to_workbook
from oyu.workbook import OB_ECON, OB_INCOME, OB_NRI, OB_OTHER, OB_REV

try:
    from test_workbook import needs_lo, recalculated
except ImportError:  # pragma: no cover
    from tests.test_workbook import needs_lo, recalculated

ROOT = Path(__file__).parent.parent
EXPECTED = json.loads((ROOT / "samples" / "expected.json").read_text())
CAT = EXPECTED["t12"]["categories"]
LOSSES = ["loss_to_lease", "vacancy", "concessions", "bad_debt", "non_revenue_units"]
EXPENSES = ["payroll", "repairs", "turnover", "contract_services", "utilities", "marketing", "general_admin", "management_fee", "taxes", "insurance"]
EXP_ROW = {k: 31 + i for i, k in enumerate(EXPENSES)}  # Larkspur has no unmapped expense lines
YEARS = range(3, 9)  # columns C-H = years 1-6


def larkspur():
    s = ROOT / "samples"
    return process(rent_roll=((s / "larkspur-flats-rent-roll.xlsx").read_bytes(), "larkspur-flats-rent-roll.xlsx"),
                   t12=((s / "larkspur-flats-t12.xlsx").read_bytes(), "larkspur-flats-t12.xlsx"))


def row(ws, r):
    return [ws.cell(row=r, column=c).value for c in YEARS]


def test_blank_inputs_are_the_t12_line_by_line():
    wb = load_workbook(io.BytesIO(to_workbook(larkspur())), data_only=True)
    ob, pf = wb["Operating Build"], wb["Pro Forma"]
    assert row(ob, OB_REV) == pytest.approx([CAT["gpr"]] * 6)
    for j, k in enumerate(LOSSES, start=1):
        assert row(ob, OB_REV + j) == pytest.approx([CAT[k]] * 6), k
    assert row(ob, OB_OTHER) == pytest.approx([CAT["other_income"]] * 6)
    assert row(ob, OB_INCOME) == pytest.approx([EXPECTED["t12"]["total_income"]] * 6)
    for k, r in EXP_ROW.items():
        assert row(ob, r) == pytest.approx([CAT[k]] * 6), k
    assert row(ob, 41) == pytest.approx([EXPECTED["t12"]["total_expenses"]] * 6)
    assert row(pf, 14) == pytest.approx([EXPECTED["t12"]["total_income"]] * 6)
    assert row(pf, 15) == pytest.approx([EXPECTED["t12"]["total_expenses"]] * 6)
    nri = CAT["gpr"] + sum(CAT[k] for k in LOSSES)
    assert ob.cell(row=OB_ECON, column=3).value == pytest.approx(nri / CAT["gpr"])
    assert ob["C15"].value == pytest.approx(EXPECTED["rent_roll"]["market_rent_monthly"] * 12)  # reference only
    assert wb["Quick Underwrite"]["C15"].value in (None, "")  # no reassessment without a ratio, millage and price


def _typed():
    """A workbook with build inputs typed, recalculated, plus the inputs used."""
    wb = load_workbook(io.BytesIO(to_workbook(larkspur(), cached_values=False)))
    qu, pf, ob = wb["Quick Underwrite"], wb["Pro Forma"], wb["Operating Build"]
    price, mgmt, ins, ratio, mills = 10_000_000, 0.03, 45_000, 0.80, 22.5
    for r, val in ((6, price), (10, mgmt), (12, ins), (14, ratio), (15, mills)):
        qu.cell(row=r, column=2, value=val)
    g_inc, g_exp = 0.03, 0.025
    pf["B6"], pf["B7"] = g_inc, g_exp
    gpr1 = EXPECTED["rent_roll"]["market_rent_monthly"] * 12
    rent_g = [None, 0.04, 0.035, 0.03, 0.03, 0.03]
    vac = [0.05, None, 0.045, None, None, None]
    ltl = [0.01, None, None, None, None, None]
    other_g = [None, 0.02, 0.02, 0.02, 0.02, 0.02]
    tax_g = 0.04
    ob["C7"] = gpr1
    for i, c in enumerate("CDEFGH"):
        for r, seq in ((8, rent_g), (10, vac), (9, ltl), (14, other_g)):
            if seq[i] is not None:
                ob[f"{c}{r}"] = seq[i]
    ob.cell(row=EXP_ROW["taxes"], column=2, value=tax_g)
    buf = io.BytesIO()
    wb.save(buf)
    return recalculated(buf.getvalue()), dict(price=price, mgmt=mgmt, ins=ins, ratio=ratio, mills=mills, g_inc=g_inc, g_exp=g_exp,
                                              gpr1=gpr1, rent_g=rent_g, vac=vac, ltl=ltl, other_g=other_g, tax_g=tax_g)


def _by_hand(x):
    gpr = [x["gpr1"]]
    for g in x["rent_g"][1:]:
        gpr.append(gpr[-1] * (1 + g))
    pct = {}
    for k in LOSSES:
        typed = {"vacancy": x["vac"], "loss_to_lease": x["ltl"]}.get(k, [None] * 6)
        p = [typed[0] if typed[0] is not None else -CAT[k] / CAT["gpr"]]
        for t in typed[1:]:
            p.append(t if t is not None else p[-1])
        pct[k] = p
    losses = {k: [-pct[k][i] * gpr[i] for i in range(6)] for k in LOSSES}
    nri = [gpr[i] + sum(losses[k][i] for k in LOSSES) for i in range(6)]
    other = [CAT["other_income"]]
    for g in x["other_g"][1:]:
        other.append(other[-1] * (1 + g))
    inc = [nri[i] + other[i] for i in range(6)]
    taxes1 = x["price"] * x["ratio"] * x["mills"] / 1000
    exp = {}
    for k in EXPENSES:
        if k == "management_fee":
            exp[k] = [x["mgmt"] * inc[i] for i in range(6)]
            continue
        start = {"taxes": taxes1, "insurance": x["ins"]}.get(k, CAT[k])
        g = x["tax_g"] if k == "taxes" else x["g_exp"]
        exp[k] = [start * (1 + g) ** i for i in range(6)]
    tot = [sum(exp[k][i] for k in EXPENSES) for i in range(6)]
    return dict(gpr=gpr, losses=losses, nri=nri, other=other, inc=inc, exp=exp, tot=tot, taxes1=taxes1)


@needs_lo
def test_build_by_hand():
    out, x = _typed()
    h = _by_hand(x)
    ob, pf, qu = out["Operating Build"], out["Pro Forma"], out["Quick Underwrite"]
    assert row(ob, OB_REV) == pytest.approx(h["gpr"], abs=0.01)
    for j, k in enumerate(LOSSES, start=1):
        assert row(ob, OB_REV + j) == pytest.approx(h["losses"][k], abs=0.01), k
    assert row(ob, OB_NRI) == pytest.approx(h["nri"], abs=0.01)
    assert row(ob, OB_OTHER) == pytest.approx(h["other"], abs=0.01)
    assert row(ob, OB_INCOME) == pytest.approx(h["inc"], abs=0.01)
    for k, r in EXP_ROW.items():
        assert row(ob, r) == pytest.approx(h["exp"][k], abs=0.01), k
    assert row(pf, 14) == pytest.approx(h["inc"], abs=0.01)  # no renovations typed
    assert row(pf, 15) == pytest.approx(h["tot"], abs=0.01)
    assert row(pf, 16) == pytest.approx([a - b for a, b in zip(h["inc"], h["tot"])], abs=0.01)
    # Reassessed taxes: price x ratio x millage / 1,000, used on Quick Underwrite because row 11 is blank.
    assert qu["C15"].value == pytest.approx(h["taxes1"])
    assert qu["B20"].value == pytest.approx(h["taxes1"] - CAT["taxes"])


@needs_lo
def test_typed_taxes_beat_the_reassessment():
    wb = load_workbook(io.BytesIO(to_workbook(larkspur(), cached_values=False)))
    qu = wb["Quick Underwrite"]
    for r, val in ((6, 10_000_000), (11, 150_000), (14, 0.8), (15, 22.5)):
        qu.cell(row=r, column=2, value=val)
    buf = io.BytesIO()
    wb.save(buf)
    out = recalculated(buf.getvalue())
    assert out["Quick Underwrite"]["C15"].value == pytest.approx(180_000)  # still shown
    assert out["Quick Underwrite"]["B20"].value == pytest.approx(150_000 - CAT["taxes"])  # row 11 wins
    assert out["Operating Build"].cell(row=EXP_ROW["taxes"], column=3).value == pytest.approx(150_000)


@needs_lo
def test_downside_with_no_shocks_equals_a_line_by_line_base():
    """Uneven year-to-year growth from the build: with every shock blank the downside NOI is the base NOI."""
    out, _ = _typed()
    pf = out["Pro Forma"]
    assert row(pf, 70) == pytest.approx(row(pf, 16), abs=0.01)
