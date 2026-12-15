"""GP/LP waterfall on the Pro Forma (rows 140-175) and its Deal Summary lines.

Expected values come from a plain-Python waterfall written here, run on the workbook's own levered cash flows (row
31), plus two checks that need no waterfall code at all: with no promote the LP earns the deal's levered IRR, and
LP + GP always add back to the levered cash flows. Recalculated in LibreOffice.
"""

from __future__ import annotations

import io
from pathlib import Path

import pytest
from openpyxl import load_workbook

from oyu.pipeline import process, to_workbook
from oyu.workbook import WF, WF_OUT, WF_ROWS

try:
    from test_workbook import needs_lo, recalculated
except ImportError:  # pragma: no cover
    from tests.test_workbook import needs_lo, recalculated

ROOT = Path(__file__).parent.parent
HEAD = WF + 7
ROW = {k: HEAD + 1 + i for i, k in enumerate(WF_ROWS)}


def larkspur():
    s = ROOT / "samples"
    return process(rent_roll=((s / "larkspur-flats-rent-roll.xlsx").read_bytes(), "larkspur-flats-rent-roll.xlsx"),
                   t12=((s / "larkspur-flats-t12.xlsx").read_bytes(), "larkspur-flats-t12.xlsx"))


def irr(flows):
    lo, hi = -0.99, 1.0
    npv = lambda r: sum(f / (1 + r) ** i for i, f in enumerate(flows))  # noqa: E731
    for _ in range(200):
        mid = (lo + hi) / 2
        lo, hi = (mid, hi) if npv(mid) > 0 else (lo, mid)
    return (lo + hi) / 2


def waterfall(flows, share, pref, p1, hurdle, p2):
    """Yearly IRR-hurdle waterfall: tier 1 capital + pref pari passu; tier 2 GP promote p1 off the top up to the LP
    hurdle; tier 3 promote p2 above it. Every LP distribution reduces both hurdle balances."""
    e = -flows[0]
    h1, h2 = e * share, e * share
    lp, gp = [-e * share], [-e * (1 - share)]
    for d in flows[1:]:
        call, dist = max(0.0, -d), max(0.0, d)
        h1 = h1 * (1 + pref) + call * share
        h2 = h2 * (1 + hurdle) + call * share if hurdle is not None else 0.0
        t1 = min(dist, h1 / share)
        lp1 = t1 * share
        rest = dist - t1
        if hurdle is None:
            t2 = rest
        else:
            t2 = min(rest, max(0.0, h2 - lp1) / ((1 - p1) * share))
        lp_total = lp1 + t2 * (1 - p1) * share + (rest - t2) * (1 - p2) * share
        h1 = max(0.0, h1 - lp_total)
        h2 = max(0.0, h2 - lp_total) if hurdle is not None else 0.0
        lp.append(lp_total - call * share)
        gp.append(dist - lp_total - call * (1 - share))
    return lp, gp


def run(wf: dict, hold=7):
    wb = load_workbook(io.BytesIO(to_workbook(larkspur(), cached_values=False)))
    for r, v in ((6, 10_000_000), (7, 6_500_000), (8, 0.06), (9, 30)):
        wb["Quick Underwrite"].cell(row=r, column=2, value=v)
    for r, v in {6: 0.04, 7: 0.025, 8: 0.05, 9: 0.02, 12: hold, **wf}.items():
        wb["Pro Forma"].cell(row=r, column=2, value=v)
    buf = io.BytesIO()
    wb.save(buf)
    return recalculated(buf.getvalue())


def years(ws, r):
    return [ws.cell(row=r, column=c).value for c in range(2, 13)]


def test_blank_share_is_off():
    wb = load_workbook(io.BytesIO(to_workbook(larkspur())), data_only=True)
    pf = wb["Pro Forma"]
    assert pf.cell(row=WF, column=1).value.startswith("GP / LP waterfall")
    assert all(v in (None, "") for v in years(pf, ROW["lpcf"]))
    ds = wb["Deal Summary"]
    labels = {ds.cell(row=r, column=1).value: ds.cell(row=r, column=2).value for r in range(1, ds.max_row + 1)}
    assert labels["LP IRR"] in (None, "") and labels["GP promote earned"] in (None, "")


@needs_lo
def test_no_promote_gives_the_lp_the_deal_irr():
    out = run({WF + 1: 0.9, WF + 2: 0.08})
    pf = out["Pro Forma"]
    assert pf.cell(row=WF_OUT + 1, column=2).value == pytest.approx(pf["B33"].value, abs=1e-6)
    assert pf.cell(row=WF_OUT + 5, column=2).value == pytest.approx(0, abs=0.01)


@needs_lo
def test_two_tier_waterfall_by_hand():
    share, pref, p1, hurdle, p2 = 0.9, 0.08, 0.2, 0.12, 0.3
    out = run({WF + 1: share, WF + 2: pref, WF + 3: p1, WF + 4: hurdle, WF + 5: p2})
    pf, ds = out["Pro Forma"], out["Deal Summary"]
    flows = years(pf, 31)
    lp, gp = waterfall(flows, share, pref, p1, hurdle, p2)
    assert years(pf, ROW["lpcf"]) == pytest.approx(lp, abs=0.01)
    assert years(pf, ROW["gpcf"]) == pytest.approx(gp, abs=0.01)
    assert [a + b for a, b in zip(lp, gp)] == pytest.approx(flows, abs=0.01)  # nothing lost or made up
    lp_irr, gp_irr = irr(lp), irr(gp)
    assert pf.cell(row=WF_OUT + 1, column=2).value == pytest.approx(lp_irr, abs=1e-6)
    assert pf.cell(row=WF_OUT + 3, column=2).value == pytest.approx(gp_irr, abs=1e-6)
    assert gp_irr > pf["B33"].value > lp_irr  # the promote moves return from LP to GP
    gp_dist = sum(g + max(0.0, -d) * (1 - share) for g, d in zip(gp[1:], flows[1:]))
    promote = gp_dist - (1 - share) * sum(max(0.0, d) for d in flows[1:])
    assert sum(pf.cell(row=ROW["t3"], column=c).value for c in range(3, 13)) > 0  # the deal clears the second hurdle
    assert pf.cell(row=WF_OUT + 5, column=2).value == pytest.approx(promote, abs=0.01)
    assert pf.cell(row=WF_OUT + 6, column=2).value == "OK"
    labels = {ds.cell(row=r, column=1).value: ds.cell(row=r, column=2).value for r in range(1, ds.max_row + 1)}
    assert labels["LP IRR"] == pytest.approx(lp_irr, abs=1e-6)
    assert labels["GP promote earned"] == pytest.approx(promote, abs=0.01)
