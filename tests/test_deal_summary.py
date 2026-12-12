"""Deal Summary tab: one page of links to the other tabs, plus value at the user's target cap rate.

Expected values come from the Larkspur sample's expected.json and the inputs typed here, worked in plain Python.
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


def rows(ws) -> dict[str, int]:
    out: dict[str, int] = {}
    for r in range(1, ws.max_row + 1):
        label = ws.cell(row=r, column=1).value
        if isinstance(label, str) and label not in out:
            out[label] = r
    return out


def test_file_numbers_and_blank_inputs():
    ws = load_workbook(io.BytesIO(to_workbook(larkspur())), data_only=True)["Deal Summary"]
    at = rows(ws)
    assert ws.cell(row=at["Units"], column=2).value == EXPECTED["rent_roll"]["total_units"]
    assert ws.cell(row=at["NOI (T-12)"], column=2).value == pytest.approx(EXPECTED["t12"]["noi"], abs=0.01)
    assert ws.cell(row=at["Underwritten NOI"], column=2).value == pytest.approx(EXPECTED["t12"]["noi"], abs=0.01)
    for label in ("Price", "Value at your target cap rate", "Loan", "Levered IRR", "Max loan from your lender's limits"):
        assert ws.cell(row=at[label], column=2).value in (None, ""), label


@needs_lo
def test_value_and_links_by_hand():
    wb = load_workbook(io.BytesIO(to_workbook(larkspur(), cached_values=False)))
    qu, pf, ds = wb["Quick Underwrite"], wb["Pro Forma"], wb["Deal Summary"]
    price, loan, rate, amort = 9_500_000, 6_000_000, 0.06, 30
    for r, v in zip((6, 7, 8, 9), (price, loan, rate, amort)):
        qu.cell(row=r, column=2, value=v)
    for r, v in zip((6, 7, 8, 61), (0.03, 0.025, 0.055, 0.05)):
        pf.cell(row=r, column=2, value=v)
    target = 0.0525
    ds["B6"] = target
    buf = io.BytesIO()
    wb.save(buf)
    out = recalculated(buf.getvalue())
    s, q, p = out["Deal Summary"], out["Quick Underwrite"], out["Pro Forma"]
    at = rows(s)
    get = lambda label: s.cell(row=at[label], column=2).value  # noqa: E731

    noi = EXPECTED["t12"]["noi"]
    units = EXPECTED["rent_roll"]["total_units"]
    value = noi / target
    assert get("Value at your target cap rate") == pytest.approx(value, abs=0.01)
    assert get("Value per unit at your target cap") == pytest.approx(value / units, abs=0.01)
    assert get("Price less value (+ = paying more)") == pytest.approx(price - value, abs=0.01)
    assert get("Going-in cap rate (T-12)") == pytest.approx(noi / price)
    assert get("Loan-to-value") == pytest.approx(loan / price)
    assert get("DSCR, year 1") == pytest.approx(q["B34"].value)
    assert get("Levered IRR") == pytest.approx(p["B33"].value)
    assert get("Equity multiple") == pytest.approx(p["B34"].value)
    # the downside section is the second "Levered IRR" line
    down = [r for r in range(1, s.max_row + 1) if s.cell(row=r, column=1).value == "Levered IRR"][1]
    assert s.cell(row=down, column=2).value == pytest.approx(p["B76"].value)
    assert s.cell(row=down, column=2).value < get("Levered IRR")
