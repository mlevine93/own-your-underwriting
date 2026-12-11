"""Rent trade-outs: new leases vs renewals in the last 90 days, against the rent on the lease before.

Made up in the test, as of Nov 30, 2026 (recent window: lease starts after Sep 1, 2026 through Nov 30, 2026).
Every expected number is worked out by hand.

  unit  market  rent   prior  move-in     lease start   -> kind              trade-out
  1     1,500   1,450  1,400  10/01/2026  10/01/2026    new (same day)        +50
  2     1,500   1,500  1,450  08/15/2024  11/01/2026    renewal (2+ years)    +50
  3     1,600   1,520  1,600  11/15/2026  11/15/2026    new                   -80
  4     1,600   1,580  1,500  01/01/2025  10/15/2026    renewal               +80
  5     1,500   1,400  (none) 09/20/2026  09/20/2026    new, no prior rent    left out of trade-out
  6     1,500   1,380  1,300  03/01/2025  03/01/2026    not recent
  7     vacant
  New leases: 3, average rent (1,450 + 1,520 + 1,400) / 3;  trade-out over units 1 and 3: (50 - 80) / 2 = -15,
              % = (1,450 + 1,520) / (1,400 + 1,600) - 1 = -1%
  Renewals: 2, average rent 1,540;  trade-out (50 + 80) / 2 = 65,  % = 3,080 / 2,950 - 1
"""

from __future__ import annotations

import io
from datetime import date

import pytest
from openpyxl import load_workbook

from oyu.pipeline import process, to_workbook
from oyu.rentroll import trade_name

try:
    from test_workbook import needs_lo, recalculated
except ImportError:  # pragma: no cover
    from tests.test_workbook import needs_lo, recalculated

AS_OF = date(2026, 11, 30)
HEAD = ["Unit", "Market Rent", "Lease Rent", "Prior Rent", "Move In", "Lease Start", "Lease End", "Status"]
ROWS = [
    [1, 1500, 1450, 1400, "10/01/2026", "10/01/2026", "09/30/2027", "Occupied"],
    [2, 1500, 1500, 1450, "08/15/2024", "11/01/2026", "10/31/2027", "Occupied"],
    [3, 1600, 1520, 1600, "11/15/2026", "11/15/2026", "11/14/2027", "Occupied"],
    [4, 1600, 1580, 1500, "01/01/2025", "10/15/2026", "10/14/2027", "Occupied"],
    [5, 1500, 1400, "", "09/20/2026", "09/20/2026", "09/19/2027", "Occupied"],
    [6, 1500, 1380, 1300, "03/01/2025", "03/01/2026", "02/28/2027", "Occupied"],
    [7, 1500, "", "", "", "", "", "Vacant"],
]


def csv(rows: list[list]) -> bytes:
    return "\n".join(",".join(str(c) for c in r) for r in rows).encode()


def report(rows=None):
    return process(rent_roll=(csv(rows or [HEAD] + ROWS), "rr.csv"), as_of=AS_OF)


def metrics(rep) -> dict:
    return {m.name: m.value for _, m in rep.metrics}


def test_new_vs_renewal_trade_outs_by_hand():
    m = metrics(report())
    assert m[trade_name("New", "count")] == 3
    assert m[trade_name("New", "avg")] == pytest.approx((1450 + 1520 + 1400) / 3)
    assert m[trade_name("New", "dollars")] == pytest.approx(-15)
    assert m[trade_name("New", "pct")] == pytest.approx(2970 / 3000 - 1)
    assert m[trade_name("Renewal", "count")] == 2
    assert m[trade_name("Renewal", "avg")] == pytest.approx(1540)
    assert m[trade_name("Renewal", "dollars")] == pytest.approx(65)
    assert m[trade_name("Renewal", "pct")] == pytest.approx(3080 / 2950 - 1)
    assert trade_name("All", "count") not in m  # split by kind instead


def test_lease_type_column_wins_over_move_in():
    head = HEAD + ["Lease Type"]
    rows = [r + [t] for r, t in zip(ROWS, ["New Lease", "New", "Renewal", "Transfer", "", "Renewal", ""])]
    rep = report([head] + rows)
    units = {u.unit: u.lease_kind for u in rep.rent_roll.units}
    assert units["2"] == "New"  # the lease type says new, though the move-in is two years back
    assert units["3"] == "Renewal"  # the lease type says renewal, though moved in the same day
    assert units["4"] == "Renewal"  # "Transfer" says neither: falls back to the move-in date
    assert any("neither new nor renewal" in f.message and "Transfer" in f.message for f in rep.flags)
    m = metrics(rep)
    assert (m[trade_name("New", "count")], m[trade_name("Renewal", "count")]) == (3, 2)  # units 1, 2, 5 / 3, 4


def test_prior_rent_without_move_in_gives_one_trade_out_for_all_recent_leases():
    rows = [[r[0], r[1], r[2], r[3], r[5], r[6], r[7]] for r in ROWS]
    rep = report([["Unit", "Market Rent", "Lease Rent", "Prior Rent", "Lease Start", "Lease End", "Status"]] + rows)
    m = metrics(rep)
    assert m[trade_name("All", "count")] == 5
    assert m[trade_name("All", "dollars")] == pytest.approx((50 + 50 - 80 + 80) / 4)
    assert m[trade_name("All", "pct")] == pytest.approx((1450 + 1500 + 1520 + 1580) / (1400 + 1450 + 1600 + 1500) - 1)
    assert trade_name("New", "count") not in m


def test_no_trade_out_columns_means_no_trade_out_metrics():
    rows = [[r[0], r[1], r[2], r[5], r[6], r[7]] for r in ROWS]
    m = metrics(report([["Unit", "Market Rent", "Lease Rent", "Lease Start", "Lease End", "Status"]] + rows))
    assert not any(k.startswith("Trade-out") or k.startswith("New leases") for k in m)


def test_prior_and_previous_headers_are_not_read_as_rent():
    rows = [["Unit", "Previous Rent Amt", "Current Rent Amt", "Prior Balance", "Status"], [1, 900, 1000, 50, "Occupied"]]
    rep = process(rent_roll=(csv(rows), "rr.csv"), as_of=AS_OF)
    assert rep.rent_roll.columns["rent"] == "Current Rent Amt"
    assert "prior_rent" not in rep.rent_roll.columns


def test_workbook_columns_and_formulas():
    wb = load_workbook(io.BytesIO(to_workbook(report())))
    ws = wb["Rent Roll (clean)"]
    head = [c.value for c in ws[1]]
    assert {"Move-in", "New / renewal", "Prior rent", "Trade-out"} <= set(head)
    assert str(ws.cell(row=2, column=head.index("Trade-out") + 1).value).startswith("=")
    f = {r[1].value: r[2].value for r in wb["Summary"].iter_rows(min_row=12) if r[1].value}
    for kind in ("New", "Renewal"):
        for what in ("count", "avg", "dollars", "pct"):
            assert str(f[trade_name(kind, what)]).startswith("="), (kind, what)


@needs_lo
@pytest.mark.parametrize("which", ["split", "all"])
def test_formulas_recalculate_to_the_hand_numbers(which):
    if which == "split":
        rep = report()
    else:
        rep = report([["Unit", "Market Rent", "Lease Rent", "Prior Rent", "Lease Start", "Lease End", "Status"]]
                     + [[r[0], r[1], r[2], r[3], r[5], r[6], r[7]] for r in ROWS])
    wb = recalculated(to_workbook(rep, cached_values=False))
    got = {r[1].value: r[2].value for r in wb["Summary"].iter_rows(min_row=12) if r[1].value}
    for _, mm in rep.metrics:
        if isinstance(mm.value, (int, float)):
            assert got[mm.name] == pytest.approx(mm.value), mm.name
