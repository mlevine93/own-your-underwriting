"""Build samples/hollis-park/: a made-up 96-unit rent roll that prints the prior rent and the lease type, so
trade-outs (new lease and renewal rent vs the rent on the lease before) can be shown for real.

Hollis Park is fictional. The rent roll is one row per unit, in the style of a common property-management export:
Unit, Unit Type, Sq Ft, Unit Status, Resident (an id, no names), Market Rent, Lease Rent, Prior Rent, Lease Type,
Move In, Lease Start, Lease End, Concession, Balance, and a Total row at the bottom.

expected.json is worked out here from the data this script makes, never from our parser:
  - unit counts, rents, loss-to-lease;
  - trade-outs for leases that started in the 90 days to the as-of date (after Sep 1, 2026 through Nov 30, 2026),
    split new / renewal: count, average rent, average $ change vs the prior rent, and % = their rent / their prior rent - 1;
  - concessions, balances, month-to-month and holdover counts.

Run: python scripts/make_tradeout_sample.py
"""

from __future__ import annotations

import json
import random
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "samples" / "hollis-park"
AS_OF = date(2026, 11, 30)
RECENT_START = AS_OF - timedelta(days=90)  # leases starting after this, through the as-of date
FICTION = "Fictional sample prepared for Own Your Underwriting. Every property, person and number in it is made up."

PLANS = [  # code, sq ft, market rent, units
    ("A1 - 1x1", 650, 1350, 32),
    ("A2 - 1x1", 760, 1460, 24),
    ("B1 - 2x2", 1010, 1760, 28),
    ("C1 - 3x2", 1240, 2110, 12),
]


def _r5(x: float) -> float:
    return float(round(x / 5) * 5)


def _add_months(d: date, n: int) -> date:
    y, m = divmod(d.month - 1 + n, 12)
    day = min(d.day, [31, 29 if (d.year + y) % 4 == 0 else 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31][m])
    return date(d.year + y, m + 1, day)


def build() -> tuple[list[dict], dict]:
    rng = random.Random(20261130)
    units = []
    n = 0
    for plan, sf, mkt, count in PLANS:
        for _ in range(count):
            floor = n % 4 + 1
            units.append({"unit": f"{floor}{(n // 4) + 1:02d}", "plan": plan, "sf": sf, "market": float(mkt)})
            n += 1
    statuses = ["Occupied"] * len(units)
    picks = rng.sample(range(len(units)), 10)
    for i in picks[:3]:
        statuses[i] = "Vacant-Unrented"
    statuses[picks[3]] = "Vacant-Leased"
    statuses[picks[4]] = "Down"
    for i in picks[5:8]:
        statuses[i] = "Notice-Unrented"
    statuses[picks[8]] = "Notice-Rented"
    mtm_i = picks[9]  # occupied, lease marked MTM
    holdover_i = rng.choice([i for i in range(len(units)) if statuses[i] == "Occupied" and i != mtm_i])
    for i, u in enumerate(units):
        u["status"] = statuses[i]
        u.update(resident="", rent=None, prior=None, kind="", move_in=None, start=None, end=None, conc=None, balance=0.0)
        if statuses[i].startswith(("Vacant", "Down")):
            continue
        u["resident"] = f"h{100000 + i * 37:06d}"
        # lease start spread over the last 14 months; about a third in the last 90 days
        term = rng.choice([12] * 8 + [6, 9, 13, 15])
        days_back = rng.randint(1, 89) if rng.random() < 0.33 else rng.randint(91, term * 30 - 5)  # still in place
        start = AS_OF - timedelta(days=days_back)
        end = _add_months(start, term) - timedelta(days=1)
        new = rng.random() < 0.42
        mkt = u["market"]
        if new:
            rent = _r5(mkt * rng.uniform(0.975, 1.01))
            prior = _r5(mkt * rng.uniform(0.94, 0.985))  # the last resident's rent in this unit
            move_in = start
        else:
            prior = _r5(mkt * rng.uniform(0.93, 0.98))
            rent = _r5(prior * rng.uniform(1.02, 1.05))
            move_in = _add_months(start, -12 * rng.randint(1, 4))
        u.update(rent=rent, prior=prior, kind="New Lease" if new else "Renewal", move_in=move_in, start=start, end=end)
        if new and rng.random() < 0.25:
            u["conc"] = float(rng.choice([50, 75, 100]))
        if rng.random() < 0.12:
            u["balance"] = round(rent * rng.choice([0.2, 0.5, 1.0, 1.5, 2.5]), 2)
    # one lease marked month-to-month, one held over past its end
    m = units[mtm_i]
    m["end"] = "MTM"
    h = units[holdover_i]
    h["start"] = AS_OF - timedelta(days=400)
    h["end"] = AS_OF - timedelta(days=35)
    h["kind"] = "Renewal"
    h["move_in"] = _add_months(h["start"], -24)
    return units, _expected(units)


def _expected(units: list[dict]) -> dict:
    occ = [u for u in units if u["status"].startswith(("Occupied", "Notice"))]
    paid = [u for u in occ if u["rent"]]
    both = [u for u in paid if u["market"]]
    recent = [u for u in paid if isinstance(u["start"], date) and RECENT_START < u["start"] <= AS_OF]
    out: dict = {
        "property": "Hollis Park",
        "as_of": AS_OF.isoformat(),
        "rent_roll": {
            "total_units": len(units),
            "occupied": len(occ),
            "vacant": sum(u["status"].startswith("Vacant") for u in units),
            "non_revenue": sum(u["status"] == "Down" for u in units),
            "on_notice_not_released": sum(u["status"] == "Notice-Unrented" for u in units),
            "vacant_pre_leased": sum(u["status"] == "Vacant-Leased" for u in units),
            "market_rent_monthly": sum(u["market"] for u in units),
            "inplace_rent_occupied": sum(u["rent"] for u in paid),
            "loss_to_lease_monthly": sum(u["market"] - u["rent"] for u in both),
            "concessions_monthly": sum(u["conc"] or 0 for u in paid),
            "balance_owed": round(sum(u["balance"] for u in units if u["balance"] > 0), 2),
            "month_to_month": sum(u["end"] == "MTM" for u in occ),
            "holdover": sum(isinstance(u["end"], date) and u["end"] < AS_OF for u in occ),
        },
        "trade_outs": {"window": f"lease start after {RECENT_START.isoformat()} through {AS_OF.isoformat()}"},
    }
    for kind, word in (("New", "New Lease"), ("Renewal", "Renewal")):
        us = [u for u in recent if u["kind"] == word]
        pr = [u for u in us if u["prior"]]
        out["trade_outs"][kind] = {
            "count": len(us),
            "avg_rent": sum(u["rent"] for u in us) / len(us),
            "avg_change": sum(u["rent"] - u["prior"] for u in pr) / len(pr),
            "pct": sum(u["rent"] for u in pr) / sum(u["prior"] for u in pr) - 1,
        }
    return out


def write(units: list[dict], expected: dict) -> None:
    OUT.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "Rent Roll"
    ws.append(["Hollis Park"])
    ws.append([f"Rent Roll with Lease Charges   As of {AS_OF:%m/%d/%Y}"])
    ws.append([FICTION])
    ws.append([])
    head = ["Unit", "Unit Type", "Sq Ft", "Unit Status", "Resident", "Market Rent", "Lease Rent", "Prior Rent", "Lease Type",
            "Move In", "Lease Start", "Lease End", "Concession", "Balance"]
    ws.append(head)
    for c in ws[5]:
        c.font = Font(bold=True)
    for u in units:
        ws.append([u["unit"], u["plan"], u["sf"], u["status"], u["resident"] or None, u["market"], u["rent"], u["prior"], u["kind"] or None,
                   u["move_in"], u["start"], u["end"], u["conc"], u["balance"] if u["resident"] else None])
    for row in ws.iter_rows(min_row=6, min_col=10, max_col=12):
        for c in row:
            if isinstance(c.value, date):
                c.number_format = "mm/dd/yyyy"
    rr = expected["rent_roll"]
    ws.append(["Total", None, sum(u["sf"] for u in units), None, None, rr["market_rent_monthly"], rr["inplace_rent_occupied"]])
    ws.column_dimensions["B"].width = 12
    wb.save(OUT / "hollis-park-rent-roll.xlsx")
    (OUT / "expected.json").write_text(json.dumps(expected, indent=2) + "\n")


if __name__ == "__main__":
    us, exp = build()
    write(us, exp)
    print(json.dumps(exp, indent=2))
