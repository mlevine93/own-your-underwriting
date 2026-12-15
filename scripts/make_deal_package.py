"""Build samples/wrenfield-commons/: a complete, made-up multifamily deal package that ties out like a real one.

Wrenfield Commons is a fictional 216-unit, 1999 garden community in the fictional city of Larkin Springs, Texas.
The package is what an acquisitions analyst gets from a broker on a marketed deal:

  - rent roll with lease charges (Excel + printed PDF), one row per charge code, a future-residents section that
    repeats units, and summary blocks at the bottom;
  - the owner's 12-month operating statement, Dec 2025 - Nov 2026 (Excel + PDF), GL account numbers, section
    subtotals, one-time items, a tax accrual true-up, and capex / debt / depreciation below NOI;
  - aged receivables (A/R) detail (Excel + PDF): current, notice and former residents, charge-code rows, 0-30 /
    31-60 / 61-90 / over-90 buckets, prepayments and collection notes;
  - a broker offering memorandum (PDF, landscape) with an executive summary, unit mix, renovation story, rent and
    sales comps, an adjusted T-12 vs Year 1 pro forma, pricing guidance and a call-for-offers date;
  - "scanned" copies of the T-12, A/R and rent roll PDFs (image only, slightly rotated and noisy) for the scan reader.

Everything ties: the rent roll's November numbers are the T-12's November rental lines, each current resident's
A/R balance is that unit's rent roll balance, and the OM's "T-12 Adjusted" column is the T-12 with three broker
adjustments, two of them rosy (see ANSWER_KEY.md and expected.json, both written from the data below, never from
our parser).

Every name in it (property, city, owner, manager, brokerage, brokers, residents, comps) is invented. Layouts are
generic, in the style of common property-management and broker documents, not copies of any company's template.

Needs reportlab (pip install -e ".[dev]") and, for the scanned copies, pdftoppm (poppler-utils) and Pillow.
"""

from __future__ import annotations

import calendar
import json
import random
import shutil
import subprocess
import tempfile
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.worksheet.pagebreak import Break
from reportlab import rl_config
from reportlab.lib.colors import Color, HexColor, white
from reportlab.lib.pagesizes import landscape, legal, letter
from reportlab.pdfgen.canvas import Canvas

rl_config.invariant = 1  # same bytes every run

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "samples" / "wrenfield-commons"

PROPERTY = "Wrenfield Commons"
CODE = "wrnfld"
ADDRESS = "4180 Wrenfield Parkway, Larkin Springs, TX"
OWNER = "Wrenfield Commons Owner, LLC"
MANAGER = "Pellham Lane Residential"
BROKER = "Ashbury Rowe Multifamily Advisors"
FICTION = "Fictional sample prepared for Own Your Underwriting. Every property, person, company and number in it is made up."
AS_OF = date(2026, 11, 30)
MONTHS = [date(2025, 12, 1)] + [date(2026, m, 1) for m in range(1, 12)]
MLABEL = [f"{calendar.month_abbr[m.month]} {m.year}" for m in MONTHS]
PRINTED = "12/02/2026 8:47 AM"

rng = random.Random(20261130)

# ---------------------------------------------------------------- units

# plan, bed, bath, sq ft, count, classic market rent, renovation premium, renovated units
PLANS = [
    ("A1", 1, 1, 640, 44, 1295, 140, 14),
    ("A2", 1, 1, 735, 52, 1375, 150, 16),
    ("B1", 2, 2, 980, 60, 1640, 170, 18),
    ("B2", 2, 2, 1085, 36, 1735, 175, 8),
    ("C1", 3, 2, 1260, 24, 2015, 195, 6),
]
THIRD_FLOOR = 10  # third-floor units carry a $10 amenity premium in market rent
RUBS = {1: 62.0, 2: 78.0, 3: 94.0}
DEPOSIT = {1: 300.0, 2: 400.0, 3: 500.0}

FIRST = ["James", "Maria", "Robert", "Linda", "Michael", "Patricia", "David", "Jennifer", "Carlos", "Aisha", "Daniel", "Grace",
         "Kevin", "Priya", "Marcus", "Hannah", "Luis", "Tanya", "Andre", "Emily", "Victor", "Nadia", "Trevor", "Leah", "Omar",
         "Brianna", "Wesley", "Sofia", "Darnell", "Megan", "Ethan", "Rosa", "Tyler", "Keisha", "Noah", "Hailey", "Jamal", "Lauren"]
LAST = ["Alvarez", "Brennan", "Castillo", "Dawson", "Ellison", "Fontaine", "Garrity", "Holloway", "Ibarra", "Jessup", "Kowalski",
        "Lindqvist", "Mbeki", "Navarro", "Okafor", "Pruitt", "Quintero", "Rasmussen", "Sandoval", "Thibodeaux", "Underhill",
        "Vasquez", "Whitlock", "Yarbrough", "Zamora", "Abernathy", "Beltran", "Crowder", "Delacroix", "Easley", "Farrow",
        "Gutierrez", "Hargrove", "Iverson", "Jimenez", "Kessler", "Lattimore", "Mercado", "Nordstrom", "Ortega", "Pendleton"]


def add_months(d: date, n: int) -> date:
    y, m = divmod(d.month - 1 + n, 12)
    y, m = d.year + y, m + 1
    return date(y, m, min(d.day, calendar.monthrange(y, m)[1]))


def r5(x: float) -> float:
    return float(round(x / 5) * 5)


def name() -> str:
    return f"{rng.choice(LAST)}, {rng.choice(FIRST)}"


def build_units() -> list[dict]:
    plan_list = [p for p in PLANS for _ in range(p[4])]
    rng.shuffle(plan_list)
    units = []
    for i, p in enumerate(plan_list):
        b, rest = divmod(i, 24)
        fl, n = divmod(rest, 8)
        units.append({"unit": f"{b + 1}{fl + 1}{n + 1:02d}", "bldg": f"{b + 1:02d}", "floor": fl + 1, "plan": p[0], "beds": p[1],
                      "baths": p[2], "sqft": p[3], "reno": False})
    for p in PLANS:  # renovated units: a fixed share of each plan
        group = [u for u in units if u["plan"] == p[0]]
        for u in rng.sample(group, p[7]):
            u["reno"] = True
    for u in units:
        p = next(x for x in PLANS if x[0] == u["plan"])
        u["type"] = f"{u['plan']} {'Reno' if u['reno'] else 'Classic'}"
        u["market"] = float(p[5] + (p[6] if u["reno"] else 0) + (THIRD_FLOOR if u["floor"] == 3 else 0))

    idx = list(range(len(units)))
    rng.shuffle(idx)
    order = (["Model"] + ["Down"] + ["Employee"] + ["Vacant-Unrented"] * 9 + ["Vacant-Rented"] * 4 + ["Notice-Unrented"] * 6
             + ["Notice-Rented"] * 2)
    for k, s in zip(idx, order):
        units[k]["status"] = s
    # The model is a renovated B1 and the down unit a classic A2 (fire, Sep 2026), so swap them in if the shuffle missed.
    for u in units:
        u.setdefault("status", "Occupied")
    model = next(u for u in units if u["status"] == "Model")
    if not (model["plan"] == "B1" and model["reno"]):
        swap = next(u for u in units if u["plan"] == "B1" and u["reno"] and u["status"] == "Occupied")
        model["status"], swap["status"] = swap["status"], "Model"
    down = next(u for u in units if u["status"] == "Down")
    if not (down["plan"] == "A2" and not down["reno"]):
        swap = next(u for u in units if u["plan"] == "A2" and not u["reno"] and u["status"] == "Occupied")
        down["status"], swap["status"] = swap["status"], "Down"

    occupied = [u for u in units if u["status"] in ("Occupied", "Notice-Unrented", "Notice-Rented", "Employee")]
    mtm = {id(u) for u in rng.sample([u for u in occupied if u["status"] == "Occupied"], 5)}
    for u in units:
        u["charges"] = []
        u["resident"] = u["name"] = ""
        u["move_in"] = u["lease_from"] = u["lease_to"] = u["move_out"] = None
        u["deposit"] = 0.0
        u["balance"] = 0.0
        u["rent"] = 0.0
        if u not in occupied:
            continue
        u["resident"] = f"t{rng.randint(10000, 99999):07d}"
        u["name"] = name()
        if id(u) in mtm:
            start = date(2025, rng.randint(1, 10), rng.randint(1, 28))
            term = 12
        else:
            start = date(2025, 12, 1) + timedelta(days=rng.randint(0, 363))
            term = rng.choices([12, 13, 7, 15], [80, 10, 5, 5])[0]
        u["lease_from"] = start
        u["lease_to"] = add_months(start, term) - timedelta(days=1)
        u["mtm"] = id(u) in mtm
        renewal = rng.random() < 0.55
        u["move_in"] = date(rng.randint(2016, 2024), rng.randint(1, 12), rng.randint(1, 28)) if renewal else start
        u["move_in"] = min(u["move_in"], start)
        months_ago = (AS_OF.year - start.year) * 12 + AS_OF.month - start.month
        rent = r5(u["market"] * (1 - 0.0026 * months_ago) * (1 + rng.uniform(-0.012, 0.010)))
        if u["status"] == "Employee":
            rent = u["market"]
        u["rent"] = rent
        u["deposit"] = DEPOSIT[u["beds"]] if rng.random() > 0.12 else 0.0  # some residents bought a deposit alternative
        ch = [("rent", rent), ("rubs", RUBS[u["beds"]]), ("vtrash", 30.0), ("techpkg", 65.0)]
        if rng.random() < 0.30:
            ch.append(("petrent", 70.0 if rng.random() < 0.2 else 35.0))
        if rng.random() < 0.18:
            ch.append(("parking", 35.0))
        if rng.random() < 0.24:
            ch.append(("wdrent", 45.0))
        if rng.random() < 0.05:
            ch.append(("storage", 50.0))
        if u["mtm"]:
            ch.append(("mtmfee", 200.0))
        if u["status"] == "Employee":
            ch.append(("emplcr", -round(rent * 0.5, 2)))
        u["charges"] = ch
        if u["status"].startswith("Notice"):
            u["move_out"] = date(2026, 12, rng.randint(5, 31)) if rng.random() < 0.7 else date(2027, 1, rng.randint(2, 15))
    # Concessions: $75-$125 a month on leases signed in the soft fall months.
    fall = [u for u in occupied if u["status"] == "Occupied" and u["lease_from"] >= date(2026, 9, 15) and not u["mtm"]]
    for u in rng.sample(fall, min(9, len(fall))):
        u["charges"].append(("conc", -float(rng.choice([75, 100, 125]))))
    return units


UNITS = build_units()
OCC = [u for u in UNITS if u["status"] in ("Occupied", "Notice-Unrented", "Notice-Rented")]  # paying residents
EMP = [u for u in UNITS if u["status"] == "Employee"]
VAC = [u for u in UNITS if u["status"].startswith("Vacant")]
NONREV = [u for u in UNITS if u["status"] in ("Model", "Down", "Employee")]


def monthly_charges(u: dict) -> float:
    return round(sum(a for _, a in u["charges"]), 2)


# ---------------------------------------------------------------- receivables

AR_NOTES = ["Payment plan through 12/15", "Promised to pay 12/05", "Eviction filed 11/18", "Judgment 11/20 - writ pending",
            "NSF 11/04 - certified funds only", "Partial pay accepted per mgr", "Waiting on rental assistance", "", "", "", ""]


def build_receivables() -> tuple[list[dict], list[dict]]:
    """Current/notice residents who owe or prepaid, and former residents with balances. Buckets build the balance."""
    current = []
    owe = rng.sample([u for u in OCC], 23)
    prepaid = rng.sample([u for u in OCC if u not in owe], 14)
    for k, u in enumerate(owe):
        mc = monthly_charges(u)
        months = 1 if k < 12 else (2 if k < 18 else (3 if k < 21 else 5))
        b = [0.0, 0.0, 0.0, 0.0]
        detail = []  # (code, bucket, amount)
        for m in range(months):
            bucket = min(m, 3)
            share = round(mc * rng.choice([0.25, 0.4, 0.5, 1.0]), 2) if months == 1 else mc
            if share == mc:  # a whole month unpaid: every charge code on its own line
                detail += [(c, bucket, a) for c, a in u["charges"]]
            else:  # part of a month: payments went to rent first, so the utility charges and the rest of rent are left
                rubs = min(RUBS[u["beds"]], share)
                detail += [("rubs", bucket, rubs), ("rent", bucket, round(share - rubs, 2))]
            b[bucket] += share
        late = 75.0 if months > 1 or k % 3 == 0 else 0.0
        if late:
            detail.append(("latefee", 0, late))
            b[0] += late
        b = [round(x, 2) for x in b]
        bal = round(sum(b), 2)
        u["balance"] = bal
        note = AR_NOTES[k % len(AR_NOTES)] if months > 1 else rng.choice(["", "", "Promised to pay 12/05", "Payment plan through 12/15"])
        if months >= 3:
            note = AR_NOTES[2] if months == 3 else AR_NOTES[3]
        last_pay = date(2026, 11 - min(months, 4) + 1, rng.randint(1, 20))
        current.append({"unit": u["unit"], "resident": u["resident"], "name": u["name"], "status": "Notice" if u["status"].startswith("Notice") else "Current",
                        "buckets": b, "prepay": 0.0, "balance": bal, "detail": [d for d in detail if d[2]], "last_pay": last_pay,
                        "last_amt": r5(mc * rng.uniform(0.4, 1.0)), "note": note})
    for u in prepaid:
        p = -round(rng.choice([50.0, 125.0, 250.0, monthly_charges(u)]), 2)
        u["balance"] = p
        current.append({"unit": u["unit"], "resident": u["resident"], "name": u["name"], "status": "Notice" if u["status"].startswith("Notice") else "Current",
                        "buckets": [0.0] * 4, "prepay": p, "balance": p, "detail": [("prepay", None, p)], "last_pay": date(2026, 11, rng.randint(24, 30)),
                        "last_amt": r5(monthly_charges(u) - p), "note": ""})
    current.sort(key=lambda r: r["unit"])
    former = []
    for k in range(11):
        unit = rng.choice(UNITS)["unit"]
        over90 = round(rng.uniform(450, 5200), 2)
        b = [0.0, 0.0, round(rng.uniform(0, 600), 2) if k % 4 == 0 else 0.0, over90]
        status = ["Former", "Former", "Collections", "Former", "Eviction", "Collections", "Former", "Collections", "Former", "Former", "Eviction"][k]
        detail = [("rent", 3, round(over90 * 0.7, 2)), ("damages", 3, round(over90 - round(over90 * 0.7, 2), 2))]
        if b[2]:
            detail.append(("rent", 2, b[2]))
        former.append({"unit": unit, "resident": f"t{rng.randint(10000, 99999):07d}", "name": name(), "status": status, "buckets": b, "prepay": 0.0,
                       "balance": round(sum(b), 2), "detail": detail, "last_pay": date(2026, rng.randint(2, 8), rng.randint(1, 28)), "last_amt": r5(rng.uniform(200, 1500)),
                       "note": {"Collections": "Placed with agency", "Eviction": "Writ executed - skip", "Former": "Final account statement sent"}[status]})
    former.sort(key=lambda r: r["unit"])
    return current, former


AR_CURRENT, AR_FORMER = build_receivables()

# ---------------------------------------------------------------- T-12

MKT_ALL = sum(u["market"] for u in UNITS)
MKT_VAC = sum(u["market"] for u in VAC)
LTL_NOV = round(sum(u["rent"] - u["market"] for u in OCC), 2)
CONC_RR = sum(a for u in UNITS for c, a in u["charges"] if c == "conc")
EMP_CREDIT = sum(a for u in UNITS for c, a in u["charges"] if c == "emplcr")
MODEL_MKT = sum(u["market"] for u in UNITS if u["status"] == "Model")
DOWN_MKT = sum(u["market"] for u in UNITS if u["status"] == "Down")
INPLACE_OCC = sum(u["rent"] for u in OCC)


def charge_total(code: str, units=None) -> float:
    return sum(a for u in (units or UNITS) for c, a in u["charges"] if c == code)


def series(nov: float, shape: list[float], noise: float = 0.0, cents: bool = True) -> list[float]:
    """Twelve months ending at `nov`, the earlier months scaled by `shape` (Dec..Oct) with a little noise."""
    vals = [nov * s * (1 + rng.uniform(-noise, noise)) for s in shape] + [nov]
    return [round(v, 2) if cents else float(round(v)) for v in vals]


def flat(v: float, noise: float, cents: bool = True) -> list[float]:
    return [round(v * (1 + rng.uniform(-noise, noise)), 2 if cents else 0) for _ in range(12)]


def spread(total: float, weights: list[float]) -> list[float]:
    s = sum(weights)
    vals = [round(total * w / s, 2) for w in weights]
    vals[-1] = round(total - sum(vals[:-1]), 2)
    return vals


GROWTH = [1 - 0.0022 * (11 - i) for i in range(11)]
RENO_RAMP = [-(62 - 44) * 165 * (11 - i) / 11 for i in range(11)]  # 18 units renovated during the year
gpr = [round(MKT_ALL * g + r, 2) for g, r in zip(GROWTH, RENO_RAMP)] + [MKT_ALL]
vac_pct = [0.071, 0.078, 0.083, 0.076, 0.069, 0.064, 0.066, 0.079, 0.084, 0.073, 0.067]
vacancy = [round(-g * p, 2) for g, p in zip(gpr, vac_pct)] + [-MKT_VAC]
ltl_pct = [0.024, 0.025, 0.024, 0.022, 0.021, 0.019, 0.018, 0.019, 0.020, 0.018, 0.017]
ltl = [round(-g * p, 2) for g, p in zip(gpr, ltl_pct)] + [LTL_NOV]
MOVEIN_SPECIALS_NOV = -1250.0
conc = [-5810.0, -6240.0, -4975.0, -3820.0, -2650.0, -1980.0, -1450.0, -1875.0, -2940.0, -3610.0, -4380.0, CONC_RR + MOVEIN_SPECIALS_NOV]
model = [-MODEL_MKT + (0 if i > 5 else -10 * (6 - i)) for i in range(12)]
down = [0.0] * 9 + [-DOWN_MKT] * 3  # fire in unit, Sep 2026
employee = [round(EMP_CREDIT, 2)] * 12
bad_debt = [-3184.27, -2096.5, -1812.0, -14627.83, -2911.4, -2388.15, -3102.6, -2240.0, -11846.92, -2615.33, -3398.71, -2904.18]
bd_recovery = [450.0, 0.0, 820.0, 135.0, 0.0, 610.0, 0.0, 275.0, 0.0, 940.0, 0.0, 310.0]

n_occ = [len(OCC) + len(EMP)] * 12
rubs_nov = round(charge_total("rubs") * 0.962, 2)
OTHER = [  # account, name, monthly values
    ("4410-0000", "Utility Reimbursement - Water/Sewer", series(rubs_nov, [0.93 + 0.004 * i for i in range(11)], 0.01)),
    ("4415-0000", "Valet Trash Income", series(round(charge_total("vtrash") * 0.97, 2), [0.95 + 0.004 * i for i in range(11)], 0.01)),
    ("4420-0000", "Technology Package Income", series(round(charge_total("techpkg") * 0.97, 2), [0.95 + 0.004 * i for i in range(11)], 0.01)),
    ("4430-0000", "Pet Rent", series(charge_total("petrent"), [0.9 + 0.008 * i for i in range(11)], 0.02)),
    ("4431-0000", "Pet Fees - Non-Refundable", [1500.0, 750.0, 1250.0, 1000.0, 2250.0, 2500.0, 3000.0, 2750.0, 1750.0, 1250.0, 1000.0, 750.0]),
    ("4440-0000", "Covered Parking", series(charge_total("parking"), [0.97] * 11, 0.015)),
    ("4445-0000", "Washer/Dryer Rental", series(charge_total("wdrent"), [0.96] * 11, 0.015)),
    ("4450-0000", "Storage Income", series(charge_total("storage"), [1.0] * 11, 0.0)),
    ("4460-0000", "Late Fees", [4125.0, 4650.0, 3975.0, 4500.0, 3825.0, 3450.0, 3600.0, 3900.0, 4275.0, 3750.0, 3525.0, 3975.0]),
    ("4461-0000", "NSF Fees", [150.0, 225.0, 75.0, 150.0, 75.0, 150.0, 75.0, 0.0, 150.0, 75.0, 75.0, 150.0]),
    ("4465-0000", "Application Fees", [1050.0, 1400.0, 1925.0, 2275.0, 2800.0, 3150.0, 3325.0, 2975.0, 2450.0, 1925.0, 1575.0, 1225.0]),
    ("4466-0000", "Administrative Fees", [2100.0, 2800.0, 3850.0, 4550.0, 5600.0, 6300.0, 6650.0, 5950.0, 4900.0, 3850.0, 3150.0, 2450.0]),
    ("4470-0000", "Month-to-Month Fees", series(charge_total("mtmfee"), [0.6, 0.8, 0.8, 1.0, 1.2, 1.0, 0.8, 0.8, 1.0, 1.0, 1.0], 0.0)),
    ("4475-0000", "Lease Termination Fees", [0.0, 2950.0, 0.0, 0.0, 3280.0, 0.0, 1640.0, 0.0, 0.0, 2875.0, 0.0, 0.0]),
    ("4480-0000", "Damage / Cleaning Charges", [1874.5, 2410.0, 1385.25, 2967.8, 3412.0, 2205.6, 3884.15, 4120.0, 2716.4, 1988.0, 1645.75, 2102.3]),
    ("4490-0000", "Insurance Claim Proceeds", [0.0] * 6 + [48500.0] + [0.0] * 5),
    ("4495-0000", "Interest Income - Operating Acct", [212.41, 198.77, 221.06, 205.33, 230.18, 217.92, 244.6, 251.37, 239.84, 226.5, 219.03, 208.66]),
]

EXP = [  # section, [(account, name, 12 months)]
    ("PAYROLL & BENEFITS", [
        ("6010-0000", "Salaries - Office", flat(14000, 0.03)),
        ("6020-0000", "Salaries - Maintenance", flat(13000, 0.04)),
        ("6030-0000", "Payroll Taxes", flat(2290, 0.06)),
        ("6040-0000", "Employee Benefits - Health", flat(3230, 0.02)),
        ("6050-0000", "Leasing Commissions & Bonuses", [520.0, 610.0, 880.0, 1140.0, 1520.0, 1730.0, 1810.0, 1650.0, 1290.0, 980.0, 1060.0, 1010.0]),
        ("6060-0000", "Workers Compensation", flat(640, 0.0)),
    ]),
    ("REPAIRS & MAINTENANCE", [
        ("6110-0000", "Repairs - General", flat(4000, 0.25)),
        ("6115-0000", "HVAC Repairs", [1210.0, 1585.0, 980.0, 1440.0, 2260.0, 3780.0, 4925.0, 5310.0, 4120.0, 2190.0, 1360.0, 1080.0]),
        ("6120-0000", "Plumbing Repairs", flat(1900, 0.35)),
        ("6125-0000", "Appliance Repairs", flat(1215, 0.4)),
        ("6130-0000", "Electrical Repairs", flat(660, 0.5)),
        ("6135-0000", "Pool Maintenance & Supplies", [180.0, 160.0, 240.0, 520.0, 1180.0, 1460.0, 1620.0, 1590.0, 1240.0, 760.0, 340.0, 220.0]),
        ("6140-0000", "Keys & Locks", flat(260, 0.5)),
        ("6145-0000", "Fire & Life Safety", [0.0, 0.0, 3850.0, 0.0, 0.0, 420.0, 0.0, 0.0, 1960.0, 0.0, 0.0, 380.0]),
        ("6150-0000", "Storm Damage Repairs", [0.0] * 6 + [38450.0, 12750.0] + [0.0] * 4),
    ]),
    ("TURNOVER", [
        ("6210-0000", "Make Ready - Painting", flat(3470, 0.3)),
        ("6215-0000", "Make Ready - Cleaning", flat(1575, 0.3)),
        ("6220-0000", "Carpet Cleaning & Replacement", flat(1870, 0.45)),
    ]),
    ("CONTRACT SERVICES", [
        ("6310-0000", "Landscaping Contract", [4400.0] * 12),
        ("6315-0000", "Pest Control", [960.0] * 12),
        ("6320-0000", "Valet Trash Contract", [5400.0] * 12),
        ("6325-0000", "Security Patrol", [1500.0] * 12),
        ("6330-0000", "Access Gate Maintenance", [0.0, 0.0, 1240.0, 0.0, 0.0, 860.0, 0.0, 0.0, 1475.0, 0.0, 0.0, 1225.0]),
        ("6335-0000", "Bulk Internet Service", [14040.0] * 12),
    ]),
    ("UTILITIES", [
        ("6410-0000", "Electric - Common Area", [3480.0, 3610.0, 3390.0, 3150.0, 3420.0, 4280.0, 4960.0, 5170.0, 4590.0, 3820.0, 3360.0, 3410.0]),
        ("6415-0000", "Electric - Vacant Units", [710.0, 860.0, 920.0, 780.0, 690.0, 750.0, 940.0, 1120.0, 1040.0, 820.0, 700.0, 680.0]),
        ("6420-0000", "Water & Sewer", [16120.0, 15880.0, 15240.0, 16410.0, 17350.0, 19220.0, 21480.0, 22160.0, 20310.0, 18040.0, 16690.0, 16380.0]),
        ("6425-0000", "Gas", [880.0, 1020.0, 940.0, 610.0, 420.0, 360.0, 330.0, 320.0, 340.0, 390.0, 560.0, 790.0]),
        ("6430-0000", "Trash Removal", flat(2860, 0.03)),
    ]),
    ("MARKETING", [
        ("6510-0000", "Internet Listing Services", [1800.0] * 12),
        ("6515-0000", "Advertising & Promotions", [180.0, 120.0, 420.0, 650.0, 380.0, 220.0, 160.0, 140.0, 310.0, 240.0, 190.0, 150.0]),
        ("6520-0000", "Resident Retention & Events", [940.0, 120.0, 260.0, 310.0, 520.0, 180.0, 890.0, 240.0, 310.0, 1150.0, 420.0, 760.0]),
        ("6525-0000", "Locator Fees", [380.0, 520.0, 610.0, 940.0, 1120.0, 1360.0, 1240.0, 980.0, 760.0, 540.0, 420.0, 600.0]),
    ]),
    ("GENERAL & ADMINISTRATIVE", [
        ("6610-0000", "Office Supplies", flat(615, 0.3)),
        ("6615-0000", "Software & Licensing", [2050.0] * 12),
        ("6620-0000", "Telephone & Office Internet", flat(435, 0.05)),
        ("6625-0000", "Bank Fees", flat(240, 0.2)),
        ("6630-0000", "Legal & Eviction Fees", [960.0, 1240.0, 2860.0, 3410.0, 880.0, 640.0, 1120.0, 760.0, 2580.0, 1940.0, 1360.0, 1180.0]),
        ("6635-0000", "Credit & Background Screening", [180.0, 240.0, 330.0, 390.0, 480.0, 540.0, 570.0, 510.0, 420.0, 330.0, 270.0, 210.0]),
        ("6640-0000", "Dues & Subscriptions", [0.0, 1450.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 650.0]),
        ("6645-0000", "Training & Travel", [0.0, 0.0, 640.0, 0.0, 1180.0, 0.0, 0.0, 0.0, 860.0, 0.0, 720.0, 0.0]),
        ("6650-0000", "Postage & Courier", flat(75, 0.4)),
    ]),
]
TAXES = [("6810-0000", "Real Estate Taxes", [38750.0, 38750.0, -12400.0 + 38750.0] + [38750.0] * 9),
         ("6815-0000", "Tax Consulting Fees", [0.0] * 10 + [6900.0, 0.0])]
INSURANCE = [("6910-0000", "Property & Liability Insurance", [10250.0] * 6 + [11840.0] * 6)]
MGMT_RATE = 0.03

BELOW = [  # below NOI, in the owner's own sections
    ("CAPITAL EXPENDITURES", [
        ("7110-0000", "Capex - Interior Renovations", spread(18 * 11600.0, [1, 2, 2, 1, 2, 2, 1, 2, 2, 1, 1, 1])),
        ("7120-0000", "Capex - Roof Replacement Bldg 4", [0.0, 0.0, 0.0, 0.0, 86400.0] + [0.0] * 7),
        ("7130-0000", "Capex - HVAC Replacements", [0.0, 0.0, 0.0, 6800.0, 0.0, 7350.0, 8900.0, 7600.0, 7550.0, 0.0, 0.0, 0.0]),
        ("7140-0000", "Capex - Parking Lot Seal & Stripe", [0.0] * 9 + [22800.0, 0.0, 0.0]),
    ]),
    ("NON-OPERATING EXPENSES", [
        ("8010-0000", "Replacement Reserve Deposit", [4500.0] * 12),
        ("8110-0000", "Mortgage Interest", [88165.83] * 12),
        ("8210-0000", "Asset Management Fee", [3000.0] * 12),
        ("8220-0000", "Partnership Legal & Accounting", [0.0, 0.0, 0.0, 18500.0] + [0.0] * 8),
        ("8310-0000", "Depreciation", [98750.0] * 12),
        ("8320-0000", "Amortization - Loan Costs", [1825.0] * 12),
    ]),
]

RENTAL = [
    ("4000-0000", "Gross Potential Rent", gpr),
    ("4010-0000", "Gain / (Loss) to Lease", ltl),
    ("4020-0000", "Vacancy Loss", vacancy),
    ("4030-0000", "Concessions", conc),
    ("4040-0000", "Model / Office Unit", model),
    ("4045-0000", "Down Unit", down),
    ("4050-0000", "Employee Unit Discount", employee),
    ("4060-0000", "Bad Debt - Write-Offs", bad_debt),
    ("4065-0000", "Bad Debt - Recoveries", bd_recovery),
]


def msum(rows) -> list[float]:
    return [round(sum(r[2][i] for r in rows), 2) for i in range(12)]


TOT_RENTAL = msum(RENTAL)
TOT_OTHER = msum(OTHER)
TOT_INCOME = [round(a + b, 2) for a, b in zip(TOT_RENTAL, TOT_OTHER)]
MGMT = [("6710-0000", "Management Fee", [round(v * MGMT_RATE, 2) for v in TOT_INCOME])]
EXP_SECTIONS = EXP + [("MANAGEMENT FEES", MGMT), ("REAL ESTATE TAXES", TAXES), ("INSURANCE", INSURANCE)]
TOT_EXP = msum([r for _, rows in EXP_SECTIONS for r in rows])
NOI = [round(a - b, 2) for a, b in zip(TOT_INCOME, TOT_EXP)]
TOT_BELOW = msum([r for _, rows in BELOW for r in rows])
NET_INCOME = [round(a - b, 2) for a, b in zip(NOI, TOT_BELOW)]


def yr(v: list[float]) -> float:
    return round(sum(v), 2)


def line_total(name_: str) -> float:
    for rows in [RENTAL, OTHER] + [r for _, r in EXP_SECTIONS] + [r for _, r in BELOW]:
        for _, n, v in rows:
            if n == name_:
                return yr(v)
    raise KeyError(name_)


# ---------------------------------------------------------------- broker (OM) numbers

GUIDANCE = 45_000_000
UNITS_N = len(UNITS)
RSF = sum(u["sqft"] for u in UNITS)
STORM = line_total("Storm Damage Repairs")
BAD_DEBT_T12 = yr(bad_debt) + yr(bd_recovery)
BROKER_BAD_DEBT = round(-0.0075 * yr(gpr), 2)  # "normalized" to 0.75% of GPR
CLAIM = line_total("Insurance Claim Proceeds")


def cat_total(names: list[str]) -> float:
    return round(sum(line_total(n) for n in names), 2)


def sec_total(section: str) -> float:
    return yr(msum(dict(EXP_SECTIONS)[section]))


T12 = {
    "gpr": yr(gpr), "ltl": yr(ltl), "vacancy": yr(vacancy), "concessions": yr(conc),
    "non_revenue": round(yr(model) + yr(down) + yr(employee), 2), "bad_debt": BAD_DEBT_T12,
    "other_income": yr(TOT_OTHER), "income": yr(TOT_INCOME),
    "payroll": sec_total("PAYROLL & BENEFITS"), "repairs": sec_total("REPAIRS & MAINTENANCE"), "turnover": sec_total("TURNOVER"),
    "contract": sec_total("CONTRACT SERVICES"), "utilities": sec_total("UTILITIES"), "marketing": sec_total("MARKETING"),
    "g_and_a": sec_total("GENERAL & ADMINISTRATIVE"), "mgmt": sec_total("MANAGEMENT FEES"), "taxes": sec_total("REAL ESTATE TAXES"),
    "insurance": sec_total("INSURANCE"), "expense": yr(TOT_EXP), "noi": yr(NOI),
}
# Broker "T-12 Adjusted": bad debt normalized, storm repairs removed as non-recurring, but the insurance claim that paid
# for them left in other income. Management fee left as booked.
ADJ = dict(T12)
ADJ["bad_debt"] = BROKER_BAD_DEBT
ADJ["income"] = round(T12["income"] - T12["bad_debt"] + BROKER_BAD_DEBT, 2)
ADJ["repairs"] = round(T12["repairs"] - STORM, 2)
ADJ["expense"] = round(T12["expense"] - STORM, 2)
ADJ["noi"] = round(ADJ["income"] - ADJ["expense"], 2)

# Year 1 pro forma, the broker's way: market rents + 3%, 40 more renovations at the proven premium (half a year each),
# 5% vacancy, loss to lease and concessions mostly burned off, taxes NOT reassessed to the sale price, a lower insurance quote.
PF_GPR = round(MKT_ALL * 12 * 1.03 + 40 * 165 * 6, 0)
PF = {
    "gpr": PF_GPR, "ltl": round(-0.01 * PF_GPR), "vacancy": round(-0.05 * PF_GPR), "concessions": round(-0.0025 * PF_GPR),
    "non_revenue": round(-0.004 * PF_GPR), "bad_debt": round(-0.005 * PF_GPR),
    "other_income": round((T12["other_income"] - CLAIM) * 1.08),
}
PF["income"] = sum(PF[k] for k in ("gpr", "ltl", "vacancy", "concessions", "non_revenue", "bad_debt", "other_income"))
PF.update({
    "payroll": round(T12["payroll"] * 0.98), "repairs": round((T12["repairs"] - STORM) * 0.95), "turnover": round(T12["turnover"] * 0.95),
    "contract": round(T12["contract"] * 1.02), "utilities": round(T12["utilities"] * 1.02), "marketing": round(T12["marketing"] * 0.90),
    "g_and_a": round(T12["g_and_a"] * 0.97), "mgmt": round(PF["income"] * 0.0275), "taxes": round(T12["taxes"] * 1.02),
    "insurance": 575 * UNITS_N,
})
PF["expense"] = sum(PF[k] for k in ("payroll", "repairs", "turnover", "contract", "utilities", "marketing", "g_and_a", "mgmt", "taxes", "insurance"))
PF["noi"] = PF["income"] - PF["expense"]
CAP_ADJ = ADJ["noi"] / GUIDANCE
CAP_PF = PF["noi"] / GUIDANCE
CAP_ACTUAL = T12["noi"] / GUIDANCE
OCC_PHYS = (len(OCC) + len(EMP)) / UNITS_N  # residents living there, employee unit included
OCC_BROKER = (len(OCC) + len(NONREV)) / UNITS_N  # broker counts model, down and employee units as occupied
TAX_RATE = 0.02195  # fictional combined millage for Larkin Springs
TAX_REASSESSED = round(GUIDANCE * 0.85 * TAX_RATE)  # what taxes look like if the county assesses at 85% of the price


# ---------------------------------------------------------------- Excel helpers

F = "Arial"
THIN = Side(style="thin")
NUM = '#,##0.00_);(#,##0.00)'
NUM0 = '#,##0_);(#,##0)'


def style_row(ws, r: int, bold=False, size=8, top=False, double=False, italic=False):
    for c in ws[r]:
        c.font = Font(name=F, size=size, bold=bold, italic=italic)
        if top or double:
            c.border = Border(top=THIN, bottom=Side(style="double") if double else None)


def setup_print(ws, title_rows: str, landscape_=True, legal_=False):
    ws.page_setup.orientation = "landscape" if landscape_ else "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_LEGAL if legal_ else ws.PAPERSIZE_LETTER
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = title_rows
    ws.oddFooter.left.text = f"{PROPERTY} ({CODE})"
    ws.oddFooter.center.text = "Page &P of &N"
    ws.oddFooter.right.text = f"Printed {PRINTED}"


def d(v):
    return v.strftime("%m/%d/%Y") if v else ""


# ---------------------------------------------------------------- rent roll

RR_HEAD = ["Unit", "Bldg", "Unit Type", "Sq Ft", "Unit Status", "Resident", "Name", "Market Rent", "Charge Code", "Amount",
           "Resident Deposit", "Move In", "Lease From", "Lease To", "Move Out", "Balance"]


def rr_rows() -> list[tuple[str, list]]:
    """(kind, values) rows of the rent roll body, shared by the Excel and PDF versions."""
    rows: list[tuple[str, list]] = [("section", ["Current/Notice/Vacant Residents"])]
    for u in UNITS:
        nm = {"Vacant-Unrented": "VACANT", "Vacant-Rented": "VACANT", "Model": "MODEL", "Down": "DOWN"}.get(u["status"], u["name"])
        ch = u["charges"] or [(None, None)]
        rows.append(("unit", [u["unit"], u["bldg"], u["type"], u["sqft"], u["status"], u["resident"] or None, nm, u["market"], ch[0][0], ch[0][1],
                              u["deposit"] or (0.0 if u["resident"] else None), u["move_in"], u["lease_from"], u["lease_to"], u["move_out"],
                              u["balance"] if u["resident"] else None]))
        for code, amt in ch[1:]:
            rows.append(("charge", [None] * 8 + [code, amt] + [None] * 6))
        if u["resident"]:
            rows.append(("unit_total", [None] * 8 + ["Total", monthly_charges(u)] + [None] * 6))
    rows.append(("blank", []))
    rows.append(("section", ["Future Residents/Applicants"]))
    for u in UNITS:
        if u["status"] in ("Vacant-Rented", "Notice-Rented"):
            start = date(2026, 12, rng.randint(3, 28)) if u["status"] == "Vacant-Rented" else add_months(u["move_out"], 0) + timedelta(days=4)
            rent = r5(u["market"] * 0.99)
            rows.append(("future", [u["unit"], u["bldg"], u["type"], u["sqft"], "Applicant", f"p{rng.randint(10000, 99999):07d}", name(), u["market"],
                                    "rent", rent, DEPOSIT[u["beds"]], start, start, add_months(start, 12) - timedelta(days=1), None, 0.0]))
            rows.append(("charge", [None] * 8 + ["rubs", RUBS[u["beds"]]] + [None] * 6))
    rows.append(("blank", []))
    occ = len(OCC) + len(EMP)
    rows.append(("total", ["Totals:", None, None, RSF, None, None, f"{UNITS_N} Units", MKT_ALL, None,
                           round(sum(monthly_charges(u) for u in UNITS), 2), sum(u["deposit"] for u in UNITS), None, None, None, None,
                           round(sum(u["balance"] for u in UNITS), 2)]))
    rows.append(("blank", []))
    rows.append(("section", ["Summary Groups"]))
    rows.append(("summary_head", [None, None, "Unit Type", "Units", "Avg Sq Ft", "Avg Market", "Occupied", "% Occ"]))
    for p in PLANS:
        for fin in ("Classic", "Reno"):
            g = [u for u in UNITS if u["type"] == f"{p[0]} {fin}"]
            o = sum(u in OCC or u in EMP for u in g)
            rows.append(("summary", [None, None, f"{p[0]} {fin}", len(g), p[3], round(sum(u["market"] for u in g) / len(g), 2), o, round(o / len(g), 4)]))
    rows.append(("summary", [None, None, "Total", UNITS_N, round(RSF / UNITS_N, 2), round(MKT_ALL / UNITS_N, 2), occ, round(occ / UNITS_N, 4)]))
    rows.append(("blank", []))
    rows.append(("summary_head", [None, None, "Charge Code", None, None, None, "Description", "Units", None, "Amount"]))
    desc = {"rent": "Rent", "rubs": "Utility Billing - W/S/T", "vtrash": "Valet Trash", "techpkg": "Technology Package", "petrent": "Pet Rent",
            "parking": "Covered Parking", "wdrent": "Washer/Dryer Rental", "storage": "Storage", "mtmfee": "Month-to-Month Fee",
            "conc": "Concession - Recurring", "emplcr": "Employee Rent Credit"}
    for code, label in desc.items():
        rows.append(("charge_summary", [None, None, code, None, None, None, label, sum(any(c == code for c, _ in u["charges"]) for u in UNITS), None,
                                        round(charge_total(code), 2)]))
    return rows


RR_ROWS = rr_rows()


def write_rent_roll_xlsx(path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Rent Roll"
    ws.append([f"{PROPERTY} ({CODE})"])
    ws.append(["Rent Roll with Lease Charges"])
    ws.append([f"As Of = {AS_OF:%m/%d/%Y}"])
    ws.append(["Month Year = 11/2026"])
    ws.append([])
    ws.append(RR_HEAD)
    for r in range(1, 5):
        style_row(ws, r, bold=r <= 2, size=10 if r == 1 else 9)
    style_row(ws, 6, bold=True)
    for c in ws[6]:
        c.border = Border(bottom=THIN)
        c.alignment = Alignment(wrap_text=True, horizontal="center")
    for kind, vals in RR_ROWS:
        ws.append(vals)
        r = ws.max_row
        style_row(ws, r, bold=kind in ("section", "total", "summary_head", "unit_total"), top=kind == "total", italic=kind == "future")
        for ci, v in enumerate(vals):
            cell = ws.cell(r, ci + 1)
            if isinstance(v, date):
                cell.number_format = "mm/dd/yyyy"
            elif isinstance(v, float):
                cell.number_format = "0.0%" if kind == "summary" and ci == 7 else NUM
    widths = [7, 5, 11, 6, 15, 10, 22, 10, 10, 10, 10, 10, 10, 10, 10, 10]
    for i, w in enumerate(widths):
        ws.column_dimensions[chr(65 + i)].width = w
    ws.freeze_panes = "A7"
    setup_print(ws, "6:6")
    wb.save(path)


# ---------------------------------------------------------------- T-12

def t12_rows() -> list[tuple[str, str, str, list[float] | None]]:
    """(kind, account, label, 12 months or None). kind: head, line, total, grand, blank."""
    rows = [("head", "", "INCOME", None), ("head", "", "RENTAL INCOME", None)]
    rows += [("line", a, n, v) for a, n, v in RENTAL]
    rows.append(("total", "", "TOTAL RENTAL INCOME", TOT_RENTAL))
    rows += [("blank", "", "", None), ("head", "", "OTHER INCOME", None)]
    rows += [("line", a, n, v) for a, n, v in OTHER]
    rows.append(("total", "", "TOTAL OTHER INCOME", TOT_OTHER))
    rows += [("blank", "", "", None), ("grand", "", "TOTAL INCOME", TOT_INCOME), ("blank", "", "", None), ("head", "", "OPERATING EXPENSES", None)]
    for sec, lines in EXP_SECTIONS:
        rows.append(("head", "", sec, None))
        rows += [("line", a, n, v) for a, n, v in lines]
        rows.append(("total", "", f"TOTAL {sec}", msum(lines)))
        rows.append(("blank", "", "", None))
    rows.append(("grand", "", "TOTAL OPERATING EXPENSES", TOT_EXP))
    rows.append(("blank", "", "", None))
    rows.append(("grand", "", "NET OPERATING INCOME", NOI))
    rows.append(("blank", "", "", None))
    for sec, lines in BELOW:
        rows.append(("head", "", sec, None))
        rows += [("line", a, n, v) for a, n, v in lines]
        rows.append(("total", "", f"TOTAL {sec}", msum(lines)))
        rows.append(("blank", "", "", None))
    rows.append(("grand", "", "NET INCOME", NET_INCOME))
    return rows


T12_ROWS = t12_rows()


def write_t12_xlsx(path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "12 Month Statement"
    ws.append([f"{PROPERTY} ({CODE})"])
    ws.append(["12 Month Statement"])
    ws.append([f"Period = {MLABEL[0][:3]} {MONTHS[0].year}-{MLABEL[-1][:3]} {MONTHS[-1].year}"])
    ws.append(["Book = Accrual"])
    ws.append([])
    ws.append(["Account", "Account Name"] + [m.strftime("%b %Y") for m in MONTHS] + ["Total"])
    for r in range(1, 5):
        style_row(ws, r, bold=r <= 2, size=10 if r == 1 else 9)
    style_row(ws, 6, bold=True)
    for c in ws[6]:
        c.border = Border(bottom=THIN)
        c.alignment = Alignment(horizontal="center")
    for kind, acct, label, vals in T12_ROWS:
        if vals is None:
            ws.append([acct or None, label or None])
        else:
            ws.append([acct or None, ("    " if kind == "line" else "") + label] + vals + [yr(vals)])
        r = ws.max_row
        style_row(ws, r, bold=kind in ("head", "total", "grand"), top=kind == "total", double=kind == "grand")
        for c in ws[r][2:]:
            c.number_format = NUM
        if label == "NET OPERATING INCOME":
            ws.row_breaks.append(Break(id=r + 1))
    ws.column_dimensions["A"].width = 10
    ws.column_dimensions["B"].width = 34
    for i in range(3, 16):
        ws.column_dimensions[ws.cell(1, i).column_letter].width = 11.5
    ws.freeze_panes = "C7"
    setup_print(ws, "6:6", legal_=True)
    wb.save(path)


# ---------------------------------------------------------------- A/R aging

AR_HEAD = ["Unit", "Resident", "Name", "Status", "Charge Code", "Total Unpaid", "0-30 Days", "31-60 Days", "61-90 Days", "Over 90 Days",
           "Prepayments", "Net Balance", "Last Pmt Date", "Last Pmt Amt", "Notes"]


def ar_rows() -> list[tuple[str, list]]:
    rows = []
    for title, short, group in (("Current & Notice Residents", "Current", AR_CURRENT), ("Past Residents", "Past", AR_FORMER)):
        rows.append(("section", [title]))
        for r in group:
            rows.append(("resident", [r["unit"], r["resident"], r["name"], r["status"]] + [None] * 8 + [r["last_pay"], r["last_amt"], r["note"]]))
            for code, bucket, amt in r["detail"]:
                if code == "prepay":
                    rows.append(("charge", [None] * 4 + ["prepay", 0.0, 0.0, 0.0, 0.0, 0.0, amt, amt]))
                    continue
                b = [0.0] * 4
                b[bucket] = amt
                rows.append(("charge", [None] * 4 + [code, amt] + b + [0.0, amt]))
            rows.append(("sub", [None, None, None, None, f"Total {r['unit']}", round(sum(r["buckets"]), 2)] + r["buckets"] + [r["prepay"], r["balance"]]))
        tb = [round(sum(r["buckets"][i] for r in group), 2) for i in range(4)]
        tp = round(sum(r["prepay"] for r in group), 2)
        rows.append(("total", [None, None, None, None, f"Total {short}", round(sum(tb), 2)] + tb + [tp, round(sum(tb) + tp, 2)]))
        rows.append(("blank", []))
    allr = AR_CURRENT + AR_FORMER
    tb = [round(sum(r["buckets"][i] for r in allr), 2) for i in range(4)]
    tp = round(sum(r["prepay"] for r in allr), 2)
    rows.append(("grand", [None, None, None, None, "Grand Total", round(sum(tb), 2)] + tb + [tp, round(sum(tb) + tp, 2)]))
    return rows


AR_ROWS = ar_rows()


def write_ar_xlsx(path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Aged Receivables"
    ws.append([f"{PROPERTY} ({CODE})"])
    ws.append(["Aged Receivables Detail"])
    ws.append([f"As of {AS_OF:%m/%d/%Y}   Post Month 11/2026   Residents: Current, Notice, Past   Balance: Non-Zero"])
    ws.append([])
    ws.append(AR_HEAD)
    for r in range(1, 4):
        style_row(ws, r, bold=r <= 2, size=10 if r == 1 else 9)
    style_row(ws, 5, bold=True)
    for c in ws[5]:
        c.border = Border(bottom=THIN)
        c.alignment = Alignment(wrap_text=True, horizontal="center")
    for kind, vals in AR_ROWS:
        ws.append(vals)
        r = ws.max_row
        style_row(ws, r, bold=kind in ("section", "resident", "total", "grand", "sub"), top=kind in ("sub", "total"), double=kind == "grand")
        for c in ws[r]:
            if isinstance(c.value, date):
                c.number_format = "mm/dd/yyyy"
            elif isinstance(c.value, float):
                c.number_format = NUM
    for i, w in enumerate([7, 10, 22, 11, 11, 11, 10, 10, 10, 10, 11, 11, 11, 10, 34]):
        ws.column_dimensions[chr(65 + i)].width = w
    ws.freeze_panes = "A6"
    setup_print(ws, "5:5")
    wb.save(path)


# ---------------------------------------------------------------- printed reports (PDF)

FONT, BOLD, ITAL = "Helvetica", "Helvetica-Bold", "Helvetica-Oblique"


def fmt(v, money=True) -> str:
    if v is None or v == "":
        return ""
    if isinstance(v, date):
        return v.strftime("%m/%d/%Y")
    if isinstance(v, str):
        return v
    if isinstance(v, int) or (isinstance(v, float) and not money):
        return f"{v:,.0f}"
    return f"({-v:,.2f})" if v < 0 else f"{v:,.2f}"


class Printed:
    """A table printed over as many pages as it needs, header repeated, 'Page N of M' footer."""

    def __init__(self, path: Path, pagesize, titles: list[str], head: list[str], xs: list[float], right: set[int], size=6.5, lead=8.6):
        self.path, self.W, self.H = path, *pagesize
        self.titles, self.head, self.xs, self.right, self.size, self.lead = titles, head, xs, right, size, lead
        self.pages: list[list[tuple[str, list[str]]]] = [[]]
        self.rows_per_page = int((self.H - 120) // lead)

    def add(self, kind: str, cells: list[str]):
        if len(self.pages[-1]) >= self.rows_per_page:
            self.pages.append([])
        self.pages[-1].append((kind, cells))

    def save(self):
        c = Canvas(str(self.path), pagesize=(self.W, self.H), invariant=1)
        n = len(self.pages)
        for p, rows in enumerate(self.pages, 1):
            y = self.H - 36
            for i, t in enumerate(self.titles):
                c.setFont(BOLD if i == 0 else FONT, 10 if i == 0 else 8)
                c.drawCentredString(self.W / 2, y, t)
                y -= 12
            y -= 6
            c.setFont(BOLD, self.size)
            for i, h in enumerate(self.head):
                (c.drawRightString if i in self.right else c.drawString)(self.xs[i], y, h)
            c.setLineWidth(0.5)
            c.line(24, y - 3, self.W - 24, y - 3)
            y -= self.lead + 2
            for kind, cells in rows:
                c.setFont(BOLD if kind in ("section", "total", "grand", "head", "resident", "sub", "unit_total", "summary_head") else
                          ITAL if kind == "future" else FONT, self.size)
                if kind in ("total", "grand", "sub"):
                    c.setLineWidth(0.4)
                    c.line(self.xs[min(self.right or {0})] - 60, y + self.lead - 2, self.W - 24, y + self.lead - 2)
                for i, s in enumerate(cells):
                    if s:
                        (c.drawRightString if i in self.right else c.drawString)(self.xs[i], y, s)
                y -= self.lead
            c.setFont(FONT, 6.5)
            c.drawString(24, 20, f"{PROPERTY} ({CODE})    Printed {PRINTED}")
            c.drawRightString(self.W - 24, 20, f"Page {p} of {n}")
            c.setFont(FONT, 5.5)
            c.drawCentredString(self.W / 2, 12, FICTION)
            c.showPage()
        c.save()


def write_rent_roll_pdf(path: Path) -> None:
    W = landscape(letter)[0]
    xs = [24, 52, 74, 140, 150, 210, 250, 380, 390, 465, 510, 520, 568, 616, 664, W - 24]
    right = {3, 7, 9, 10, 15}
    p = Printed(path, landscape(letter), [f"{PROPERTY} ({CODE})", "Rent Roll with Lease Charges", f"As Of = {AS_OF:%m/%d/%Y}   Month Year = 11/2026"],
                RR_HEAD, xs, right, size=6.3, lead=8.2)
    # Deposit column moved left of the dates so the money columns don't touch the dates.
    p.xs[10], p.xs[11], p.xs[12], p.xs[13], p.xs[14] = 556, 566, 612, 658, 704
    for kind, vals in RR_ROWS:
        if kind == "blank":
            p.add(kind, [])
            continue
        cells = []
        for i, v in enumerate(vals):
            if kind.startswith("summary") and i == 7 and isinstance(v, float):
                cells.append(f"{v:.1%}")
            elif i == 3 or (kind.startswith("summary") and i in (3, 4, 6)) or (kind == "charge_summary" and i == 7):
                cells.append(fmt(v, money=False))
            else:
                cells.append(fmt(v))
        p.add(kind, cells)
    p.save()


def write_t12_pdf(path: Path) -> None:
    W, H = landscape(legal)
    xs = [24, 70] + [255 + 58 * i for i in range(13)]
    right = set(range(2, 15))
    p = Printed(path, (W, H), [f"{PROPERTY} ({CODE})", "12 Month Statement", "Period = Dec 2025-Nov 2026    Book = Accrual"],
                ["Account", "Account Name"] + MLABEL + ["Total"], xs, right, size=6.3, lead=8.4)
    for kind, acct, label, vals in T12_ROWS:
        if vals is None:
            p.add("head" if kind == "head" else "blank", [acct, label])
        else:
            p.add(kind, [acct, ("  " if kind == "line" else "") + label] + [fmt(v) for v in vals] + [fmt(yr(vals))])
    p.save()


def write_ar_pdf(path: Path) -> None:
    xs = [24, 54, 96, 176, 224, 320, 364, 408, 452, 496, 542, 588, 598, 668, 676]
    right = {5, 6, 7, 8, 9, 10, 11, 13}
    head = ["Unit", "Resident", "Name", "Status", "Charge Code", "Total Unpaid", "0-30", "31-60", "61-90", "Over 90", "Prepaid", "Net Bal",
            "Last Pmt", "Amt", "Notes"]
    p = Printed(path, landscape(letter), [f"{PROPERTY} ({CODE})", "Aged Receivables Detail",
                                          f"As of {AS_OF:%m/%d/%Y}   Post Month 11/2026   Residents: Current, Notice, Past"], head, xs, right, size=6.3, lead=8.4)
    for kind, vals in AR_ROWS:
        cells = [fmt(v) for v in vals]
        if kind == "resident":  # last payment date, amount and note on the resident's line
            cells[12], cells[13], cells[14] = fmt(vals[12]), fmt(vals[13]), vals[14][:32]
        p.add(kind, cells)
    p.save()


# ---------------------------------------------------------------- offering memorandum

TEAL, NAVY, GOLD, GRAY = HexColor("#1f4e5f"), HexColor("#16222e"), HexColor("#b08d3c"), HexColor("#5f6b75")
LIGHT = Color(0.93, 0.95, 0.96)
BROKERS = [("Daniel Okonkwo-Reyes", "Senior Managing Director", "512.555.0142"),
           ("Whitney Halvorsen", "Managing Director", "512.555.0187"),
           ("Graham Petrakis", "Director", "512.555.0119")]
DEBT_BROKER = ("Lena Marchetti", "Director, Debt & Structured Finance", "512.555.0164")
CFO_DATE = "Thursday, January 21, 2027"
TOUR_DATES = "January 6 - 14, 2027"

RENT_COMPS = [  # name, year, units, avg sf, avg rent, occupancy, miles
    ("Bristlecone Flats", 2004, 248, 905, 1790, 0.948, 0.8),
    ("Arden Mill", 1998, 192, 870, 1615, 0.932, 1.1),
    ("The Quarry at Larkin", 2001, 280, 942, 1745, 0.941, 1.6),
    ("Marisol Park", 1996, 176, 838, 1530, 0.919, 2.0),
    ("Halden Creek", 2008, 300, 968, 1915, 0.953, 2.4),
    ("Sable Point", 2002, 228, 915, 1750, 0.944, 2.9),
]
SALES_COMPS = [  # name, date, year, units, price, cap
    ("Arden Mill", "Sep-26", 1998, 192, 39_150_000, 0.0512),
    ("Cottonwood Reach", "Jul-26", 2000, 264, 55_440_000, 0.0498),
    ("Marisol Park", "May-26", 1996, 176, 33_440_000, 0.0531),
    ("Veranda at Hollis Bend", "Mar-26", 2003, 240, 52_800_000, 0.0487),
    ("Tessaly Commons", "Jan-26", 1999, 220, 44_660_000, 0.0505),
]


class Om:
    def __init__(self, path: Path):
        self.W, self.H = landscape(letter)
        self.c = Canvas(str(path), pagesize=(self.W, self.H), invariant=1)
        self.page = 0

    def frame(self, title: str, section: str = ""):
        c = self.c
        self.page += 1
        c.setFillColor(TEAL)
        c.rect(0, self.H - 54, self.W, 54, stroke=0, fill=1)
        c.setFillColor(white)
        c.setFont(BOLD, 18)
        c.drawString(36, self.H - 35, title)
        c.setFont(FONT, 8)
        c.drawRightString(self.W - 36, self.H - 33, section.upper())
        c.setFillColor(GOLD)
        c.rect(0, self.H - 58, self.W, 4, stroke=0, fill=1)
        c.setFillColor(GRAY)
        c.setFont(FONT, 6.5)
        c.drawString(36, 22, f"{BROKER.upper()}  |  {PROPERTY.upper()}  |  CONFIDENTIAL OFFERING MEMORANDUM")
        c.drawRightString(self.W - 36, 22, str(self.page))
        c.setFont(FONT, 5.5)
        c.drawString(36, 13, FICTION)
        c.setFillColor(NAVY)

    def text(self, x, y, s, size=9, bold=False, color=NAVY, right=False):
        self.c.setFillColor(color)
        self.c.setFont(BOLD if bold else FONT, size)
        (self.c.drawRightString if right else self.c.drawString)(x, y, s)

    def para(self, x, y, lines: list[str], size=9, lead=13):
        for s in lines:
            self.text(x, y, s, size)
            y -= lead
        return y

    def facts(self, x, y, rows: list[tuple[str, str]], w=250, size=9, lead=15):
        for i, (k, v) in enumerate(rows):
            if i % 2 == 0:
                self.c.setFillColor(LIGHT)
                self.c.rect(x - 4, y - 4, w + 8, lead, stroke=0, fill=1)
            self.text(x, y, k, size)
            self.text(x + w, y, v, size, bold=True, right=True)
            y -= lead
        return y

    def table(self, x, y, head: list[str], rows: list[list[str]], widths: list[float], size=8, lead=13, bold_rows=(), right_from=1):
        c = self.c
        tw = sum(widths)
        c.setFillColor(NAVY)
        c.rect(x - 4, y - 4, tw + 8, lead + 2, stroke=0, fill=1)
        xx = x
        for i, h in enumerate(head):
            self.text(xx + (widths[i] if i >= right_from else 0), y, h, size, bold=True, color=white, right=i >= right_from)
            xx += widths[i]
        y -= lead + 2
        for r, row in enumerate(rows):
            bold = r in bold_rows
            if bold:
                c.setStrokeColor(NAVY)
                c.setLineWidth(0.6)
                c.line(x - 4, y + lead - 3, x + tw + 4, y + lead - 3)
            xx = x
            for i, s in enumerate(row):
                self.text(xx + (widths[i] if i >= right_from else 0), y, s, size, bold=bold, right=i >= right_from)
                xx += widths[i]
            y -= lead
        return y

    def save(self):
        self.c.save()


def money0(v: float) -> str:
    return f"(${-v:,.0f})" if v < 0 else f"${v:,.0f}"


def num0(v: float) -> str:
    return f"({-v:,.0f})" if v < 0 else f"{v:,.0f}"


def write_om(path: Path) -> None:
    om = Om(path)
    c, W, H = om.c, om.W, om.H
    # cover
    om.page += 1
    c.setFillColor(NAVY)
    c.rect(0, 0, W, H, stroke=0, fill=1)
    c.setFillColor(TEAL)
    c.rect(0, 0, W * 0.42, H, stroke=0, fill=1)
    for i in range(9):  # a simple drawn "site" motif standing in for the aerial photo
        c.setFillColor(Color(1, 1, 1, alpha=0.08 + 0.02 * (i % 3)))
        c.rect(40 + (i % 3) * 82, 150 + (i // 3) * 92, 70, 76, stroke=0, fill=1)
    c.setFillColor(GOLD)
    c.rect(W * 0.42, H * 0.52, 6, 120, stroke=0, fill=1)
    om.text(W * 0.42 + 24, H * 0.52 + 92, "OFFERING MEMORANDUM", 11, bold=True, color=GOLD)
    om.text(W * 0.42 + 24, H * 0.52 + 56, PROPERTY.upper(), 32, bold=True, color=white)
    om.text(W * 0.42 + 24, H * 0.52 + 30, f"{UNITS_N} Units  |  Built 1999  |  Larkin Springs, Texas", 13, color=white)
    om.text(W * 0.42 + 24, H * 0.52 + 8, "Value-add garden community with a proven renovation premium", 10, color=white)
    om.text(W * 0.42 + 24, 120, BROKER, 11, bold=True, color=white)
    om.text(W * 0.42 + 24, 104, "Exclusive Marketing Advisor to Ownership", 8, color=white)
    om.text(W * 0.42 + 24, 72, f"Call for Offers: {CFO_DATE}", 10, bold=True, color=GOLD)
    om.text(36, 20, FICTION, 6, color=white)
    c.showPage()

    om.frame("Confidentiality & Disclaimer", "")
    om.para(36, H - 100, [
        f"This Confidential Offering Memorandum has been prepared by {BROKER} (\"Advisor\") for use by a limited number of",
        f"prospective investors in {PROPERTY} (the \"Property\") and is not to be used for any other purpose. It has been prepared to provide",
        "summary, unverified information to establish a preliminary level of interest in the Property. The information contained herein",
        "is not a substitute for a thorough due diligence investigation. Advisor has not made any investigation, and makes no warranty",
        "or representation, with respect to the income or expenses for the Property, the future projected financial performance of the",
        "Property, the size and square footage of the Property and improvements, or the physical condition of the improvements.",
        "",
        "All projections, opinions, assumptions or estimates used herein are for example only and do not represent the current or",
        "future performance of the Property. Prospective purchasers should conduct their own investigation and rely on their own",
        "underwriting. Ownership reserves the right to reject any and all offers and to terminate discussions at any time.",
        "",
        "Do not contact on-site staff, management or residents. All tours must be scheduled through Advisor.",
    ], size=9.5, lead=14)
    c.showPage()

    om.frame("Investment Advisors", "Contacts")
    y = H - 110
    om.text(36, y, "INVESTMENT SALES", 9, bold=True, color=TEAL)
    y -= 22
    for n, t, ph in BROKERS:
        om.text(36, y, n, 11, bold=True)
        om.text(36, y - 13, t, 8.5, color=GRAY)
        om.text(36, y - 25, f"T {ph}", 8.5, color=GRAY)
        y -= 48
    om.text(420, H - 110, "DEBT & STRUCTURED FINANCE", 9, bold=True, color=TEAL)
    om.text(420, H - 132, DEBT_BROKER[0], 11, bold=True)
    om.text(420, H - 145, DEBT_BROKER[1], 8.5, color=GRAY)
    om.text(420, H - 157, f"T {DEBT_BROKER[2]}", 8.5, color=GRAY)
    om.text(420, H - 210, "TABLE OF CONTENTS", 9, bold=True, color=TEAL)
    om.para(420, H - 232, ["01  Executive Summary", "02  Property Description", "03  Unit Mix & Renovation Program", "04  Rent Comparables",
                           "05  Sales Comparables", "06  Financial Analysis", "07  Pricing & Offering Process"], size=10, lead=18)
    c.showPage()

    om.frame("Executive Summary", "01  Executive Summary")
    om.para(36, H - 92, [
        f"{BROKER} is pleased to present the opportunity to acquire {PROPERTY}, a {UNITS_N}-unit garden community",
        "built in 1999 in Larkin Springs, Texas. The Property is offered free and clear of existing debt. Ownership has renovated",
        "62 interiors since 2024 and is achieving an average premium of $165 per month on renovated leases, leaving 154",
        "classic units for a buyer to complete. In-place rents trail the competitive set by an average of $140 per month.",
    ], size=10, lead=14)
    om.text(36, H - 168, "OFFERING SUMMARY", 9, bold=True, color=TEAL)
    om.facts(36, H - 190, [
        ("Address", ADDRESS), ("Units", f"{UNITS_N}"), ("Year Built", "1999"), ("Rentable Square Feet", f"{RSF:,}"),
        ("Average Unit Size", f"{RSF / UNITS_N:,.0f} SF"), ("Occupancy", f"{OCC_BROKER:.1%}"), ("Buildings / Stories", "9 / 3"),
        ("Pricing Guidance", f"${GUIDANCE:,.0f}"), ("Price per Unit", f"${GUIDANCE / UNITS_N:,.0f}"),
        ("In-Place Cap Rate", f"{CAP_ADJ:.2%}"), ("Year 1 Cap Rate", f"{CAP_PF:.2%}"),
    ], w=300)
    om.text(400, H - 168, "INVESTMENT HIGHLIGHTS", 9, bold=True, color=TEAL)
    om.para(400, H - 190, [
        "- Proven value-add: 62 units renovated, $165 average premium",
        "- 154 classic units remain for the next owner's program",
        "- Rents ~$140 below the competitive set average",
        "- Strong in-place occupancy and a stable resident base",
        "- Recent capital: Building 4 roof (2026), 18 interiors, HVAC",
        "- Free and clear: buyer may place new financing",
        "- Larkin Springs job growth and limited new supply nearby",
    ], size=9.5, lead=16)
    om.text(400, H - 330, "Occupancy as of the 11/30/2026 rent roll.", 7, color=GRAY)
    c.showPage()

    om.frame("Property Description", "02  Property Description")
    om.text(36, H - 92, "SITE & IMPROVEMENTS", 9, bold=True, color=TEAL)
    om.facts(36, H - 114, [
        ("Land Area", "11.8 acres"), ("Density", "18.3 units per acre"), ("Parking", "392 spaces (96 covered)"), ("Parking Ratio", "1.81 per unit"),
        ("Construction", "Wood frame on slab"), ("Exterior", "Brick and fiber-cement siding"), ("Roofs", "Pitched, composition shingle"),
        ("HVAC", "Individual split systems"), ("Hot Water", "Individual electric water heaters"), ("Wiring", "Copper"),
        ("Plumbing", "CPVC supply, PVC waste"), ("Utilities Billed Back", "Water, sewer, trash (RUBS)"),
    ], w=300, size=8.5, lead=14)
    om.text(400, H - 92, "COMMUNITY AMENITIES", 9, bold=True, color=TEAL)
    om.para(400, H - 114, ["Resort-style pool and sundeck", "24-hour fitness center", "Clubhouse with business center", "Controlled-access gates",
                           "Dog park and pet wash station", "Covered parking and storage units", "Valet trash service"], size=9, lead=14)
    om.text(400, H - 230, "UNIT FEATURES (RENOVATED)", 9, bold=True, color=TEAL)
    om.para(400, H - 252, ["Quartz countertops and tile backsplash", "Stainless steel appliance package", "Wood-style plank flooring",
                           "Two-inch faux wood blinds", "Brushed nickel fixtures and LED lighting", "Washer/dryer connections in all units"], size=9, lead=14)
    c.showPage()

    om.frame("Unit Mix", "03  Unit Mix & Renovation Program")
    rows = []
    for p in PLANS:
        g = [u for u in UNITS if u["plan"] == p[0]]
        occ = [u for u in g if u in OCC]
        rows.append([p[0], f"{p[1]} BR / {p[2]} BA", str(len(g)), f"{p[3]:,}", str(p[7]), money0(sum(u["rent"] for u in occ) / len(occ)),
                     money0(sum(u["market"] for u in g) / len(g)), money0(p[5] + p[6] + 75), f"${(p[5] + p[6] + 75) / p[3]:.2f}"])
    occ = OCC
    rows.append(["Total / Avg", "", str(UNITS_N), f"{RSF / UNITS_N:,.0f}", "62", money0(INPLACE_OCC / len(OCC)), money0(MKT_ALL / UNITS_N),
                 money0(sum((p[5] + p[6] + 75) * p[4] for p in PLANS) / UNITS_N), f"${sum((p[5] + p[6] + 75) * p[4] for p in PLANS) / RSF:.2f}"])
    om.table(36, H - 100, ["Plan", "Type", "Units", "Avg SF", "Renovated", "In-Place Rent", "Market Rent", "Pro Forma Rent", "PF Rent / SF"], rows,
             [60, 90, 60, 70, 80, 90, 90, 100, 80], bold_rows=(len(rows) - 1,), right_from=2)
    om.text(36, H - 220, "In-place rent is the average lease rent of occupied units on the 11/30/2026 rent roll. Pro forma rent assumes a full renovation", 7.5, color=GRAY)
    om.text(36, H - 230, "at the achieved premium plus $75 of market growth. Market rent is ownership's current asking rent.", 7.5, color=GRAY)
    om.text(36, H - 268, "RENOVATION PROGRAM", 9, bold=True, color=TEAL)
    om.facts(36, H - 290, [("Units Renovated to Date", "62"), ("Classic Units Remaining", "154"), ("Average Premium Achieved", "$165"),
                           ("Average Cost per Unit", "$11,600"), ("Return on Cost", f"{165 * 12 / 11600:.1%}")], w=300)
    om.para(400, H - 290, ["Scope: quartz counters, tile backsplash, stainless appliances,", "plank flooring, lighting and hardware package, two-tone paint.",
                           "Ownership's program averaged 1.5 units per month in 2026.", "Renovated units lease in an average of 21 days."], size=9, lead=14)
    c.showPage()

    om.frame("Rent Comparables", "04  Rent Comparables")
    rows = [[n, str(yb), str(u), f"{sf:,}", money0(r), f"${r / sf:.2f}", f"{o:.1%}", f"{mi:.1f}"] for n, yb, u, sf, r, o, mi in RENT_COMPS]
    avg_r = sum(x[4] for x in RENT_COMPS) / len(RENT_COMPS)
    avg_sf = sum(x[3] for x in RENT_COMPS) / len(RENT_COMPS)
    rows.append(["Comp Average", "", "", f"{avg_sf:,.0f}", money0(avg_r), f"${avg_r / avg_sf:.2f}", "", ""])
    rows.append([f"{PROPERTY} (in-place)", "1999", str(UNITS_N), f"{RSF / UNITS_N:,.0f}", money0(INPLACE_OCC / len(OCC)),
                 f"${INPLACE_OCC / sum(u['sqft'] for u in OCC):.2f}", f"{OCC_BROKER:.1%}", "-"])
    om.table(36, H - 100, ["Property", "Year Built", "Units", "Avg SF", "Avg Rent", "Rent / SF", "Occupancy", "Miles"], rows,
             [200, 70, 60, 70, 80, 80, 80, 60], bold_rows=(len(rows) - 2, len(rows) - 1), right_from=1)
    om.text(36, H - 260, "Survey of advertised rents, November 2026. Comparable properties are fictional.", 7.5, color=GRAY)
    c.showPage()

    om.frame("Sales Comparables", "05  Sales Comparables")
    rows = [[n, dt, str(yb), str(u), money0(pr), money0(pr / u), f"{cap:.2%}"] for n, dt, yb, u, pr, cap in SALES_COMPS]
    rows.append(["Average", "", "", "", "", money0(sum(x[4] / x[3] for x in SALES_COMPS) / len(SALES_COMPS)),
                 f"{sum(x[5] for x in SALES_COMPS) / len(SALES_COMPS):.2%}"])
    om.table(36, H - 100, ["Property", "Sale Date", "Year Built", "Units", "Sale Price", "Price / Unit", "Cap Rate"], rows,
             [220, 70, 70, 60, 110, 90, 80], bold_rows=(len(rows) - 1,), right_from=1)
    om.text(36, H - 230, "Cap rates as reported by the buyer's or seller's representative on trailing income. Comparable sales are fictional.", 7.5, color=GRAY)
    c.showPage()

    om.frame("Financial Analysis", "06  Financial Analysis")
    keys = [("Gross Potential Rent", "gpr"), ("Loss to Lease", "ltl"), ("Vacancy Loss", "vacancy"), ("Concessions", "concessions"),
            ("Non-Revenue Units", "non_revenue"), ("Bad Debt", "bad_debt"), ("Total Other Income", "other_income"), ("Effective Gross Income", "income"),
            ("Payroll & Benefits", "payroll"), ("Repairs & Maintenance", "repairs"), ("Turnover", "turnover"), ("Contract Services", "contract"),
            ("Utilities", "utilities"), ("Marketing", "marketing"), ("General & Administrative", "g_and_a"), ("Management Fee", "mgmt"),
            ("Real Estate Taxes", "taxes"), ("Insurance", "insurance"), ("Total Operating Expenses", "expense"), ("Net Operating Income", "noi")]
    rows = [[lab, num0(ADJ[k]), num0(PF[k]), num0(PF[k] / UNITS_N)] for lab, k in keys]
    bold = tuple(i for i, (lab, _) in enumerate(keys) if lab.startswith(("Effective", "Total Operating", "Net")))
    om.table(36, H - 92, ["", "T-12 Adjusted", "Year 1 Pro Forma", "Per Unit"], rows, [190, 100, 110, 80], size=8, lead=12.4, bold_rows=bold, right_from=1)
    om.text(560, H - 92, "NOTES TO T-12 ADJUSTED", 8.5, bold=True, color=TEAL)
    om.para(560, H - 110, [
        "T-12: Dec 2025 - Nov 2026, per ownership.",
        "Bad debt normalized to 0.75% of GPR;",
        "  2026 write-offs reflect a one-time",
        "  eviction cleanup.",
        f"Storm damage repairs ({money0(STORM)}) removed",
        "  as non-recurring.",
        "",
        "YEAR 1 PRO FORMA ASSUMPTIONS",
        "Market rents +3.0%; 40 renovations at",
        "  $165 premium (6 months average).",
        "Vacancy 5.0%; loss to lease 1.0%;",
        "  concessions 0.25%; bad debt 0.50%.",
        "Other income +8% (RUBS optimization).",
        "Management fee 2.75% of EGI.",
        "Real estate taxes: 2026 taxes +2%.",
        "Insurance: $575 per unit quote.",
    ], size=7.5, lead=11)
    c.showPage()

    om.frame("Pricing & Offering Process", "07  Pricing & Offering Process")
    om.text(36, H - 92, "PRICING", 9, bold=True, color=TEAL)
    om.facts(36, H - 114, [("Pricing Guidance", f"${GUIDANCE:,.0f}"), ("Price per Unit", f"${GUIDANCE / UNITS_N:,.0f}"),
                           ("Price per Square Foot", f"${GUIDANCE / RSF:,.2f}"), ("In-Place Cap Rate", f"{CAP_ADJ:.2%}"),
                           ("Year 1 Cap Rate", f"{CAP_PF:.2%}")], w=300)
    om.text(36, H - 200, "In-place cap rate on the T-12 Adjusted NOI; Year 1 on the pro forma NOI.", 7.5, color=GRAY)
    om.text(400, H - 92, "OFFERING PROCESS", 9, bold=True, color=TEAL)
    om.para(400, H - 114, [f"Property tours: {TOUR_DATES}", f"Call for offers: {CFO_DATE}, 5:00 PM CT",
                           "Offers should state price, earnest money, due diligence", "and closing periods, financing source and any",
                           "contingencies. Ownership will select a short list", "for a best-and-final round.", "",
                           "The Property is offered free and clear of debt.", "Ownership will not provide a seller credit for capital."], size=9.5, lead=15)
    c.showPage()
    om.save()


# ---------------------------------------------------------------- scanned copies

def scan(src: Path, dst: Path, dpi: int = 110, seed: int = 7) -> None:
    """An image-only copy that looks like it went through an office scanner: gray, slightly rotated, speckled."""
    from PIL import Image, ImageFilter

    r = random.Random(seed)
    with tempfile.TemporaryDirectory() as tmp:
        subprocess.run(["pdftoppm", "-r", str(dpi), "-gray", str(src), f"{tmp}/p"], check=True)
        pages = []
        for f in sorted(Path(tmp).glob("p-*.pgm")):
            im = Image.open(f).convert("L")
            im = im.rotate(r.uniform(-0.9, 0.9), resample=Image.BICUBIC, expand=False, fillcolor=255)
            im = im.filter(ImageFilter.GaussianBlur(0.45))
            px = im.load()
            w, h = im.size
            for _ in range(w * h // 900):  # speckle
                x, y = r.randrange(w), r.randrange(h)
                px[x, y] = r.randint(90, 200)
            im = im.point(lambda v: min(255, int(v * 0.94 + 10)))  # dingy paper
            pages.append(im)
        pages[0].save(dst, "PDF", resolution=dpi, save_all=True, append_images=pages[1:], quality=55,
                      creationDate=None, modDate=None, title=f"Scan {src.stem}", producer="", creator="")


# ---------------------------------------------------------------- expected answers

# The category each T-12 line belongs in (our chart of accounts), decided here from what the line is, not from the parser.
# Mostly the owner's own section; a few lines sit in a section that isn't where an underwriter puts them.
SECTION_CATEGORY = {"PAYROLL & BENEFITS": "payroll", "REPAIRS & MAINTENANCE": "repairs", "TURNOVER": "turnover", "CONTRACT SERVICES": "contract_services",
                    "UTILITIES": "utilities", "MARKETING": "marketing", "GENERAL & ADMINISTRATIVE": "general_admin", "MANAGEMENT FEES": "management_fee",
                    "REAL ESTATE TAXES": "taxes", "INSURANCE": "insurance"}
RENTAL_CATEGORY = {"Gross Potential Rent": "gpr", "Gain / (Loss) to Lease": "loss_to_lease", "Vacancy Loss": "vacancy", "Concessions": "concessions",
                   "Model / Office Unit": "non_revenue_units", "Down Unit": "non_revenue_units", "Employee Unit Discount": "non_revenue_units",
                   "Bad Debt - Write-Offs": "bad_debt", "Bad Debt - Recoveries": "bad_debt"}
CATEGORY_OVERRIDES = {
    "Fire & Life Safety": "contract_services",  # alarm monitoring and inspections are contracts, though the owner books them in R&M
    "Access Gate Maintenance": "repairs",  # a repair line the owner keeps under contract services
    "Bulk Internet Service": "utilities",  # a bulk service billed back through the technology package, like a utility
    "Insurance Claim Proceeds": "unmapped_income",  # one-time: left unmapped on purpose so it's flagged for a human, never folded into NOI quietly
}


def line_categories() -> dict[str, str]:
    out = dict(RENTAL_CATEGORY)
    out.update({n: "other_income" for _, n, _ in OTHER})
    for sec, rows in EXP_SECTIONS:
        out.update({n: SECTION_CATEGORY[sec] for _, n, _ in rows})
    for _, rows in BELOW:
        out.update({n: "below_line" for _, n, _ in rows})
    out.update(CATEGORY_OVERRIDES)
    return out


def expected() -> dict:
    occ_units = OCC + EMP
    ar_cur_bal = round(sum(r["balance"] for r in AR_CURRENT), 2)
    return {
        "property": PROPERTY,
        "as_of": AS_OF.isoformat(),
        "rent_roll": {
            "total_units": UNITS_N,
            "occupied": len(OCC),
            "vacant": len(VAC),
            "non_revenue": len(NONREV),
            "physical_occupancy_incl_employee": round(OCC_PHYS, 6),
            "notice": sum(u["status"].startswith("Notice") for u in UNITS),
            "vacant_leased": sum(u["status"] == "Vacant-Rented" for u in UNITS),
            "month_to_month_fee_units": sum(bool(u.get("mtm")) for u in UNITS),
            "leases_past_end": sum(1 for u in OCC + EMP if u["lease_to"] < AS_OF),
            "market_rent_monthly": round(MKT_ALL, 2),
            "inplace_rent_occupied": round(INPLACE_OCC, 2),
            "total_sqft": RSF,
            "renovated_units": sum(u["reno"] for u in UNITS),
            "concession_units": sum(any(c == "conc" for c, _ in u["charges"]) for u in UNITS),
            "concessions_monthly": round(-CONC_RR, 2),
            "units_by_bedrooms": {f"{b} bed": sum(u["beds"] == b for u in UNITS) for b in (1, 2, 3)},
            "balance_owed": round(sum(u["balance"] for u in UNITS if u["balance"] > 0), 2),
            "balance_prepaid": round(sum(u["balance"] for u in UNITS if u["balance"] < 0), 2),
            "future_residents_rows": sum(u["status"] in ("Vacant-Rented", "Notice-Rented") for u in UNITS),
            "other_charges_occupied": round(sum(a for u in OCC for c, a in u["charges"] if c not in ("rent", "conc")), 2),
            "units_living_there": len(occ_units),
        },
        "t12": {
            "months": MLABEL,
            "total_income": T12["income"],
            "total_expenses": T12["expense"],
            "noi": T12["noi"],
            "below_line": yr(TOT_BELOW),
            "net_income": yr(NET_INCOME),
            "noi_t3_annualized": round(sum(NOI[-3:]) * 4, 2),
            "gpr": T12["gpr"],
            "gpr_last_month": MKT_ALL,
            "vacancy_last_month": -MKT_VAC,
            "loss_to_lease_last_month": LTL_NOV,
            "one_time_items": {"Insurance Claim Proceeds": CLAIM, "Storm Damage Repairs": STORM, "Real estate tax true-up (Feb 2026)": -12400.0},
            "lines": line_categories(),
            "owner_sections": {k: T12[k] for k in ("gpr", "ltl", "vacancy", "concessions", "non_revenue", "bad_debt", "other_income", "payroll", "repairs",
                                                "turnover", "contract", "utilities", "marketing", "g_and_a", "mgmt", "taxes", "insurance")},
        },
        "ar_aging": {
            "residents_current_with_balance": len(AR_CURRENT),
            "residents_former": len(AR_FORMER),
            "current_net_balance": ar_cur_bal,
            "current_net_balance_equals_rent_roll_balances": round(sum(u["balance"] for u in UNITS), 2),
            "buckets_all": [round(sum(r["buckets"][i] for r in AR_CURRENT + AR_FORMER), 2) for i in range(4)],
            "prepaid_all": round(sum(r["prepay"] for r in AR_CURRENT), 2),
            "former_total": round(sum(r["balance"] for r in AR_FORMER), 2),
            "grand_total_net": round(sum(r["balance"] for r in AR_CURRENT + AR_FORMER), 2),
        },
        "om": {
            "pages": 10,
            "facts": {"units": UNITS_N, "year_built": 1999, "rentable_sf": RSF, "occupancy": round(OCC_BROKER, 3), "price": GUIDANCE,
                      "price_per_unit": round(GUIDANCE / UNITS_N), "cap_in_place": round(CAP_ADJ, 4), "cap_pro_forma": round(CAP_PF, 4)},
            "columns": ["T-12 Adjusted", "Year 1 Pro Forma", "Per Unit"],
            "t12_adjusted": {k: ADJ[k] for k in ("gpr", "vacancy", "other_income", "income", "taxes", "insurance", "expense", "noi")},
            "year1_pro_forma": {k: PF[k] for k in ("gpr", "vacancy", "other_income", "income", "taxes", "insurance", "expense", "noi")},
            "broker_vs_actual": {
                "noi_gap": round(ADJ["noi"] - T12["noi"], 2),
                "bad_debt_normalization": round(BROKER_BAD_DEBT - BAD_DEBT_T12, 2),
                "storm_repairs_removed": STORM,
                "insurance_claim_left_in_income": CLAIM,
                "occupancy_broker": round(OCC_BROKER, 4),
                "occupancy_rent_roll": round(len(occ_units) / UNITS_N, 4),
                "cap_rate_on_actual_t12": round(CAP_ACTUAL, 4),
                "taxes_year1_broker": PF["taxes"],
                "taxes_if_reassessed_at_85pct_of_guidance": TAX_REASSESSED,
                "mgmt_fee_broker_rate": 0.0275,
                "mgmt_fee_actual_rate": MGMT_RATE,
            },
        },
    }


def answer_key(e: dict) -> str:
    b = e["om"]["broker_vs_actual"]
    t = e["t12"]
    rr = e["rent_roll"]
    return f"""# {PROPERTY}: answer key (fictional sample deal)

{FICTION}

Built by `scripts/make_deal_package.py`. Every number below comes from the generator's own data, not from our parser.

## The property
- {UNITS_N} units, built 1999, {RSF:,} rentable sq ft, 5 floorplans (A1, A2, B1, B2, C1), each Classic or Reno ({rr['renovated_units']} renovated)
- Rent roll as of {AS_OF:%m/%d/%Y}: {rr['occupied']} occupied (incl. {rr['notice']} on notice), {rr['vacant']} vacant ({rr['vacant_leased']} pre-leased), {rr['non_revenue']} non-revenue (model, down, employee)
- Market rent ${rr['market_rent_monthly']:,.2f}/month; in-place rent of occupied units ${rr['inplace_rent_occupied']:,.2f}/month
- {rr['leases_past_end']} leases past their end date ({rr['month_to_month_fee_units']} paying a month-to-month fee), {rr['concession_units']} units with recurring concessions (${rr['concessions_monthly']:,.2f}/month)

## The T-12 (Dec 2025 - Nov 2026)
- Total income ${t['total_income']:,.2f}; operating expenses ${t['total_expenses']:,.2f}; NOI ${t['noi']:,.2f}
- Below NOI (capex, reserves, interest, asset management, partnership costs, depreciation): ${t['below_line']:,.2f}
- One-time items an analyst should catch: insurance claim proceeds ${CLAIM:,.0f} (Jun) in other income, storm damage repairs ${STORM:,.0f} (Jun-Jul), a ${12400:,.0f} real estate tax true-up credit (Feb), a down unit from Sep (fire)
- November rental lines tie to the rent roll: GPR = market rent ${MKT_ALL:,.2f}; vacancy = vacant units' market rent ${MKT_VAC:,.2f}; loss to lease = in-place minus market on occupied units -${-LTL_NOV:,.2f}

## The A/R aging
- {e['ar_aging']['residents_current_with_balance']} current/notice residents with a non-zero balance; each matches that unit's Balance on the rent roll (net ${e['ar_aging']['current_net_balance']:,.2f})
- {e['ar_aging']['residents_former']} past residents owe ${e['ar_aging']['former_total']:,.2f}, nearly all over 90 days (future bad debt, not collectible rent)

## What the broker made rosier (the Broker vs Actual story)
- T-12 Adjusted NOI is ${b['noi_gap']:,.0f} above the owner's T-12:
  - bad debt "normalized" to 0.75% of GPR: +${b['bad_debt_normalization']:,.0f}
  - storm repairs removed as one-time: +${b['storm_repairs_removed']:,.0f}, BUT the ${b['insurance_claim_left_in_income']:,.0f} insurance claim that paid for them stays in income
- Occupancy {b['occupancy_broker']:.1%} in the OM counts the model, down and employee units as occupied; the rent roll says {rr['occupied'] / rr['total_units']:.1%} ({rr['occupied']} of {rr['total_units']} units; {b['occupancy_rent_roll']:.1%} if you count the employee unit)
- In-place cap rate {e['om']['facts']['cap_in_place']:.2%} at guidance is on the adjusted NOI; on the actual T-12 it's {b['cap_rate_on_actual_t12']:.2%}
- Year 1 taxes ${b['taxes_year1_broker']:,.0f} are 2026 taxes +2%, not reassessed. At 85% of the ${GUIDANCE:,.0f} guidance and a {TAX_RATE:.3%} rate, taxes would be about ${b['taxes_if_reassessed_at_85pct_of_guidance']:,.0f}
- Management fee 2.75% in the pro forma vs 3.00% in the actuals; insurance at a $575/unit quote vs ${T12['insurance'] / UNITS_N:,.0f}/unit actual
- Pro forma vacancy 5.0%, loss to lease 1.0%, bad debt 0.5%, other income +8% with the insurance claim removed
"""


def main() -> None:
    OUT.mkdir(parents=True, exist_ok=True)
    write_rent_roll_xlsx(OUT / "wrenfield-commons-rent-roll.xlsx")
    write_t12_xlsx(OUT / "wrenfield-commons-t12.xlsx")
    write_ar_xlsx(OUT / "wrenfield-commons-ar-aging.xlsx")
    write_rent_roll_pdf(OUT / "wrenfield-commons-rent-roll.pdf")
    write_t12_pdf(OUT / "wrenfield-commons-t12.pdf")
    write_ar_pdf(OUT / "wrenfield-commons-ar-aging.pdf")
    write_om(OUT / "wrenfield-commons-om.pdf")
    if shutil.which("pdftoppm"):
        for stem in ("t12", "ar-aging", "rent-roll"):
            scan(OUT / f"wrenfield-commons-{stem}.pdf", OUT / f"wrenfield-commons-{stem}-scanned.pdf")
    else:
        print("pdftoppm not found: skipped the scanned copies")
    e = expected()
    (OUT / "expected.json").write_text(json.dumps(e, indent=2, default=str) + "\n")
    (OUT / "ANSWER_KEY.md").write_text(answer_key(e))
    print(f"Wrote {OUT}")


if __name__ == "__main__":
    main()
