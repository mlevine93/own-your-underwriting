"""Build the synthetic sample deal ("Larkspur Flats", a made-up 48-unit property).

Writes a rent roll and T-12 in the shapes property-management exports usually take,
plus expected.json: the right answers, computed straight from the data below (not by the parser),
so the tests can check the parser against them.

All names, rents and expenses are invented. Never put a real deal's files in this repo.
"""

from __future__ import annotations

import csv
import json
from datetime import date
from pathlib import Path

from openpyxl import Workbook

OUT = Path(__file__).resolve().parent.parent / "samples"
AS_OF = date(2026, 11, 30)
PLANS = [("A1 - 1x1", 700, 1450.0, 16), ("B1 - 2x2", 1000, 1850.0, 24), ("C1 - 3x2", 1250, 2250.0, 8)]
VACANT = {5, 17, 29, 40}
MODEL = {1}
DISCOUNTS = [0.0, 25.0, 50.0, 75.0]
MONTHS = ["Dec 2025", "Jan 2026", "Feb 2026", "Mar 2026", "Apr 2026", "May 2026", "Jun 2026",
          "Jul 2026", "Aug 2026", "Sep 2026", "Oct 2026", "Nov 2026"]

INCOME = [
    ("4000", "Gross Potential Rent", 85600.0),
    ("4010", "Loss to Lease", -1500.0),
    ("4020", "Vacancy Loss", -5200.0),
    ("4030", "Concessions", -800.0),
    ("4040", "Bad Debt Write-Off", -400.0),
    ("4050", "Model Unit", -1850.0),
    ("4100", "Utility Reimbursement (RUBS)", 2900.0),
    ("4110", "Late Fees", 350.0),
    ("4120", "Pet Rent", 600.0),
    ("4130", "Parking Income", 480.0),
]
EXPENSES = [
    ("5000", "Payroll", 9800.0),
    ("5010", "Payroll Taxes & Benefits", 2100.0),
    ("5100", "Repairs & Maintenance", 2600.0),
    ("5110", "Make Ready / Turnover", 1400.0),
    ("5200", "Landscaping", 900.0),
    ("5210", "Pest Control", 250.0),
    ("5300", "Electric", 1700.0),
    ("5310", "Water & Sewer", 3400.0),
    ("5320", "Trash Removal", 650.0),
    ("5400", "Marketing & Advertising", 700.0),
    ("5500", "Office Supplies", 300.0),
    ("5510", "Legal & Professional", 400.0),
    ("5520", "Software & Technology", 350.0),
    ("5600", "Management Fee", None),  # 3% of total income, computed per month
    ("5700", "Real Estate Taxes", 9500.0),
    ("5800", "Property Insurance", 3200.0),
]
BELOW = [("6000", "Capital Expenditures", 2000.0), ("6100", "Replacement Reserves", 1000.0)]

EXPECTED_CATEGORY = {
    "Gross Potential Rent": "gpr", "Loss to Lease": "loss_to_lease", "Vacancy Loss": "vacancy",
    "Concessions": "concessions", "Bad Debt Write-Off": "bad_debt", "Model Unit": "non_revenue_units",
    "Utility Reimbursement (RUBS)": "other_income", "Late Fees": "other_income", "Pet Rent": "other_income",
    "Parking Income": "other_income", "Payroll": "payroll", "Payroll Taxes & Benefits": "payroll",
    "Repairs & Maintenance": "repairs", "Make Ready / Turnover": "turnover", "Landscaping": "contract_services",
    "Pest Control": "contract_services", "Electric": "utilities", "Water & Sewer": "utilities",
    "Trash Removal": "utilities", "Marketing & Advertising": "marketing", "Office Supplies": "general_admin",
    "Legal & Professional": "general_admin", "Software & Technology": "general_admin",
    "Management Fee": "management_fee", "Real Estate Taxes": "taxes", "Property Insurance": "insurance",
    "Capital Expenditures": "below_line", "Replacement Reserves": "below_line",
}


# Month-by-month factors (Dec 2025 .. Nov 2026). Deliberately not a repeating pattern, so the
# last 3 months x 4 (T-3 annualized) differs from the T-12. A flat or repeating pattern would
# let a bug that picks the wrong 3 months pass the tests.
SEASON = [0.97, 0.96, 0.97, 0.98, 0.99, 1.00, 1.01, 1.02, 1.02, 1.03, 1.04, 1.05]


def month_value(base: float, i: int) -> float:
    """Deterministic seasonal month-to-month movement."""
    return round(base * SEASON[i], 2)


def build_units() -> list[dict]:
    units, n = [], 0
    for plan, sqft, mkt, count in PLANS:
        for _ in range(count):
            n += 1
            uid = f"{100 + n}"
            if n in MODEL:
                status, rent, tenant, start, end = "Model", None, "", None, None
            elif n in VACANT:
                status, rent, tenant, start, end = "Vacant", None, "VACANT", None, None
            else:
                status = "Occupied - NTV" if n % 11 == 0 else "Occupied"
                rent = mkt - DISCOUNTS[n % 4]
                tenant = f"Resident {n:03d}"
                start = date(2026 if n % 2 else 2025, (n % 12) + 1, 1)
                end_month = (n % 12) + 1
                end = date(2026, 12, 31) if n % 7 == 0 else date(2027 if end_month < 12 else 2026, end_month, 28)
                if n % 13 == 0:
                    end = date(2026, 9, 30)  # expired, month-to-month
            units.append(dict(unit=uid, plan=plan, sqft=sqft, market=mkt, rent=rent, status=status,
                              tenant=tenant, start=start, end=end))
    return units


def write_rent_roll(units: list[dict]) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Rent Roll"
    ws.append(["Larkspur Flats (sample data)"])
    ws.append([f"Rent Roll as of {AS_OF:%m/%d/%Y}"])
    ws.append([])
    ws.append(["Unit", "Unit Type", "Sq Ft", "Resident", "Status", "Market Rent", "Lease Rent", "Lease From", "Lease To"])
    for u in units:
        ws.append([u["unit"], u["plan"], u["sqft"], u["tenant"], u["status"], u["market"], u["rent"], u["start"], u["end"]])
    ws.append([])
    ws.append(["Total", None, sum(u["sqft"] for u in units), None, None, sum(u["market"] for u in units), None])
    wb.save(OUT / "larkspur-flats-rent-roll.xlsx")


def t12_rows(include_codes: bool = True) -> tuple[list[list], dict]:
    rows: list[list] = []
    pre = (lambda code: [code]) if include_codes else (lambda code: [])
    head = (["Account"] if include_codes else []) + ["Description"] + MONTHS + ["Total"]
    rows.append(["Larkspur Flats (sample data)"])
    rows.append(["Trailing 12 Month Income Statement"])
    rows.append([])
    rows.append(head)

    income_months = [0.0] * 12
    rows.append(pre("") + ["INCOME"])
    cat_totals: dict[str, float] = {}
    for code, name, base in INCOME:
        vals = [month_value(base, i) for i in range(12)]
        income_months = [a + b for a, b in zip(income_months, vals)]
        cat_totals[EXPECTED_CATEGORY[name]] = cat_totals.get(EXPECTED_CATEGORY[name], 0) + sum(vals)
        rows.append(pre(code) + [name] + vals + [round(sum(vals), 2)])
    rows.append(pre("") + ["Total Income"] + [round(v, 2) for v in income_months] + [round(sum(income_months), 2)])
    rows.append([])
    rows.append(pre("") + ["OPERATING EXPENSES"])
    exp_months = [0.0] * 12
    for code, name, base in EXPENSES:
        vals = [round(income_months[i] * 0.03, 2) for i in range(12)] if base is None else [month_value(base, i) for i in range(12)]
        exp_months = [a + b for a, b in zip(exp_months, vals)]
        cat_totals[EXPECTED_CATEGORY[name]] = cat_totals.get(EXPECTED_CATEGORY[name], 0) + sum(vals)
        rows.append(pre(code) + [name] + vals + [round(sum(vals), 2)])
    rows.append(pre("") + ["Total Operating Expenses"] + [round(v, 2) for v in exp_months] + [round(sum(exp_months), 2)])
    noi = [a - b for a, b in zip(income_months, exp_months)]
    rows.append(pre("") + ["Net Operating Income"] + [round(v, 2) for v in noi] + [round(sum(noi), 2)])
    rows.append([])
    rows.append(pre("") + ["CAPITAL / BELOW THE LINE"])
    below = 0.0
    for code, name, base in BELOW:
        vals = [month_value(base, i) for i in range(12)]
        below += sum(vals)
        rows.append(pre(code) + [name] + vals + [round(sum(vals), 2)])
    expected = {
        "total_income": round(sum(income_months), 2),
        "total_expenses": round(sum(exp_months), 2),
        "noi": round(sum(noi), 2),
        "noi_t3": round(sum(noi[-3:]) * 4, 2),
        "income_t3": round(sum(income_months[-3:]) * 4, 2),
        "expenses_t3": round(sum(exp_months[-3:]) * 4, 2),
        "below_line": round(below, 2),
        "categories": {k: round(v, 2) for k, v in cat_totals.items()},
        "line_items": len(INCOME) + len(EXPENSES) + len(BELOW),
    }
    return rows, expected


def recon_expected(units: list[dict]) -> dict:
    """Rent roll vs T-12 checks, computed from the sample data (last T-12 month = index 11)."""
    base = {name: b for _, name, b in INCOME}
    mkt = sum(u["market"] for u in units)
    gpr_year = sum(month_value(base["Gross Potential Rent"], i) for i in range(12))
    gpr_last = month_value(base["Gross Potential Rent"], 11)
    vac_rr = sum(u["market"] for u in units if u["status"] == "Vacant") / mkt
    nr_rr = sum(u["market"] for u in units if u["status"] == "Model") / mkt
    vac_t = -month_value(base["Vacancy Loss"], 11) / gpr_last
    nr_t = -month_value(base["Model Unit"], 11) / gpr_last
    in_place = sum(u["rent"] for u in units if u["status"].startswith("Occupied") and u["rent"])
    nri_last = sum(month_value(base[n], 11) for n in ("Gross Potential Rent", "Loss to Lease", "Vacancy Loss", "Concessions", "Bad Debt Write-Off", "Model Unit"))
    return {
        "net_rent_rent_roll": in_place,
        "net_rent_t12_last_month": nri_last,
        "net_rent_diff": (nri_last - in_place) / in_place,
        "gpr_annual_diff": (gpr_year - mkt * 12) / (mkt * 12),
        "gpr_last_month_diff": (gpr_last - mkt) / mkt,
        "vacancy_rent_roll_pct": vac_rr,
        "vacancy_t12_pct": vac_t,
        "non_revenue_rent_roll_pct": nr_rr,
        "non_revenue_t12_pct": nr_t,
    }


def main() -> None:
    OUT.mkdir(exist_ok=True)
    units = build_units()
    write_rent_roll(units)

    rows, t12_expected = t12_rows(include_codes=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "T12"
    for r in rows:
        ws.append(r)
    wb.save(OUT / "larkspur-flats-t12.xlsx")
    csv_rows, _ = t12_rows(include_codes=False)
    with open(OUT / "larkspur-flats-t12.csv", "w", newline="") as f:
        csv.writer(f).writerows(csv_rows)

    occ = [u for u in units if u["status"].startswith("Occupied")]
    mkt_total = sum(u["market"] for u in units)
    expected = {
        "as_of": AS_OF.isoformat(),
        "rent_roll": {
            "total_units": len(units),
            "occupied": len(occ),
            "vacant": sum(u["status"] == "Vacant" for u in units),
            "non_revenue": sum(u["status"] == "Model" for u in units),
            "market_rent_monthly": mkt_total,
            "inplace_rent_occupied": sum(u["rent"] for u in occ),
            "loss_to_lease_monthly": sum(u["market"] - u["rent"] for u in occ),
            "total_sqft": sum(u["sqft"] for u in units),
            "expired_mtm": sum(1 for u in occ if u["end"] and u["end"] < AS_OF),
            "on_notice": sum(u["status"] == "Occupied - NTV" for u in units),
            "market_rent_per_sqft": mkt_total / sum(u["sqft"] for u in units),
        },
        "t12": t12_expected,
        "reconciliation": recon_expected(units),
    }
    (OUT / "expected.json").write_text(json.dumps(expected, indent=2))
    print(f"Wrote samples to {OUT}")


if __name__ == "__main__":
    main()
