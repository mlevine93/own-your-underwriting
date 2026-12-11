"""Build synthetic "messy" rent rolls and T-12s shaped like common property-management exports.

One made-up 24-unit property ("Birch Hollow Apartments") is written out in ten different shapes:
five rent rolls and five T-12s, loosely modeled on traits seen in Yardi, RealPage, Entrata,
AppFolio and ResMan exports (title rows, two-row and merged headers, multi-line charges,
floorplan subtotals, status codes, text amounts, 13 and 24 month columns, cash basis, blank
months, deductions shown as positive numbers).

These are approximations written from general knowledge of those exports, not copies of
any real file or template. Each one should be checked against a real export during the beta.

expected.json holds the right answers, computed from the data below, never from the parser.
All names, rents and expenses are invented.
"""

from __future__ import annotations

import csv
import json
from datetime import date
from pathlib import Path

from openpyxl import Workbook

OUT = Path(__file__).resolve().parent.parent / "tests" / "fixtures" / "pms"
PROPERTY = "Birch Hollow Apartments (synthetic)"
AS_OF = date(2026, 11, 30)

# ---------------------------------------------------------------- rent roll data

PLANS = [("A1", "1x1", 650, 1400.0, 10), ("B1", "2x1", 900, 1700.0, 10), ("C1", "3x2", 1200, 2100.0, 4)]
STATUS = {0: "model", 3: "vacant", 11: "vacant", 7: "vacant_leased", 19: "down", 5: "notice", 15: "notice"}


def build_units() -> list[dict]:
    units, i = [], 0
    for plan, bedbath, sqft, market, count in PLANS:
        for _ in range(count):
            st = STATUS.get(i, "occupied")
            lives = st in ("occupied", "notice")
            base = market - [0.0, 25.0, 50.0][i % 3] if lives else 0.0
            charges = {}
            if lives:
                charges["rent"] = base
                charges["rubs"] = 60.0
                if i % 4 == 1:
                    charges["pet"] = 35.0
                if i % 5 == 2:
                    charges["park"] = 50.0
            end_month = (i % 12) + 1
            units.append({
                "idx": i,
                "unit": str(101 + i),
                "plan": plan,
                "bedbath": bedbath,
                "sqft": sqft,
                "market": market,
                "status": st,
                "rent": base,
                "charges": charges,
                "tenant": f"Resident {i + 1:02d}" if lives else "",
                "code": f"t{1000 + i:07d}",
                "start": date(2025 if end_month > 11 else 2026, end_month, 1) if lives else None,
                "end": date(2026 if end_month == 12 else 2027, end_month, 28) if lives else None,
            })
            i += 1
    return units


def rr_expected(units: list[dict]) -> dict:
    occ = [u for u in units if u["status"] in ("occupied", "notice")]
    return {
        "total_units": len(units),
        "occupied": len(occ),
        "vacant": sum(u["status"] in ("vacant", "vacant_leased") for u in units),
        "non_revenue": sum(u["status"] in ("model", "down") for u in units),
        "market_rent_monthly": sum(u["market"] for u in units),
        "inplace_rent_occupied": sum(u["rent"] for u in occ),
        "total_sqft": sum(u["sqft"] for u in units),
    }


def entrata_concession(u: dict) -> float:
    """The Entrata-shaped file's monthly concession column: $25 off on every sixth occupied unit, printed in parentheses."""
    return -25.0 if u["idx"] % 6 == 4 and u["rent"] else 0.0


def fmt_money(v: float) -> str:
    return f"(${abs(v):,.2f})" if v < 0 else f"${v:,.2f}"


def rr_yardi(units: list[dict]) -> None:
    """Two-row header, one row per lease charge, a future-residents section that repeats a unit,
    and a summary block at the bottom. No status column: occupancy comes from the resident cell."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Rent Roll"
    ws.append([PROPERTY])
    ws.append(["Rent Roll with Lease Charges"])
    ws.append([f"As Of = {AS_OF:%m/%d/%Y}"])
    ws.append(["Month Year = 11/2026"])
    ws.append([])
    ws.append(["Unit", "Unit", "Unit", "Resident", "Name", "Market", "Charge", "Amount", "Move In", "Lease"])
    ws.append([None, "Type", "Sq Ft", None, None, "Rent", "Code", None, None, "Expiration"])
    ws.append(["Current/Notice/Vacant Residents"])
    for u in units:
        name = {"vacant": "VACANT", "vacant_leased": "VACANT", "model": "MODEL", "down": "DOWN"}.get(u["status"], u["tenant"])
        resident = u["code"] if u["charges"] else name
        charges = list(u["charges"].items()) or [(None, None)]
        first_code, first_amt = charges[0]
        ws.append([u["unit"], u["plan"], u["sqft"], resident, name, u["market"], first_code, first_amt, u["start"], u["end"]])
        for code, amt in charges[1:]:
            ws.append([None, None, None, None, None, None, code, amt])
    ws.append(["Future Residents/Applicants"])
    for u in units:
        if u["status"] == "vacant_leased":
            ws.append([u["unit"], u["plan"], u["sqft"], "t0009999", "Applicant 01", u["market"], "rent", u["market"], date(2026, 12, 15), date(2027, 12, 14)])
    ws.append([])
    ws.append(["Summary Groups"])
    occ = sum(u["status"] in ("occupied", "notice") for u in units)
    ws.append(["Occupied Units", None, None, None, None, None, None, occ])
    ws.append(["Total Vacant Units", None, None, None, None, None, None, sum(u["status"] in ("vacant", "vacant_leased") for u in units)])
    ws.append(["Totals:", None, sum(u["sqft"] for u in units), None, None, sum(u["market"] for u in units), None, None])
    wb.save(OUT / "yardi-rent-roll.xlsx")


def rr_realpage(units: list[dict]) -> None:
    """One header row, units grouped by floorplan with a subtotal after each group, status codes."""
    code = {"occupied": "Occupied", "notice": "Occupied-NTV", "vacant": "Vacant", "vacant_leased": "Vacant-Leased", "model": "Model", "down": "Down"}
    wb = Workbook()
    ws = wb.active
    ws.title = "Rent Roll"
    ws.append([PROPERTY])
    ws.append([f"Rent Roll Detail as of {AS_OF:%m/%d/%Y}"])
    ws.append(["Unit", "Floorplan", "SQFT", "Status", "Name", "Move-In", "Lease Expiration", "Market Rent", "Actual Rent", "Other Charges", "Total Billing"])
    for plan, *_ in PLANS:
        group = [u for u in units if u["plan"] == plan]
        for u in group:
            other = sum(v for k, v in u["charges"].items() if k != "rent")
            ws.append([u["unit"], u["plan"], u["sqft"], code[u["status"]], u["tenant"], u["start"], u["end"], u["market"], u["rent"], other, u["rent"] + other])
        ws.append([None, f"{plan} Subtotal", sum(u["sqft"] for u in group), None, None, None, None, sum(u["market"] for u in group), sum(u["rent"] for u in group), None, None])
    ws.append([None, "Total", sum(u["sqft"] for u in units), None, None, None, None, sum(u["market"] for u in units), sum(u["rent"] for u in units), None, None])
    wb.save(OUT / "realpage-rent-roll.xlsx")


def rr_entrata(units: list[dict]) -> None:
    """CSV, building-unit IDs, money as text with $ and commas, a concession column in parentheses, 2-digit-year dates."""
    code = {"occupied": "Current", "notice": "Notice", "vacant": "Vacant", "vacant_leased": "Vacant - Pre-leased", "model": "Model", "down": "Admin/Down"}
    rows = [[PROPERTY], ["Rent Roll"], [], ["Bldg-Unit", "Unit Type", "Sq. Ft.", "Resident", "Status", "Market Rent", "Rent", "Concession", "Lease Start", "Lease End"]]
    for u in units:
        conc = entrata_concession(u)
        rows.append([
            f"01-{u['unit']}", u["plan"], str(u["sqft"]), u["tenant"], code[u["status"]], fmt_money(u["market"]),
            fmt_money(u["rent"]), fmt_money(conc), f"{u['start']:%m/%d/%y}" if u["start"] else "", f"{u['end']:%m/%d/%y}" if u["end"] else "",
        ])
    rows.append(["Total", "", str(sum(u["sqft"] for u in units)), "", "", fmt_money(sum(u["market"] for u in units)), fmt_money(sum(u["rent"] for u in units)), "", "", ""])
    with open(OUT / "entrata-rent-roll.csv", "w", newline="") as f:
        csv.writer(f).writerows(rows)


def rr_appfolio(units: list[dict]) -> None:
    """Property group row, BD/BA instead of a floorplan name, AppFolio-style statuses (Notice-Unrented, Vacant-Rented)."""
    code = {"occupied": "Current", "notice": "Notice-Unrented", "vacant": "Vacant-Unrented", "vacant_leased": "Vacant-Rented", "model": "Model", "down": "Down"}
    wb = Workbook()
    ws = wb.active
    ws.title = "Rent Roll"
    ws.append(["Rent Roll"])
    ws.append([f"As of: {AS_OF:%m/%d/%Y}"])
    ws.append([])
    ws.append(["Unit", "BD/BA", "Tenant", "Status", "Sqft", "Market Rent", "Rent", "Deposit", "Lease From", "Lease To", "Past Due"])
    ws.append([f"-> {PROPERTY} - 100 Example Way"])
    for u in units:
        ws.append([u["unit"], u["bedbath"], u["tenant"], code[u["status"]], u["sqft"], u["market"], u["rent"], 500.0 if u["rent"] else 0.0, u["start"], u["end"], 0.0])
    ws.append([f"Total {len(units)} Units", None, None, None, sum(u["sqft"] for u in units), sum(u["market"] for u in units), sum(u["rent"] for u in units)])
    wb.save(OUT / "appfolio-rent-roll.xlsx")


def rr_resman(units: list[dict]) -> None:
    """Two-row header with merged group cells ('Rent' over Market and Lease, 'Lease' over Start and End)."""
    code = {"occupied": "Occupied", "notice": "Occupied - Notice", "vacant": "Vacant", "vacant_leased": "Vacant", "model": "Model", "down": "Down"}
    wb = Workbook()
    ws = wb.active
    ws.title = "Rent Roll"
    ws.append([PROPERTY])
    ws.append([f"Rent Roll - {AS_OF:%B %d, %Y}"])
    ws.append(["Unit", "Type", "SqFt", "Resident", "Status", "Rent", None, "Lease", None])
    ws.append([None, None, None, None, None, "Market", "Lease", "Start", "End"])
    ws.merge_cells("F3:G3")
    ws.merge_cells("H3:I3")
    for u in units:
        ws.append([u["unit"], u["plan"], u["sqft"], u["tenant"], code[u["status"]], u["market"], u["rent"], u["start"], u["end"]])
    ws.append(["Totals", None, sum(u["sqft"] for u in units), None, None, sum(u["market"] for u in units), sum(u["rent"] for u in units)])
    wb.save(OUT / "resman-rent-roll.xlsx")


# ---------------------------------------------------------------- T-12 data

# (account, label, category, monthly base). Losses are negative: that's the economics,
# whatever sign a given export happens to print.
LINES = [
    ("4000", "Gross Potential Rent", "gpr", 41800.0),
    ("4010", "Loss to Lease", "loss_to_lease", -600.0),
    ("4020", "Vacancy Loss", "vacancy", -2900.0),
    ("4030", "Concessions", "concessions", -300.0),
    ("4040", "Bad Debt", "bad_debt", -250.0),
    ("4050", "Model/Admin Units", "non_revenue_units", -1400.0),
    ("4100", "Utility Reimbursement", "other_income", 1150.0),
    ("4110", "Pet Fees", "other_income", 210.0),
    ("4120", "Late Fees", "other_income", 180.0),
    ("4130", "Parking", "other_income", 200.0),
    ("5000", "Salaries - Office", "payroll", 4200.0),
    ("5010", "Payroll Taxes", "payroll", 650.0),
    ("5100", "Repairs - Plumbing", "repairs", 520.0),
    ("5110", "Repairs - HVAC", "repairs", 610.0),
    ("5120", "Make Ready", "turnover", 700.0),
    ("5200", "Landscaping", "contract_services", 450.0),
    ("5210", "Pest Control", "contract_services", 140.0),
    ("5300", "Electricity", "utilities", 900.0),
    ("5310", "Water/Sewer", "utilities", 1650.0),
    ("5320", "Trash", "utilities", 320.0),
    ("5400", "Advertising", "marketing", 300.0),
    ("5500", "Office Supplies", "general_admin", 160.0),
    ("5510", "Legal", "general_admin", 400.0),  # billed every 4th month only: blank months
    ("5600", "Management Fees", "management_fee", 1150.0),
    ("5700", "Property Taxes", "taxes", 4800.0),
    ("5800", "Insurance", "insurance", 1600.0),
    ("7000", "Capital Improvements", "below_line", 1200.0),
    ("7100", "Mortgage Interest", "below_line", 9500.0),
    ("7200", "Depreciation", "below_line", 6000.0),
]
INCOME_CATS = {"gpr", "loss_to_lease", "vacancy", "concessions", "bad_debt", "non_revenue_units", "other_income"}
LOSS_CATS = {"loss_to_lease", "vacancy", "concessions", "bad_debt", "non_revenue_units"}
# 24 months, Dec 2024 .. Nov 2026. The trailing twelve are the last 12.
MONTHS24 = [date(2024 + (11 + k) // 12, (11 + k) % 12 + 1, 1) for k in range(24)]


def value(base: float, label: str, k: int) -> float | None:
    """Month k (0..23) value. Non-repeating drift so T-3 x 4 never equals the T-12."""
    if label == "Legal" and k % 4 != 0:
        return None
    factor = 0.94 + 0.005 * k + (0.01 if k % 5 == 0 else 0.0)
    return round(base * factor, 2)


def months_for(line: tuple, ks: range) -> list[float | None]:
    return [value(line[3], line[1], k) for k in ks]


def t12_expected(labels: dict[str, str] | None = None, file_has_noi: bool = True) -> dict:
    """labels maps our label -> the label text as it appears in that file."""
    labels = labels or {}
    last12 = range(12, 24)
    tot = lambda cats: round(sum(sum(v or 0 for v in months_for(l, last12)) for l in LINES if l[2] in cats), 2)  # noqa: E731
    t3 = lambda cats: round(sum(sum(v or 0 for v in months_for(l, range(21, 24))) for l in LINES if l[2] in cats) * 4, 2)  # noqa: E731
    exp_cats = {l[2] for l in LINES} - INCOME_CATS - {"below_line"}
    income, expenses = tot(INCOME_CATS), tot(exp_cats)
    return {
        "total_income": income,
        "total_expenses": expenses,
        "noi": round(income - expenses, 2),
        "noi_t3": round(t3(INCOME_CATS) - t3(exp_cats), 2),
        "below_line": tot({"below_line"}),
        "file_has_noi_row": file_has_noi,
        "lines": {labels.get(l[1], l[1]): l[2] for l in LINES},
    }


def sum_rows(ks: range, cats: set[str]) -> list[float]:
    return [round(sum((value(l[3], l[1], k) or 0) for l in LINES if l[2] in cats), 2) for k in ks]


def t12_yardi() -> dict:
    """Accrual book, account codes like 4000-0000, nested sections with subtotals for each group."""
    ks = range(12, 24)
    wb = Workbook()
    ws = wb.active
    ws.title = "Report1"
    ws.append([PROPERTY])
    ws.append(["12 Month Statement"])
    ws.append(["Period = Dec 2025-Nov 2026"])
    ws.append(["Book = Accrual ; Tree = ysi_is"])
    ws.append([None, None] + [f"{MONTHS24[k]:%b %Y}" for k in ks] + ["Total"])
    groups = [
        ("INCOME", None),
        ("RENTAL INCOME", ["gpr", "loss_to_lease", "vacancy", "concessions", "bad_debt", "non_revenue_units"]),
        ("OTHER INCOME", ["other_income"]),
        ("TOTAL INCOME", "grand_income"),
        ("EXPENSES", None),
        ("PAYROLL", ["payroll"]),
        ("REPAIRS & MAINTENANCE", ["repairs", "turnover"]),
        ("CONTRACT SERVICES", ["contract_services"]),
        ("UTILITIES", ["utilities"]),
        ("MARKETING", ["marketing"]),
        ("ADMINISTRATIVE", ["general_admin"]),
        ("MANAGEMENT FEES", ["management_fee"]),
        ("TAXES & INSURANCE", ["taxes", "insurance"]),
        ("TOTAL OPERATING EXPENSES", "grand_expense"),
        ("NET OPERATING INCOME", "noi"),
        ("NON-OPERATING EXPENSES", ["below_line"]),
    ]
    exp_cats = {l[2] for l in LINES} - INCOME_CATS - {"below_line"}
    labels = {}
    for name, what in groups:
        if what is None:
            ws.append([None, name])
        elif what == "grand_income":
            v = sum_rows(ks, INCOME_CATS)
            ws.append([None, name] + v + [round(sum(v), 2)])
        elif what == "grand_expense":
            v = sum_rows(ks, exp_cats)
            ws.append([None, name] + v + [round(sum(v), 2)])
        elif what == "noi":
            a, b = sum_rows(ks, INCOME_CATS), sum_rows(ks, exp_cats)
            v = [round(x - y, 2) for x, y in zip(a, b)]
            ws.append([None, name] + v + [round(sum(v), 2)])
        else:
            ws.append([None, name])
            for l in LINES:
                if l[2] in what:
                    vals = months_for(l, ks)
                    ws.append([f"{l[0]}-0000", l[1]] + [v if v is not None else 0.0 for v in vals] + [round(sum(v or 0 for v in vals), 2)])
            v = sum_rows(ks, set(what))
            ws.append([None, f"TOTAL {name}"] + v + [round(sum(v), 2)])
    wb.save(OUT / "yardi-t12.xlsx")
    return t12_expected(labels)


def t12_realpage() -> dict:
    """13 month columns as real dates, a '12 Mo Total' of the last 12, negatives as '(1,234.56)' text, '-' for zero."""
    ks = range(11, 24)
    wb = Workbook()
    ws = wb.active
    ws.title = "T12"
    ws.append([PROPERTY])
    ws.append(["Income Statement - 13 Month Trend"])
    ws.append(["Account", "Description"] + [MONTHS24[k] for k in ks] + ["12 Mo Total"])
    exp_cats = {l[2] for l in LINES} - INCOME_CATS - {"below_line"}

    def cell(v):
        if v is None or v == 0:
            return "-"
        return f"({abs(v):,.2f})" if v < 0 else f"{v:,.2f}"

    def line_row(code, label, vals):
        return [code, label] + [cell(v) for v in vals] + [cell(round(sum(v or 0 for v in vals[-12:]), 2))]

    ws.append([None, "Revenue"])
    for l in LINES:
        if l[2] in INCOME_CATS:
            ws.append(line_row(l[0], l[1], months_for(l, ks)))
    ws.append(line_row(None, "Total Revenue", sum_rows(ks, INCOME_CATS)))
    ws.append([None, "Operating Expenses"])
    for l in LINES:
        if l[2] in exp_cats:
            ws.append(line_row(l[0], l[1], months_for(l, ks)))
    ws.append(line_row(None, "Total Operating Expenses", sum_rows(ks, exp_cats)))
    a, b = sum_rows(ks, INCOME_CATS), sum_rows(ks, exp_cats)
    ws.append(line_row(None, "Net Operating Income", [round(x - y, 2) for x, y in zip(a, b)]))
    ws.append([None, "Capital & Non-Operating"])
    for l in LINES:
        if l[2] == "below_line":
            ws.append(line_row(l[0], l[1], months_for(l, ks)))
    for r in ws.iter_rows(min_row=3, max_row=3, min_col=3, max_col=15):
        for c in r:
            c.number_format = "mmm-yy"
    wb.save(OUT / "realpage-t12.xlsx")
    return t12_expected()


def t12_entrata() -> dict:
    """Cash basis CSV, MM/YYYY month headers, no total column, no section headers, blank cells for zero months."""
    ks = range(12, 24)
    exp_cats = {l[2] for l in LINES} - INCOME_CATS - {"below_line"}
    rows = [[PROPERTY], ["Trailing 12 - Cash"], [], ["GL Account", "Account Name"] + [f"{MONTHS24[k]:%m/%Y}" for k in ks]]

    def money(v):
        return "" if v is None else f"{v:.2f}"

    for l in LINES:
        if l[2] in INCOME_CATS:
            rows.append([l[0], l[1]] + [money(v) for v in months_for(l, ks)])
    rows.append(["", "Total Revenue"] + [money(v) for v in sum_rows(ks, INCOME_CATS)])
    for l in LINES:
        if l[2] in exp_cats:
            rows.append([l[0], l[1]] + [money(v) for v in months_for(l, ks)])
    rows.append(["", "Total Expenses"] + [money(v) for v in sum_rows(ks, exp_cats)])
    a, b = sum_rows(ks, INCOME_CATS), sum_rows(ks, exp_cats)
    rows.append(["", "Net Operating Income"] + [money(round(x - y, 2)) for x, y in zip(a, b)])
    for l in LINES:
        if l[2] == "below_line":
            rows.append([l[0], l[1]] + [money(v) for v in months_for(l, ks)])
    with open(OUT / "entrata-t12.csv", "w", newline="") as f:
        csv.writer(f).writerows(rows)
    return t12_expected()


def t12_appfolio() -> dict:
    """24 month columns with a 24-month Total, account numbers inside the label ('4000 - Gross Potential Rent')."""
    ks = range(0, 24)
    exp_cats = {l[2] for l in LINES} - INCOME_CATS - {"below_line"}
    wb = Workbook()
    ws = wb.active
    ws.title = "Twelve Month Cash Flow"
    ws.append(["Twenty-Four Month Cash Flow"])
    ws.append([f"Properties: {PROPERTY}"])
    ws.append(["Accounting Basis: Cash"])
    ws.append(["Account Name"] + [f"{MONTHS24[k]:%b %Y}" for k in ks] + ["Total"])
    labels = {l[1]: f"{l[0]} - {l[1]}" for l in LINES}

    def add(label, vals):
        ws.append([label] + [v if v is not None else 0.0 for v in vals] + [round(sum(v or 0 for v in vals), 2)])

    ws.append(["Operating Income & Expense"])
    ws.append(["Income"])
    for l in LINES:
        if l[2] in INCOME_CATS:
            add(labels[l[1]], months_for(l, ks))
    add("Total Operating Income", sum_rows(ks, INCOME_CATS))
    ws.append(["Expense"])
    for l in LINES:
        if l[2] in exp_cats:
            add(labels[l[1]], months_for(l, ks))
    add("Total Operating Expense", sum_rows(ks, exp_cats))
    a, b = sum_rows(ks, INCOME_CATS), sum_rows(ks, exp_cats)
    add("NOI - Net Operating Income", [round(x - y, 2) for x, y in zip(a, b)])
    ws.append(["Other Items"])
    for l in LINES:
        if l[2] == "below_line":
            add(labels[l[1]], months_for(l, ks))
    wb.save(OUT / "appfolio-t12.xlsx")
    return t12_expected(labels)


def t12_resman() -> dict:
    """Full month names, losses printed as positive numbers under a 'Less:' heading, no NOI row."""
    ks = range(12, 24)
    exp_cats = {l[2] for l in LINES} - INCOME_CATS - {"below_line"}
    wb = Workbook()
    ws = wb.active
    ws.title = "Income Statement"
    ws.append([PROPERTY])
    ws.append(["Income Statement - Trailing 12 Months"])
    ws.append([])
    ws.append(["", "Account"] + [f"{MONTHS24[k]:%B %Y}" for k in ks] + ["Total"])

    def add(code, label, vals, flip=False):
        vals = [(-v if (flip and v is not None) else v) for v in vals]
        ws.append([code, label] + [v if v is not None else None for v in vals] + [round(sum(v or 0 for v in vals), 2)])

    ws.append([None, "Rental Income"])
    for l in LINES:
        if l[2] == "gpr":
            add(l[0], l[1], months_for(l, ks))
    ws.append([None, "Less: Rental Losses"])
    for l in LINES:
        if l[2] in LOSS_CATS:
            add(l[0], "    " + l[1], months_for(l, ks), flip=True)
    ws.append([None, "Other Income"])
    for l in LINES:
        if l[2] == "other_income":
            add(l[0], l[1], months_for(l, ks))
    add(None, "Total Income", sum_rows(ks, INCOME_CATS))
    ws.append([None, "Operating Expenses"])
    for l in LINES:
        if l[2] in exp_cats:
            add(l[0], l[1], months_for(l, ks))
    add(None, "Total Operating Expenses", sum_rows(ks, exp_cats))
    ws.append([None, "Non-Operating Expenses"])
    for l in LINES:
        if l[2] == "below_line":
            add(l[0], l[1], months_for(l, ks))
    wb.save(OUT / "resman-t12.xlsx")
    return t12_expected(file_has_noi=False)


def main() -> None:
    OUT.mkdir(parents=True, exist_ok=True)
    units = build_units()
    rr_exp = rr_expected(units)
    for fn in (rr_yardi, rr_realpage, rr_entrata, rr_appfolio, rr_resman):
        fn(units)
    occ = [u for u in units if u["status"] in ("occupied", "notice")]
    rent_rolls = {
        name: dict(rr_exp) for name in (
            "yardi-rent-roll.xlsx", "realpage-rent-roll.xlsx", "entrata-rent-roll.csv",
            "appfolio-rent-roll.xlsx", "resman-rent-roll.xlsx",
        )
    }
    # Monthly concessions (shown as a positive discount) and charges that aren't rent, from the same made-up units.
    rent_rolls["entrata-rent-roll.csv"]["concessions_monthly"] = -sum(entrata_concession(u) for u in occ)
    rent_rolls["entrata-rent-roll.csv"]["concession_units"] = sum(entrata_concession(u) != 0 for u in occ)
    # The AppFolio-shaped file prints bed x bath ("2x1") instead of a plan name: units by bedroom count.
    beds: dict[str, int] = {}
    for u in units:
        beds[f"{u['bedbath'].split('x')[0]} bed"] = beds.get(f"{u['bedbath'].split('x')[0]} bed", 0) + 1
    rent_rolls["appfolio-rent-roll.xlsx"]["units_by_bedrooms"] = beds
    rent_rolls["appfolio-rent-roll.xlsx"]["total_bedrooms"] = sum(int(u["bedbath"].split("x")[0]) for u in units)
    rent_rolls["yardi-rent-roll.xlsx"]["other_charges_occupied"] = sum(v for u in occ for k, v in u["charges"].items() if k != "rent")
    expected = {
        "as_of": AS_OF.isoformat(),
        "rent_rolls": rent_rolls,
        "t12s": {
            "yardi-t12.xlsx": t12_yardi(),
            "realpage-t12.xlsx": t12_realpage(),
            "entrata-t12.csv": t12_entrata(),
            "appfolio-t12.xlsx": t12_appfolio(),
            "resman-t12.xlsx": t12_resman(),
        },
    }
    (OUT / "expected.json").write_text(json.dumps(expected, indent=2))
    print(f"Wrote {len(expected['rent_rolls']) + len(expected['t12s'])} files to {OUT}")


if __name__ == "__main__":
    main()
