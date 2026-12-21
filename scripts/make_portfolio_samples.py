"""Build samples/calder-valley-portfolio/ and tests/fixtures/portfolio/: a made-up 3-property portfolio deal.

The Calder Valley Portfolio is three fictional garden communities offered together:

  Quillon Ridge    120 units   1x1 / 2x2 / 3x2
  Brannock Court    64 units   studio / 1x1 / 2x1
  Tessaly Gardens   88 units   1x1 / 2x2 / 3x2

The package is shaped the way portfolio sellers usually send files, one export per system:

  samples/calder-valley-portfolio/
    calder-valley-rent-roll-quillon-brannock.xlsx   two properties in ONE rent roll: a "Property: code - name" heading
                                                    before each block, a "Total <code>" row after it, a Grand Total
                                                    row at the end (the way a multi-property PM export prints)
    calder-valley-rent-roll-tessaly.csv             the third property's rent roll from a different system: one row
                                                    per unit, a Property column on every row, status codes
    calder-valley-t12-owner-package.xlsx            the owner's statements: a cover sheet, one 12-month statement per
                                                    property on its own sheet, and a Consolidated sheet that adds them
    expected.json, ANSWER_KEY.md                    the right answers, written from the data below (never our parser)

  tests/fixtures/portfolio/ (other shapes of the same data, for the splitter tests)
    rent-roll-property-column.csv   all three properties in one CSV with a Property column and a grand total row
    t12-stacked.xlsx                all three statements stacked on one sheet under "Property:" headings
    rent-roll-bad-grand-total.xlsx  the combined rent roll with a Grand Total that's $100 off (must be an error)

Every name in it (portfolio, properties, codes, residents) is invented and every number is made up. Layouts are generic,
in the style of common property-management exports, not copies of any company's template. No randomness: the same
bytes every run.
"""

from __future__ import annotations

import calendar
import csv
import json
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "samples" / "calder-valley-portfolio"
FIX = ROOT / "tests" / "fixtures" / "portfolio"

PORTFOLIO = "Calder Valley Portfolio"
FICTION = "Fictional sample prepared for Own Your Underwriting. Every property, person, company and number in it is made up."
AS_OF = date(2026, 11, 30)
MONTHS = [date(2025, 12, 1)] + [date(2026, m, 1) for m in range(1, 12)]
MLABEL = [f"{calendar.month_abbr[m.month]} {m.year}" for m in MONTHS]

# name, code, plans (plan, bed/bath, sq ft, market rent, count), unit numbering start, per-unit annual expense scale
PROPERTIES = [
    ("Quillon Ridge", "qlnrdg", [("A1", "1x1", 700, 1150.0, 48), ("B1", "2x2", 1000, 1425.0, 56), ("C1", "3x2", 1250, 1690.0, 16)], 1001, 1.00),
    ("Brannock Court", "brnkct", [("S1", "0x1", 480, 925.0, 8), ("A1", "1x1", 650, 1075.0, 32), ("B1", "2x1", 900, 1295.0, 24)], 101, 0.92),
    ("Tessaly Gardens", "tsslyg", [("A2", "1x1", 720, 1210.0, 40), ("B2", "2x2", 1080, 1520.0, 40), ("C2", "3x2", 1300, 1780.0, 8)], 2101, 1.06),
]


# ---------------------------------------------------------------- rent roll data


def build_units(p: int) -> list[dict]:
    name, code, plans, start, _ = PROPERTIES[p]
    units, i = [], 0
    for plan, bb, sqft, market, count in plans:
        for _ in range(count):
            # Statuses by position, different per property so the three don't look alike.
            k = i + 7 * p
            if i == 0:
                st = "model"
            elif p == 0 and i == 37:
                st = "down"
            elif k % 17 == 5:
                st = "vacant"
            elif k % 23 == 9:
                st = "notice"
            else:
                st = "occupied"
            lives = st in ("occupied", "notice")
            rent = market - (0.0, 15.0, 30.0, 45.0, 10.0)[k % 5] if lives else 0.0
            end_m = (k % 12) + 1
            units.append({
                "unit": str(start + i), "plan": plan, "bedbath": bb, "sqft": sqft, "market": market, "status": st, "rent": rent,
                "tenant": f"Resident {code[:3].upper()}-{i + 1:03d}" if lives else "",
                "code": f"t{p + 1}{i:05d}",
                "start": date(2025 if end_m > 11 else 2026, end_m, 1) if lives else None,
                "end": date(2026 if end_m == 12 else 2027, end_m, 1) - date.resolution if lives else None,
                "move_in": date(2022 + k % 4, (k % 12) + 1, 1) if lives else None,
            })
            i += 1
    return units


def rr_answer(units: list[dict]) -> dict:
    occ = [u for u in units if u["status"] in ("occupied", "notice")]
    return {
        "total_units": len(units),
        "occupied": len(occ),
        "vacant": sum(u["status"] == "vacant" for u in units),
        "non_revenue": sum(u["status"] in ("model", "down") for u in units),
        "market_rent_monthly": round(sum(u["market"] for u in units), 2),
        "inplace_rent_occupied": round(sum(u["rent"] for u in occ), 2),
        "total_sqft": sum(u["sqft"] for u in units),
    }


YARDI_STATUS = {"occupied": "Occupied", "notice": "Notice", "vacant": "Vacant", "model": "Model", "down": "Down"}


def rr_combined(props: list[int], path: Path, grand_offset: float = 0.0) -> None:
    """Several properties in one rent roll: heading row, units, 'Total <code>' row, then a Grand Total."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Rent Roll"
    ws.append(["Rent Roll"])
    ws.append([f"Properties: {', '.join(PROPERTIES[p][1] for p in props)}"])
    ws.append([f"As Of = {AS_OF:%m/%d/%Y}"])
    ws.append([])
    ws.append(["Unit", "Unit Type", "Sq Ft", "Resident", "Name", "Status", "Market Rent", "Actual Rent", "Move In", "Lease Start", "Lease Expiration"])
    ws["A1"].font = Font(bold=True, size=12)
    gs = gm = gr = 0.0
    for p in props:
        name, code = PROPERTIES[p][0], PROPERTIES[p][1]
        units = build_units(p)
        ws.append([f"Property: {code} - {name}"])
        for u in units:
            nm = {"vacant": "VACANT", "model": "MODEL", "down": "DOWN"}.get(u["status"], u["tenant"])
            ws.append([u["unit"], u["plan"], u["sqft"], u["code"] if u["tenant"] else None, nm, YARDI_STATUS[u["status"]], u["market"],
                       u["rent"] if u["rent"] else None, u["move_in"], u["start"], u["end"]])
        s, m, r = sum(u["sqft"] for u in units), sum(u["market"] for u in units), sum(u["rent"] for u in units)
        ws.append([f"Total {code}", None, s, None, None, None, m, r])
        ws.append([])
        gs, gm, gr = gs + s, gm + m, gr + r
    ws.append(["Grand Total", None, gs, None, None, None, gm + grand_offset, gr])
    ws.append([])
    ws.append([FICTION])
    for col, w in zip("ABCDEFGHIJK", (20, 10, 8, 11, 22, 10, 12, 12, 12, 12, 16)):
        ws.column_dimensions[col].width = w
    for row in ws.iter_rows(min_row=6):
        for c in row:
            if hasattr(c.value, "year"):
                c.number_format = "mm/dd/yyyy"
            elif isinstance(c.value, float):
                c.number_format = "#,##0.00"
    wb.save(path)


RP_STATUS = {"occupied": "O", "notice": "NTV", "vacant": "V", "model": "M", "down": "D"}


def rr_property_column(props: list[int], path: Path, grand_total: bool) -> None:
    """One row per unit with the property on every row (status codes, a Total row per file)."""
    rows = [["Rent Roll Detail"], [f"As of {AS_OF:%m/%d/%Y}"], [],
            ["Property", "Unit", "Floorplan", "SQFT", "Status", "Resident Name", "Market Rent", "Lease Rent", "Lease Start", "Lease End"]]
    gs = gm = gr = 0.0
    for p in props:
        name = PROPERTIES[p][0]
        units = build_units(p)
        for u in units:
            rows.append([name, u["unit"], u["plan"], str(u["sqft"]), RP_STATUS[u["status"]], u["tenant"], f"{u['market']:.2f}",
                         f"{u['rent']:.2f}" if u["rent"] else "", f"{u['start']:%m/%d/%Y}" if u["start"] else "",
                         f"{u['end']:%m/%d/%Y}" if u["end"] else ""])
        gs += sum(u["sqft"] for u in units)
        gm += sum(u["market"] for u in units)
        gr += sum(u["rent"] for u in units)
    if grand_total:
        rows.append(["Grand Total", "", "", str(gs), "", "", f"{gm:.2f}", f"{gr:.2f}", "", ""])
    else:
        rows.append(["Total", "", "", str(gs), "", "", f"{gm:.2f}", f"{gr:.2f}", "", ""])
    with open(path, "w", newline="") as f:
        csv.writer(f).writerows(rows)


# ---------------------------------------------------------------- T-12 data

# (account, label, category, kind, base). kind: "gpr" = the units' market rent; "loss" = share of GPR (negative);
# "unit" = $ per unit per year; "mgmt" = share of effective income; "flat" = same every month ($ per year).
LINES = [
    ("4000", "Gross Potential Rent", "gpr", "gpr", 0.0),
    ("4010", "Loss to Lease", "loss_to_lease", "loss", 0.012),
    ("4020", "Vacancy Loss", "vacancy", "loss", 0.045),
    ("4030", "Concessions", "concessions", "loss", 0.006),
    ("4040", "Bad Debt Expense", "bad_debt", "loss", 0.009),
    ("4050", "Model Unit / Down Unit", "non_revenue_units", "loss", 0.008),
    ("4100", "Utility Reimbursement", "other_income", "unit", 540.0),
    ("4110", "Late Fees", "other_income", "unit", 85.0),
    ("4120", "Pet Fees", "other_income", "unit", 60.0),
    ("4130", "Application Fees", "other_income", "unit", 22.0),
    ("6000", "Payroll", "payroll", "unit", 1250.0),
    ("6010", "Payroll Taxes & Benefits", "payroll", "unit", 310.0),
    ("6100", "Repairs & Maintenance", "repairs", "unit", 520.0),
    ("6110", "Make Ready", "turnover", "unit", 260.0),
    ("6200", "Landscaping", "contract_services", "unit", 180.0),
    ("6210", "Pest Control", "contract_services", "unit", 40.0),
    ("6300", "Electric", "utilities", "unit", 210.0),
    ("6310", "Water & Sewer", "utilities", "unit", 640.0),
    ("6400", "Advertising", "marketing", "unit", 95.0),
    ("6500", "Office Supplies", "general_admin", "unit", 75.0),
    ("6510", "Legal & Professional", "general_admin", "unit", 45.0),
    ("6600", "Management Fees", "management_fee", "mgmt", 0.03),
    ("6700", "Real Estate Taxes", "taxes", "flat", 1480.0),
    ("6710", "Property Insurance", "insurance", "flat", 610.0),
    ("7000", "Capital Expenditures", "below_line", "unit", 350.0),
    ("7100", "Mortgage Interest", "below_line", "flat", 2400.0),
]
INCOME = {"gpr", "loss_to_lease", "vacancy", "concessions", "bad_debt", "non_revenue_units", "other_income"}
BELOW = {"below_line"}


def drift(k: int, p: int) -> float:
    """Month k (0-11) multiplier: a slow climb and a bump every fifth month, so T-3 x 4 isn't the T-12."""
    return 0.97 + 0.004 * k + (0.012 if (k + p) % 5 == 0 else 0.0)


def t12_lines(p: int) -> list[dict]:
    """Every line's 12 months, rounded to cents. November's GPR is the rent roll's market rent."""
    units = build_units(p)
    n = len(units)
    mkt = sum(u["market"] for u in units)
    scale = PROPERTIES[p][4]
    gpr = [round(mkt * (0.985 + 0.0015 * (k - 0)) if k < 11 else mkt, 2) for k in range(12)]
    out = []
    for acct, label, cat, kind, base in LINES:
        if kind == "gpr":
            months = gpr
        elif kind == "loss":
            months = [round(-g * base * drift(k, p), 2) for k, g in enumerate(gpr)]
        elif kind == "unit":
            months = [round(base * n * scale / 12 * drift(k, p), 2) for k in range(12)]
        elif kind == "flat":
            months = [round(base * n * scale / 12, 2)] * 12
        else:
            months = None  # management fee: filled in below from effective income
        out.append({"account": f"{acct}-000{p}", "label": label, "category": cat, "kind": kind, "base": base, "months": months})
    egi = [round(sum(l["months"][k] for l in out if l["category"] in INCOME), 2) for k in range(12)]
    for l in out:
        if l["kind"] == "mgmt":
            l["months"] = [round(e * l["base"], 2) for e in egi]
    for l in out:
        l["total"] = round(sum(l["months"]), 2)
    return out


def sums(lines: list[dict], cats) -> list[float]:
    return [round(sum(l["months"][k] for l in lines if l["category"] in cats), 2) for k in range(12)]


def expense_cats(lines: list[dict]) -> set[str]:
    return {l["category"] for l in lines} - INCOME - BELOW


def t12_answer(lines: list[dict]) -> dict:
    inc = round(sum(sums(lines, INCOME)), 2)
    exp = round(sum(sums(lines, expense_cats(lines))), 2)
    t3i = round(sum(sums(lines, INCOME)[-3:]) * 4, 2)
    t3e = round(sum(sums(lines, expense_cats(lines))[-3:]) * 4, 2)
    return {"total_income": inc, "total_expenses": exp, "noi": round(inc - exp, 2), "noi_t3": round(t3i - t3e, 2),
            "below_line": round(sum(sums(lines, BELOW)), 2), "lines": {l["label"]: l["category"] for l in lines}}


SECTIONS = [
    ("RENTAL INCOME", ["gpr", "loss_to_lease", "vacancy", "concessions", "bad_debt", "non_revenue_units"]),
    ("OTHER INCOME", ["other_income"]),
    ("TOTAL INCOME", "income"),
    ("OPERATING EXPENSES", None),
    ("PAYROLL", ["payroll"]),
    ("REPAIRS & MAINTENANCE", ["repairs", "turnover"]),
    ("CONTRACT SERVICES", ["contract_services"]),
    ("UTILITIES", ["utilities"]),
    ("MARKETING", ["marketing"]),
    ("GENERAL & ADMINISTRATIVE", ["general_admin"]),
    ("MANAGEMENT FEES", ["management_fee"]),
    ("TAXES & INSURANCE", ["taxes", "insurance"]),
    ("TOTAL OPERATING EXPENSES", "expense"),
    ("NET OPERATING INCOME", "noi"),
    ("NON-OPERATING", ["below_line"]),
    ("NET CASH FLOW", "cash"),
]


def write_statement(ws, lines: list[dict], header: bool = True) -> None:
    """One 12-month statement under the rows already on the sheet: sections, subtotals, NOI, below-NOI items."""
    if header:
        ws.append(["Account", "Description"] + MLABEL + ["Total"])
    ws.append([None, "INCOME"])
    exp = expense_cats(lines)
    for name, what in SECTIONS:
        if what is None:
            ws.append([None, name])
            continue
        if isinstance(what, str):
            v = {"income": sums(lines, INCOME), "expense": sums(lines, exp)}.get(what)
            if what == "noi":
                v = [round(a - b, 2) for a, b in zip(sums(lines, INCOME), sums(lines, exp))]
            if what == "cash":
                v = [round(a - b - c, 2) for a, b, c in zip(sums(lines, INCOME), sums(lines, exp), sums(lines, BELOW))]
            ws.append([None, name] + v + [round(sum(v), 2)])
            continue
        ws.append([None, name])
        for l in lines:
            if l["category"] in what:
                ws.append([l["account"], l["label"]] + l["months"] + [l["total"]])
        v = sums(lines, set(what))
        ws.append([None, f"Total {name.title()}"] + v + [round(sum(v), 2)])


def money_formats(ws) -> None:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, float):
                c.number_format = "#,##0.00_);(#,##0.00)"
    ws.column_dimensions["B"].width = 30


def t12_package(path: Path) -> None:
    wb = Workbook()
    cover = wb.active
    cover.title = "Cover"
    cover.append([PORTFOLIO])
    cover.append(["Owner's operating statements, December 2025 through November 2026"])
    cover.append([])
    for name, code, *_ in PROPERTIES:
        cover.append([f"{name} ({code})"])
    cover.append(["Consolidated (all three)"])
    cover.append([])
    cover.append([FICTION])
    all_lines = []
    for p, (name, code, *_rest) in enumerate(PROPERTIES):
        lines = t12_lines(p)
        all_lines.append(lines)
        ws = wb.create_sheet(name)
        ws.append([name])
        ws.append(["12 Month Statement"])
        ws.append(["Period = Dec 2025-Nov 2026"])
        ws.append(["Book = Accrual"])
        write_statement(ws, lines)
        money_formats(ws)
    ws = wb.create_sheet("Consolidated")
    ws.append([f"{PORTFOLIO} - Consolidated"])
    ws.append(["12 Month Statement"])
    ws.append(["Period = Dec 2025-Nov 2026"])
    ws.append(["Book = Accrual"])
    write_statement(ws, consolidated_lines(all_lines))
    money_formats(ws)
    wb.save(path)


def consolidated_lines(all_lines: list[list[dict]]) -> list[dict]:
    """The three statements added line by line (same chart of accounts, account numbers without the property suffix)."""
    out = []
    for i, l in enumerate(all_lines[0]):
        months = [round(sum(ls[i]["months"][k] for ls in all_lines), 2) for k in range(12)]
        out.append({**l, "account": l["account"].rsplit("-", 1)[0], "months": months, "total": round(sum(months), 2)})
    return out


def t12_stacked(path: Path) -> None:
    """All three statements on one sheet under 'Property:' headings, one month header at the top."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Income Statement"
    ws.append(["12 Month Income Statement - All Properties"])
    ws.append(["Period = Dec 2025-Nov 2026"])
    ws.append(["Account", "Description"] + MLABEL + ["Total"])
    for p, (name, code, *_rest) in enumerate(PROPERTIES):
        ws.append([f"Property: {name}"])
        write_statement(ws, t12_lines(p), header=False)
        ws.append([])
    money_formats(ws)
    wb.save(path)


# ---------------------------------------------------------------- answers


def answers() -> dict:
    props = {}
    for p, (name, code, *_rest) in enumerate(PROPERTIES):
        props[name] = {"code": code, "rent_roll": rr_answer(build_units(p)), "t12": t12_answer(t12_lines(p))}
    tot = lambda part, key: round(sum(v[part][key] for v in props.values()), 2)  # noqa: E731
    port = {
        "properties": len(props),
        "total_units": int(tot("rent_roll", "total_units")),
        "occupied": int(tot("rent_roll", "occupied")),
        "market_rent_monthly": tot("rent_roll", "market_rent_monthly"),
        "inplace_rent_occupied": tot("rent_roll", "inplace_rent_occupied"),
        "total_income": tot("t12", "total_income"),
        "total_expenses": tot("t12", "total_expenses"),
        "noi": tot("t12", "noi"),
    }
    return {"portfolio": PORTFOLIO, "as_of": AS_OF.isoformat(), "period": f"{MLABEL[0]} to {MLABEL[-1]}", "properties": props, "totals": port,
            "files": {
                "calder-valley-rent-roll-quillon-brannock.xlsx": ["Quillon Ridge", "Brannock Court"],
                "calder-valley-rent-roll-tessaly.csv": ["Tessaly Gardens"],
                "calder-valley-t12-owner-package.xlsx": ["Quillon Ridge", "Brannock Court", "Tessaly Gardens"],
            }}


def answer_key(a: dict) -> str:
    t = a["totals"]
    lines = [
        f"# {PORTFOLIO}: answer key", "", FICTION, "",
        "Three fictional garden communities sold together. Every number below comes from `scripts/make_portfolio_samples.py`, "
        "not from our parser.", "",
        "## What's in the package", "",
        "- `calder-valley-rent-roll-quillon-brannock.xlsx`: Quillon Ridge and Brannock Court in ONE rent roll. Each property starts "
        "with a `Property: <code> - <name>` row and ends with a `Total <code>` row; a `Grand Total` row closes the file.",
        "- `calder-valley-rent-roll-tessaly.csv`: Tessaly Gardens from a different system: a Property column on every row, "
        "status codes (O, NTV, V, M), money as text.",
        "- `calder-valley-t12-owner-package.xlsx`: a cover sheet, one 12-month statement per property on its own sheet "
        "(GL accounts, section subtotals, NOI, capex and mortgage interest below NOI), and a Consolidated sheet that adds them up.",
        "", "## Per property", "",
        "| Property | Units | Occupied | Market rent / mo | In-place rent / mo (occupied) | Total income (T-12) | Operating expenses | NOI (T-12) | Below NOI |",
        "|---|---|---|---|---|---|---|---|---|",
    ]
    for name, v in a["properties"].items():
        r, x = v["rent_roll"], v["t12"]
        lines.append(f"| {name} | {r['total_units']} | {r['occupied']} | {r['market_rent_monthly']:,.2f} | {r['inplace_rent_occupied']:,.2f} | "
                     f"{x['total_income']:,.2f} | {x['total_expenses']:,.2f} | {x['noi']:,.2f} | {x['below_line']:,.2f} |")
    lines.append(f"| **Portfolio** | **{t['total_units']}** | **{t['occupied']}** | **{t['market_rent_monthly']:,.2f}** | "
                 f"**{t['inplace_rent_occupied']:,.2f}** | **{t['total_income']:,.2f}** | **{t['total_expenses']:,.2f}** | **{t['noi']:,.2f}** | |")
    lines += [
        "", "## What the tool should do", "",
        "- Split the combined rent roll into Quillon Ridge and Brannock Court, and tie its Grand Total to the two properties' totals.",
        "- Name Tessaly Gardens from its Property column.",
        "- Read one statement per sheet, skip the cover, and tie the Consolidated sheet's income, expenses and NOI to the three "
        "properties added up.",
        "- Pair each rent roll with its statement by property name, then underwrite each property and roll them up.",
        "- Keep capex and mortgage interest below NOI on every statement.",
        "", "Other shapes of the same data, for tests, are in `tests/fixtures/portfolio/` (all three in one CSV with a Property "
        "column; all three statements stacked on one sheet; a combined rent roll whose Grand Total is $100 off).", "",
    ]
    return "\n".join(lines)


def main() -> None:
    OUT.mkdir(parents=True, exist_ok=True)
    FIX.mkdir(parents=True, exist_ok=True)
    rr_combined([0, 1], OUT / "calder-valley-rent-roll-quillon-brannock.xlsx")
    rr_property_column([2], OUT / "calder-valley-rent-roll-tessaly.csv", grand_total=False)
    t12_package(OUT / "calder-valley-t12-owner-package.xlsx")
    a = answers()
    (OUT / "expected.json").write_text(json.dumps(a, indent=2) + "\n")
    (OUT / "ANSWER_KEY.md").write_text(answer_key(a))
    rr_property_column([0, 1, 2], FIX / "rent-roll-property-column.csv", grand_total=True)
    t12_stacked(FIX / "t12-stacked.xlsx")
    rr_combined([0, 1], FIX / "rent-roll-bad-grand-total.xlsx", grand_offset=100.0)
    print(f"Wrote {OUT} and {FIX}")


if __name__ == "__main__":
    main()
