"""Build tests/fixtures/templates/: made-up acquisitions models in four common layouts, for template fill.

None of these is any real firm's model. Each is the shape analysts commonly build by hand:

- firm-a-inputs-and-tabs.xlsx: an Inputs sheet (labels in B, values in D, a T-12 / T-3 / Year 1 expense block),
  a Rent Roll tab with a 400-row block holding the last deal's units and a Total row, a "T12 Drop" tab for the
  T-12 line by line, and a Summary of SUMIF / COUNTIF formulas, a chart, data validation and a defined name.
- firm-b-one-page.xlsx: one sheet; property, units, an operating statement with T12 / T3 Ann. / Pro Forma columns
  and subtotal formulas.
- firm-c-monthly.xlsx: a category-by-month history (text month headings, a T-12 SUM column, total formulas), with
  a Valuation sheet that reads it.
- firm-d-map-sheet.xlsx: a template that carries its own map on an "OYU Map" sheet, so it needs no map file.

expected.json holds, per template, the map a careful analyst would write by hand (sheet, cell, key, rows). It is
the answer the map helper (oyu/fill_suggest.py) is tested against; it is written from the layouts below, not from
running the helper.

Run: python scripts/make_template_samples.py
"""

from __future__ import annotations

import json
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "tests" / "fixtures" / "templates"

INCOME = [("Gross Potential Rent", "Gross potential rent"), ("Loss to Lease", "Loss-to-lease"), ("Vacancy", "Vacancy loss"),
          ("Concessions", "Concessions"), ("Bad Debt", "Bad debt"), ("Non-Revenue Units", "Non-revenue units"), ("Other Income", "Other income")]
EXPENSE = [("Payroll", "Payroll"), ("Repairs & Maintenance", "Repairs & maintenance"), ("Turnover", "Turnover / make-ready"),
           ("Contract Services", "Contract services"), ("Utilities", "Utilities"), ("Marketing", "Marketing"),
           ("G&A", "General & administrative"), ("Management Fees", "Management fee"), ("Property Taxes", "Real estate taxes"),
           ("Insurance", "Insurance")]
INCOME_KEYS = ["gpr", "loss_to_lease", "vacancy", "concessions", "bad_debt", "non_revenue_units", "other_income"]
EXPENSE_KEYS = ["payroll", "repairs", "turnover", "contract_services", "utilities", "marketing", "general_admin", "management_fee", "taxes", "insurance"]


def firm_a() -> tuple[Workbook, list]:
    wb = Workbook()
    ws = wb.active
    ws.title = "Inputs"
    ws["B2"] = "Deal Inputs"
    rows = [("Property Name", "Old Deal Apartments"), ("Rent Roll Date", None), ("Total Units", 120), ("Total SF", None),
            ("Occupancy", None), ("Avg Market Rent", None), ("Average Rent", None)]
    for i, (label, v) in enumerate(rows, start=4):
        ws.cell(i, 2, label)
        ws.cell(i, 4, v)
    ws["D8"].number_format = "0.0%"
    dv = DataValidation(type="decimal", operator="between", formula1="0", formula2="1")
    ws.add_data_validation(dv)
    dv.add("D8")
    ws["B13"], ws["D13"], ws["E13"], ws["F13"] = "Expenses", "T-12", "T-3 Annualized", "Year 1"
    exp = [("Payroll", "payroll"), ("R&M", "repairs"), ("Utilities", "utilities"), ("Real Estate Taxes", "taxes"),
           ("Insurance", "insurance"), ("Management Fee", "management_fee")]
    for i, (label, _k) in enumerate(exp, start=14):
        ws.cell(i, 2, label)
        ws.cell(i, 6, f"=D{i}*1.03")
    ws["B20"], ws["D20"], ws["E20"], ws["F20"] = "Total Expenses", "=SUM(D14:D19)", "=SUM(E14:E19)", "=SUM(F14:F19)"
    ws["B22"], ws["B23"], ws["B24"] = "T-12 NOI", "Purchase Price", "Going-in Cap"
    ws["D23"], ws["D24"] = 30_000_000, "=IF(D23>0,D22/D23,\"\")"
    wb.defined_names["PurchasePrice"] = DefinedName("PurchasePrice", attr_text="Inputs!$D$23")

    rr = wb.create_sheet("Rent Roll")
    rr["A1"] = "Rent Roll Input (paste values only)"
    heads = ["Unit #", "Unit Type", "SF", "Market Rent", "Lease Rent", "Status", "Lease Start", "Lease End"]
    for c, h in enumerate(heads, start=1):
        rr.cell(3, c, h)
    for i in range(60):  # the last deal's units: must be replaced or cleared, never left behind
        r = 4 + i
        rr.cell(r, 1, f"OLD-{i + 1:03d}")
        rr.cell(r, 2, "1x1")
        rr.cell(r, 3, 700)
        rr.cell(r, 4, 1000)
        rr.cell(r, 5, 990)
        rr.cell(r, 6, "Occupied")
    rr["A404"] = "Total"
    for col in "CDE":
        rr[f"{col}404"] = f"=SUM({col}4:{col}403)"

    drop = wb.create_sheet("T12 Drop")
    drop["A2"], drop["B2"] = "Line Item", "Category"
    for m in range(12):
        drop.cell(2, 3 + m, f"Month {m + 1}")
    drop["O2"] = "Total"
    for r in range(3, 203):
        drop[f"O{r}"] = f"=SUM(C{r}:N{r})"

    s = wb.create_sheet("Summary")
    rng = lambda c: f"'Rent Roll'!{c}4:{c}403"  # noqa: E731
    s["A1"] = "Summary"
    s["A3"], s["B3"] = "Units", f"=COUNTA({rng('A')})"
    s["A4"], s["B4"] = "Occupied", f'=COUNTIF({rng("F")},"Occupied")'
    s["A5"], s["B5"] = "Market rent (monthly)", f"=SUM({rng('D')})"
    s["A6"], s["B6"] = "In-place rent, occupied (monthly)", f'=SUMIF({rng("F")},"Occupied",{rng("E")})'
    cat, tot = "'T12 Drop'!$B$3:$B$202", "'T12 Drop'!$O$3:$O$202"
    s["A8"], s["B8"] = "Payroll (T-12)", f'=SUMIF({cat},"Payroll",{tot})'
    s["A9"], s["B9"] = "Total income (T-12)", "=" + "+".join(f'SUMIF({cat},"{n}",{tot})' for _, n in INCOME)
    s["A10"], s["B10"] = "Total expenses (T-12)", "=" + "+".join(f'SUMIF({cat},"{n}",{tot})' for _, n in EXPENSE)
    s["A11"], s["B11"] = "NOI (T-12)", "=B9-B10"
    s["A12"], s["B12"] = "Going-in cap", "=IF(PurchasePrice>0,B11/PurchasePrice,\"\")"
    chart = BarChart()
    chart.add_data(Reference(s, min_col=2, min_row=9, max_row=11))
    s.add_chart(chart, "D3")

    expected = [("Inputs", "D4", "property_name", None), ("Inputs", "D5", "rent_roll_as_of", None), ("Inputs", "D6", "units", None),
                ("Inputs", "D7", "total_sqft", None), ("Inputs", "D8", "physical_occupancy", None), ("Inputs", "D9", "avg_market_rent", None),
                ("Inputs", "D10", "avg_in_place_rent", None)]
    for i, (_l, k) in enumerate(exp, start=14):
        expected += [("Inputs", f"D{i}", f"t12_{k}", None), ("Inputs", f"E{i}", f"t3a_{k}", None)]
    expected += [("Inputs", "D22", "t12_noi", None)]
    for c, k in zip("ABCDEFGH", ["unit", "floorplan", "sqft", "market_rent", "rent", "status", "lease_start", "lease_end"]):
        expected.append(("Rent Roll", f"{c}4", f"rr.{k}", 400))
    expected += [("T12 Drop", "A3", "t12.label", 200), ("T12 Drop", "B3", "t12.category", 200)]
    for m in range(12):
        expected.append(("T12 Drop", f"{chr(ord('C') + m)}3", f"t12.m{m + 1:02d}", 200))
    return wb, expected


def _statement(ws, top: int, label_col: int, value_cols: list[int], heads: list[str], head_row: int, extra=None) -> dict[str, int]:
    """An operating statement block; returns line key -> row. Subtotals are formulas in every value column."""
    for c, h in zip(value_cols, heads):
        ws.cell(head_row, c, h)
    rows: dict[str, int] = {}
    r = top
    for (label, _n), k in zip(INCOME, INCOME_KEYS):
        ws.cell(r, label_col, label)
        rows[k] = r
        r += 1
    ws.cell(r, label_col, "Effective Gross Income")
    for c in value_cols:
        L = ws.cell(r, c).column_letter
        ws.cell(r, c, f"=SUM({L}{top}:{L}{r - 1})")
    rows["egi"] = r
    r += 1
    first_exp = r
    for (label, _n), k in zip(EXPENSE, EXPENSE_KEYS):
        ws.cell(r, label_col, label)
        rows[k] = r
        r += 1
    ws.cell(r, label_col, "Total Operating Expenses")
    for c in value_cols:
        L = ws.cell(r, c).column_letter
        ws.cell(r, c, f"=SUM({L}{first_exp}:{L}{r - 1})")
    rows["opex"] = r
    r += 1
    ws.cell(r, label_col, "Net Operating Income")
    for c in value_cols:
        L = ws.cell(r, c).column_letter
        ws.cell(r, c, f"={L}{rows['egi']}-{L}{rows['opex']}")
    rows["noi"] = r
    if extra:
        extra(rows)
    return rows


def firm_b() -> tuple[Workbook, list]:
    wb = Workbook()
    ws = wb.active
    ws.title = "Model"
    ws["A1"] = "Acquisition Model"
    ws["A3"], ws["A4"], ws["A5"] = "Property", "Units", "Rent Roll As Of"
    ws["A8"] = "Operating Statement"
    rows = _statement(ws, 9, 1, [3, 4, 5], ["T12", "T3 Ann.", "Pro Forma"], 8)
    for k, r in rows.items():
        if k not in ("egi", "opex", "noi"):
            ws.cell(r, 5, f"=C{r}*1.03")  # Year-one assumptions are the firm's, not ours
    ws.cell(rows["noi"] + 2, 1, "Value at a 5.25% cap")
    ws.cell(rows["noi"] + 2, 3, f"=C{rows['noi']}/0.0525")
    expected = [("Model", "B3", "property_name", None), ("Model", "B4", "units", None), ("Model", "B5", "rent_roll_as_of", None)]
    for k in INCOME_KEYS + EXPENSE_KEYS:
        expected += [("Model", f"C{rows[k]}", f"t12_{k}", None), ("Model", f"D{rows[k]}", f"t3a_{k}", None)]
    return wb, expected, rows


def firm_c() -> tuple[Workbook, list]:
    wb = Workbook()
    ws = wb.active
    ws.title = "Historicals"
    ws["B3"] = "Trailing Operating History"
    months = ["Dec-25", "Jan-26", "Feb-26", "Mar-26", "Apr-26", "May-26", "Jun-26", "Jul-26", "Aug-26", "Sep-26", "Oct-26", "Nov-26"]
    ws["A5"] = "Account"
    rows = _statement(ws, 6, 1, list(range(2, 14)), months, 5)
    ws["N5"] = "T-12"
    for r in range(6, rows["noi"] + 1):
        ws[f"N{r}"] = f"=SUM(B{r}:M{r})"
    v = wb.create_sheet("Valuation")
    v["A1"], v["B1"] = "T-12 NOI", f"=Historicals!N{rows['noi']}"
    v["A2"], v["B2"] = "Cap rate", 0.055
    v["A3"], v["B3"] = "Value", "=B1/B2"
    expected = [("Historicals", "B5", "t12m.months", None)]
    expected += [("Historicals", f"B{rows[k]}", f"t12m.{k}", None) for k in INCOME_KEYS + EXPENSE_KEYS]
    return wb, expected, rows


def firm_d() -> tuple[Workbook, list]:
    wb = Workbook()
    ws = wb.active
    ws.title = "Deal"
    ws["A1"], ws["A2"], ws["A3"] = "Name", "Unit count", "NOI"
    u = wb.create_sheet("Units")
    for c, h in enumerate(["Unit", "Rent", "Occupied?"], start=1):
        u.cell(1, c, h)
    u["E1"], u["F1"] = "Occupied rent", "=SUMPRODUCT(B2:B301,C2:C301)"
    m = wb.create_sheet("OYU Map")
    entries = [("Deal", "B1", "property_name", None), ("Deal", "B2", "units", None), ("Deal", "B3", "t12_noi", None),
               ("Units", "A2", "rr.unit", 300), ("Units", "B2", "rr.rent", 300), ("Units", "C2", "rr.occupied", 300)]
    m.append(["sheet", "cell", "key", "rows"])
    for e in entries:
        m.append(list(e))
    return wb, entries


def main() -> None:
    OUT.mkdir(parents=True, exist_ok=True)
    a, ea = firm_a()
    b, eb, rows_b = firm_b()
    c, ec, rows_c = firm_c()
    d, ed = firm_d()
    for name, wb in (("firm-a-inputs-and-tabs.xlsx", a), ("firm-b-one-page.xlsx", b), ("firm-c-monthly.xlsx", c), ("firm-d-map-sheet.xlsx", d)):
        wb.save(OUT / name)
    exp = {
        "firm-a-inputs-and-tabs.xlsx": {"map": ea, "summary": {"units": "Summary!B3", "occupied": "Summary!B4", "market": "Summary!B5",
                                                                "inplace": "Summary!B6", "payroll": "Summary!B8", "income": "Summary!B9",
                                                                "expenses": "Summary!B10", "noi": "Summary!B11"}},
        "firm-b-one-page.xlsx": {"map": eb, "noi_t12": f"Model!C{rows_b['noi']}", "noi_t3": f"Model!D{rows_b['noi']}",
                                 "egi_t12": f"Model!C{rows_b['egi']}", "opex_t12": f"Model!C{rows_b['opex']}"},
        "firm-c-monthly.xlsx": {"map": ec, "noi_t12": f"Historicals!N{rows_c['noi']}", "value": "Valuation!B3",
                                "payroll_row": rows_c["payroll"]},
        "firm-d-map-sheet.xlsx": {"map": ed, "occupied_rent": "Units!F1"},
    }
    (OUT / "expected.json").write_text(json.dumps(exp, indent=1) + "\n")
    print(f"Wrote 4 templates and expected.json to {OUT}")


if __name__ == "__main__":
    main()
