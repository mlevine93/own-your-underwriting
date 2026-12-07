"""Build synthetic rent rolls for three export shapes that used to fool the parser.

One made-up 16-unit property ("Juniper Court") is written out three ways:

- juniper-cover-page.xlsx: a report-info sheet comes first, the unit table is on the second sheet.
- juniper-subtotals.xlsx: a recap block above the header, units grouped by building and floorplan with
  "<plan> Subtotal" and "Building <n> Total" rows, and a Grand Total row.
- juniper-future-residents.csv: applicant and future-resident rows listed under the unit they will move into,
  month-to-month leases spelled three ways, and less common status words (Offline, Make Ready, Staff).

expected.json holds the right answers, computed from the data below, never from the parser.
All names and rents are invented.
"""

from __future__ import annotations

import csv
import json
from datetime import date
from pathlib import Path

from openpyxl import Workbook

OUT = Path(__file__).resolve().parent.parent / "tests" / "fixtures" / "edge"
PROPERTY = "Juniper Court (synthetic)"

# unit, building, plan, sq ft, market rent, status as printed, kind, rent, lease start, lease end (or MTM text)
# kind: occupied | vacant | non_revenue
UNITS = [
    ("1101", "1", "S1", 520, 1195.0, "Occupied", "occupied", 1150.0, date(2025, 6, 1), date(2026, 5, 31)),
    ("1102", "1", "S1", 520, 1195.0, "Notice", "occupied", 1125.0, date(2025, 1, 1), date(2025, 12, 31)),
    ("1103", "1", "S1", 525, 1210.0, "Vacant", "vacant", None, None, None),
    ("1104", "1", "S1", 520, 1195.0, "Occupied", "occupied", 1195.0, date(2024, 9, 1), "Month-to-Month"),
    ("1201", "1", "A2", 760, 1525.0, "Occupied", "occupied", 1480.0, date(2025, 8, 15), date(2026, 8, 14)),
    ("1202", "1", "A2", 760, 1525.0, "Make Ready", "vacant", None, None, None),
    ("1203", "1", "A2", 765, 1540.0, "Occupied", "occupied", 1540.0, date(2025, 11, 1), date(2026, 10, 31)),
    ("1204", "1", "A2", 760, 1525.0, "Model", "non_revenue", None, None, None),
    ("2101", "2", "A2", 760, 1525.0, "Occupied", "occupied", 1450.0, date(2024, 3, 1), "MTM"),
    ("2102", "2", "A2", 760, 1525.0, "Offline", "non_revenue", None, None, None),
    ("2103", "2", "A2", 770, 1550.0, "Occupied", "occupied", 1515.0, date(2026, 2, 1), date(2027, 1, 31)),
    ("2201", "2", "B3", 1080, 1975.0, "Occupied", "occupied", 1925.0, date(2025, 7, 1), date(2026, 6, 30)),
    ("2202", "2", "B3", 1080, 1975.0, "Vacant - Pending Move In", "vacant", None, None, None),
    ("2203", "2", "B3", 1090, 1995.0, "Staff", "non_revenue", 0.0, None, None),
    ("2204", "2", "B3", 1080, 1975.0, "Occupied", "occupied", 1890.0, date(2023, 5, 1), "M-T-M"),
    ("2205", "2", "B3", 1080, 1975.0, "Occupied", "occupied", 1975.0, date(2026, 4, 1), date(2027, 3, 31)),
]
# Rows that are not units: someone moving into a unit listed above. (unit, status, market, rent, start, end)
FUTURE = [
    ("1102", "Applicant", 1220.0, 1220.0, date(2026, 1, 15), date(2027, 1, 14)),
    ("1103", "Future", 1210.0, 1210.0, date(2026, 12, 15), date(2027, 12, 14)),
    ("2202", "Pending Move In", 1995.0, 1995.0, date(2026, 12, 1), date(2027, 11, 30)),
]


def expected() -> dict:
    occ = [u for u in UNITS if u[6] == "occupied"]
    return {
        "total_units": len(UNITS),
        "occupied": len(occ),
        "vacant": sum(u[6] == "vacant" for u in UNITS),
        "non_revenue": sum(u[6] == "non_revenue" for u in UNITS),
        "market_rent_monthly": sum(u[4] for u in UNITS),
        "inplace_rent_occupied": sum(u[7] for u in occ),
        "loss_to_lease_monthly": sum(u[4] - u[7] for u in occ),
        "total_sqft": sum(u[3] for u in UNITS),
        "month_to_month": sum(isinstance(u[9], str) for u in UNITS),
        "future_rows": len(FUTURE),
        "units": [u[0] for u in UNITS],
    }


def all_rent() -> float:
    return sum(u[7] or 0.0 for u in UNITS)


def cell_date(d):
    return d.strftime("%m/%d/%Y") if isinstance(d, date) else d


def cover_page() -> None:
    wb = Workbook()
    info = wb.active
    info.title = "Report Info"
    info.append([PROPERTY])
    info.append(["Property", "As of", "Prepared by"])
    info.append(["Juniper Court", "11/30/2026", "Leasing office"])
    info.append(["Unit details are on the next sheet."])
    ws = wb.create_sheet("Units")
    ws.append(["Unit", "Floorplan", "SF", "Unit Status", "Market Rent", "Lease Rent", "Lease Start", "Lease End"])
    for u in UNITS:
        ws.append([u[0], u[2], u[3], u[5], u[4], u[7], u[8], u[9]])
    ws.append(["Total", None, None, None, sum(u[4] for u in UNITS), all_rent()])
    wb.save(OUT / "juniper-cover-page.xlsx")


def subtotals() -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Rent Roll"
    ws.append([PROPERTY])
    ws.append(["Total Units", len(UNITS), None, "Occupied Units", expected()["occupied"], None, "Vacant Units", expected()["vacant"]])
    ws.append(["Total Market Rent", sum(u[4] for u in UNITS), None, "Total Rent", all_rent()])
    ws.append([])
    ws.append(["Bldg", "Unit", "Plan", "Sq Ft", "Status", "Market Rent", "Rent", "Lease From", "Lease To"])
    groups: dict[tuple[str, str], list] = {}
    for u in UNITS:
        groups.setdefault((u[1], u[2]), []).append(u)
    current_bldg = None
    for (bldg, plan), us in groups.items():
        if current_bldg is not None and bldg != current_bldg:
            done = [u for u in UNITS if u[1] == current_bldg]
            ws.append([None, f"Building {current_bldg} Total", None, sum(u[3] for u in done), None, sum(u[4] for u in done), sum(u[7] or 0 for u in done)])
        current_bldg = bldg
        for u in us:
            ws.append([u[1], u[0], u[2], u[3], u[5], u[4], u[7], u[8], u[9]])
        ws.append([bldg, f"{plan} Subtotal", None, sum(u[3] for u in us), None, sum(u[4] for u in us), sum(u[7] or 0 for u in us)])
    done = [u for u in UNITS if u[1] == current_bldg]
    ws.append([None, f"Building {current_bldg} Total", None, sum(u[3] for u in done), None, sum(u[4] for u in done), sum(u[7] or 0 for u in done)])
    ws.append(["Grand Total", None, None, sum(u[3] for u in UNITS), None, sum(u[4] for u in UNITS), all_rent()])
    wb.save(OUT / "juniper-subtotals.xlsx")


def future_residents() -> None:
    future = {f[0]: f for f in FUTURE}
    with open(OUT / "juniper-future-residents.csv", "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["Unit #", "Unit Type", "Sq. Ft.", "Status", "Market", "Actual Rent", "Move In", "Lease Expiration"])
        for u in UNITS:
            w.writerow([u[0], u[2], u[3], u[5], f"{u[4]:,.2f}", "" if u[7] is None else f"{u[7]:,.2f}", cell_date(u[8]) or "", cell_date(u[9]) or ""])
            if u[0] in future:
                f = future[u[0]]
                w.writerow([f[0], u[2], u[3], f[1], f"{f[2]:,.2f}", f"{f[3]:,.2f}", cell_date(f[4]), cell_date(f[5])])
        w.writerow(["Grand Total", "", "", "", f"{sum(u[4] for u in UNITS):,.2f}", f"{all_rent():,.2f}", "", ""])


def main() -> None:
    OUT.mkdir(parents=True, exist_ok=True)
    cover_page()
    subtotals()
    future_residents()
    e = expected()
    files = ["juniper-cover-page.xlsx", "juniper-subtotals.xlsx", "juniper-future-residents.csv"]
    (OUT / "expected.json").write_text(json.dumps({"files": files, **e}, indent=2) + "\n", encoding="utf-8")
    print(f"Wrote {len(files)} files to {OUT}")


if __name__ == "__main__":
    main()
