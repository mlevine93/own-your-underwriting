"""Build synthetic rent rolls with subsidized / affordable units, written three ways.

One made-up 12-unit property ("Alder Commons") with a mix of market-rate, Section 8 voucher, LIHTC and
project-based units:

- alder-subsidy-column.xlsx: a "Subsidy" column names the program (or says Market / is blank).
- alder-status-words.csv: no subsidy column; the program is written into the status ("Occupied - Section 8").
- alder-hap-charges.xlsx: one row per lease charge; subsidized units have a resident "rent" charge plus a
  "hap" charge paid by the housing authority. Contract rent = rent + hap.

expected.json holds the right answers, computed from the data below, never from the parser.
All names, programs and rents are invented.
"""

from __future__ import annotations

import csv
import json
from datetime import date
from pathlib import Path

from openpyxl import Workbook

OUT = Path(__file__).resolve().parent.parent / "tests" / "fixtures" / "subsidy"
PROPERTY = "Alder Commons (synthetic)"

# unit, plan, sq ft, market rent, kind, contract rent, program (None = market rate), resident share, lease start, lease end
# For subsidized units: contract rent = resident share + HAP. Market-rate units pay the whole contract rent.
UNITS = [
    ("101", "A1", 640, 1350.0, "occupied", 1325.0, None, None, date(2026, 1, 1), date(2026, 12, 31)),
    ("102", "A1", 640, 1350.0, "occupied", 1350.0, "Section 8", 410.0, date(2025, 9, 1), date(2026, 8, 31)),
    ("103", "A1", 640, 1350.0, "vacant", None, None, None, None, None),
    ("104", "A1", 650, 1375.0, "occupied", 1180.0, "LIHTC 60% AMI", 1180.0, date(2026, 3, 1), date(2027, 2, 28)),
    ("105", "A1", 640, 1350.0, "occupied", 1300.0, None, None, date(2025, 11, 1), date(2026, 10, 31)),
    ("106", "A1", 640, 1350.0, "occupied", 1350.0, "HCV Voucher", 295.0, date(2026, 6, 1), date(2027, 5, 31)),
    ("201", "B2", 960, 1795.0, "occupied", 1750.0, None, None, date(2026, 2, 1), date(2027, 1, 31)),
    ("202", "B2", 960, 1795.0, "occupied", 1795.0, "Project-Based HAP", 520.0, date(2025, 7, 1), date(2026, 6, 30)),
    ("203", "B2", 960, 1795.0, "occupied", 1440.0, "LIHTC 50% AMI", 1440.0, date(2026, 4, 1), date(2027, 3, 31)),
    ("204", "B2", 975, 1825.0, "occupied", 1795.0, None, None, date(2026, 8, 1), date(2027, 7, 31)),
    ("205", "B2", 960, 1795.0, "vacant", None, None, None, None, None),
    ("206", "B2", 960, 1795.0, "occupied", 1725.0, None, None, date(2025, 12, 1), date(2026, 11, 30)),
]
# How each program is written in the status column of the CSV, and which charge code its subsidy uses.
STATUS_WORD = {"Section 8": "Occupied - Sec 8", "LIHTC 60% AMI": "Occupied-LIHTC", "HCV Voucher": "Current - Voucher",
               "Project-Based HAP": "Occupied HAP", "LIHTC 50% AMI": "Notice - LIHTC"}


def hap(u) -> float:
    return u[5] - u[7]


def expected() -> dict:
    occ = [u for u in UNITS if u[4] == "occupied"]
    sub = [u for u in UNITS if u[6]]
    mr_occ = [u for u in occ if not u[6]]
    ltl_mr = sum(u[3] - u[5] for u in mr_occ)
    return {
        "total_units": len(UNITS),
        "occupied": len(occ),
        "vacant": sum(u[4] == "vacant" for u in UNITS),
        "market_rent_monthly": sum(u[3] for u in UNITS),
        "inplace_rent_occupied": sum(u[5] for u in occ),
        "loss_to_lease_monthly": sum(u[3] - u[5] for u in occ),
        "subsidized_units": [u[0] for u in sub],
        "subsidized_market_rent": sum(u[3] for u in sub),
        "subsidized_inplace_rent": sum(u[5] for u in sub),
        "market_rate_inplace_rent": sum(u[5] for u in mr_occ),
        "market_rate_loss_to_lease": ltl_mr,
        "market_rate_loss_to_lease_pct": ltl_mr / sum(u[3] for u in mr_occ),
        "hap_units": [u[0] for u in sub if hap(u) > 0],
        # The charge-code file only shows a subsidy where a HAP charge exists; tax-credit units with no HAP
        # charge look market-rate there, so that file has its own expected split.
        "hap_file_market_rate_inplace_rent": sum(u[5] for u in occ if not (u[6] and hap(u) > 0)),
        "hap_file_subsidized_inplace_rent": sum(u[5] for u in occ if u[6] and hap(u) > 0),
        "hap_amounts": {u[0]: hap(u) for u in sub if hap(u) > 0},
        "units": [u[0] for u in UNITS],
    }


def subsidy_column() -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Rent Roll"
    ws.append([PROPERTY])  # title sits right on top of the header, no blank row
    ws.append(["Unit", "Floorplan", "Sq Ft", "Status", "Subsidy", "Market Rent", "Lease Rent", "Lease Start", "Lease End"])
    for i, u in enumerate(UNITS):
        program = u[6] or ("Market" if i % 2 else None)  # market-rate units say "Market" or leave it blank
        ws.append([u[0], u[1], u[2], u[4].title(), program, u[3], u[5], u[8], u[9]])
    ws.append(["Total", None, None, None, None, sum(u[3] for u in UNITS), sum(u[5] or 0 for u in UNITS)])
    wb.save(OUT / "alder-subsidy-column.xlsx")


def status_words() -> None:
    with open(OUT / "alder-status-words.csv", "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["Unit #", "Unit Type", "Sq. Ft.", "Status", "Market", "Actual Rent", "Move In", "Lease Expiration"])
        for u in UNITS:
            status = STATUS_WORD[u[6]] if u[6] else u[4].title()
            w.writerow([u[0], u[1], u[2], status, f"{u[3]:,.2f}", "" if u[5] is None else f"{u[5]:,.2f}",
                        u[8].strftime("%m/%d/%Y") if u[8] else "", u[9].strftime("%m/%d/%Y") if u[9] else ""])


def hap_charges() -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Rent Roll"
    ws.append([PROPERTY])
    ws.append(["Rent Roll with Lease Charges"])  # title sits right on top of the header, no blank row
    ws.append(["Unit", "Unit Type", "Sq Ft", "Resident", "Market Rent", "Charge Code", "Amount", "Lease From", "Lease To"])
    for i, u in enumerate(UNITS):
        if u[4] == "vacant":
            ws.append([u[0], u[1], u[2], "VACANT", u[3], None, None, None, None])
            continue
        share = u[7] if u[6] else u[5]
        ws.append([u[0], u[1], u[2], f"Resident {i + 1:02d}", u[3], "rent", share, u[8], u[9]])
        if u[6] and hap(u) > 0:
            ws.append([None, None, None, None, None, "hap", hap(u)])
        if u[0] in ("101", "201"):
            ws.append([None, None, None, None, None, "pet", 35.0])
    wb.save(OUT / "alder-hap-charges.xlsx")


def main() -> None:
    OUT.mkdir(parents=True, exist_ok=True)
    subsidy_column()
    status_words()
    hap_charges()
    files = ["alder-subsidy-column.xlsx", "alder-status-words.csv", "alder-hap-charges.xlsx"]
    (OUT / "expected.json").write_text(json.dumps({"files": files, **expected()}, indent=2) + "\n", encoding="utf-8")
    print(f"Wrote {len(files)} files to {OUT}")


if __name__ == "__main__":
    main()
