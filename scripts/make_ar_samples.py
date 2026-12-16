"""Build synthetic A/R aging reports in shapes other than the Wrenfield Commons detail report.

One made-up 14-resident property ("Cedarline Court"), written three ways:

- cedarline-delinquency.csv: one row per resident, money as text ("$1,234.56"), buckets "Current / 31-60 / 61-90 /
  90+", a "Total Balance" column, no prepaid column (a negative balance is a credit), former residents marked by
  status, a "Totals" row, and title lines above the header.
- cedarline-aging-sections.xlsx: "Current Residents" and "Former Residents" sections, the over-90 money split into
  "91-120" and "Over 120" (read together as over 90), a "Prepaid" column, "Subtotal" rows and a "Grand Total".
- cedarline-aging-broken.xlsx: the sections file with one resident's 31-60 cell changed after the totals were
  printed, so the Current Residents subtotal and the Grand Total no longer tie (must be an error, never fixed).

expected.json holds the right answers, computed from the data below, never from the parser.
Every name and number is invented.
"""

from __future__ import annotations

import csv
import json
from pathlib import Path

from openpyxl import Workbook

OUT = Path(__file__).resolve().parent.parent / "tests" / "fixtures" / "ar"
PROPERTY = "Cedarline Court (synthetic)"
AS_OF = "11/30/2026"

# unit, resident name, status, 0-30, 31-60, 61-90, 91-120, over 120, prepaid (<= 0)
RESIDENTS = [
    ("A-101", "Okafor, Dana", "Current", 1245.00, 0.0, 0.0, 0.0, 0.0, 0.0),
    ("A-104", "Lindqvist, Petra", "Current", 0.0, 0.0, 0.0, 0.0, 0.0, -310.00),
    ("A-108", "Barros, Tomas", "Notice", 1380.50, 1380.50, 0.0, 0.0, 0.0, 0.0),
    ("A-112", "Whitcombe, Jo", "Current", 95.00, 0.0, 0.0, 0.0, 0.0, 0.0),
    ("B-203", "Nakashima, Ren", "Current", 1510.00, 1510.00, 1510.00, 410.00, 0.0, 0.0),
    ("B-207", "Adeyemi, Clara", "Current", 0.0, 0.0, 0.0, 0.0, 0.0, -1495.00),
    ("B-210", "Fairbanks, Lou", "Current", 62.75, 0.0, 0.0, 0.0, 0.0, 0.0),
    ("C-301", "Ortega-Shaw, Mia", "Notice", 1625.00, 0.0, 0.0, 0.0, 0.0, 0.0),
    ("C-306", "Dubrovnik, Sam", "Current", 0.0, 0.0, 0.0, 0.0, 0.0, -45.00),
    ("C-311", "Pemberton, Ava", "Current", 1290.00, 1290.00, 0.0, 0.0, 0.0, 0.0),
    ("A-110", "Halloran, Gus", "Former", 0.0, 0.0, 0.0, 1820.00, 2405.60, 0.0),
    ("B-201", "Sato-Rivera, Kim", "Former", 0.0, 0.0, 975.00, 0.0, 0.0, 0.0),
    ("C-304", "Mbeki, Lars", "Former", 0.0, 0.0, 0.0, 0.0, 3160.25, 0.0),
    ("C-309", "Quintero, Elle", "Former", 0.0, 0.0, 0.0, 0.0, 0.0, -120.00),
]
CURRENT = [r for r in RESIDENTS if r[2] != "Former"]
FORMER = [r for r in RESIDENTS if r[2] == "Former"]
BROKEN_UNIT, BROKEN_DELTA = "C-311", 100.00  # its 31-60 cell is raised by this after the totals were printed


def buckets(r) -> list[float]:
    return [r[3], r[4], r[5], round(r[6] + r[7], 2)]


def money(v: float) -> str:
    return f"-${-v:,.2f}" if v < 0 else f"${v:,.2f}"


def write_csv(path: Path) -> None:
    with path.open("w", newline="") as fh:
        w = csv.writer(fh)
        w.writerow([PROPERTY])
        w.writerow([f"Delinquency Report as of {AS_OF}"])
        w.writerow([])
        w.writerow(["Unit", "Tenant", "Status", "Current", "31-60", "61-90", "90+", "Total Balance"])
        for r in RESIDENTS:
            b = buckets(r)
            if r[8]:  # no prepaid column: a credit shows as a negative current balance
                b = [r[8], 0.0, 0.0, 0.0]
            w.writerow([r[0], r[1], r[2]] + [money(v) for v in b] + [money(round(sum(b), 2))])
        tb = [round(sum(buckets(r)[i] for r in RESIDENTS), 2) for i in range(4)]
        tb[0] = round(tb[0] + sum(r[8] for r in RESIDENTS), 2)
        w.writerow(["Totals", "", ""] + [money(v) for v in tb] + [money(round(sum(tb), 2))])


def write_sections(path: Path, broken: bool = False) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Aging"
    ws.append([PROPERTY])
    ws.append(["Resident Aging Summary"])
    ws.append([f"As Of: {AS_OF}"])
    ws.append([])
    ws.append(["Unit", "Name", "Status", "0-30", "31-60", "61-90", "91-120", "Over 120", "Prepaid", "Balance"])
    grand = [0.0] * 6
    for title, group in (("Current Residents", CURRENT), ("Former Residents", FORMER)):
        ws.append([title])
        sub = [0.0] * 6
        for r in group:
            vals = list(r[3:9])
            sub = [round(a + b, 2) for a, b in zip(sub, vals)]
            if broken and r[0] == BROKEN_UNIT:
                vals[1] = round(vals[1] + BROKEN_DELTA, 2)
            ws.append([r[0], r[1], r[2]] + vals + [round(sum(vals), 2)])
        ws.append(["Subtotal", None, None] + sub + [round(sum(sub), 2)])
        ws.append([])
        grand = [round(a + b, 2) for a, b in zip(grand, sub)]
    ws.append(["Grand Total", None, None] + grand + [round(sum(grand), 2)])
    wb.save(path)


def expected() -> dict:
    def totals(group):
        b = [round(sum(buckets(r)[i] for r in group), 2) for i in range(4)]
        pre = round(sum(r[8] for r in group), 2)
        return {"buckets": b, "owed": round(sum(b), 2), "prepaid": pre, "net": round(sum(b) + pre, 2),
                "owing": sum(1 for r in group if sum(buckets(r)) > 0)}

    return {
        "property": PROPERTY,
        "as_of": "2026-11-30",
        "residents": len(RESIDENTS),
        "current": len(CURRENT),
        "past": len(FORMER),
        "all": totals(RESIDENTS),
        "current_totals": totals(CURRENT),
        "past_totals": totals(FORMER),
        "over_60_current": round(sum(r[5] + r[6] + r[7] for r in CURRENT), 2),
        "by_unit_net": {r[0]: round(sum(buckets(r)) + r[8], 2) for r in RESIDENTS},
        "broken": {"unit": BROKEN_UNIT, "delta": BROKEN_DELTA},
    }


def main() -> None:
    OUT.mkdir(parents=True, exist_ok=True)
    write_csv(OUT / "cedarline-delinquency.csv")
    write_sections(OUT / "cedarline-aging-sections.xlsx")
    write_sections(OUT / "cedarline-aging-broken.xlsx", broken=True)
    (OUT / "expected.json").write_text(json.dumps(expected(), indent=2) + "\n")
    print(f"wrote {OUT}")


if __name__ == "__main__":
    main()
