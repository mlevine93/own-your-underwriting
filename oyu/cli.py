"""Command line: oyu --rent-roll rr.xlsx --t12 t12.xlsx --out underwriting.xlsx"""

from __future__ import annotations

import argparse
import sys
from datetime import date
from pathlib import Path

from .pipeline import process, to_workbook


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(prog="oyu", description="Standardize a multifamily rent roll and T-12 into one traceable workbook.")
    p.add_argument("--rent-roll", type=Path, help="Rent roll (.xlsx or .csv)")
    p.add_argument("--t12", type=Path, help="T-12 operating statement (.xlsx or .csv)")
    p.add_argument("--out", type=Path, default=Path("underwriting.xlsx"), help="Output workbook (default: underwriting.xlsx)")
    p.add_argument("--as-of", type=date.fromisoformat, default=None, help="Rent roll as-of date, YYYY-MM-DD (default: today)")
    a = p.parse_args(argv)
    if not a.rent_roll and not a.t12:
        p.error("give --rent-roll, --t12, or both")
    report = process(
        rent_roll=(a.rent_roll.read_bytes(), a.rent_roll.name) if a.rent_roll else None,
        t12=(a.t12.read_bytes(), a.t12.name) if a.t12 else None,
        as_of=a.as_of,
    )
    a.out.write_bytes(to_workbook(report))
    for section, m in report.metrics:
        if m.value is None:
            continue
        v = f"{m.value:.1%}" if ("%" in m.name or "occupancy" in m.name.lower() or "ratio" in m.name.lower() or " vs " in m.name) else f"{m.value:,.0f}"
        print(f"{section:12} {m.name:48} {v:>14}")
    print()
    for f in report.flags:
        if f.severity != "info":
            print(f"[{f.severity}] {f.message} {f.ref}")
    print(f"\nWrote {a.out}  ({len(report.errors)} errors, {sum(f.severity == 'warning' for f in report.flags)} warnings)")
    return 1 if report.errors else 0


if __name__ == "__main__":
    sys.exit(main())
