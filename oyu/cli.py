"""Command line: oyu --rent-roll rr.xlsx --t12 t12.xlsx --out underwriting.xlsx"""

from __future__ import annotations

import argparse
import sys
from datetime import date
from pathlib import Path

from .coa import DEFAULT_MAPPING, load_mapping
from .pipeline import process, to_workbook


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(prog="oyu", description="Standardize a multifamily rent roll and T-12 into one traceable workbook.")
    p.add_argument("--rent-roll", type=Path, help="Rent roll (.xlsx, .csv or text-based .pdf)")
    p.add_argument("--t12", type=Path, help="T-12 operating statement (.xlsx, .csv or text-based .pdf)")
    p.add_argument("--out", type=Path, default=Path("underwriting.xlsx"), help="Output workbook (default: underwriting.xlsx)")
    p.add_argument("--as-of", type=date.fromisoformat, default=None, help="Rent roll as-of date, YYYY-MM-DD (default: the date printed on the rent roll, else today)")
    p.add_argument("--mapping", type=Path, help="Your chart-of-accounts mapping file (.csv, see --export-mapping)")
    p.add_argument("--export-mapping", type=Path, metavar="FILE", help="Write the mapping in use (built-in rules, or --mapping) to FILE and exit")
    a = p.parse_args(argv)
    mapping = load_mapping(a.mapping.read_bytes(), a.mapping.name) if a.mapping else DEFAULT_MAPPING
    if a.export_mapping:
        a.export_mapping.write_text(mapping.to_csv())
        print(f"Wrote {a.export_mapping}. Edit it in Excel, then pass it back with --mapping.")
        return 0
    if not a.rent_roll and not a.t12:
        p.error("give --rent-roll, --t12, or both")
    report = process(
        rent_roll=(a.rent_roll.read_bytes(), a.rent_roll.name) if a.rent_roll else None,
        t12=(a.t12.read_bytes(), a.t12.name) if a.t12 else None,
        as_of=a.as_of,
        mapping=mapping,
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
