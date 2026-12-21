"""oyu-portfolio: several properties in, one portfolio workbook (plus each property's own workbook) out.

    oyu-portfolio --rent-roll combined-rent-roll.xlsx --rent-roll tessaly.csv --t12 owner-package.xlsx --out portfolio.xlsx

A file may hold one property or several (a multi-property export is split by its 'Property:' headings, its Property
column, or one sheet per property). Rent rolls and T-12s are paired by the property name the files print; use --pair
for two files that don't print matching names. Files are read and never kept.
"""

from __future__ import annotations

import argparse
import io
import re
import sys
import zipfile
from datetime import date
from pathlib import Path

from .coa import DEFAULT_MAPPING, load_mapping
from .pipeline import count_words


def safe_name(name: str, fallback: str) -> str:
    """A file-name-safe version of a printed property name (only plain characters; never made up)."""
    s = re.sub(r"[^A-Za-z0-9 .,&()'-]", "", name or "").strip(" .")[:80].strip()
    return s or fallback


def property_workbooks(pf) -> list[tuple[str, bytes]]:
    """(file name, bytes) of each property's full one-property workbook."""
    from .workbook import to_workbook

    out, used = [], set()
    for i, p in enumerate(pf.properties, start=1):
        base = f"P{i} {safe_name(p.name, 'property')} underwriting"
        name = base
        k = 2
        while name.lower() in used:
            name, k = f"{base} ({k})", k + 1
        used.add(name.lower())
        out.append((f"{name}.xlsx", to_workbook(p.report)))
    return out


def portfolio_zip(pf) -> tuple[bytes, str]:
    """The portfolio workbook and every property's workbook in one zip (for the web app), and the zip's name."""
    from .portfolio_book import to_portfolio_workbook

    title = safe_name(pf.name or "", "") or "Portfolio"
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr(f"{title} underwriting.xlsx", to_portfolio_workbook(pf))
        for name, data in property_workbooks(pf):
            z.writestr(f"properties/{name}", data)
    return buf.getvalue(), f"{title} underwriting.zip"


def main(argv: list[str] | None = None) -> int:
    from .portfolio import process_portfolio
    from .portfolio_book import to_portfolio_workbook
    from .thresholds import load_thresholds

    p = argparse.ArgumentParser(prog="oyu-portfolio", description="Underwrite several properties as one portfolio: each property from its own "
                                "rent roll and T-12, rolled up, with the price and loan split across them.")
    p.add_argument("--rent-roll", type=Path, action="append", default=[], help="A rent roll (.xlsx, .csv or text .pdf). Repeat for each file; "
                   "one file may hold several properties")
    p.add_argument("--t12", type=Path, action="append", default=[], help="A T-12 operating statement. Repeat for each file; one file may hold "
                   "several properties (one sheet each, or 'Property:' headings)")
    p.add_argument("--pair", nargs=2, type=Path, action="append", default=[], metavar=("RENT_ROLL", "T12"),
                   help="A rent roll and a T-12 for the same property, paired by you (use when the files don't print matching names)")
    p.add_argument("--name", default="", help="The portfolio's name (default: the property names as the files print them)")
    p.add_argument("--out", type=Path, default=Path("portfolio underwriting.xlsx"), help="Portfolio workbook (default: 'portfolio underwriting.xlsx')")
    p.add_argument("--no-property-workbooks", action="store_true", help="Don't write each property's own workbook next to the portfolio one")
    p.add_argument("--as-of", type=date.fromisoformat, default=None, help="Rent roll as-of date, YYYY-MM-DD (default: the date each rent roll prints)")
    p.add_argument("--mapping", type=Path, help="Your chart-of-accounts mapping file (.csv; see oyu --export-mapping)")
    p.add_argument("--thresholds", type=Path, metavar="CSV", help="Your warning thresholds (see oyu --export-thresholds)")
    a = p.parse_args(argv)
    if not a.rent_roll and not a.t12 and not a.pair:
        p.error("give --rent-roll and --t12 files (repeat each), or --pair RENT_ROLL T12")
    rd = lambda f: (f.read_bytes(), f.name)  # noqa: E731
    try:
        mapping = load_mapping(a.mapping.read_bytes(), a.mapping.name) if a.mapping else DEFAULT_MAPPING
        thresholds = load_thresholds(a.thresholds.read_bytes()) if a.thresholds else None
        pf = process_portfolio(rent_rolls=[rd(f) for f in a.rent_roll], t12s=[rd(f) for f in a.t12],
                               pairs=[(rd(r), rd(t)) for r, t in a.pair], as_of=a.as_of, mapping=mapping, thresholds=thresholds, name=a.name)
    except (ValueError, OSError) as e:
        print(f"oyu-portfolio: {e}", file=sys.stderr)
        return 2
    a.out.write_bytes(to_portfolio_workbook(pf))
    written = [a.out]
    if not a.no_property_workbooks:
        for name, data in property_workbooks(pf):
            out = a.out.with_name(f"{a.out.stem} - {name}")
            out.write_bytes(data)
            written.append(out)
    print(f"{'Property':32} {'Units':>6} {'Occupancy':>10} {'NOI':>14}  From")
    for x in pf.properties:
        mv = {m.name: m.value for _, m in x.report.metrics}
        noi = next((v for k, v in mv.items() if k.startswith("NOI (T-") and "T-3" not in k), None)
        occ = mv.get("Physical occupancy")
        print(f"{(x.name or 'Not printed')[:32]:32} {mv.get('Total units') or '':>6} {f'{occ:.1%}' if occ is not None else '':>10} "
              f"{f'{noi:,.0f}' if noi is not None else '':>14}  {'; '.join(s for s in (x.rr_from, x.t12_from) if s)}")
    print()
    for prop, f in pf.all_flags:
        if f.severity != "info":
            print(f"[{f.severity}] {prop}: {f.message} {f.ref}")
    for w in written:
        print(f"Wrote {w}")
    n = len(pf.properties)
    print(f"{n} {'property' if n == 1 else 'properties'}, "
          f"{count_words(len(pf.errors), sum(f.severity == 'warning' for _, f in pf.all_flags))}")
    return 1 if pf.errors else 0


if __name__ == "__main__":
    sys.exit(main())
