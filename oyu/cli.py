"""Command line: oyu --rent-roll rr.xlsx --t12 t12.xlsx --out underwriting.xlsx"""

from __future__ import annotations

import argparse
import re
import sys
from datetime import date
from pathlib import Path

from .coa import DEFAULT_MAPPING, load_mapping
from .pipeline import process, to_workbook


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(prog="oyu", description="Standardize a multifamily rent roll and T-12 into one traceable workbook.")
    p.add_argument("files", nargs="*", type=Path, help="Or just the files: oyu rent-roll.xlsx t12.xlsx (a file is read as the T-12 when its name says t12, t-12, ttm, operating or statement)")
    p.add_argument("--rent-roll", type=Path, help="Rent roll (.xlsx, .csv or text-based .pdf)")
    p.add_argument("--t12", type=Path, help="T-12 operating statement (.xlsx, .csv or text-based .pdf)")
    p.add_argument("--out", type=Path, default=Path("underwriting.xlsx"), help="Output workbook (default: underwriting.xlsx)")
    p.add_argument("--as-of", type=date.fromisoformat, default=None, help="Rent roll as-of date, YYYY-MM-DD (default: the date printed on the rent roll, else today)")
    p.add_argument("--tax-bill", type=Path, help="Property tax bill (text .pdf): total tax, assessed value, millage, shown next to Quick Underwrite rows 11 and 15")
    p.add_argument("--insurance-quote", type=Path, help="Insurance quote (text .pdf): premium, insured value, deductibles, shown next to Quick Underwrite row 12")
    p.add_argument("--loan-quote", type=Path, help="Loan quote or term sheet (text .pdf): amount, rate or spread, amortization, IO, lender limits, shown next to their inputs")
    p.add_argument("--om-ai", action="store_true", help="Also let Claude read the OM with your own Anthropic API key (ANTHROPIC_API_KEY or `ant auth login`). "
                   "The PDF is sent to Anthropic's API. Every value must quote its page, checked by code; unchecked values are warnings, not used")
    p.add_argument("--docs-ai", action="store_true", help="Also let Claude read the tax bill / insurance quote / loan quote (scanned ones too) with your own "
                   "Anthropic API key. Each PDF is sent to Anthropic's API. Same page + quote check as --om-ai; the rules reader wins")
    p.add_argument("--labels-ai", action="store_true", help="Let Claude sort the words (T-12 line names, unit statuses, charge codes, column headers) with your own Anthropic API key. "
                   "Only those words are sent to Anthropic's API: no dollars, unit numbers, names or files. Code still does every number. "
                   "Add --export-mapping FILE to keep the answers, so the next deal doesn't ask again")
    p.add_argument("--ar", type=Path, help="A/R aging / delinquency report (.xlsx, .csv or text .pdf): an AR Aging tab, each current resident checked against the rent roll balance")
    p.add_argument("--om", type=Path, help="Offering memo or broker package (text .pdf): its facts and financial summary go on a Broker vs Actual tab")
    p.add_argument("--market-address", metavar="ADDRESS", help="Pull free public market data (Census, BLS, HUD, FRED) for this address onto a Market tab. "
                   "The address is sent to the U.S. Census geocoder; only county / tract codes go to the other sources. Keys: see docs/MARKET.md")
    p.add_argument("--market-county", metavar="FIPS", help="Same, from a 5-digit county FIPS code instead of an address (no address leaves your machine)")
    p.add_argument("--market-file", type=Path, help="Your own market export (.xlsx/.csv: period rows with asking rent, vacancy, inventory, deliveries, "
                   "absorption, rent growth...). Shown as printed on the Market tab")
    p.add_argument("--market-offline", action="store_true", help="Market data from the copies saved on this machine only; fetch nothing")
    p.add_argument("--market-no-cache", action="store_true", help="Don't save market data responses on this machine (default: ~/.cache/oyu/market, or OYU_MARKET_CACHE)")
    p.add_argument("--mapping", type=Path, help="Your chart-of-accounts mapping file (.csv, see --export-mapping)")
    p.add_argument("--fill", type=Path, metavar="TEMPLATE", help="Your own model (.xlsx/.xlsm): write our numbers into a copy of it (see docs/TEMPLATES.md)")
    p.add_argument("--fill-map", type=Path, metavar="CSV", help="Which cell gets which number: sheet,cell,key[,rows]. Not needed if your template has an OYU Map sheet or names its input cells oyu_<key>")
    p.add_argument("--suggest-map", type=Path, metavar="TEMPLATE", help="Draft a fill map from your template's own labels and write it as a CSV (to --out, or '<template> map (draft).csv'), then exit. Check it, then use it with --fill-map")
    p.add_argument("--overwrite-formulas", action="store_true", help="With --fill: also write into mapped cells that hold a formula (default: skip them)")
    p.add_argument("--export-mapping", type=Path, metavar="FILE", help="Write the mapping in use (built-in rules, or --mapping) to FILE and exit. With --labels-ai, run the deal and write it with Claude's answers added")
    p.add_argument("--inputs", type=Path, metavar="CSV", help="Your underwriting inputs and return targets (key,value; see --export-inputs). Types them into the workbook, "
                   "solves the most you can pay and prints the offer (docs/OFFER.md)")
    p.add_argument("--export-inputs", type=Path, metavar="FILE", help="Write a blank inputs file with every input explained, to FILE and exit")
    p.add_argument("--thresholds", type=Path, metavar="CSV", help="Your warning thresholds (key,value). Change when a check warns; never changes a number (see --export-thresholds)")
    p.add_argument("--export-thresholds", type=Path, metavar="FILE", help="Write every warning threshold in use, with its source or why we picked it, to FILE and exit")
    a = p.parse_args(argv)
    from .thresholds import export_thresholds, load_thresholds

    try:
        thresholds = load_thresholds(a.thresholds.read_bytes()) if a.thresholds else None
    except (ValueError, OSError) as e:
        print(f"oyu: {e}", file=sys.stderr)
        return 2
    if a.export_thresholds:
        a.export_thresholds.write_text(export_thresholds(thresholds))
        print(f"Wrote {a.export_thresholds}. Change a value in Excel, then pass it back with --thresholds.")
        return 0
    mapping = load_mapping(a.mapping.read_bytes(), a.mapping.name) if a.mapping else DEFAULT_MAPPING
    if a.export_mapping and not a.labels_ai:
        a.export_mapping.write_text(mapping.to_csv())
        print(f"Wrote {a.export_mapping}. Edit it in Excel, then pass it back with --mapping.")
        return 0
    if a.export_inputs:
        from .offer import inputs_csv

        a.export_inputs.write_text(inputs_csv())
        print(f"Wrote {a.export_inputs}. Fill in the value column in Excel, then pass it back with --inputs.")
        return 0
    if a.suggest_map:
        from .fill_suggest import suggest_map, suggestions_csv

        try:
            sugg = suggest_map(a.suggest_map.read_bytes())
        except (ValueError, OSError) as e:
            print(f"oyu: {e}", file=sys.stderr)
            return 2
        out = a.out if a.out != Path("underwriting.xlsx") else a.suggest_map.with_name(f"{a.suggest_map.stem} map (draft).csv")
        if out.suffix.lower() != ".csv":
            print("oyu: with --suggest-map, --out should be a .csv file.", file=sys.stderr)
            return 2
        out.write_text(suggestions_csv(sugg))
        checks = sum(s.check for s in sugg)
        print(f"Wrote {out}: {len(sugg)} cell(s) or block(s) drafted from your template's labels"
              + (f", {checks} marked CHECK" if checks else "") + ". Look it over (the why column says where each came from), fix what's off, "
              "then fill with --fill-map. Keep it with your template, or paste it into a sheet called OYU Map inside the template.")
        return 0
    for f in a.files:
        is_t12 = bool(re.search(r"t[\s_-]?12|ttm|operating|statement|p\s?&\s?l", f.name.lower()))
        if is_t12 and not a.t12:
            a.t12 = f
        elif not is_t12 and not a.rent_roll:
            a.rent_roll = f
        else:
            p.error(f"can't tell whether {f.name} is the rent roll or the T-12; use --rent-roll and --t12")
    if not a.rent_roll and not a.t12:
        p.error("give --rent-roll, --t12, or both")
    if a.inputs and a.fill:
        p.error("--inputs types into our workbook and --fill into yours; run them one at a time")
    if a.inputs and not a.t12:
        p.error("--inputs needs a T-12: the forecast starts from its income and expenses")
    if a.om_ai and not a.om:
        p.error("--om-ai reads the file given with --om; add --om your-om.pdf")
    if a.docs_ai and not (a.tax_bill or a.insurance_quote or a.loan_quote):
        p.error("--docs-ai reads the files given with --tax-bill, --insurance-quote or --loan-quote; add one")
    if a.market_address and a.market_county:
        p.error("give --market-address or --market-county, not both")
    if a.labels_ai:
        from .labels_ai import SENT

        print(f"Claude is sorting the words. {SENT}", file=sys.stderr)
    market = None
    if a.market_address or a.market_county:
        from .market import Http, default_cache_dir, fetch_market

        if a.market_address and not a.market_offline:
            print("Market data: sending the address to the U.S. Census geocoder, then county / tract codes to Census, BLS, HUD and FRED. "
                  "Your files stay on this machine.", file=sys.stderr)
        try:
            market = fetch_market(a.market_address, a.market_county,
                                  http=Http(None if a.market_no_cache else default_cache_dir(), offline=a.market_offline))
        except ValueError as e:
            print(f"oyu: {e}", file=sys.stderr)
            return 2
    try:
        report = process(
            rent_roll=(a.rent_roll.read_bytes(), a.rent_roll.name) if a.rent_roll else None,
            t12=(a.t12.read_bytes(), a.t12.name) if a.t12 else None,
            as_of=a.as_of,
            mapping=mapping,
            thresholds=thresholds,
            om=(a.om.read_bytes(), a.om.name) if a.om else None,
            om_ai=a.om_ai,
            docs_ai=a.docs_ai,
            labels_ai=a.labels_ai,
            docs=[(f.read_bytes(), f.name, kind) for f, kind in ((a.tax_bill, "tax"), (a.insurance_quote, "insurance"), (a.loan_quote, "loan")) if f],
            ar=(a.ar.read_bytes(), a.ar.name) if a.ar else None,
            market=market,
            market_file=(a.market_file.read_bytes(), a.market_file.name) if a.market_file else None,
        )
    except (ValueError, OSError) as e:
        # A plain message, not a Python traceback: most users aren't developers.
        print(f"oyu: {e}", file=sys.stderr)
        return 2
    if a.labels_ai and a.export_mapping:
        from .labels_ai import learn

        a.export_mapping.write_text(learn(mapping, report.labels or []).to_csv())
        print(f"Wrote {a.export_mapping}: your mapping with the words sorted on this deal. Pass it back with --mapping.")
    if a.fill:
        from .fill import deal_values, fill_template, load_fill_map

        out = a.out if a.out != Path("underwriting.xlsx") else a.fill.with_name(f"{a.fill.stem} (filled){a.fill.suffix}")
        if out.resolve() == a.fill.resolve():
            print("oyu: --out must be a new file; the template is never overwritten.", file=sys.stderr)
            return 2
        if out.suffix.lower() != a.fill.suffix.lower():
            print(f"oyu: --out should end in {a.fill.suffix} like the template.", file=sys.stderr)
            return 2
        try:
            fmap = load_fill_map(a.fill_map.read_bytes(), a.fill_map.name) if a.fill_map else None
            res = fill_template(a.fill.read_bytes(), deal_values(report), fmap, a.overwrite_formulas)
        except (ValueError, OSError) as e:
            print(f"oyu: {e}", file=sys.stderr)
            return 2
        out.write_bytes(res.data)
        print(res.report())
        fill_errors = sum(sev == "error" for sev, _ in res.problems)
        a.out = out
    elif a.inputs:
        from .offer import DoesNotTie, load_inputs, offer_text, to_offer_workbook

        fill_errors = 0
        try:
            inp = load_inputs(a.inputs.read_bytes())
            price = inp.pop("price", None)
            data = to_offer_workbook(report, inp, price, {k: f"Your inputs file, {a.inputs.name}" for k in inp})
            offer = offer_text(report, inp, price)
        except (ValueError, OSError, DoesNotTie) as e:
            print(f"oyu: {e}", file=sys.stderr)
            return 2
        a.out.write_bytes(data)
        print(offer + "\n")
    else:
        fill_errors = 0
        a.out.write_bytes(to_workbook(report))
    ar_rows = [("A/R aging", m) for m in report.ar.metrics] if getattr(report, "ar", None) is not None else []
    for section, m in report.metrics + ar_rows:
        if m.value is None:
            continue
        v = f"{m.value:.1%}" if ("%" in m.name or "occupancy" in m.name.lower() or "ratio" in m.name.lower() or " vs " in m.name) else (f"{m.value:,.2f}" if "per sq ft" in m.name.lower() else f"{m.value:,.0f}")
        print(f"{section:12} {m.name:48} {v:>14}")
    print()
    for f in report.flags:
        if f.severity != "info":
            print(f"[{f.severity}] {f.message} {f.ref}")
    print(f"\nWrote {a.out}  ({report.flag_summary})")
    if fill_errors:
        print(f"{fill_errors} fill problem(s) above: the filled model is missing data until they're fixed.")
    return 1 if report.errors or fill_errors else 0


if __name__ == "__main__":
    sys.exit(main())
