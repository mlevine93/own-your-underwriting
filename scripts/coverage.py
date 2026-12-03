"""Score the parser on the synthetic property-management export files in tests/fixtures/pms/.

For each file it compares the parser's output to expected.json (built from the generator's
data, not from the parser) and reports:
- Rent rolls: whether it parsed, and which of 7 headline numbers came out right.
- T-12s: whether it parsed, the share of line items mapped to the right category with no flag,
  and whether income, expenses and NOI match the right answers.

Run: python scripts/coverage.py [--json out.json]
"""

from __future__ import annotations

import argparse
import json
from datetime import date
from pathlib import Path

from oyu.readers import read_path
from oyu.rentroll import parse_rent_roll
from oyu.t12 import parse_t12

FIX = Path(__file__).resolve().parent.parent / "tests" / "fixtures" / "pms"
RR_METRICS = {
    "total_units": "Total units",
    "occupied": "Occupied units",
    "vacant": "Vacant units",
    "non_revenue": "Non-revenue units (model/down)",
    "market_rent_monthly": "Market rent, all units (monthly)",
    "inplace_rent_occupied": "In-place rent, occupied units (monthly)",
    "total_sqft": "Total rentable sq ft",
}
T12_METRICS = {"total_income": "Total income (T-12)", "total_expenses": "Total operating expenses (T-12)", "noi": "NOI (T-12)"}


def _metric(result, name):
    try:
        return result.metric(name)
    except KeyError:
        return 0.0 if "Non-revenue" in name else None  # the parser omits this metric when it finds none


def score_rent_roll(name: str, exp: dict, as_of: date) -> dict:
    try:
        rr = parse_rent_roll(read_path(FIX / name), as_of=as_of)
    except ValueError as e:
        return {"file": name, "parsed": False, "error": str(e), "correct": 0, "of": len(RR_METRICS), "wrong": list(RR_METRICS)}
    wrong = {}
    for key, metric in RR_METRICS.items():
        got = _metric(rr.result, metric)
        if got is None or abs(got - exp[key]) > 0.01:
            wrong[key] = {"expected": exp[key], "got": got}
    errors = sum(f.severity == "error" for f in rr.result.flags)
    warnings = sum(f.severity == "warning" for f in rr.result.flags)
    return {"file": name, "parsed": True, "correct": len(RR_METRICS) - len(wrong), "of": len(RR_METRICS), "wrong": wrong, "error_flags": errors, "warning_flags": warnings}


def score_t12(name: str, exp: dict) -> dict:
    lines = exp["lines"]
    try:
        t = parse_t12(read_path(FIX / name))
    except ValueError as e:
        return {"file": name, "parsed": False, "error": str(e), "clean": 0, "of": len(lines), "totals_right": 0}
    flagged = {f.ref for f in t.result.flags if f.severity in ("error", "warning") and f.ref}
    found = {i.label: i for i in t.items}
    clean, problems = 0, {}
    for label, cat in lines.items():
        it = found.get(label)
        if it is None:
            problems[label] = "not read as a line item"
        elif it.category != cat:
            problems[label] = f"mapped to {it.category}, should be {cat}"
        elif it.row_ref in flagged or (it.total_ref and it.total_ref in flagged):
            problems[label] = "right category but flagged"
        else:
            clean += 1
    extra = [i.label for i in t.items if i.label not in lines]
    totals = {}
    for key, metric in T12_METRICS.items():
        got = t.result.metric(metric)
        totals[key] = {"expected": exp[key], "got": round(got, 2), "right": abs(got - exp[key]) <= 1.0}
    noi_tie = any("NOI ties" in f.message for f in t.result.flags)
    return {
        "file": name, "parsed": True, "clean": clean, "of": len(lines), "problems": problems, "extra_items": extra,
        "totals": totals, "totals_right": sum(v["right"] for v in totals.values()), "noi_ties_to_file": noi_tie,
        "file_has_noi_row": exp["file_has_noi_row"],
        "error_flags": sum(f.severity == "error" for f in t.result.flags),
        "warning_flags": sum(f.severity == "warning" for f in t.result.flags),
    }


def run() -> dict:
    exp = json.loads((FIX / "expected.json").read_text())
    as_of = date.fromisoformat(exp["as_of"])
    rr = [score_rent_roll(n, e, as_of) for n, e in exp["rent_rolls"].items()]
    t12 = [score_t12(n, e) for n, e in exp["t12s"].items()]
    lines_clean = sum(r["clean"] for r in t12)
    lines_total = sum(r["of"] for r in t12)
    return {
        "rent_rolls": rr,
        "t12s": t12,
        "summary": {
            "files": len(rr) + len(t12),
            "files_parsed": sum(r["parsed"] for r in rr + t12),
            "rent_roll_numbers_right": f"{sum(r['correct'] for r in rr)}/{sum(r['of'] for r in rr)}",
            "rent_rolls_fully_right": sum(r["correct"] == r["of"] for r in rr),
            "t12_lines_mapped_clean": f"{lines_clean}/{lines_total}",
            "t12_lines_mapped_clean_pct": round(100 * lines_clean / lines_total, 1),
            "t12s_with_income_expense_noi_right": sum(r.get("totals_right") == 3 for r in t12),
        },
    }


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--json")
    args = ap.parse_args()
    out = run()
    for r in out["rent_rolls"]:
        status = f"{r['correct']}/{r['of']} right" if r["parsed"] else f"FAILED: {r['error']}"
        print(f"RR   {r['file']:<26} {status}")
        if r["parsed"]:
            for k, v in r["wrong"].items():
                print(f"       {k}: expected {v['expected']}, got {v['got']}")
    for r in out["t12s"]:
        if not r["parsed"]:
            print(f"T12  {r['file']:<26} FAILED: {r['error']}")
            continue
        print(f"T12  {r['file']:<26} {r['clean']}/{r['of']} lines clean, income/opex/NOI right: {r['totals_right']}/3, {r['error_flags']} errors, {r['warning_flags']} warnings")
        for k, v in r["totals"].items():
            if not v["right"]:
                print(f"       {k}: expected {v['expected']:,.2f}, got {v['got']:,.2f}")
        for k, v in r["problems"].items():
            print(f"       {k}: {v}")
        if r["extra_items"]:
            print(f"       extra items read as lines: {r['extra_items']}")
    print("SUMMARY", json.dumps(out["summary"], indent=2))
    if args.json:
        Path(args.json).write_text(json.dumps(out, indent=2, default=str))


if __name__ == "__main__":
    main()
