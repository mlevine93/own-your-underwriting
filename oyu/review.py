"""What the review screen shows, built from a Report. No web framework here, so the same code runs in the
FastAPI apps (oyu/web.py, oyu/hosted/app.py) and in the visitor's browser on the "try it" page (oyu/browser.py)."""

from __future__ import annotations

import json

from .coa import CATEGORIES, DEFAULT_MAPPING, Mapping, load_mapping
from .pipeline import Report


def build_mapping(mf: tuple[bytes, str] | None, overrides: str | None, saved_lines: dict[str, str] | None = None) -> Mapping:
    """Mapping in use: uploaded file (or built-in rules), then saved team lines, then on-screen overrides.
    Raises ValueError / JSONDecodeError for anything it can't read."""
    m = load_mapping(mf[0], mf[1]) if mf else DEFAULT_MAPPING
    if saved_lines:
        m = m.with_lines(saved_lines)
    if overrides:
        ov = json.loads(overrides)
        if not isinstance(ov, dict):
            raise ValueError("overrides must be an object of line item -> category")
        m = m.with_lines({str(k): str(v) for k, v in ov.items()})
    return m


UNITS_KEY = "__units__"  # inside the overrides JSON: rent roll statuses set on the review screen, unit -> status


def split_overrides(overrides: str | None) -> tuple[str | None, dict[str, str] | None]:
    """(T-12 line overrides as JSON, unit statuses). Unit statuses ride in the same form field so every endpoint gets them."""
    if not overrides:
        return overrides, None
    ov = json.loads(overrides)
    if not isinstance(ov, dict) or UNITS_KEY not in ov:
        return overrides, None
    units = ov.pop(UNITS_KEY)
    if not isinstance(units, dict):
        raise ValueError("unit statuses must be an object of unit -> status")
    return json.dumps(ov), {str(k): str(v) for k, v in units.items()}


def review_payload(report: Report) -> dict:
    """What the review screen needs: summary, flags, T-12 lines and the category list."""
    P = report.t12.period if report.t12 else "T-12"
    A = report.t12.annual if report.t12 else "T-12"
    wanted = ("Total units", "Physical occupancy", "Leased %", "Exposure %", "Market rent, all units (monthly)", "Subsidized / affordable units", "In-place rent, subsidized units (monthly)", "Concessions, occupied units (monthly)", f"Total income ({P})", f"Total operating expenses ({P})", f"NOI ({P})",
              f"NOI ({A})", "NOI (T-3 annualized)")
    summary = []
    for _, m in report.metrics:
        if m.name in wanted and m.value is not None:
            pct = "occupancy" in m.name.lower() or "%" in m.name
            summary.append({"name": m.name, "value": m.value, "text": f"{m.value:.1%}" if pct else f"{m.value:,.0f}"})
    if report.rent_roll and report.rent_roll.as_of:
        summary.insert(0, {"name": "Rent roll as of", "value": None, "text": report.rent_roll.as_of.isoformat()})
    summary.append({"name": "Flags", "value": None, "text": f"{len(report.errors)} errors, {sum(f.severity == 'warning' for f in report.flags)} warnings"})
    flagged = {f.ref for f in report.flags if f.severity in ("error", "warning") and f.ref}
    lines = []
    if report.t12:
        for it in report.t12.items:
            lines.append({
                "label": it.label, "section": it.section or "", "category": it.category, "reason": it.reason,
                "total": it.total, "row_ref": it.row_ref,
                "needs_review": it.category is None or it.category.startswith("unmapped") or it.row_ref in flagged or (bool(it.total_ref) and it.total_ref in flagged),
            })
    units = []
    if report.rent_roll:
        for u in report.rent_roll.units:
            units.append({
                "unit": u.unit, "status": u.status, "raw_status": u.raw_status, "market_rent": u.market_rent, "rent": u.rent,
                "lease_end": u.lease_end.isoformat() if u.lease_end else ("MTM" if u.month_to_month else ""), "row_ref": u.row_ref,
                "needs_review": u.status == "unknown" or u.row_ref in flagged or any(r in flagged for r in u.refs.values() if r),
            })
    return {
        "summary": summary,
        "units": units,
        "flags": [{"severity": f.severity, "file": {"rent_roll": "Rent roll", "om": "Offering memo", "docs": "Quotes and bills", "ar": "A/R aging"}.get(f.source, "T-12"), "message": _for_web(f.message), "ref": f.ref}
                  for f in report.flags if f.severity != "info"],
        # The good news too: a user starts trusting the tool when they see it tie out.
        "checks": [{"name": ("Rent roll: " if f.source == "rent_roll" else "T-12: ") + f.message.split(" ties to ")[0], "result": "OK",
                    "detail": f"Ties to {f.message.split(' ties to ', 1)[1].rstrip('.')}" + (f" ({f.ref})" if f.ref else "")}
                   for f in report.flags if f.severity == "info" and " ties to " in f.message]
                  + [{"name": c.name, "result": c.result.upper(), "detail": _check_detail(c)} for c in report.checks],
        "lines": lines,
        "period": P,
        "categories": [{"key": k, "name": n, "group": g} for k, n, g in CATEGORIES],
    }


def _for_web(message: str) -> str:
    """Flag text written for the command line, reworded for the web page."""
    return message.replace("in a mapping file (oyu --export-mapping)", "with \"Download my mapping file\" to reuse your choices")


def _check_detail(c) -> str:
    if c.difference is None:
        return c.basis
    fmt = (lambda v: f"{v:.1%}") if c.is_pct else (lambda v: f"{v:,.0f}")
    diff = f"{c.difference * 100:+.1f} pts" if c.is_pct else f"{c.difference:+.1%}"
    return f"Rent roll {fmt(c.rent_roll)}, T-12 {fmt(c.t12)}: {diff} (OK if {c.tolerance})"
