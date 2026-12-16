"""Every number that decides when a check warns, in one place, with where it comes from.

Each threshold is one of two kinds:

- "source": a published lender rule, cited by document and section. We only use these where the
  rule says what our check says (for example, Freddie Mac's 5% vacancy and collection loss floor).
- "default": our own starting point. No published norm says "warn at this number", so we say so in
  the output and let you change it. Defaults decide when a flag shows; they never change a number.

Change any of them with a thresholds file (CSV with columns key,value), e.g.
`oyu rr.xlsx t12.xlsx --thresholds my-thresholds.csv`. `oyu --export-thresholds FILE` writes the
current set with each one's basis. A blank value turns off a check that can be turned off.
"""

from __future__ import annotations

import csv
import io
from collections.abc import Iterator
from contextlib import contextmanager
from contextvars import ContextVar
from dataclasses import dataclass

FREDDIE_17_2K = ("Freddie Mac Multifamily Seller/Servicer Guide, Chapter 17, Section 17.2(k) \"Vacancy/collection loss\": "
                 "\"The vacancy and collection loss rate used in underwriting may not be less than 5 percent.\" "
                 "https://mf.freddiemac.com/docs/chapters/mf_guide_ch_17.pdf")
FANNIE_107_01 = ("Fannie Mae Multifamily Selling and Servicing Guide, Part II, Chapter 1, Section 107.01 \"Residential Occupancy\": "
                 "85% physical occupancy and 70% economic occupancy, on the Commitment Date and for the 3 months before. "
                 "https://mfguide.fanniemae.com/node/3041")


@dataclass(frozen=True)
class Threshold:
    key: str
    default: float | None  # None = the check is off unless you set a value
    unit: str  # "share" (0.05 = 5%), "points" (0.05 = 5 points of GPR), "times", "months", "year", "years", "dollars"
    what: str  # what the number does, in plain words
    basis: str  # "source" or "default"
    why: str  # the citation, or why we picked this default
    can_turn_off: bool = False


THRESHOLDS: tuple[Threshold, ...] = (
    # ---- rent roll vs T-12 (oyu/reconcile.py) ----
    Threshold("recon_gpr_tolerance", 0.05, "share", "GPR check: rent roll market rent vs T-12 gross potential rent may differ by this share before it warns.",
              "default", "Our starting point; no published norm. Market rents move during a year, so the T-12 and today's rent roll rarely match exactly."),
    Threshold("recon_vacancy_tolerance_pts", 0.05, "points", "Vacancy check: rent roll vacant units vs T-12 last-month vacancy loss, in points of GPR.",
              "default", "Our starting point; no published norm. One month of vacancy loss vs one day's vacant units can differ by a few move-ins."),
    Threshold("recon_non_revenue_tolerance_pts", 0.03, "points", "Non-revenue check: model/down/employee units on the rent roll vs the T-12 line, in points of GPR.",
              "default", "Our starting point; no published norm. Set tighter than vacancy because non-revenue units change rarely."),
    Threshold("recon_net_rent_tolerance", 0.05, "share", "Net rent check: rent roll in-place rent vs T-12 last-month net rental income.",
              "default", "Our starting point; no published norm. Delinquency, concessions and timing all move this a few percent."),
    Threshold("recon_big_gap_multiple", 3, "times", "A reconciliation gap this many times its tolerance is an error, not a warning.",
              "default", "Our starting point. At 3x (15% on GPR) the two files usually aren't the same property, units or period."),
    Threshold("recon_close_share", 0.8, "share", "A check that passes but uses more than this share of its tolerance shows as CLOSE.",
              "default", "Our starting point, so a pass right on the line gets a look. Display only; it never turns a pass into a warning."),
    # ---- lender rules (sourced) ----
    Threshold("agency_min_vacancy_collection_loss", 0.05, "share",
              "Info flag when the T-12's vacancy plus bad debt (collection loss) is under this share of GPR: an agency lender will underwrite at least this much.",
              "source", FREDDIE_17_2K, can_turn_off=True),
    Threshold("agency_min_physical_occupancy", 0.85, "share",
              "Info flag when rent roll physical occupancy is under this share: below the Fannie Mae minimum for a DUS loan.",
              "source", FANNIE_107_01, can_turn_off=True),
    # ---- T-12 (oyu/t12.py) ----
    Threshold("t12_bad_debt_warn_share", None, "share", "Warn when bad debt is more than this share of GPR (T-12 and T-3 each). Off unless you set it.",
              "default", "Off by default: we found no published benchmark for \"too much\" bad debt. We show bad debt as % of GPR for the T-12 and T-3 "
              "side by side so a trend shows. Set your own line here.", can_turn_off=True),
    Threshold("t12_t3_swing_share", 0.5, "share", "Warn when a line's last 3 months x 4 differs from its 12-month pace by more than this share (and the floor below).",
              "default", "Our starting point; no published norm. Catches lumpy bills (taxes, insurance) and one-offs that make T-3 annualized wrong for a line."),
    Threshold("t12_t3_swing_floor_dollars", 1000, "dollars", "...and by more than this many dollars (or the share of income below, whichever is larger).",
              "default", "Our starting point, so small lines don't flag on noise."),
    Threshold("t12_t3_swing_floor_income_share", 0.01, "share", "...and by more than this share of total income (or the dollar floor above, whichever is larger).",
              "default", "Our starting point, so a large property's small lines don't flag on noise."),
    Threshold("t12_odd_month_share", 0.2, "share", "Warn when a line is the same amount every month but one or two, and an odd month differs from that amount by more than this share (and the dollar floor above).",
              "default", "Our starting point; no published norm. A flat bill (taxes, a contract) with one different month is usually a true-up, credit or one-off to normalize.",
              can_turn_off=True),
    # ---- offering memo (oyu/om.py) ----
    Threshold("om_tax_reassess_share", 0.1, "share", "Warn when an OM that prices a sale projects Year 1 taxes less than this share above the T-12's taxes.",
              "default", "Our starting point; no published norm. Many places reassess on sale, so a projection near last year's bill may be low; check the rules where the property is.",
              can_turn_off=True),
    # ---- rent roll (oyu/rentroll.py) ----
    Threshold("rr_rent_high_multiple", 2.0, "times", "Warn when an occupied unit's in-place rent is more than this multiple of its market rent.",
              "default", "Our starting point for catching typos (an extra digit, a monthly/annual mix-up). No published norm."),
    Threshold("rr_rent_low_multiple", 0.5, "times", "Warn when an occupied unit's in-place rent is less than this multiple of its market rent.",
              "default", "Our starting point for catching typos and resident-share-only rents on subsidized units. No published norm."),
    Threshold("rr_concession_rent_share", 0.5, "share", "Warn when a unit's monthly concession is more than this share of its rent.",
              "default", "Our starting point: above half the rent it is more often a one-time or whole-lease amount than a monthly one."),
    Threshold("rr_max_lease_months", 36, "months", "Warn when a lease runs longer than this many months.",
              "default", "Our starting point for catching date typos; multifamily leases are rarely past 24 months."),
    Threshold("rr_oldest_lease_year", 1980, "year", "Warn when a lease date is before this year.",
              "default", "Our starting point for catching date typos."),
    Threshold("rr_future_lease_years", 10, "years", "Warn when a lease date is more than this many years after the as-of date.",
              "default", "Our starting point for catching date typos."),
)

_BY_KEY = {t.key: t for t in THRESHOLDS}


class Thresholds:
    """The values in use: defaults, with any of yours on top."""

    def __init__(self, overrides: dict[str, float | None] | None = None):
        self.overrides: dict[str, float | None] = {}
        for k, v in (overrides or {}).items():
            if k not in _BY_KEY:
                raise ValueError(f"Unknown threshold '{k}'. Known: {', '.join(_BY_KEY)}")
            if v is None and not _BY_KEY[k].can_turn_off:
                raise ValueError(f"Threshold '{k}' can't be turned off; give it a number.")
            if v is not None and v < 0:
                raise ValueError(f"Threshold '{k}' can't be negative ({v}).")
            self.overrides[k] = v

    def __getitem__(self, key: str) -> float | None:
        return self.overrides[key] if key in self.overrides else _BY_KEY[key].default

    def changed(self, key: str) -> bool:
        return key in self.overrides and self.overrides[key] != _BY_KEY[key].default

    def rows(self) -> list[tuple[Threshold, float | None, bool]]:
        """(threshold, value in use, changed from default) for every threshold."""
        return [(t, self[t.key], self.changed(t.key)) for t in THRESHOLDS]


DEFAULTS = Thresholds()
_active: ContextVar[Thresholds] = ContextVar("oyu_thresholds", default=DEFAULTS)


def current() -> Thresholds:
    """The thresholds for the file being processed (set by pipeline.process)."""
    return _active.get()


@contextmanager
def using(th: Thresholds | None) -> Iterator[Thresholds]:
    token = _active.set(th or DEFAULTS)
    try:
        yield _active.get()
    finally:
        _active.reset(token)


def fmt_value(t: Threshold, v: float | None) -> str:
    if v is None:
        return "off"
    if t.unit == "share":
        return f"{v:.1%}".replace(".0%", "%")
    if t.unit == "points":
        return f"{v * 100:g} pts"
    if t.unit == "times":
        return f"{v:g}x"
    if t.unit == "dollars":
        return f"${v:,.0f}"
    if t.unit == "year":
        return f"{v:.0f}"
    return f"{v:g} {t.unit}"


def load_thresholds(data: bytes | str) -> Thresholds:
    """Read a thresholds CSV: header key,value (extra columns ignored). Blank value = off."""
    text = data.decode("utf-8-sig") if isinstance(data, bytes) else data.lstrip("﻿")
    reader = csv.DictReader(io.StringIO(text))
    if not reader.fieldnames or "key" not in [f.strip().lower() for f in reader.fieldnames] or "value" not in [f.strip().lower() for f in reader.fieldnames]:
        raise ValueError("A thresholds file needs a header row with columns key,value (see --export-thresholds).")
    out: dict[str, float | None] = {}
    for n, row in enumerate(reader, start=2):
        row = {(k or "").strip().lower(): (v or "").strip() for k, v in row.items()}
        key, raw = row.get("key", ""), row.get("value", "")
        if not key or key.startswith("#"):
            continue
        if raw == "" or raw.lower() == "off":
            out[key] = None
            continue
        pct = raw.endswith("%")
        try:
            v = float(raw.rstrip("%").replace(",", "").replace("$", ""))
        except ValueError:
            raise ValueError(f"Thresholds file line {n}: '{raw}' for {key} isn't a number.") from None
        out[key] = v / 100 if pct else v
    return Thresholds(out)


def export_thresholds(th: Thresholds | None = None) -> str:
    th = th or DEFAULTS
    buf = io.StringIO()
    w = csv.writer(buf, lineterminator="\n")
    w.writerow(["key", "value", "unit", "basis", "what it does", "source or why"])
    for t, v, _ in th.rows():
        w.writerow([t.key, "" if v is None else f"{v:g}", t.unit, t.basis, t.what, t.why])
    return buf.getvalue()
