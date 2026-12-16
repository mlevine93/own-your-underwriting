"""The "Rent Roll Analytics" tab: what an acquisitions analyst pulls from a rent roll after the totals.

Occupancy and leased % by floorplan, loss-to-lease by floorplan, leasing activity by the month leases started,
recent leases against in-place rents of the same floorplan (and against the prior lease where the file prints a
prior rent), lease expirations by month and floorplan, lease terms and month-to-month exposure, concessions
burning off, and how concentrated the balances owed are (rent roll balance column and the A/R aging).

Every number is a live formula over the Rent Roll (clean) tab (or a link to the Summary / AR Aging tab), with the
value Python worked out stored next to it. Each block is built from a `Mask`: the Excel test and the Python test
for the same units, written side by side so the two can't drift. A block the files can't support is not drawn:
the "Not shown" list at the bottom of the key figures says which and why. Nothing here feeds the model.
"""

from __future__ import annotations

from dataclasses import dataclass
from datetime import date, timedelta
from typing import Any, Callable

from .workbook import (
    BLACK,
    COUNT,
    GREY,
    MONEY,
    MONEY2,
    NAVY,
    PCT,
    RR_SHEET,
    TOTAL_BORDER,
    Book,
    Ctx,
    _font,
    _header_row,
    _print_setup,
    _title_block,
    _widths,
    q,
)

SHEET = "Rent Roll Analytics"
ASOF = "'Summary'!$B$6"
RECENT_DAYS = 90  # same window as rentroll.RECENT_DAYS (the trade-out read on the Summary)
NEAR_DAYS = 90  # "rent rolling soon" window
TOP_N = 10
PCT_DIFF = '+0.0%;-0.0%;0.0%'

# Key figures, in order. The IC memo and deck find them by these labels (report.analytics_figs).
KEY = {
    "leased": "Leased %",
    "ltl": "Loss-to-lease (monthly)",
    "ltl_pct": "Loss-to-lease %",
    "new_vs": "New leases vs in-place, same floorplan (last 90 days)",
    "ren_vs": "Renewals vs in-place, same floorplan (last 90 days)",
    "all_vs": "Recent leases vs in-place, same floorplan (last 90 days)",
    "trade_new": "Trade-out vs prior lease, new leases",
    "trade_ren": "Trade-out vs prior lease, renewals",
    "trade_all": "Trade-out vs prior lease, all recent leases",
    "mtm": "Rent month-to-month or past lease end (% of in-place)",
    "near": "Rent rolling in the next 90 days, incl. month-to-month (% of in-place)",
    "short": "Leases shorter than 12 months (% of in-place rent)",
    "burn": "Concessions burning off in the next 12 months (monthly)",
    "burn_pct": "Concessions burning off in the next 12 months (% of concessions)",
    "owed": "Balances owed (rent roll)",
    "top_owed": f"Top {TOP_N} balances, share of all owed (rent roll)",
    "ar_60": "A/R over 60 days, share of owed (current residents)",
    "ar_top": f"Top {TOP_N} current residents, share of A/R owed",
}

# Short names for the analytics key figures (the tab's labels are long); same keys as KEY; used by the memo, deck and review screen.
SHORT = {
    "leased": "Leased %", "ltl": "Loss-to-lease (monthly)", "ltl_pct": "Loss-to-lease %",
    "new_vs": "New leases vs in-place (90 days)", "ren_vs": "Renewals vs in-place (90 days)", "all_vs": "Recent leases vs in-place (90 days)",
    "trade_new": "Trade-out, new leases", "trade_ren": "Trade-out, renewals", "trade_all": "Trade-out, recent leases",
    "mtm": "Rent MTM or past lease end", "near": "Rent rolling in 90 days", "short": "Rent on leases under 12 months",
    "burn": "Concessions burning off (12 mo)", "burn_pct": "Share of concessions burning off", "owed": "Balances owed",
    "top_owed": "Top 10 share of balances owed", "ar_60": "A/R over 60 days (current)", "ar_top": "Top 10 share of A/R owed",
}


@dataclass
class Mask:
    """The same set of units as an Excel array test (`f`, 1/0 per row) and a Python test (`p`)."""
    f: str
    p: Callable[[Any], bool]

    def __mul__(self, other: "Mask") -> "Mask":
        return Mask(f"{self.f}*{other.f}", lambda u, a=self.p, b=other.p: a(u) and b(u))


def _add_months(d: date, k: int) -> date:
    """First day of the month k months after d's month."""
    y, m = divmod(d.month - 1 + k, 12)
    return date(d.year + y, m + 1, 1)


def _first(k: int) -> str:
    """Excel: first day of the month k months after the as-of month."""
    return f"DATE(YEAR({ASOF}),MONTH({ASOF}){k:+d},1)" if k else f"DATE(YEAR({ASOF}),MONTH({ASOF}),1)"


def _term(u) -> int | None:
    """Lease term in whole months, start to end (same rounding as the formula: half up)."""
    if u.lease_start is None or u.lease_end is None:
        return None
    return int(((u.lease_end - u.lease_start).days + 1) / 30.4375 + 0.5)


def _avg(xs: list[float]) -> Any:
    return sum(xs) / len(xs) if xs else ""


def _lit(s: str) -> str:
    return '"' + s.replace('"', '""') + '"'


class _Tab:
    def __init__(self, book: Book, ctx: Ctx):
        self.book, self.ctx = book, ctx
        rep = ctx.report
        self.rr = rep.rent_roll
        self.units = self.rr.units
        self.as_of: date = self.rr.as_of
        self.c = ctx.rr
        cols = self.rr.columns
        r = self.c
        G, E, D = r["status"], r["rent"], r["market"]
        self.occ = Mask(f'({G}="Occupied")', lambda u: u.status == "occupied")
        self.paid = self.occ * Mask(f"({E}<>0)", lambda u: bool(u.rent))
        self.mkt = Mask(f"({D}<>0)", lambda u: bool(u.market_rent))
        self.has_plan = "floorplan" in cols and any(u.floorplan for u in self.units)
        self.has_start = "lease_start" in cols and any(u.lease_start for u in self.units)
        self.has_end = "lease_end" in cols or any(u.month_to_month for u in self.units)
        self.has_kind = "kind" in r and any(u.lease_kind for u in self.units)
        self.has_prior = "prior" in r and "prior_rent" in cols
        self.has_states = "lease_state" in r
        self.has_conc = "concession" in r and any(u.concession for u in self.units if u.status == "occupied")
        self.has_bal = "balance" in r
        self.ar = getattr(rep, "ar", None)
        self.plans = sorted({u.floorplan for u in self.units}, key=lambda p: (p == "", p)) if self.has_plan else []
        self.missing: list[tuple[str, str]] = []  # (what, why)
        self.key: dict[str, tuple[str | None, Any, str, str]] = {}  # key -> (formula or None, cached, format, how)

    # -- small helpers

    def plan(self, fp: str, label_cell: str | None = None) -> Mask:
        B = self.c["floorplan"]
        return Mask(f'({B}={label_cell or _lit(fp)})' if fp else f'({B}="")', lambda u, fp=fp: u.floorplan == fp)

    def count(self, m: Mask) -> tuple[str, int]:
        return f"SUMPRODUCT({m.f})", sum(1 for u in self.units if m.p(u))

    def total(self, m: Mask, field: str) -> tuple[str, float]:
        col = {"rent": "rent", "market": "market", "balance": "balance", "concession": "concession", "prior": "prior"}[field]
        get = {"rent": lambda u: u.rent or 0, "market": lambda u: u.market_rent or 0, "balance": lambda u: u.balance or 0,
               "concession": lambda u: u.concession or 0, "prior": lambda u: u.prior_rent or 0}[field]
        return f"SUMPRODUCT({m.f},{self.c[col]})", sum(get(u) for u in self.units if m.p(u))

    def f(self, ws, r: int, c: int, formula: str, cached: Any, fmt: str | None = None, bold: bool = False):
        if isinstance(cached, float):
            cached = round(cached, 10)
        return self.book.formula(ws, r, c, formula, cached, fmt, bold=bold)

    def label(self, ws, r: int, text: str, bold: bool = False):
        ws.cell(row=r, column=1, value=text).font = _font(BLACK, bold)

    def note(self, ws, r: int, text: str) -> int:
        ws.cell(row=r, column=1, value=text).font = _font(GREY, italic=True, size=9)
        return r + 1

    def heading(self, ws, r: int, text: str) -> int:
        ws.cell(row=r, column=1, value=text).font = _font(NAVY, True, 12)
        return r + 1

    def ratio(self, ws, r: int, c: int, num: str, den: str, nv: Any, dv: Any, fmt: str = PCT, minus_one: bool = False):
        v = (nv / dv - (1 if minus_one else 0)) if isinstance(nv, (int, float)) and isinstance(dv, (int, float)) and dv else ""
        self.f(ws, r, c, f'IFERROR({num}/{den}{"-1" if minus_one else ""},"")', v, fmt)
        return v

    # -- the tab

    def build(self) -> None:
        ws = self.book.sheet(SHEET, grid=False)
        self.ws = ws
        _title_block(self.book, ws, self.ctx, "Rent roll analytics: leasing, loss-to-lease, rollover, concessions, delinquency", 12)
        ws.cell(row=5, column=1, value=(
            "Formulas over the Rent Roll (clean) tab and the as-of date on the Summary tab: change a unit there and this follows. "
            "A rent roll only lists leases in place today, so leases that already ended don't show here.")).font = _font(GREY, italic=True)
        ws.cell(row=7, column=1, value="Key figures").font = _font(NAVY, True, 12)
        _header_row(ws, 8, ["Figure", "Value", "How it is worked out"], {1, 3})
        key_top = 9
        r = key_top + len(KEY) + 1
        r += 12  # room for the "Not shown" list under the key figures
        r = self.occupancy_by_plan(r)
        r = self.ltl_by_plan(r)
        r = self.leasing_by_month(r)
        r = self.recent_by_plan(r)
        r = self.expirations_by_plan(r)
        r = self.terms_and_mtm(r)
        r = self.burn_off(r)
        r = self.delinquency(r)
        r = self.ar_concentration(r)
        self.key_figures(key_top)
        ws.freeze_panes = "B9"
        _widths(ws, [44, 14, 14, 14, 14, 14, 14, 14, 14, 14, 14, 14, 14])
        _print_setup(ws)

    def key_figures(self, top: int) -> None:
        ws, S = self.ws, self.ctx.summary_cell
        rrm = {m.name: m.value for m in self.rr.result.metrics}

        def link(k: str, metric: str, fmt: str, how: str) -> None:
            if metric in S and k not in self.key:
                self.key[k] = (S[metric], rrm.get(metric, ""), fmt, how)

        from .rentroll import EXP, trade_name
        link("leased", "Leased %", PCT, "Summary tab: (occupied - on notice not re-leased + vacant pre-leased) / total units")
        link("ltl", "Loss-to-lease (monthly)", MONEY, "Summary tab: market minus in-place rent, occupied units with both")
        link("ltl_pct", "Loss-to-lease %", PCT, "Summary tab: loss-to-lease / market rent of those units")
        for k, kind in (("trade_new", "New"), ("trade_ren", "Renewal"), ("trade_all", "All")):
            link(k, trade_name(kind, "pct"), PCT_DIFF, "Summary tab: in-place rent / the prior rent the file prints, leases started in the last 90 days, minus 1")
        link("mtm", EXP["mtm_pct"], PCT, "Summary tab: rent of leases marked month-to-month or past their end date / in-place rent")
        link("owed", "Balances owed (total)", MONEY, "Summary tab: sum of positive balances on the rent roll")
        why = {
            "leased": "The status column doesn't say which units are on notice or pre-leased",
            "ltl": "No market rent and in-place rent on the same units", "ltl_pct": "No market rent and in-place rent on the same units",
            "new_vs": "The file doesn't say new or renewal (no lease type or move-in date), or no lease start dates",
            "ren_vs": "The file doesn't say new or renewal (no lease type or move-in date), or no lease start dates",
            "all_vs": "No lease start dates or floorplans on the rent roll",
            "trade_new": "No prior rent column, or the file doesn't say new or renewal",
            "trade_ren": "No prior rent column, or the file doesn't say new or renewal",
            "trade_all": "No prior rent column (or the new / renewal split is shown instead)",
            "mtm": "No lease end dates on the rent roll", "near": "No lease end dates on the rent roll",
            "short": "No lease start and end dates on the rent roll",
            "burn": "No concessions on occupied units (or no lease end dates)", "burn_pct": "No concessions on occupied units (or no lease end dates)",
            "owed": "No balance column on the rent roll", "top_owed": "No balance column on the rent roll, or nobody owes",
            "ar_60": "No A/R aging uploaded", "ar_top": "No A/R aging uploaded, or no current resident owes",
        }
        for i, (k, label) in enumerate(KEY.items()):
            r = top + i
            self.label(ws, r, label)
            if k in self.key:
                formula, v, fmt, how = self.key[k]
                if formula:
                    self.f(ws, r, 2, formula, v if v is not None else "", fmt)
                ws.cell(row=r, column=3, value=how).font = _font(GREY, italic=True)
            else:
                ws.cell(row=r, column=3, value=f"Not shown: {why[k]}.").font = _font(GREY, italic=True)
        r = top + len(KEY) + 1
        if self.missing:
            ws.cell(row=r, column=1, value="Not shown (the files don't have what it needs)").font = _font(NAVY, True)
            for j, (what, why_) in enumerate(self.missing[:10], start=1):
                ws.cell(row=r + j, column=1, value=f"{what}: {why_}.").font = _font(GREY, italic=True)

    # -- 1. occupancy and leasing by floorplan

    def _rows_by_plan(self):
        """(label shown, mask) per floorplan; one 'All units' row when the file has no floorplans."""
        if not self.plans:
            U = self.c["unit"]
            return [("All units", Mask(f'({U}<>"")', lambda u: True))]
        return [(fp or "(no floorplan)", None) for fp in self.plans]

    def occupancy_by_plan(self, r: int) -> int:
        ws, G = self.ws, self.c["status"]
        r = self.heading(ws, r, "Occupancy and leasing by floorplan")
        head = ["Floorplan", "Units", "Occupied", "Vacant", "Non-revenue", "Physical occupancy"]
        if self.has_states:
            head += ["On notice, not re-leased", "Vacant, pre-leased", "Leased %", "Exposure %"]
        _header_row(ws, r, head, {1})
        r += 1
        first = r
        LS = self.c.get("lease_state")
        for i, (label, mask) in enumerate(self._rows_by_plan()):
            ws.cell(row=r, column=1, value=label).font = _font(BLACK)
            m = mask or self.plan(self.plans[i], f"$A{r}" if self.plans[i] else None)
            for c, word in ((2, None), (3, "Occupied"), (4, "Vacant"), (5, "Non-revenue")):
                mm = m if word is None else m * Mask(f'({G}="{word}")', lambda u, w=word: {"Occupied": "occupied", "Vacant": "vacant", "Non-revenue": "non_revenue"}[w] == u.status)
                self.f(ws, r, c, *self.count(mm), COUNT)
            n = sum(1 for u in self.units if m.p(u))
            occ = sum(1 for u in self.units if m.p(u) and u.status == "occupied")
            self.ratio(ws, r, 6, f"C{r}", f"B{r}", occ, n)
            if self.has_states:
                no = sum(1 for u in self.units if m.p(u) and u.lease_state == "Notice")
                pre = sum(1 for u in self.units if m.p(u) and u.lease_state == "Pre-leased")
                self.f(ws, r, 7, *self.count(m * Mask(f'({LS}="Notice")', lambda u: u.lease_state == "Notice")), COUNT)
                self.f(ws, r, 8, *self.count(m * Mask(f'({LS}="Pre-leased")', lambda u: u.lease_state == "Pre-leased")), COUNT)
                self.f(ws, r, 9, f'IFERROR((C{r}-G{r}+H{r})/B{r},"")', (occ - no + pre) / n if n else "", PCT)
                vac = sum(1 for u in self.units if m.p(u) and u.status == "vacant")
                self.f(ws, r, 10, f'IFERROR((D{r}-H{r}+G{r})/B{r},"")', (vac - pre + no) / n if n else "", PCT)
            r += 1
        last = r - 1
        self.label(ws, r, "Total", True)
        tot = {c: sum(self.book.cache[SHEET][f"{col}{x}"] for x in range(first, last + 1))
               for c, col in ((2, "B"), (3, "C"), (4, "D"), (5, "E")) + (((7, "G"), (8, "H")) if self.has_states else ())}
        for c, v in tot.items():
            col = "ABCDEFGHIJ"[c - 1]
            self.f(ws, r, c, f"SUM({col}{first}:{col}{last})", v, COUNT, bold=True)
        self.ratio(ws, r, 6, f"C{r}", f"B{r}", tot[3], tot[2])
        if self.has_states:
            n = tot[2]
            self.f(ws, r, 9, f'IFERROR((C{r}-G{r}+H{r})/B{r},"")', (tot[3] - tot[7] + tot[8]) / n if n else "", PCT, bold=True)
            self.f(ws, r, 10, f'IFERROR((D{r}-H{r}+G{r})/B{r},"")', (tot[4] - tot[8] + tot[7]) / n if n else "", PCT, bold=True)
        for c in range(1, len(head) + 1):
            ws.cell(row=r, column=c).border = TOTAL_BORDER
        if not self.has_states:
            self.missing.append(("Leased % and exposure by floorplan", "the status column doesn't say which units are on notice or pre-leased"))
            r = self.note(ws, r + 1, "Leased % and exposure aren't shown: the status column doesn't say notice or pre-leased. Get them from the box score.")
        if not self.plans:
            self.missing.append(("Splits by floorplan", "the rent roll has no floorplan / unit type column"))
        return r + 2

    # -- 2. loss-to-lease by floorplan

    def ltl_by_plan(self, r: int) -> int:
        ws = self.ws
        both = self.paid * self.mkt
        if not any(both.p(u) for u in self.units):
            self.missing.append(("Loss-to-lease by floorplan", "no unit shows both a market rent and an in-place rent"))
            return r
        r = self.heading(ws, r, "Loss-to-lease by floorplan (occupied units with a market and in-place rent)")
        _header_row(ws, r, ["Floorplan", "Units", "Market rent (monthly)", "In-place rent (monthly)", "Loss-to-lease (monthly)",
                            "Loss-to-lease %", "Loss-to-lease (annual)", "Share of total loss-to-lease"], {1})
        r += 1
        first = r
        rows = []
        for i, (label, mask) in enumerate(self._rows_by_plan()):
            m = (mask or self.plan(self.plans[i], f"$A{r}" if self.plans[i] else None)) * both
            ws.cell(row=r, column=1, value=label).font = _font(BLACK)
            self.f(ws, r, 2, *self.count(m), COUNT)
            fm, mk = self.total(m, "market")
            fr, ip = self.total(m, "rent")
            self.f(ws, r, 3, fm, mk, MONEY)
            self.f(ws, r, 4, fr, ip, MONEY)
            self.f(ws, r, 5, f"C{r}-D{r}", mk - ip, MONEY)
            self.ratio(ws, r, 6, f"E{r}", f"C{r}", mk - ip, mk)
            self.f(ws, r, 7, f"E{r}*12", (mk - ip) * 12, MONEY)
            rows.append((r, mk - ip))
            r += 1
        last = r - 1
        total = sum(v for _, v in rows)
        for rr_, v in rows:
            self.f(ws, rr_, 8, f'IFERROR(E{rr_}/E${r},"")', v / total if total else "", PCT)
        self.label(ws, r, "Total", True)
        sums = {}
        for c, col, fmt in ((2, "B", COUNT), (3, "C", MONEY), (4, "D", MONEY), (5, "E", MONEY), (7, "G", MONEY)):
            v = sum(self.book.cache[SHEET][f"{col}{x}"] for x in range(first, last + 1))
            sums[col] = v
            self.f(ws, r, c, f"SUM({col}{first}:{col}{last})", v, fmt, bold=True)
        self.ratio(ws, r, 6, f"E{r}", f"C{r}", sums["E"], sums["C"])
        S = self.ctx.summary_cell.get("Loss-to-lease (monthly)")
        if S:
            want = self.rr.result.metric("Loss-to-lease (monthly)") or 0
            self.f(ws, r, 8, f'IF(ABS(E{r}-{S})<0.01,"Ties to the Summary","CHECK: differs from the Summary")',
                   "Ties to the Summary" if abs(sums["E"] - want) < 0.01 else "CHECK: differs from the Summary")
        for c in range(1, 9):
            ws.cell(row=r, column=c).border = TOTAL_BORDER
        r = self.note(ws, r + 1, "Negative = in-place rent above market rent (a gain-to-lease). Market rent is the property's own number from the rent roll, not a market survey.")
        return r + 1

    # -- 3. leasing activity by month

    def leasing_by_month(self, r: int) -> int:
        ws = self.ws
        if not self.has_start or not self.as_of:
            self.missing.append(("Leasing activity by month", "no lease start dates on the rent roll"))
            return r
        LSt = self.c["lease_start"]
        r = self.heading(ws, r, "Leasing activity: leases still in place, by the month they started (last 12 months)")
        head = ["Month started"]
        if self.has_kind:
            head += ["New leases", "Avg new-lease rent", "Renewals", "Avg renewal rent"]
        head += ["All leases", "Avg rent", "vs their market rent"]
        if self.has_prior:
            head += ["With a prior rent", "Trade-out vs prior lease"]
        _header_row(ws, r, head, {1})
        r += 1
        first = r
        K, P = self.c.get("kind"), self.c.get("prior")
        for k in range(-11, 1):
            lo, hi = _add_months(self.as_of, k), _add_months(self.as_of, k + 1)
            hi_f = f"MIN({_first(k + 1)},{ASOF}+1)"  # never past the as-of date
            hi_p = min(hi, self.as_of + timedelta(days=1))
            mon = self.paid * Mask(f"({LSt}>={_first(k)})*({LSt}<{hi_f})",
                                   lambda u, lo=lo, hi=hi_p: u.lease_start is not None and lo <= u.lease_start < hi)
            self.f(ws, r, 1, _first(k), lo, "mmm yyyy")
            c = 2
            if self.has_kind:
                for kind in ("New", "Renewal"):
                    mk = mon * Mask(f'({K}="{kind}")', lambda u, kind=kind: u.lease_kind == kind)
                    fc, n = self.count(mk)
                    fs, s = self.total(mk, "rent")
                    self.f(ws, r, c, fc, n, COUNT)
                    self.f(ws, r, c + 1, f'IFERROR({fs}/{fc},"")', s / n if n else "", MONEY)
                    c += 2
            fc, n = self.count(mon)
            fs, s = self.total(mon, "rent")
            self.f(ws, r, c, fc, n, COUNT)
            self.f(ws, r, c + 1, f'IFERROR({fs}/{fc},"")', s / n if n else "", MONEY)
            mm = mon * self.mkt
            fa, a = self.total(mm, "rent")
            fb, b = self.total(mm, "market")
            self.ratio(ws, r, c + 2, fa, fb, a, b, PCT_DIFF, minus_one=True)
            c += 3
            if self.has_prior:
                pm = mon * Mask(f"({P}>0)", lambda u: (u.prior_rent or 0) > 0)
                fc, n = self.count(pm)
                fa, a = self.total(pm, "rent")
                fb, b = self.total(pm, "prior")
                self.f(ws, r, c, fc, n, COUNT)
                self.ratio(ws, r, c + 1, fa, fb, a, b, PCT_DIFF, minus_one=True)
            r += 1
        r = self.note(ws, r, "Occupied units with an in-place rent, by lease start. Older months look thin because leases that already ended are gone from a rent roll. "
                      "'vs their market rent' = their in-place rent / their market rent, minus 1.")
        if self.has_kind and "lease_type" not in self.rr.columns:
            r = self.note(ws, r, "New vs renewal read from the move-in date: a move-in more than 31 days before the lease start is a renewal.")
        if not self.has_kind:
            self.missing.append(("New leases vs renewals", "the file has no lease type column and no move-in dates"))
        if not self.has_prior:
            self.missing.append(("Trade-outs vs the prior lease", "the rent roll prints no prior rent; recent leases are compared with in-place rents of the same floorplan instead"))
        del first
        return r + 1

    # -- 4. recent leases vs in-place, same floorplan

    def recent_by_plan(self, r: int) -> int:
        ws = self.ws
        if not self.has_start or not self.as_of or not self.plans:
            if self.has_start and not self.plans:
                self.missing.append(("Recent leases vs in-place by floorplan", "the rent roll has no floorplan / unit type column"))
            return r
        LSt, K, P = self.c["lease_start"], self.c.get("kind"), self.c.get("prior")
        start = self.as_of - timedelta(days=RECENT_DAYS)
        recent = self.paid * Mask(f"({LSt}>{ASOF}-{RECENT_DAYS})*({LSt}<={ASOF})",
                                  lambda u: u.lease_start is not None and start < u.lease_start <= self.as_of)
        r = self.heading(ws, r, f"Recent leases (last {RECENT_DAYS} days) vs in-place rent of the same floorplan")
        kinds = [("New", "new leases"), ("Renewal", "renewals")] if self.has_kind else []
        kinds.append(("All", "all recent leases"))
        head = ["Floorplan", "Avg in-place rent (all occupied)"]
        for _, word in kinds:
            head += [f"{word.capitalize()}", "Avg rent", "vs in-place"]
        if self.has_prior:
            head += ["Trade-out vs prior lease (all recent)"]
        _header_row(ws, r, head, {1})
        r += 1
        first = r
        sums = {kind: [0, 0.0] for kind, _ in kinds}  # count, weighted pct sum (for the key figure)
        for fp in self.plans:
            m = self.plan(fp, f"$A{r}" if fp else None)
            ws.cell(row=r, column=1, value=fp or "(no floorplan)").font = _font(BLACK)
            fc, n = self.count(m * self.paid)
            fs, s = self.total(m * self.paid, "rent")
            base = s / n if n else ""
            self.f(ws, r, 2, f'IFERROR({fs}/{fc},"")', base, MONEY)
            c = 3
            for kind, _ in kinds:
                mk = m * recent * (Mask("1", lambda u: True) if kind == "All" else Mask(f'({K}="{kind}")', lambda u, kind=kind: u.lease_kind == kind))
                fc, n = self.count(mk)
                fs, s = self.total(mk, "rent")
                avg = s / n if n else ""
                self.f(ws, r, c, fc, n, COUNT)
                self.f(ws, r, c + 1, f'IFERROR({fs}/{fc},"")', avg, MONEY)
                L = "ABCDEFGHIJKLMNOP"
                vs = avg / base - 1 if avg != "" and base else ""
                self.f(ws, r, c + 2, f'IFERROR({L[c]}{r}/$B{r}-1,"")', vs, PCT_DIFF)
                if vs != "":
                    sums[kind][0] += n
                    sums[kind][1] += n * vs
                c += 3
            if self.has_prior:
                pm = m * recent * Mask(f"({P}>0)", lambda u: (u.prior_rent or 0) > 0)
                fa, a = self.total(pm, "rent")
                fb, b = self.total(pm, "prior")
                self.ratio(ws, r, c, fa, fb, a, b, PCT_DIFF, minus_one=True)
            r += 1
        last = r - 1
        self.label(ws, r, "Weighted by recent leases", True)
        c = 3
        L = "ABCDEFGHIJKLMNOP"
        for kind, _ in kinds:
            n_col, v_col = L[c - 1], L[c + 1]
            n, w = sums[kind]
            v = w / n if n else ""
            self.f(ws, r, c + 2, f'IFERROR(SUMPRODUCT({n_col}{first}:{n_col}{last},{v_col}{first}:{v_col}{last})/SUMPRODUCT(({v_col}{first}:{v_col}{last}<>"")*{n_col}{first}:{n_col}{last}),"")',
                   v, PCT_DIFF, bold=True)
            k = {"New": "new_vs", "Renewal": "ren_vs", "All": "all_vs"}[kind]
            self.key[k] = (f"$" + f"{L[c + 1]}${r}", v, PCT_DIFF,
                           "Each floorplan's recent leases / that floorplan's average in-place rent, minus 1, weighted by recent leases (like for like, not a trade-out)")
            c += 3
        for cc in range(1, len(head) + 1):
            ws.cell(row=r, column=cc).border = TOTAL_BORDER
        r = self.note(ws, r + 1, "Like for like: each recent lease is compared with what occupied units of its own floorplan pay today (recent leases included). "
                      "This is not a trade-out; a true trade-out needs the rent on the lease before, which only a prior rent column gives.")
        return r + 1

    # -- 5. lease expirations by month and floorplan

    def _exp_periods(self) -> list[tuple[str, Any, Mask]]:
        """(label, label value, mask) per expiration period, same buckets as the Lease Expirations tab."""
        r = self.c
        G, MT, LE = r["status"], r["mtm"], r["lease_end"]
        a = self.as_of
        live = self.occ * Mask(f'({MT}<>"Yes")', lambda u: not u.month_to_month)
        out = [("Expired / month-to-month", "Expired / month-to-month",
                self.occ * Mask(f'(({MT}="Yes")+({MT}<>"Yes")*({LE}<>"")*({LE}<{ASOF})>0)',
                                lambda u: u.month_to_month or (u.lease_end is not None and u.lease_end < a)))]
        for k in range(12):
            lo_f = ASOF if k == 0 else _first(k)
            lo = a if k == 0 else _add_months(a, k)
            hi = _add_months(a, k + 1)
            out.append((_first(k), _add_months(a, k), live * Mask(f"({LE}>={lo_f})*({LE}<{_first(k + 1)})",
                                                                   lambda u, lo=lo, hi=hi: u.lease_end is not None and lo <= u.lease_end < hi)))
        out.append(("12+ months", "12+ months", live * Mask(f"({LE}>={_first(12)})", lambda u, hi=_add_months(a, 12): u.lease_end is not None and u.lease_end >= hi)))
        out.append(("No lease end date", "No lease end date", live * Mask(f'({LE}="")', lambda u: u.lease_end is None)))
        del G
        return out

    def expirations_by_plan(self, r: int) -> int:
        ws = self.ws
        if not self.has_end or not self.as_of:
            self.missing.append(("Lease expirations by floorplan", "no lease end dates on the rent roll"))
            return r
        plans = self.plans or [None]
        if len(plans) > 10:
            plans = plans[:10]
            self.missing.append(("Expirations for floorplans past the 10th", "the grid shows the first 10 floorplans; the Total column counts every unit"))
        r = self.heading(ws, r, "Lease expirations by month and floorplan (occupied units; count of leases)")
        head = ["Lease ends"] + [(fp or "(no floorplan)") if fp is not None else "All units" for fp in plans] + ["Total", "In-place rent expiring (monthly)"]
        _header_row(ws, r, head, {1})
        hr = r
        r += 1
        first = r
        tc = len(plans) + 2
        for label, lv, m in self._exp_periods():
            if isinstance(lv, date):
                self.f(ws, r, 1, label, lv, "mmm yyyy")
            else:
                ws.cell(row=r, column=1, value=label).font = _font(BLACK)
            for j, fp in enumerate(plans):
                pm = m if fp is None else m * self.plan(fp, f"{_col(j + 2)}${hr}" if fp else None)
                self.f(ws, r, j + 2, *self.count(pm), COUNT)
            self.f(ws, r, tc, *self.count(m), COUNT)
            self.f(ws, r, tc + 1, *self.total(m, "rent"), MONEY)
            r += 1
        last = r - 1
        self.label(ws, r, "Total (equals occupied units)", True)
        for c in range(2, tc + 2):
            col = _col(c)
            v = sum(self.book.cache[SHEET][f"{col}{x}"] for x in range(first, last + 1))
            self.f(ws, r, c, f"SUM({col}{first}:{col}{last})", v, MONEY if c == tc + 1 else COUNT, bold=True)
        for c in range(1, tc + 2):
            ws.cell(row=r, column=c).border = TOTAL_BORDER
        r = self.note(ws, r + 1, "Same buckets as the Lease Expirations tab. A floorplan with many leases ending in one month is a turnover and pricing risk in that month.")
        return r + 1

    # -- 6. lease terms and month-to-month exposure

    def terms_and_mtm(self, r: int) -> int:
        ws = self.ws
        if not self.has_end or not self.as_of:
            return r
        rc = self.c
        MT, LE, E = rc["mtm"], rc["lease_end"], rc["rent"]
        ip_ref = self.ctx.summary_cell.get("In-place rent, occupied units (monthly)")
        ip = self.rr.result.metric("In-place rent, occupied units (monthly)") or 0
        r = self.heading(ws, r, "Month-to-month and near-term exposure (occupied units)")
        _header_row(ws, r, ["Group", "Leases", "In-place rent (monthly)", "% of in-place rent"], {1})
        r += 1
        a = self.as_of
        near = a + timedelta(days=NEAR_DAYS)
        groups = [
            ("Marked month-to-month", self.occ * Mask(f'({MT}="Yes")', lambda u: u.month_to_month)),
            ("Past lease end (holdover)", self.occ * Mask(f'({MT}<>"Yes")*({LE}<>"")*({LE}<{ASOF})',
                                                          lambda u: not u.month_to_month and u.lease_end is not None and u.lease_end < a)),
            (f"Lease ends in the next {NEAR_DAYS} days", self.occ * Mask(f'({MT}<>"Yes")*({LE}>={ASOF})*({LE}<={ASOF}+{NEAR_DAYS})',
                                                                         lambda u: not u.month_to_month and u.lease_end is not None and a <= u.lease_end <= near)),
        ]
        first = r
        tot_n = tot_s = 0
        for label, m in groups:
            self.label(ws, r, label)
            fc, n = self.count(m)
            fs, s = self.total(m, "rent")
            self.f(ws, r, 2, fc, n, COUNT)
            self.f(ws, r, 3, fs, s, MONEY)
            if ip_ref:
                self.ratio(ws, r, 4, f"C{r}", ip_ref, s, ip)
            tot_n += n
            tot_s += s
            r += 1
        self.label(ws, r, f"Rolling in the next {NEAR_DAYS} days, incl. month-to-month", True)
        self.f(ws, r, 2, f"SUM(B{first}:B{r - 1})", tot_n, COUNT, bold=True)
        self.f(ws, r, 3, f"SUM(C{first}:C{r - 1})", tot_s, MONEY, bold=True)
        if ip_ref:
            v = self.ratio(ws, r, 4, f"C{r}", ip_ref, tot_s, ip)
            self.key["near"] = (f"$D${r}", v, PCT, f"(Month-to-month + holdover + leases ending within {NEAR_DAYS} days) rent / in-place rent")
        for c in range(1, 5):
            ws.cell(row=r, column=c).border = TOTAL_BORDER
        r += 2
        if not self.has_start:
            self.missing.append(("Lease terms (short-term leases)", "no lease start dates on the rent roll"))
            return r
        LSt = rc["lease_start"]
        r = self.heading(ws, r, "Lease terms (occupied units with a start and end date, not month-to-month)")
        _header_row(ws, r, ["Lease term", "Leases", "In-place rent (monthly)", "% of in-place rent"], {1})
        r += 1
        term_f = f"ROUND(({LE}-{LSt}+1)/30.4375,0)"
        dated = self.paid * Mask(f'({MT}<>"Yes")*({LE}<>"")*({LSt}<>"")', lambda u: not u.month_to_month and _term(u) is not None)
        buckets = [("Under 6 months", f"({term_f}<6)", lambda t: t < 6), ("6 to 11 months", f"({term_f}>=6)*({term_f}<12)", lambda t: 6 <= t < 12),
                   ("12 months", f"({term_f}=12)", lambda t: t == 12), ("Over 12 months", f"({term_f}>12)", lambda t: t > 12)]
        first = r
        short_s = 0.0
        for label, tf, tp in buckets:
            m = dated * Mask(tf, lambda u, tp=tp: tp(_term(u)))
            self.label(ws, r, label)
            fc, n = self.count(m)
            fs, s = self.total(m, "rent")
            self.f(ws, r, 2, fc, n, COUNT)
            self.f(ws, r, 3, fs, s, MONEY)
            if ip_ref:
                self.ratio(ws, r, 4, f"C{r}", ip_ref, s, ip)
            if label in ("Under 6 months", "6 to 11 months"):
                short_s += s
            r += 1
        if ip_ref:
            self.key["short"] = (f'IFERROR(($C${first}+$C${first + 1})/{ip_ref},"")', short_s / ip if ip else "", PCT,
                                 "Rent on leases under 12 months long (start to end date) / in-place rent")
        r = self.note(ws, r, "Term = lease start to lease end, in months rounded. Leases marked month-to-month, or missing a date, aren't counted here.")
        return r + 1

    # -- 7. concessions burning off

    def burn_off(self, r: int) -> int:
        ws = self.ws
        if not self.has_conc:
            self.missing.append(("Concessions burning off", "no concessions on occupied units on the rent roll"))
            return r
        if not self.has_end or not self.as_of:
            self.missing.append(("Concessions burning off", "no lease end dates on the rent roll"))
            return r
        K = self.c["concession"]
        conc = self.paid * Mask(f"({K}>0)", lambda u: (u.concession or 0) > 0)
        total_f, total_v = self.total(conc, "concession")
        r = self.heading(ws, r, "Concessions burning off, by the month the lease ends (occupied units)")
        _header_row(ws, r, ["Lease ends", "Units with a concession", "Concession ending (monthly)", "Cumulative", "% of all concessions"], {1})
        r += 1
        first = r
        running = 0.0
        twelve = 0.0
        for label, lv, m in self._exp_periods():
            if isinstance(lv, date):
                self.f(ws, r, 1, label, lv, "mmm yyyy")
            else:
                ws.cell(row=r, column=1, value=label).font = _font(BLACK)
            mm = m * conc
            self.f(ws, r, 2, *self.count(mm), COUNT)
            fs, s = self.total(mm, "concession")
            self.f(ws, r, 3, fs, s, MONEY2)
            running += s
            if label not in ("12+ months", "No lease end date"):
                twelve = running
            self.f(ws, r, 4, f"SUM(C${first}:C{r})", running, MONEY2)
            self.f(ws, r, 5, f'IFERROR(C{r}/SUM(C${first}:C${first + 14}),"")', s / total_v if total_v else "", PCT)
            r += 1
        self.label(ws, r, "Total (equals concessions on occupied units)", True)
        self.f(ws, r, 3, f"SUM(C{first}:C{r - 1})", running, MONEY2, bold=True)
        S = self.ctx.summary_cell.get("Concessions, occupied units (monthly)")
        if S:
            want = self.rr.result.metric("Concessions, occupied units (monthly)") or 0
            self.f(ws, r, 5, f'IF(ABS(C{r}-{S})<0.01,"Ties to the Summary","CHECK: differs from the Summary")',
                   "Ties to the Summary" if abs(running - want) < 0.01 else "CHECK: differs from the Summary")
        for c in range(1, 6):
            ws.cell(row=r, column=c).border = TOTAL_BORDER
        last12 = first + 12  # expired/MTM row + 12 month rows
        self.key["burn"] = (f"$D${last12}", twelve, MONEY, "Concessions on leases that are month-to-month, past their end, or end within 12 months")
        self.key["burn_pct"] = (f'IFERROR($D${last12}/$C${r},"")', twelve / running if running else "", PCT, "That / all concessions on occupied units")
        r = self.note(ws, r + 1, "Assumes a concession runs until its lease ends; the rent roll doesn't say when a concession stops, so check the leases. "
                      "Concessions on leases that roll to new residents at full price burn off; renewals may get a new concession.")
        return r + 1

    # -- 8. delinquency concentration (rent roll balances)

    def delinquency(self, r: int) -> int:
        ws = self.ws
        if not self.has_bal:
            self.missing.append(("Delinquency on the rent roll", "no balance column on the rent roll"))
            return r
        B, E = self.c["balance"], self.c["rent"]
        owe = [u for u in self.units if (u.balance or 0) > 0]
        if not owe:
            return r
        total = sum(u.balance for u in owe)
        r = self.heading(ws, r, "Delinquency on the rent roll: balances owed, by months of rent")
        _header_row(ws, r, ["Balance owed", "Units", "Owed", "% of owed"], {1})
        r += 1
        first = r
        pos = Mask(f"({B}>0)", lambda u: (u.balance or 0) > 0)
        rent = Mask(f"({E}>0)", lambda u: (u.rent or 0) > 0)
        groups = [
            ("Under 1 month's rent", pos * rent * Mask(f"({B}<{E})", lambda u: u.balance < u.rent)),
            ("1 to 2 months", pos * rent * Mask(f"({B}>={E})*({B}<2*{E})", lambda u: u.rent <= u.balance < 2 * u.rent)),
            ("2 to 3 months", pos * rent * Mask(f"({B}>=2*{E})*({B}<3*{E})", lambda u: 2 * u.rent <= u.balance < 3 * u.rent)),
            ("3 months or more", pos * rent * Mask(f"({B}>=3*{E})", lambda u: u.balance >= 3 * u.rent)),
            ("No in-place rent (vacant, model, no rent shown)", pos * Mask(f"({E}<=0)", lambda u: not ((u.rent or 0) > 0))),
        ]
        for label, m in groups:
            self.label(ws, r, label)
            self.f(ws, r, 2, *self.count(m), COUNT)
            fs, s = self.total(m, "balance")
            self.f(ws, r, 3, fs, s, MONEY2)
            self.f(ws, r, 4, f'IFERROR(C{r}/C${first + len(groups)},"")', s / total if total else "", PCT)
            r += 1
        self.label(ws, r, "Total owed", True)
        self.f(ws, r, 2, f"SUM(B{first}:B{r - 1})", len(owe), COUNT, bold=True)
        self.f(ws, r, 3, f"SUM(C{first}:C{r - 1})", total, MONEY2, bold=True)
        tot_row = r
        for c in range(1, 5):
            ws.cell(row=r, column=c).border = TOTAL_BORDER
        r += 2
        top = sorted(owe, key=lambda u: -u.balance)[:TOP_N]
        idx = {id(u): i for i, u in enumerate(self.units)}
        ws.cell(row=r, column=1, value=f"Largest {len(top)} balances (linked to the Rent Roll (clean) tab; ranked when the file was read)").font = _font(NAVY, True)
        r += 1
        _header_row(ws, r, ["Unit", "Status", "Balance owed", "In-place rent", "Months of rent", "Share of all owed"], {1, 2})
        r += 1
        t_first = r
        col_of = lambda field: self.c[field].split("!")[1].split(":")[0].replace("$", "").rstrip("0123456789")  # noqa: E731
        for u in top:
            row = idx[id(u)] + 2
            self.book.formula(ws, r, 1, f"{q(RR_SHEET)}!${col_of('unit')}${row}", u.unit)
            self.book.formula(ws, r, 2, f"{q(RR_SHEET)}!${col_of('status')}${row}", {"occupied": "Occupied", "vacant": "Vacant", "non_revenue": "Non-revenue", "unknown": "Unknown"}[u.status])
            self.f(ws, r, 3, f"{q(RR_SHEET)}!${col_of('balance')}${row}", u.balance, MONEY2)
            self.f(ws, r, 4, f"N({q(RR_SHEET)}!${col_of('rent')}${row})", u.rent or 0, MONEY2)
            self.f(ws, r, 5, f'IFERROR(C{r}/D{r},"")', u.balance / u.rent if u.rent else "", "0.0")
            self.f(ws, r, 6, f'IFERROR(C{r}/$C${tot_row},"")', u.balance / total, PCT)
            r += 1
        self.label(ws, r, f"Top {len(top)}, share of all owed", True)
        top_s = sum(u.balance for u in top)
        self.f(ws, r, 3, f"SUM(C{t_first}:C{r - 1})", top_s, MONEY2, bold=True)
        self.f(ws, r, 6, f'IFERROR(C{r}/$C${tot_row},"")', top_s / total, PCT, bold=True)
        self.key["top_owed"] = (f"$F${r}", top_s / total, PCT, f"The {len(top)} largest rent roll balances / all balances owed")
        for c in range(1, 7):
            ws.cell(row=r, column=c).border = TOTAL_BORDER
        r = self.note(ws, r + 1, "A rent roll balance isn't aged. The A/R aging (if uploaded) says how old it is; see the next block and the AR Aging tab.")
        return r + 1

    # -- 9. A/R aging concentration

    def ar_concentration(self, r: int) -> int:
        ws = self.ws
        ag = self.ar
        if ag is None:
            self.missing.append(("A/R aging concentration", "no A/R aging uploaded"))
            return r
        from .ar_tab import AR_SHEET, FIRST

        A = q(AR_SHEET)
        cur = [(i, x) for i, x in enumerate(ag.residents) if not x.past and x.owed > 0]
        owed = round(sum(x.owed for x in ag.current), 2)
        o60 = round(sum(x.buckets[2] + x.buckets[3] for x in ag.current), 2)
        self.key["ar_60"] = (f"{A}!$B$16", round(o60 / owed, 6) if owed else "", PCT, "AR Aging tab: (61-90 + over 90 days) / owed, current residents")
        if not cur:
            return r
        top = sorted(cur, key=lambda t: -t[1].owed)[:TOP_N]
        r = self.heading(ws, r, f"A/R aging: largest {len(top)} current residents by amount owed (linked to the AR Aging tab)")
        _header_row(ws, r, ["Unit", "0-30 days", "31-60 days", "61-90 days", "Over 90 days", "Owed", "Share of current owed"], {1})
        r += 1
        t_first = r
        for i, x in top:
            row = FIRST + i
            self.book.formula(ws, r, 1, f"{A}!$A${row}", x.unit)
            for b, col in enumerate("FGHI"):
                self.f(ws, r, 2 + b, f"{A}!${col}${row}", x.buckets[b], MONEY2)
            self.f(ws, r, 6, f"{A}!$J${row}", round(x.owed, 2), MONEY2)
            self.f(ws, r, 7, f'IFERROR(F{r}/{A}!$B$12,"")', x.owed / owed if owed else "", PCT)
            r += 1
        self.label(ws, r, f"Top {len(top)}", True)
        s = round(sum(x.owed for _, x in top), 2)
        for c, col in enumerate("BCDEF", start=2):
            v = round(sum(x.buckets[c - 2] for _, x in top), 2) if col != "F" else s
            self.f(ws, r, c, f"SUM({col}{t_first}:{col}{r - 1})", v, MONEY2, bold=True)
        self.f(ws, r, 7, f'IFERROR(F{r}/{A}!$B$12,"")', s / owed if owed else "", PCT, bold=True)
        self.key["ar_top"] = (f"$G${r}", s / owed if owed else "", PCT, f"The {len(top)} current residents owing the most / all owed by current residents (A/R aging)")
        for c in range(1, 8):
            ws.cell(row=r, column=c).border = TOTAL_BORDER
        r = self.note(ws, r + 1, "Current and notice residents only. Past residents' balances are mostly write-offs; they're on the AR Aging tab.")
        return r + 1


def _col(n: int) -> str:
    from openpyxl.utils import get_column_letter

    return get_column_letter(n)


def analytics_tab(book: Book, ctx: Ctx) -> None:
    rr = ctx.report.rent_roll
    if rr is None or not rr.units or not ctx.rr:
        return
    _Tab(book, ctx).build()


def key_figures(report) -> list[dict]:
    """The key figures as the review screen shows them: [{name, value, text, how}], only the ones the files support.
    Built on a scratch workbook (Summary, Rent Roll (clean), AR Aging and this tab only), so the numbers are the same
    ones the downloaded workbook stores, with nothing written anywhere."""
    rr = report.rent_roll
    if rr is None or not rr.units:
        return []
    from .workbook import _rent_roll_tab, _summary_tab

    book = Book()
    ctx = Ctx(report)
    _summary_tab(book, ctx, book.sheet("Summary", grid=False))
    _rent_roll_tab(book, ctx)
    if getattr(report, "ar", None) is not None:
        from .ar_tab import ar_tab

        ar_tab(book, ctx)
    tab = _Tab(book, ctx)
    tab.build()
    out = []
    for k, label in KEY.items():
        if k not in tab.key:
            continue
        _, v, fmt, how = tab.key[k]
        if not isinstance(v, (int, float)):
            continue
        if fmt == MONEY:
            text = f"${v:,.0f}"
        elif fmt == PCT_DIFF:
            text = f"{v:+.1%}"
        else:
            text = f"{v:.1%}"
        out.append({"key": k, "name": label, "short": SHORT[k], "value": v, "text": text, "how": how})
    return out
