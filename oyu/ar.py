"""Read an A/R aging (aged receivables / delinquency) report: who owes what, and how old it is.

Rules only, from the column headers:
  - aging buckets: 0-30 (or "Current"), 31-60, 61-90 and over 90 (91-120, 120+ and the like are added into over 90);
  - prepayments / credits, total owed and net balance when the report prints them;
  - unit, resident id, name, status and charge code when they're there.

Layouts handled: one row per resident; or a resident line followed by one row per charge code and a "Total <unit>"
line; residents grouped under section headings ("Current Residents", "Past Residents") with section and grand totals.

Tie out, never guess: a resident's charge rows must add up to their total line, every section and grand total line
must equal the residents above it (a gap is an error), and each resident's buckets must add up to the total column.
Compared with the rent roll, each current resident's net balance should be that unit's balance; a gap is a warning.

Past residents are kept apart from current ones: what they owe is mostly a future write-off, not rent you'll collect.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import date

from . import scanfix
from .model import Flag, Metric
from .readers import Cell, Grid

BUCKETS = ["0-30", "31-60", "61-90", "Over 90"]

# Header patterns on the raw header text, lower case. Order matters: more specific first.
COLUMNS: list[tuple[str, re.Pattern]] = [
    ("b3", re.compile(r"^(over|more than|greater than|>)\s*90|^9[01]\s*(\+|plus|and over|or more|days and over|-\s*120)|^120\s*\+|^over\s*120|"
                      r"^121|^90\s*\+|^90\s*(days\s*)?(plus|and over|or more)")),
    ("b2", re.compile(r"^6[01]\s*-\s*90|^6[01]\s*to\s*90")),
    ("b1", re.compile(r"^3[01]\s*-\s*60|^3[01]\s*to\s*60")),
    ("b0", re.compile(r"^(0|1)\s*-\s*30|^(0|1)\s*to\s*30|^current(\s*\(0\s*-\s*30\))?\s*$|^under\s*30|^<\s*30")),
    ("prepay", re.compile(r"prepa(y|id)|credits?\b|unapplied")),
    ("net", re.compile(r"\bnet\b")),
    ("total", re.compile(r"total\s*(unpaid|owed|due|balance|delinquen)|^total$|^balance(\s*due)?$|^amount\s*due|^delinquent\s*(amount|balance)")),
    ("code", re.compile(r"charge\s*code|^code$|^charge$")),
    ("status", re.compile(r"status")),
    ("unit", re.compile(r"^(unit|apt|apartment|bldg\s*-\s*unit|unit\s*(#|no\.?|number))$")),
    ("name", re.compile(r"name|^tenant$")),
    ("resident", re.compile(r"^(resident|resident\s*(id|code)|tenant\s*(id|code)|account|lease\s*id)$")),
    ("last_pay", re.compile(r"last\s*(pmt|payment)\s*(date)?$")),
    ("notes", re.compile(r"note|comment|collection")),
]
PAST = re.compile(r"\b(past|former|moved\s*out|prior)\b", re.IGNORECASE)
PAST_STATUS = re.compile(r"\b(past|former|moved\s*out|collections?|skip|write\s*-?\s*off|written\s*off)\b", re.IGNORECASE)
CURRENT_SECTION = re.compile(r"\b(current|notice|residents?)\b", re.IGNORECASE)
TOTAL_ROW = re.compile(r"^\s*(grand\s+)?(sub)?totals?\b", re.IGNORECASE)


@dataclass
class Resident:
    unit: str
    resident: str
    name: str
    status: str  # as printed
    past: bool  # a former resident (moved out), from the section heading or the status
    buckets: list[float] = field(default_factory=lambda: [0.0, 0.0, 0.0, 0.0])
    prepay: float = 0.0  # credits, negative
    ref: str = ""  # the resident's first line
    total_ref: str = ""  # the line the numbers come from (their total line, or their own line)
    note: str = ""

    @property
    def owed(self) -> float:
        return round(sum(self.buckets), 2)

    @property
    def net(self) -> float:
        return round(self.owed + self.prepay, 2)


@dataclass
class Aging:
    name: str
    residents: list[Resident] = field(default_factory=list)
    as_of: tuple[date, str] | None = None
    flags: list[Flag] = field(default_factory=list)
    metrics: list[Metric] = field(default_factory=list)
    rent_roll_check: list[tuple[str, float | None, str, float | None, str]] = field(default_factory=list)  # unit, A/R net, ref, rent roll balance, ref

    @property
    def current(self) -> list[Resident]:
        return [r for r in self.residents if not r.past]

    @property
    def past(self) -> list[Resident]:
        return [r for r in self.residents if r.past]


def _cols(row: list[Cell]) -> dict[str, list[int]]:
    found: dict[str, list[int]] = {}
    for i, c in enumerate(row):
        t = c.text.lower().strip()
        if not t or c.number is not None:
            continue
        for key, pat in COLUMNS:
            if pat.search(t):
                if key == "b3" or key not in found:
                    found.setdefault(key, []).append(i)
                break
    return found


def _find_header(grid: Grid) -> tuple[int, dict[str, list[int]]] | None:
    for r, row in enumerate(grid[:40]):
        cols = _cols(row)
        if sum(k in cols for k in ("b0", "b1", "b2", "b3")) >= 3 and ("unit" in cols or "name" in cols or "resident" in cols):
            return r, cols
    return None


def _num(row: list[Cell], cols: dict[str, list[int]], key: str) -> float | None:
    vals = [row[i].number for i in cols.get(key, []) if i < len(row) and row[i].number is not None]
    return round(sum(vals), 2) if vals else None


def _txt(row: list[Cell], cols: dict[str, list[int]], key: str) -> str:
    i = cols.get(key, [None])[0]
    return row[i].text if i is not None and i < len(row) else ""


def _numbers(row: list[Cell], cols: dict[str, list[int]]) -> tuple[list[float], float | None, bool]:
    b = [_num(row, cols, k) for k in ("b0", "b1", "b2", "b3")]
    has = any(v is not None for v in b)
    return [v or 0.0 for v in b], _num(row, cols, "prepay"), has


def _same_unit(a: str, b: str) -> bool:
    """Two readings of one unit number on a scan: the same digits after look-alikes ('$107' / '5107'), or one digit
    apart ('102' / '5102', '7206' / '7306')."""
    da, db = scanfix.page_digits(a), scanfix.page_digits(b)
    return bool(da and db) and scanfix._edits(da, db) <= 1


def _unit_widths(grid: Grid, h: int, cols: dict[str, list[int]]) -> dict[int, int]:
    """How many units have unit numbers of each length (4 for 2104): the usual shape of a unit number here."""
    from collections import Counter

    return dict(Counter(len(u) for row in grid[h + 1:] if (u := _txt(row, cols, "unit").strip()).isdigit()))


def _better_unit(line: str, total: str, widths: dict[int, int]) -> str:
    """The resident line's unit number unless it isn't shaped like the other units and the total line's (after
    look-alikes) is: '102' on the resident line and 'Total 5102' gives 5102; '$107' / '5107' stays 5107."""
    d = scanfix.page_digits(total)
    usual = max(widths, key=widths.get) if widths else None
    if usual and not (line.isdigit() and len(line) == usual) and d and len(d) == usual:
        return d
    return line


def _scan_repair(grid: Grid, h: int, cols: dict[str, list[int]]) -> tuple[Grid, list[tuple[str, list]]]:
    """A scanned aging report repeats every number: each charge row's buckets add up to its Total Unpaid column (and
    that plus prepaid is its Net), and each unit's charge rows add up to its "Total <unit>" line, which in turn add up
    to the section total. Misread cells are fixed only where those totals prove one value one character from the page
    (oyu/scanfix.py), on a copy of the grid. Returns (the copy, [(where, fixes)])."""
    import copy

    buckets = [i for k in ("b0", "b1", "b2", "b3") for i in cols.get(k, [])]
    tot, pre, net = (cols.get(k, [None])[0] for k in ("total", "prepay", "net"))
    if tot is None or len(buckets) < 4:
        return grid, []
    g = copy.copy(grid)
    g[:] = [list(row) for row in grid]
    label_at = {}
    units: list[tuple[list[int], int]] = []
    sections: list[tuple[list[int], int]] = []
    charge_rows: list[int] = []
    unit_totals: list[int] = []
    for r in range(h + 1, len(g)):
        row = g[r]
        label = next((c.text for c in row if c.text and c.number is None and re.search(r"[A-Za-z]", c.text)), "")
        nums = any(i < len(row) and not row[i].is_empty for i in buckets + [tot])
        if label and TOTAL_ROW.match(label):
            label_at[r] = label
            if re.search(r"\d", label) or re.match(r"^\s*total\s+\S{3,6}\s*$", label, re.IGNORECASE) and not \
                    re.match(r"^\s*total\s+(current|past|former|residents?|notice)\b", label, re.IGNORECASE):
                if charge_rows:
                    units.append((charge_rows, r))
                unit_totals.append(r)
            elif not re.match(r"^\s*grand", label, re.IGNORECASE):
                if unit_totals:
                    sections.append((unit_totals, r))
                unit_totals = []
            charge_rows = []
            continue
        if any(_txt(row, cols, k) for k in ("unit", "resident", "name")) and not nums:
            charge_rows = []  # a resident line starts a unit
            continue
        if nums:
            charge_rows.append(r)
    found: dict[int, list] = {}
    for _ in range(2):  # a fix in a unit can make its section tie, and the other way round
        for blocks, vals, total in ((units, buckets, tot), (sections, buckets, tot)) + (((units, [tot, pre], net),) if pre is not None and net is not None else ()):
            # The report labels each total line ("Total 2104", "Total Past"), so two tying columns are enough to trust it.
            for r, fs in scanfix.repair_blocks(g, blocks, vals, total, min_ties=2).items():
                found.setdefault(r, []).extend(fs)
    where = []
    for r, fs in sorted(found.items()):
        unit_label = next((label_at[t] for t in sorted(label_at) if t >= r), "")
        where.append((unit_label if r not in label_at else label_at[r], fs))
    return g, where


def read_aging(grid: Grid, name: str) -> Aging:
    from .rentroll import find_as_of

    ag = Aging(name)
    found = _find_header(grid)
    if found is None:
        raise ValueError(f"{name} doesn't look like an A/R aging report: no header row with 0-30 / 31-60 / 61-90 / over-90 "
                         "columns and a unit or resident column.")
    h, cols = found
    ag.as_of = find_as_of(grid, h)
    scanned = getattr(grid, "scanned", False)
    if scanned:
        grid, fixed = _scan_repair(grid, h, cols)
        for where, fs in fixed:
            parts = [f"{f.ref.rsplit(' ', 1)[-1]} read as '{f.read_as}' is {f.value:,.2f}" for f in fs[:4]]
            ag.flags.append(Flag("warning", "ar", f"Near '{where}': misread on the scan and corrected from the report's own totals: "
                                 f"{'; '.join(parts)}{f' and {len(fs) - 4} more' if len(fs) > 4 else ''}. Each is the only value that makes "
                                 "the printed totals tie, one character from the page. Check the scan if it matters.", fs[0].ref))
    renamed: list[tuple[str, str, str, str]] = []  # (unit used, resident line, total line, ref)
    unsure: list[tuple[str, str, str]] = []  # (resident line, total line, ref): two readings, both plausible
    widths = _unit_widths(grid, h, cols) if scanned else {}
    label_cols = sorted({i for k in ("unit", "resident", "name", "status", "code") for i in cols.get(k, [])} | {0})
    past_section = False
    cur: Resident | None = None
    charges: list[tuple[list[float], float, str]] = []  # rows under the current resident
    section: list[Resident] = []

    def close() -> None:
        nonlocal cur, charges
        if cur is not None and charges and not cur.total_ref:  # no total line: the charge rows are the resident's numbers
            cur.buckets = [round(sum(c[0][i] for c in charges), 2) for i in range(4)]
            cur.prepay = round(sum(c[1] for c in charges), 2)
            cur.total_ref = charges[0][2]
        cur, charges = None, []

    for row in grid[h + 1:]:
        if not row or all(c.is_empty for c in row):
            continue
        texts = [row[i].text for i in label_cols if i < len(row) and row[i].text]
        label = next((row[i].text for i in range(len(row)) if row[i].text and row[i].number is None), "")
        b, pre, has = _numbers(row, cols)
        ref = row[0].ref
        if label and TOTAL_ROW.match(label):
            m = re.match(r"^\s*total\s+(\S+)\s*$", label, re.IGNORECASE)
            is_unit_total = cur is not None and m is not None and m.group(1) == cur.unit
            if scanned and cur is not None and m is not None and not is_unit_total and _same_unit(m.group(1), cur.unit):
                # The unit number is printed twice (resident line and total line); on a scan one may be misread.
                is_unit_total = True
                fixed_unit = _better_unit(cur.unit, m.group(1), widths)
                if fixed_unit != cur.unit:
                    renamed.append((fixed_unit, cur.unit, m.group(1), cur.ref))
                    cur.unit = fixed_unit
                elif scanfix.page_digits(m.group(1)) != cur.unit:
                    unsure.append((cur.unit, m.group(1), ref))
            if is_unit_total:
                if charges:
                    s = [round(sum(c[0][i] for c in charges), 2) for i in range(4)]
                    if any(abs(s[i] - b[i]) > 0.01 for i in range(4)):
                        ag.flags.append(Flag("error", "ar", f"Unit {cur.unit}: the charge lines add up to {sum(s):,.2f} but the total line says "
                                             f"{sum(b):,.2f}. The total line is used; check the report.", ref))
                cur.buckets, cur.prepay, cur.total_ref = b, pre or 0.0, ref
                close()
                continue
            close()
            group = section if not re.match(r"^\s*grand", label, re.IGNORECASE) else ag.residents
            want = sum(b) + (pre or 0.0)
            got = sum(r.net for r in group)
            if has and abs(want - got) > 0.01:
                ag.flags.append(Flag("error", "ar", f"'{label}' prints {want:,.2f} net, but the {len(group)} resident(s) it covers add up to "
                                     f"{got:,.2f}. A resident may be misread or missing; check the report.", ref))
            elif has:
                ag.flags.append(Flag("info", "ar", f"'{label}' ties to the residents above it ({want:,.2f} net).", ref))
            if group is section:
                section = []
            continue
        unit = _txt(row, cols, "unit")
        rid = _txt(row, cols, "resident")
        nm = _txt(row, cols, "name")
        if not has and pre is None and not (unit and (rid or nm)):
            # A heading: a section title like "Past Residents" switches past/current for the rows below it.
            # Other lone text (a page footer, a note) is skipped and doesn't end the resident above it.
            if label and len(texts) <= 1 and len(label) <= 60 and (PAST.search(label) or CURRENT_SECTION.search(label)):
                close()
                past_section = bool(PAST.search(label)) or (past_section and not CURRENT_SECTION.search(label))
                section = []
            continue
        if unit or rid or nm:
            close()
            status = _txt(row, cols, "status")
            cur = Resident(unit, rid, nm, status, past_section or bool(PAST_STATUS.search(status)), ref=ref, note=_txt(row, cols, "notes"))
            ag.residents.append(cur)
            section.append(cur)
            if has or pre is not None:  # one row per resident: the numbers are on this line
                cur.buckets, cur.prepay, cur.total_ref = b, pre or 0.0, ref
                tot = _num(row, cols, "total")
                if tot is not None and abs(tot - cur.owed) > 0.01 and abs(tot - cur.net) > 0.01:
                    ag.flags.append(Flag("warning", "ar", f"Unit {unit}: the buckets add up to {cur.owed:,.2f} but the total column says {tot:,.2f}.", ref))
                if pre is None and "prepay" not in cols and "net" not in cols and cur.owed < 0:
                    # No prepay column: a negative balance in the current bucket is a credit.
                    cur.prepay, cur.buckets = cur.owed, [0.0] * 4
            continue
        if cur is not None and (has or pre is not None):
            charges.append((b, pre or 0.0, ref))
    close()
    if renamed:
        ag.flags.append(Flag("warning", "ar", f"On this scan, {len(renamed)} unit number(s) read differently on the resident line and the total line; "
                             "the one shaped like the other units is used: " + "; ".join(f"Unit {u} ('{a}' / '{b}')" for u, a, b, _ in renamed) +
                             ". Check them against the scan.", renamed[0][3]))
    if unsure:
        ag.flags.append(Flag("warning", "ar", "On this scan, the resident line and its total line show different unit numbers, so one is misread: " +
                             "; ".join(f"'{a}' / '{b}'" for a, b, _ in unsure) + ". The resident line's number is used; check the scan "
                             "(and the rent roll match for that unit).", unsure[0][2]))
    if not ag.residents:
        ag.flags.append(Flag("warning", "ar", f"Found the aging columns in {name} but no resident lines under them.", grid[h][0].ref if grid[h] else ""))
    _metrics(ag)
    return ag


def read_ar(data: bytes, name: str) -> Aging:
    """The first sheet (or PDF) with an aging header. A scanned PDF raises PdfError, like the other readers."""
    from .readers import read_sheets

    grids = list(read_sheets(data, name))
    for grid in grids:
        if _find_header(grid) is not None:
            ag = read_aging(grid, name)
            ag.flags = [Flag(sev, "ar", msg, ref) for sev, msg, ref in getattr(grid, "notes", [])] + ag.flags
            return ag
    raise ValueError(f"{name} doesn't look like an A/R aging report: no header row with 0-30 / 31-60 / 61-90 / over-90 "
                     "columns and a unit or resident column.")


def _metrics(ag: Aging) -> None:
    m = ag.metrics
    owe = [r for r in ag.residents if r.owed > 0]
    m.append(Metric("Residents with a balance owed", len(owe), f"Residents on {ag.name} owing more than zero"))
    for i, b in enumerate(BUCKETS):
        m.append(Metric(f"A/R {b} days", round(sum(r.buckets[i] for r in ag.residents), 2), f"Sum of the {b} column over {len(ag.residents)} residents"))
    m.append(Metric("A/R owed, all residents", round(sum(r.owed for r in ag.residents), 2), "Sum of the four aging buckets"))
    m.append(Metric("Prepaid / credits", round(sum(r.prepay for r in ag.residents), 2), "Sum of prepayments and credits"))
    m.append(Metric("A/R net", round(sum(r.net for r in ag.residents), 2), "Owed less prepaid"))
    cur, past = ag.current, ag.past
    m.append(Metric("A/R owed, current residents", round(sum(r.owed for r in cur), 2), f"{len(cur)} current / notice residents"))
    m.append(Metric("A/R over 60 days, current residents", round(sum(r.buckets[2] + r.buckets[3] for r in cur), 2), "61-90 plus over 90, current residents"))
    m.append(Metric("A/R owed, past residents", round(sum(r.owed for r in past), 2),
                    f"{len(past)} residents who moved out: mostly a future write-off, not rent you'll collect"))


def compare_rent_roll(ag: Aging, rr) -> list[Flag]:
    """Each current resident's net balance vs that unit's balance on the rent roll. Warnings only."""
    out: list[Flag] = []
    if rr is None:
        return out
    units = {u.unit: u for u in rr.units}
    # Loose matches by digits ("Apt 0101" = "101"), and a rent roll numbered per building ("4-4303") against an A/R
    # aging that prints just "4303". Each is used only when exactly one rent roll unit fits: never a guess between
    # buildings ("A-101" and "B-101").
    loose: dict[str, set[str]] = {}
    for k in units:
        loose.setdefault(re.sub(r"\D", "", k).lstrip("0"), set()).add(k)
    tails: dict[str, set[str]] = {}
    for k in units:
        if "-" in k:
            tails.setdefault(re.sub(r"\D", "", k.split("-", 1)[1]).lstrip("0"), set()).add(k)
    key = {d: next(iter(ks)) for d, ks in loose.items() if d and len(ks) == 1}
    for t, ks in tails.items():
        if t and len(ks) == 1 and t not in loose:
            key[t] = next(iter(ks))
    have_bal = [u for u in rr.units if u.balance is not None]
    if not have_bal:
        out.append(Flag("info", "ar", "The rent roll has no balance column, so the A/R aging can't be checked against it unit by unit."))
        return out
    by_unit: dict[str, list[Resident]] = {}
    for r in ag.current:
        by_unit.setdefault(r.unit, []).append(r)
    matched, gaps = 0, []
    for unit, rs in by_unit.items():
        k = unit if unit in units else key.get(re.sub(r"\D", "", unit).lstrip("0"))
        net = round(sum(r.net for r in rs), 2)
        u = units.get(k) if k else None
        rb = u.balance if u is not None else None
        ag.rent_roll_check.append((unit, net, rs[0].total_ref, rb, u.balance_ref if u is not None else ""))
        if u is None:
            gaps.append(unit)
            out.append(Flag("warning", "ar", f"Unit {unit} is on the A/R aging as a current resident but not on the rent roll.", rs[0].ref))
        elif rb is None or abs(rb - net) > 0.01:
            gaps.append(unit)
            out.append(Flag("warning", "ar", f"Unit {unit}: the A/R aging says {net:,.2f}, the rent roll balance says "
                            f"{'blank' if rb is None else f'{rb:,.2f}'}. Check the report dates, or a payment posted between them.", rs[0].total_ref))
        else:
            matched += 1
    on_ar = {k for k in (unit if unit in units else key.get(re.sub(r"\D", "", unit).lstrip("0")) for unit in by_unit) if k}
    missing = [u for u in have_bal if abs(u.balance) > 0.01 and u.unit not in on_ar]
    for u in missing:
        out.append(Flag("warning", "ar", f"Unit {u.unit} has a balance of {u.balance:,.2f} on the rent roll but isn't on the A/R aging.", u.balance_ref))
        ag.rent_roll_check.append((u.unit, None, "", u.balance, u.balance_ref))
    total = len(by_unit) + len(missing)
    if total and not gaps and not missing:
        out.append(Flag("info", "ar", f"All {matched} current residents' A/R balances match their rent roll balances."))
    ag.metrics.append(Metric("A/R balances matching the rent roll", matched, f"{matched} of {total} units with a balance on either report"))
    if rr.as_of and ag.as_of and ag.as_of[0] != rr.as_of:
        out.append(Flag("warning", "ar", f"The A/R aging is as of {ag.as_of[0]:%m/%d/%Y} but the rent roll is as of {rr.as_of:%m/%d/%Y}; "
                        "balances move between dates.", ag.as_of[1]))
    return out


def bad_debt_note(ag: Aging, t12) -> list[Flag]:
    """Past residents' balances next to the T-12's bad debt. Context, not a number for the model."""
    past = round(sum(r.owed for r in ag.past), 2)
    if t12 is None or past <= 0:
        return []
    bd = sum(i.total for i in t12.items if i.category == "bad_debt")
    return [Flag("info", "ar", f"Past residents owe {past:,.2f} on the A/R aging ({sum(r.buckets[3] for r in ag.past):,.2f} of it over 90 days). "
                 f"The {t12.period} books {abs(bd):,.2f} of bad debt. Expect most of the past-resident balance to be written off, not collected.")]
