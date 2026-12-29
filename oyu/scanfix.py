"""Fix OCR misreads in a scanned table only where the report's own printed totals prove the fix.

A scanned T-12 prints every number at least twice: once in its row (the 12 months add up to the line's Total column)
and once in its column (the lines of a section add up to that section's TOTAL row, month by month). When a cell is
misread, both of those checks miss by the same amount. So the right value is pinned down two independent ways:

    value from the row    = what the cell must be for the months to add up to the line's printed total
    value from the column = what the cell must be for the section's lines to add up to its printed TOTAL row

A cell is changed only when the totals leave exactly one value for it (both checks agree, or every other line or
column in its section already ties) AND the value looks like what OCR read (its digits
are at most one character from the digits on the page, after the usual look-alikes: S/$/section sign for 5, O for
0, l/I for 1). Anything else is left as read and stays an error. Every change is listed with the text as read, the
value used and the two totals that prove it (rule 1: a stated computation from source cells; rule 2: nothing guessed).

Only scans call this (PdfGrid.scanned). A typed or text-PDF file is never changed.
"""

from __future__ import annotations

import re
from collections import Counter
from dataclasses import dataclass

from .readers import Cell, parse_number

# Characters OCR prints for a digit. Only used to compare digits, never to read a value on its own.
_LOOKALIKE = str.maketrans({"§": "5", "$": "5", "S": "5", "s": "5", "O": "0", "o": "0", "D": "0", "Q": "0", "l": "1", "I": "1",
                            "i": "1", "|": "1", "!": "1", "B": "8", "Z": "2", "z": "2", "G": "6", "b": "6", "g": "9", "q": "9"})
MAX_DIGIT_EDITS = 1
CENT = 0.005


@dataclass
class Fix:
    ref: str
    read_as: str  # the text OCR produced ("" when the cell was empty)
    value: float
    why: str


def page_digits(text: str) -> str:
    """The digits a person would see in the cell: look-alikes swapped for digits, everything else dropped."""
    return re.sub(r"\D", "", text.translate(_LOOKALIKE))


def value_digits(v: float) -> list[str]:
    """How a value can print: with cents ('571327') and, for whole dollars, without ('550')."""
    cents = f"{abs(v):.2f}".replace(".", "")
    out = [cents.lstrip("0") or "0"]
    if abs(v - round(v)) < CENT:
        out.append(str(abs(int(round(v)))))
    return out


def _edits(a: str, b: str) -> int:
    """Edit distance (insert / delete / substitute one digit), capped a little above what we accept."""
    if abs(len(a) - len(b)) > 2:
        return 3
    prev = list(range(len(b) + 1))
    for i, ca in enumerate(a, 1):
        cur = [i]
        for j, cb in enumerate(b, 1):
            cur.append(min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (ca != cb)))
        prev = cur
    return prev[-1]


def looks_like(text: str | Cell, v: float, edits: int = MAX_DIGIT_EDITS) -> bool:
    """Could OCR have printed `text` for the value v? Digits within one edit (a digit misread, dropped or added), or
    two for a cell that couldn't be read as a number at all. A cell read as a number is compared as it prints, with
    cents (512.5 was on the page as 512.50)."""
    if isinstance(text, Cell):
        seen = value_digits(text.number) if text.number is not None else [page_digits(text.text)]
    else:
        seen = [page_digits(text)]
    seen = [s for s in seen if s]
    return any(_edits(s, d) <= edits for s in seen for d in value_digits(v))


def _distinctive(g: float) -> bool:
    """A gap with two or more significant digits (1,419,403.59) is too specific to match another gap by chance;
    a one-digit gap (500, 0.30) is what any single misread makes, so two of them can match by chance."""
    return len(page_digits(f"{abs(g):.2f}").strip("0")) >= 2


def _num(c: Cell | None) -> float | None:
    if c is None or c.is_empty:
        return 0.0  # an empty cell on a T-12 is a zero month
    if c.number is not None:
        return c.number
    return None  # text with digits OCR couldn't read as a number: unknown


def repair_t12(grid: list[list[Cell]], first_row: int, month_cols: list[int], total_col: int | None, label_col: int,
               subtotal_start: tuple[str, ...]) -> list[tuple[str, list[Fix]]]:
    """Fix misread month / total cells of a scanned T-12 in place. Returns [(line label, fixes)] for the flags.

    Rows: a line with numbers is a detail line; a line whose label starts with a subtotal word ("TOTAL ...") closes the
    block of detail lines above it (back to the last heading or subtotal)."""
    if total_col is None:
        return []
    cols = list(month_cols) + [total_col]

    def label(r: int) -> str:
        row = grid[r]
        return row[label_col].text if label_col < len(row) else ""

    def has_numbers(r: int) -> bool:
        row = grid[r]
        return any(c < len(row) and not row[c].is_empty and re.search(r"\d", row[c].text) for c in cols)

    blocks: list[tuple[list[int], int]] = []
    current: list[int] = []
    for r in range(first_row, len(grid)):
        lab = label(r).strip()
        if not lab:
            continue
        if not has_numbers(r):
            current = []  # a heading starts a new block
            continue
        if re.sub(r"[^a-z ]", "", lab.lower()).strip().startswith(subtotal_start):
            if current:
                blocks.append((current, r))
            current = []
            continue
        current.append(r)
    fixes = repair_blocks(grid, blocks, month_cols, total_col)
    if hasattr(grid, "read_again"):
        more = second_looks(grid, blocks, month_cols, total_col)
        if more:
            for r, fs in repair_blocks(grid, blocks, month_cols, total_col).items():
                more.setdefault(r, []).extend(fs)
            for r, fs in more.items():
                seen = {f.ref: f for f in fixes.get(r, [])}
                for f in fs:
                    first = seen.get(f.ref)
                    seen[f.ref] = Fix(f.ref, first.read_as, f.value, f.why) if first else f
                fixes[r] = sorted(seen.values(), key=lambda f: f.ref)
    return [(label(r), fs) for r, fs in sorted(fixes.items())]


# A value OCR read on a second look, after look-alikes: '2,133.08', '2.133.08', '(1,250.00)'. The last mark before
# two digits is the decimal point; any other marks must split off groups of three. Anything else isn't used.
_SHAPED = re.compile(r"^(\(|-)?(\d{1,3}(?:[.,]\d{3})*)[.,](\d{2})(\)|-)?$")


def shaped_value(text: str) -> float | None:
    t = (text or "").strip().translate(_LOOKALIKE)
    m = _SHAPED.match(t)
    if not m:
        return None
    v = int(re.sub(r"\D", "", m.group(2))) + int(m.group(3)) / 100
    return -v if m.group(1) or m.group(4) else v


def _one_way(grid, blk, kind: str, k: int, options, cell, month_cols, total_col, most: int = 3):
    """In one line (kind "row") or column ("col") that doesn't tie: the only set of second readings, fewest cells first
    (up to `most`), that makes it tie without breaking a check that tied before. None if there's none or more than one.
    The line's total never fills a cell in by itself here: on the rough Wrenfield T-12 that made 9 wrong changes,
    because a section with many misreads has more than one way to add up."""
    from itertools import combinations, product

    rows, sub = blk
    cols = list(month_cols) + [total_col]
    ties = (lambda: _row_ties(k, cell, month_cols, total_col)) if kind == "row" else (lambda: _col_ties(blk, k, cell))
    if ties():
        return None
    line = [(k, c) for c in cols] if kind == "row" else [(r, k) for r in rows + [sub]]
    mine = [rc for rc in line if rc in options]

    def other(rc):
        return (lambda: _col_ties(blk, rc[1], cell)) if kind == "row" else (lambda: _row_ties(rc[0], cell, month_cols, total_col))

    for n in range(1, min(most, len(mine)) + 1):
        hits = []
        for rcs in combinations(mine, n):
            if sum(len(options[rc]) for rc in rcs) > 40:
                continue
            before = [other(rc)() for rc in rcs]
            saved = [grid[r][c] for r, c in rcs]
            for vals in product(*(options[rc] for rc in rcs)):
                for (r, c), v, was in zip(rcs, vals, saved):
                    grid[r][c] = Cell(float(v), was.ref)
                if ties() and all(other(rc)() or not b for rc, b in zip(rcs, before)):
                    hits.append(list(zip(rcs, vals)))
            for (r, c), was in zip(rcs, saved):
                grid[r][c] = was
            if len(hits) > 1:
                return None
        if hits:
            return hits[0]
    return None


def second_looks(grid, blocks: list[tuple[list[int], int]], month_cols: list[int], total_col: int,
                 min_ties: int = 3) -> dict[int, list[Fix]]:
    """Scans only, after repair_blocks: for each section that still doesn't add up, OCR looks again at every number in
    the lines and columns that are off (oyu/ocr.py LOOKS: the same spot drawn bigger, and softened). A value read on
    a second look is used only when, with it, a line or column that was off ties to the cent, it is the only second
    reading in that line or column that does, and it doesn't break the cell's other check if that one tied before.
    The value is then both read off the page and proven by a printed total. Returns {row: [fixes]}."""
    cols = list(month_cols) + [total_col]

    def cell(r: int, c: int) -> Cell | None:
        row = grid[r]
        return row[c] if c < len(row) else None

    todo = []
    for blk in blocks:
        rows = blk[0] + [blk[1]]
        ties = sum(1 for c in cols if _col_ties(blk, c, cell))
        if ties < min(min_ties, len(cols) - 1):
            continue  # a TOTAL row that isn't a plain sum of the lines above
        bad_rows = [r for r in rows if not _row_ties(r, cell, month_cols, total_col)]
        bad_cols = [c for c in cols if not _col_ties(blk, c, cell)]
        if bad_rows or bad_cols:
            spots = {(r, c) for r in bad_rows for c in cols} | {(r, c) for c in bad_cols for r in rows}
            todo.append((blk, sorted(rc for rc in spots if cell(*rc) is not None)))
    refs = [cell(*rc).ref for _, spots in todo for rc in spots]
    if not refs:
        return {}
    looks = grid.read_again(refs)
    fixes: dict[int, list[Fix]] = {}
    for blk, spots in todo:
        rows = blk[0] + [blk[1]]
        options: dict[tuple[int, int], list[float]] = {}
        for rc in spots:
            cur = _num(cell(*rc))
            seen = list(looks.get(cell(*rc).ref, []))
            if cur is None:
                seen.append(cell(*rc).text)  # the first read, with look-alikes: '§,713.27' is 5,713.27
            vals = {round(v, 2) for t in seen if (v := shaped_value(t)) is not None}
            vals = [v for v in sorted(vals) if cur is None or abs(v - cur) >= CENT]
            if vals:
                options[rc] = vals
        for _ in range(len(options)):
            found = None
            for kind, k in [("row", r) for r in rows] + [("col", c) for c in cols]:
                found = _one_way(grid, blk, kind, k, options, cell, month_cols, total_col)
                if found:
                    break
            if not found:
                break
            for (r, c), v in found:
                was = grid[r][c]
                grid[r][c] = Cell(float(v), was.ref)
                options.pop((r, c), None)
                both = _row_ties(r, cell, month_cols, total_col) and _col_ties(blk, c, cell)
                why = ("read again on the scan; its line and its column both tie with it" if both else
                       "read again on the scan; the only second reading that makes its " + ("line" if kind == "row" else "section's TOTAL") + " tie")
                fixes.setdefault(r, []).append(Fix(was.ref, was.text, v, why))
    return fixes


def repair_blocks(grid: list[list[Cell]], blocks: list[tuple[list[int], int]], month_cols: list[int],
                  total_col: int, min_ties: int = 3) -> dict[int, list[Fix]]:
    """Fix misread cells of a scanned table in place, block by block. Each block is (detail rows, its TOTAL row): the
    detail rows add up to the TOTAL row in every column, and in every row the value columns add up to total_col.
    A block is used as a check only when its TOTAL row ties on at least min_ties columns as read, so a TOTAL that isn't
    a plain sum of the rows above is never trusted. Returns {row: [fixes]}."""
    cols = list(month_cols) + [total_col]

    def cell(r: int, c: int) -> Cell | None:
        row = grid[r]
        return row[c] if c < len(row) else None

    cell.grid = grid  # _resolve tries readings in place

    def row_gap(r: int) -> tuple[float | None, list[int]]:
        """Printed total less the sum of the months, and which cells are unreadable."""
        unknown = [c for c in cols if _num(cell(r, c)) is None]
        if unknown:
            return None, unknown
        return _num(cell(r, total_col)) - sum(_num(cell(r, c)) for c in month_cols), []

    def col_gap(block: tuple[list[int], int], c: int) -> tuple[float | None, list[int]]:
        rows, sub = block
        unknown = [r for r in rows + [sub] if _num(cell(r, c)) is None]
        if unknown:
            return None, unknown
        return _num(cell(sub, c)) - sum(_num(cell(r, c)) for r in rows), []

    def trusted(block: tuple[list[int], int]) -> bool:
        ties = sum(1 for c in cols if (g := col_gap(block, c)[0]) is not None and abs(g) < CENT)
        return ties >= min(min_ties, len(cols) - 1)  # a structural sum ties on some months even with misreads; every change is re-proven below

    original: dict[tuple[int, int], tuple[Cell, str]] = {}

    def put(r: int, c: int, v: float, why: str, edits: int = MAX_DIGIT_EDITS) -> bool:
        x = cell(r, c)
        cur = _num(x)
        v = round(v, 2)
        if x is None or (cur is not None and abs(cur - v) < CENT) or not looks_like(x, v, edits):
            return False
        original.setdefault((r, c), (x, why))
        grid[r][c] = Cell(float(v), x.ref)
        return True

    used_weak = False
    for blk, weak_ok in ((b, w) for b in blocks if trusted(b) for w in (True, False)):
        if not weak_ok and not used_weak:
            continue  # the first pass used no weak match, so it stands
        rows = blk[0] + [blk[1]]
        before = set(original)
        used_weak = False
        for _ in range(8):  # each fix can expose the next one
            bad_rows = [r for r in rows if not _row_ties(r, cell, month_cols, total_col)]
            bad_cols = [c for c in cols if not _col_ties(blk, c, cell)]
            if not bad_rows and not bad_cols:
                break
            changed = False
            # Unreadable cells: the page's own digits allow only a few readings ('2.250.S2' is 2,250.52; '134165' is
            # 1,341.65 or 134,165). Use one only when exactly one combination makes its line, or its column, tie.
            for r in bad_rows:
                changed |= _resolve([(r, c) for c in cols if _num(cell(r, c)) is None],
                                    lambda: _row_gap(r, cell, month_cols, total_col), cell, put, "its line ties only with this reading")
            for c in bad_cols:
                changed |= _resolve([(r, c) for r in rows if _num(cell(r, c)) is None],
                                    lambda: _col_gap(blk, c, cell), cell, put, "its section's TOTAL ties only with this reading")
            if changed:
                continue
            if len(bad_rows) == 1:
                # Only one line in the section is off, so every column that's off is off in that line.
                r = bad_rows[0]
                for c in bad_cols:
                    v = _need_from_col(blk, r, c, cell)
                    changed |= v is not None and put(r, c, v, "only line in its section that doesn't add up")
            elif len(bad_cols) == 1:
                # Only one column is off, so every line that's off is off in that column.
                c = bad_cols[0]
                for r in bad_rows:
                    v = _need_from_row(r, c, cell, month_cols, total_col)
                    changed |= v is not None and put(r, c, v, "only column in its section that doesn't add up")
            else:
                # One misread at a crossing: its line and its column miss by the same amount, and no other pair does.
                # Only when every off line and column has a known gap: an unreadable cell could hide a second match.
                rg = {r: g for r in bad_rows if (g := _row_gap(r, cell, month_cols, total_col)) is not None}
                cg = {c: g for c in bad_cols if (g := _col_gap(blk, c, cell)) is not None}
                all_known = len(rg) == len(bad_rows) and len(cg) == len(bad_cols)
                pairs = {}
                for r in rg:
                    for c in cg:
                        v1, v2, cur = _need_from_row(r, c, cell, month_cols, total_col), _need_from_col(blk, r, c, cell), _num(cell(r, c))
                        if v1 is not None and v2 is not None and cur is not None and abs(v1 - v2) < CENT and abs(v1 - cur) >= CENT:
                            pairs[(r, c)] = v1
                pairs = {rc: v for rc, v in pairs.items() if sum(1 for rr, cc in pairs if rr == rc[0] or cc == rc[1]) == 1}
                # A one-digit gap (0.30, 500) is what any single misread makes, so two of them can match by chance:
                # a line off 0.30 in one month and a column off 0.30 from another line's misread. Such a match is
                # "weak": kept only if the whole section ends up tying (see below), else the section is redone without.
                weak = {rc for rc, v in pairs.items() if not _distinctive(v - _num(cell(*rc)))}
                pairs = {rc: v for rc, v in pairs.items() if rc not in weak or (all_known and weak_ok)}
                used_weak |= bool(weak & set(pairs))
                for (r, c), v in pairs.items():
                    changed |= put(r, c, v, "its line and its column miss by the same amount")
                # An unreadable cell that is the only unreadable cell in the whole section.
                unknown = [(r, c) for r in rows for c in cols if _num(cell(r, c)) is None]
                for r in (bad_rows if len(unknown) == 1 else []):
                    for c in bad_cols:
                        if _num(cell(r, c)) is None:
                            v1, v2 = _need_from_row(r, c, cell, month_cols, total_col), _need_from_col(blk, r, c, cell)
                            if v1 is not None and v2 is not None and abs(v1 - v2) < CENT:
                                changed |= put(r, c, v1, "unreadable; its line and its column agree on the value", 2)
            if not changed:
                break
        # Re-prove: every changed cell must end with its line or its column tying to the cent (the other may still hold
        # a misread elsewhere, which stays an error), or the whole block goes back as read.
        # A weak match also needs every line and column of the section to tie in the end; otherwise this pass goes
        # back and the section is tried again without weak matches.
        new = [rc for rc in original if rc not in before]
        untied = any(not (_row_ties(r, cell, month_cols, total_col) or _col_ties(blk, c, cell)) for r, c in new)
        if used_weak and not untied:
            untied = any(not _row_ties(r, cell, month_cols, total_col) for r in rows) or any(not _col_ties(blk, c, cell) for c in cols)
        used_weak = used_weak and untied and weak_ok  # redo this section without weak matches
        if untied:
            for rc in new:
                grid[rc[0]][rc[1]] = original.pop(rc)[0]
    fixes: dict[int, list[Fix]] = {}
    for (r, c), (was, why) in sorted(original.items()):
        now = grid[r][c]
        fixes.setdefault(r, []).append(Fix(now.ref, was.text, now.value, why))
    return fixes


def text_readings(text: str) -> list[float]:
    """The few numbers an unreadable scanned cell can be: look-alikes as digits, then the digits as dollars or as
    dollars and cents (a dropped or misread decimal point). Signs come from a leading '-' or '('."""
    t = text.strip()
    neg = t.startswith(("-", "(")) or t.endswith(("-", ")")) and t[:1] in "-("
    d = page_digits(t)
    if not d or len(d) > 9:
        return []
    out = {float(int(d)), int(d) / 100}
    return sorted(-v if neg else v for v in out)


def _resolve(unknown: list[tuple[int, int]], gap_fn, cell, put, why: str) -> bool:
    """Try every combination of readings for the unreadable cells of one line or column; apply the only one that ties."""
    if not unknown or len(unknown) > 3:
        return False
    options = [text_readings(cell(r, c).text) for r, c in unknown]
    if not all(options):
        return False
    saved = {rc: cell(*rc) for rc in unknown}
    hits = []
    for combo in _product(options):
        for (r, c), v in zip(unknown, combo):
            cell.grid[r][c] = Cell(float(v), saved[(r, c)].ref)
        g = gap_fn()
        if g is not None and abs(g) < CENT:
            hits.append(combo)
        if len(hits) > 1:
            break
    for (r, c), x in saved.items():
        cell.grid[r][c] = x
    if len(hits) != 1:
        return False
    return any([put(r, c, v, why) for (r, c), v in zip(unknown, hits[0])])


def _product(options: list[list[float]]):
    if not options:
        yield ()
        return
    for v in options[0]:
        for rest in _product(options[1:]):
            yield (v, *rest)


def _row_ties(r: int, cell, month_cols: list[int], total_col: int) -> bool:
    vals = [_num(cell(r, c)) for c in month_cols + [total_col]]
    return None not in vals and abs(vals[-1] - sum(vals[:-1])) < CENT


def _col_ties(blk: tuple[list[int], int], c: int, cell) -> bool:
    rows, sub = blk
    vals = [_num(cell(r, c)) for r in rows]
    s = _num(cell(sub, c))
    return s is not None and None not in vals and abs(s - sum(vals)) < CENT


def _row_gap(r: int, cell, month_cols: list[int], total_col: int) -> float | None:
    vals = [_num(cell(r, c)) for c in month_cols + [total_col]]
    return None if None in vals else vals[-1] - sum(vals[:-1])


def _col_gap(blk: tuple[list[int], int], c: int, cell) -> float | None:
    rows, sub = blk
    vals = [_num(cell(r, c)) for r in rows]
    s = _num(cell(sub, c))
    return None if s is None or None in vals else s - sum(vals)


def _need_from_row(r: int, c: int, cell, month_cols: list[int], total_col: int) -> float | None:
    """The value cell (r, c) must hold for its row to tie, if every other cell in the row reads as a number."""
    others = [cc for cc in month_cols + [total_col] if cc != c]
    vals = [_num(cell(r, cc)) for cc in others]
    if any(v is None for v in vals):
        return None
    if c == total_col:
        return sum(vals)
    total = _num(cell(r, total_col))
    return total - sum(_num(cell(r, cc)) for cc in month_cols if cc != c)


def _need_from_col(blk: tuple[list[int], int], r: int, c: int, cell) -> float | None:
    """The value cell (r, c) must hold for its block's TOTAL row to tie in column c."""
    rows, sub = blk
    if r == sub:
        vals = [_num(cell(rr, c)) for rr in rows]
        return None if any(v is None for v in vals) else sum(vals)
    vals = [_num(cell(rr, c)) for rr in rows if rr != r]
    s = _num(cell(sub, c))
    if s is None or any(v is None for v in vals):
        return None
    return s - sum(vals)


def describe(label: str, fixes: list[Fix]) -> str:
    again = [f.why.startswith("read again") for f in fixes]
    parts = [f"{f.ref.split('!')[-1]} read as '{f.read_as}' is {f.value:,.2f}{' (read again)' if a else ''}" for f, a in zip(fixes[:4], again)]
    more = f" and {len(fixes) - 4} more" if len(fixes) > 4 else ""
    how = []
    if not all(again):
        how.append("its digits are within one character of the page (two for a cell OCR couldn't read at all)")
    if any(again):
        how.append("a value marked 'read again' is what OCR read on a second look at the same spot on the page")
    return (f"'{label}': misread on the scan and corrected from the report's own totals: {'; '.join(parts)}{more}. "
            f"Each is the only value that makes the report's printed totals tie, and {'; '.join(how)}. Check the scan if this line matters.")


# --- Unit numbers on a scanned rent roll -------------------------------------------------------------------------------

_UNIT_TEXT = re.compile(r"[\dSsOoIil|!§$BZG]{1,8}")


def _lis(nums: list[int]) -> set[int]:
    """Positions of one longest strictly increasing run through nums (the units that are in the report's order)."""
    import bisect
    tails: list[int] = []
    tail_at: list[int] = []
    back = [-1] * len(nums)
    for i, v in enumerate(nums):
        k = bisect.bisect_left(tails, v)
        if k == len(tails):
            tails.append(v)
            tail_at.append(i)
        else:
            tails[k] = v
            tail_at[k] = i
        back[i] = tail_at[k - 1] if k else -1
    out, i = set(), tail_at[-1] if tail_at else -1
    while i >= 0:
        out.add(i)
        i = back[i]
    return out


def renumber_units(seq: list[tuple[str, str]], min_units: int = 20) -> dict[str, tuple[str, str]]:
    """Unit numbers misread on a scanned rent roll sorted by unit number. seq is [(cell ref, unit text)] in report order.

    Only when most units are plain numbers of one length (2105, 5307) and in ascending order. A unit that breaks the
    order (or isn't a plain number) sits between two units that are in order; the run of such units between those two
    gets new numbers only when there's exactly one way to number them that is ascending, between the two, not used
    anywhere else, with each number at most one character from what the page shows (after look-alikes: § for 5),
    and the fewest changes. '102' between 5101 and 5103 is 5102; a second '1206' right after 1204 is 1205.
    When two numberings tie on changes, the one using fewer endings no unit in order has (the last two digits:
    '2203' between 2108 and 2202 is 2201, not 2200, when no floor has a unit ending 00) wins; still tied = left.
    Returns {ref: (new unit, text as read)}; anything else is left as read (the order check still flags it)."""
    digits = [page_digits(t) if _UNIT_TEXT.fullmatch(t.strip()) else "" for _, t in seq]
    plain = [t.strip() for _, t in seq]
    lengths = Counter(len(p) for p in plain if p.isdigit())
    if len(seq) < min_units or not lengths:
        return {}
    width, n_width = lengths.most_common(1)[0]
    if n_width < 0.8 * len(seq):
        return {}
    valid = [i for i, p in enumerate(plain) if p.isdigit() and len(p) == width]
    vals = [int(plain[i]) for i in valid]
    if sum(a < b for a, b in zip(vals, vals[1:])) < 0.9 * max(1, len(vals) - 1):
        return {}
    # Anchors: units in the longest ascending run that also aren't next to a duplicate or a descent.
    in_run = {valid[k] for k in _lis(vals)}
    suspect = set(range(len(seq))) - in_run
    for a, b in zip(valid, valid[1:]):
        if int(plain[a]) >= int(plain[b]):
            suspect |= {a, b}
    used = Counter(plain[i] for i in valid)
    endings = {plain[i][-2:] for i in in_run}
    out: dict[str, tuple[str, str]] = {}
    i = 0
    while i < len(seq):
        if i not in suspect:
            i += 1
            continue
        j = i
        while j < len(seq) and j in suspect:
            j += 1
        run = list(range(i, j))
        i = j
        if run[0] == 0 or j >= len(seq):
            continue  # needs a unit in order on both sides
        lo, hi = int(plain[run[0] - 1]), int(plain[j])
        choices = []
        for k in run:
            opts = []
            if digits[k]:
                for n in _numbers_near(digits[k], width, lo, hi):
                    s = str(n)
                    if s == plain[k] or used[s] == 0:
                        # edits first; an ending no unit in order has only breaks a tie (edits stay under 1,000)
                        opts.append((n, 1000 * _edits(digits[k], s) + (s[-2:] not in endings)))
            choices.append(opts)
        keep = [k for k, o in zip(run, choices) if o]
        best = _best_ascending([o for o in choices if o])
        if best is None:
            continue
        for k, n in zip(keep, best):
            s = str(n)
            if s != plain[k]:
                out[seq[k][0]] = (s, seq[k][1])
                used[s] += 1
                used[plain[k]] -= 1
    return out


def _numbers_near(d: str, width: int, lo: int, hi: int) -> list[int]:
    """Numbers of `width` digits strictly between lo and hi within one digit edit of d."""
    cands = {d} if len(d) == width else set()
    for p in range(len(d) + 1):
        for x in "0123456789":
            cands.add(d[:p] + x + d[p:])  # a dropped digit
    for p in range(len(d)):
        cands.add(d[:p] + d[p + 1:])  # an extra digit
        for x in "0123456789":
            cands.add(d[:p] + x + d[p + 1:])  # a misread digit
    return sorted(int(c) for c in cands if len(c) == width and c[0] != "0" and lo < int(c) < hi)


def _best_ascending(choices: list[list[tuple[int, int]]]) -> list[int] | None:
    """The one ascending pick (one option per slot) with the fewest edits; None if none or tied."""
    best: list = [None, 0, None]  # cost, count at that cost, pick

    def walk(k: int, floor: int, cost: int, pick: list[int]):
        if best[0] is not None and cost > best[0]:
            return
        if k == len(choices):
            if best[0] is None or cost < best[0]:
                best[:] = [cost, 1, list(pick)]
            elif cost == best[0]:
                best[1] += 1
            return
        for n, e in choices[k]:
            if n > floor:
                pick.append(n)
                walk(k + 1, n, cost + e, pick)
                pick.pop()

    if sum(len(c) for c in choices) > 400:
        return None
    walk(0, -1, 0, [])
    return best[2] if best[0] is not None and best[1] == 1 else None


__all__ = ["Fix", "describe", "looks_like", "page_digits", "parse_number", "renumber_units", "repair_t12"]
