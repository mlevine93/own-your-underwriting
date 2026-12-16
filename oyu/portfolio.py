"""Portfolio deals: several properties, each with its own rent roll and T-12, underwritten one by one and rolled up.

Files can hold one property each, or several (a multi-property PM export; see oyu/split.py). Each property's rent roll
is paired with its T-12 by the property name the files print, never by order or by guess. A pair the names can't
make is left unpaired and flagged; `pairs=` lets the user pair files by hand.

The seller's own roll-ups are tie-outs, the same as a one-property file's total row (CLAUDE.md rule 3): a rent roll's
Grand Total row must equal its properties' totals added up, and a Consolidated T-12 must equal the properties'
income, expenses and NOI added up. A gap is an error flag.

Nothing here stores a file (rule 6): bytes in, a Portfolio out. The workbook is oyu/portfolio_book.py.
"""

from __future__ import annotations

import hashlib
import re
from dataclasses import dataclass, field
from datetime import date

from .coa import Mapping
from .header import find_property_name
from .model import Flag
from .pipeline import Report, process_grids
from .readers import Grid, read_sheets
from .rentroll import _find_header as rr_header
from .rentroll import _unit_rows_under, pick_sheet
from .split import Part, Split, _keys, _norm, split_grids
from .t12 import _find_header as t12_header
from .t12 import parse_t12
from .thresholds import Thresholds, using

ORDER = {"error": 0, "warning": 1, "info": 2}
MAX_PROPERTIES = 25  # a workbook column per property; past this a portfolio needs a different layout


@dataclass
class Property:
    name: str  # as the files print it (the rent roll's, else the T-12's); "" when neither does
    name_ref: str
    report: Report
    rr_from: str = ""  # "file.xlsx, rows under 'Property: ...' (A7), A8 to K128"
    t12_from: str = ""


@dataclass
class Portfolio:
    properties: list[Property]
    flags: list[Flag]  # portfolio-level: how files were split and paired, the seller's roll-ups tied out
    inputs: list[tuple[str, str, str, int]] = field(default_factory=list)  # (role, file name, SHA-256, bytes)
    thresholds: Thresholds | None = None
    name: str = ""  # typed by the user; "" = not given (the workbook shows the property names instead)

    @property
    def all_flags(self) -> list[tuple[str, Flag]]:
        """(property name or 'Portfolio', flag), errors first."""
        out = [("Portfolio", f) for f in self.flags]
        for p in self.properties:
            out += [(p.name or "Unnamed property", f) for f in p.report.flags]
        return sorted(out, key=lambda x: ORDER.get(x[1].severity, 3))

    @property
    def errors(self) -> list[Flag]:
        return [f for _, f in self.all_flags if f.severity == "error"]


def _titles(grids: list[Grid], filename: str) -> list[str]:
    """Each sheet's name, read from its cell references ('Rent Roll!A1'); the file name for a CSV or PDF."""
    out = []
    for g in grids:
        ref = next((c.ref for row in g for c in row), "")
        out.append(ref.split("!", 1)[0] if "!" in ref else filename)
    return out


def _is_rent_roll(g: Grid) -> bool:
    found = rr_header(g)
    return bool(found) and _unit_rows_under(g, found) >= 2


def _is_t12(g: Grid) -> bool:
    return t12_header(g) is not None


def _rr_name(g: Grid) -> tuple[str, str] | None:
    found = rr_header(g)
    return find_property_name(g, found[0] if found else min(len(g), 8))


def _t12_name(g: Grid) -> tuple[str, str] | None:
    found = t12_header(g)
    return find_property_name(g, found[0] if found else min(len(g), 8))


def _pick_t12(grids: list[Grid]) -> Grid:
    return next((g for g in grids if _is_t12(g)), grids[0] if grids else [])


def split_file(data: bytes, filename: str, kind: str) -> Split:
    """The properties in one rent roll ('rent_roll') or T-12 ('t12') file."""
    grids = list(read_sheets(data, filename))
    if kind == "rent_roll":
        return split_grids(grids, _titles(grids, filename), _is_rent_roll, _rr_name, pick_sheet)
    return split_grids(grids, _titles(grids, filename), _is_t12, _t12_name, _pick_t12)


def same_property(a: str, b: str) -> bool:
    """Loose name match for pairing: 'qlnrdg - Quillon Ridge' matches 'Quillon Ridge', 'qlnrdg' and
    'Quillon Ridge Apartments'. A shared piece must be 4+ characters, so 'The' or a building letter never pairs two properties."""
    ka = {k for k in _keys(a) if len(k) >= 4}
    kb = {k for k in _keys(b) if len(k) >= 4}
    if ka & kb:
        return True
    # One name inside the other as whole words ('Quillon Ridge' in 'Quillon Ridge Apartments'), 6+ characters.
    ka, kb = {k for k in _keys(a) if len(k) >= 6}, {k for k in _keys(b) if len(k) >= 6}
    return any(f" {x} " in f" {y} " or f" {y} " in f" {x} " for x in ka for y in kb)


@dataclass
class _Piece:
    part: Part
    file: str
    sha: str
    size: int

    @property
    def where(self) -> str:
        return f"{self.file}, {self.part.how}" if self.part.how != "the whole file" else self.file


def _pieces(files: list[tuple[bytes, str]], kind: str, flags: list[Flag]) -> tuple[list[_Piece], list[tuple[Split, str]]]:
    pieces, splits = [], []
    label = "rent roll" if kind == "rent_roll" else "T-12"
    for data, name in files:
        data = bytes(data)
        s = split_file(data, name, kind)
        sha = hashlib.sha256(data).hexdigest()
        if s.shape != "one property":
            how = {"headings": "its 'Property:' headings", "column": "its Property column", "sheets": "its sheets (one per property)"}[s.shape]
            flags.append(Flag("info", kind, f"The {label} {name} holds {len(s.parts)} properties "
                              f"({', '.join(p.name for p in s.parts)}), split by {how}.", s.parts[0].name_ref))
            if s.roll_up is not None:
                flags.append(Flag("info", kind, f"{name}: '{s.roll_up_name}' is the file's own roll-up of the properties, not a property; "
                                  "it's used only to tie the properties out.", _first_ref(s.roll_up)))
        pieces += [_Piece(p, name, sha, len(data)) for p in s.parts]
        splits.append((s, name))
    return pieces, splits


def _first_ref(g: Grid) -> str:
    return next((c.ref for row in g for c in row if not c.is_empty), "")


def _pair(rrs: list[_Piece], t12s: list[_Piece], flags: list[Flag]) -> list[tuple[_Piece | None, _Piece | None]]:
    """Pair rent rolls with T-12s by printed name. One rent roll and one T-12, both unnamed, are paired (the only
    reading); otherwise an unnamed or ambiguous piece stays unpaired and is flagged."""
    if len(rrs) == 1 and len(t12s) == 1 and not (rrs[0].part.name and t12s[0].part.name
                                                  and not same_property(rrs[0].part.name, t12s[0].part.name)):
        return [(rrs[0], t12s[0])]
    used: set[int] = set()
    out: list[tuple[_Piece | None, _Piece | None]] = []
    for r in rrs:
        hits = [i for i, t in enumerate(t12s) if r.part.name and t.part.name and same_property(r.part.name, t.part.name)]
        free = [i for i in hits if i not in used]
        if len(hits) == 1 and free:
            used.add(free[0])
            out.append((r, t12s[free[0]]))
            continue
        if len(hits) > 1:
            flags.append(Flag("error", "t12", f"The rent roll for '{r.part.name}' matches more than one T-12 by name "
                              f"({', '.join(t12s[i].part.name for i in hits)}), so none was paired with it. Upload them as a pair.", r.part.name_ref))
        elif not r.part.name:
            flags.append(Flag("warning", "rent_roll", f"{r.where} doesn't print a property name, so it couldn't be paired with a T-12. "
                              "Upload it as a pair with its T-12.", r.part.name_ref))
        else:
            flags.append(Flag("warning", "rent_roll", f"No T-12 for '{r.part.name}' ({r.where}). It's underwritten from the rent roll "
                              "only: no income, expenses or NOI.", r.part.name_ref))
        out.append((r, None))
    for i, t in enumerate(t12s):
        if i in used:
            continue
        if any(t.part.name and r.part.name and same_property(r.part.name, t.part.name) for r in rrs):
            continue  # already flagged as ambiguous above
        flags.append(Flag("warning", "t12", f"No rent roll for '{t.part.name or t.where}' ({t.where}). It's underwritten from the "
                          "T-12 only: no units, so nothing per unit.", t.part.name_ref))
        out.append((None, t))
    return out


def process_portfolio(
    rent_rolls: list[tuple[bytes, str]] | None = None,
    t12s: list[tuple[bytes, str]] | None = None,
    pairs: list[tuple[tuple[bytes, str] | None, tuple[bytes, str] | None]] | None = None,
    as_of: date | None = None,
    mapping: Mapping | None = None,
    thresholds: Thresholds | None = None,
    name: str = "",
) -> Portfolio:
    """Every property in the files, each underwritten like a one-property deal, plus the portfolio-level checks.

    rent_rolls / t12s: files, each holding one or more properties; paired by name.
    pairs: (rent roll, T-12) files the user paired by hand; each must hold one property."""
    rent_rolls, t12s, pairs = rent_rolls or [], t12s or [], pairs or []
    if not rent_rolls and not t12s and not pairs:
        raise ValueError("Upload each property's rent roll and T-12 (or files that hold several properties).")
    flags: list[Flag] = []
    with using(thresholds) as th:
        rr_pieces, rr_splits = _pieces(rent_rolls, "rent_roll", flags)
        t_pieces, t_splits = _pieces(t12s, "t12", flags)
        matched = _pair(rr_pieces, t_pieces, flags)
        for rr_file, t_file in pairs:
            a, _ = _pieces([rr_file], "rent_roll", []) if rr_file else ([], [])
            b, _ = _pieces([t_file], "t12", []) if t_file else ([], [])
            if len(a) > 1 or len(b) > 1:
                many = rr_file[1] if len(a) > 1 else t_file[1]
                raise ValueError(f"{many} holds several properties. Upload it on its own (not as a pair) and each property is paired by name.")
            matched.append((a[0] if a else None, b[0] if b else None))
            if a and b and a[0].part.name and b[0].part.name and not same_property(a[0].part.name, b[0].part.name):
                flags.append(Flag("warning", "t12", f"You paired the rent roll '{a[0].part.name}' with the T-12 '{b[0].part.name}'. "
                                  "Their names don't match; check they're the same property.", b[0].part.name_ref))
        props = [_underwrite(r, t, as_of, mapping) for r, t in matched]
        if len(props) > MAX_PROPERTIES:
            raise ValueError(f"{len(props)} properties is more than this workbook lays out ({MAX_PROPERTIES}). Split the portfolio into groups.")
        _dupes(props, flags)
        for s, fname in rr_splits:
            flags += _rr_roll_up(s, fname, props)
        for s, fname in t_splits:
            flags += _t12_roll_up(s, fname, props, mapping)
    inputs = []
    seen = set()
    for p in props:
        for row in p.report.inputs:
            if (row[0], row[2]) not in seen:
                seen.add((row[0], row[2]))
                inputs.append(row)
    flags.sort(key=lambda f: ORDER.get(f.severity, 3))
    return Portfolio(props, flags, inputs, th, name.strip())


def _underwrite(r: _Piece | None, t: _Piece | None, as_of, mapping) -> Property:
    rr_name = (r.part.name, r.part.name_ref) if r and r.part.name else None
    t_name = (t.part.name, t.part.name_ref) if t and t.part.name else None
    rep = process_grids(r.part.grid if r else None, t.part.grid if t else None, as_of, mapping, None, rr_name, t_name)
    if r and t and rr_name and t_name and same_property(rr_name[0], t_name[0]):
        # Paired because the names match loosely ('qlnrdg - Quillon Ridge' and 'Quillon Ridge'): say so once,
        # instead of the one-property warning that the two names aren't spelled the same.
        rep.flags = [f for f in rep.flags if not f.message.startswith("The rent roll says '")]
        if _norm(rr_name[0]) != _norm(t_name[0]):
            rep.flags.append(Flag("info", "t12", f"Paired the rent roll '{rr_name[0]}' ({rr_name[1]}) with the T-12 '{t_name[0]}' by name.", t_name[1]))
    rep.inputs = []
    if r:
        rep.inputs.append(("Rent roll", r.where, r.sha, r.size))
    if t:
        rep.inputs.append(("T-12", t.where, t.sha, t.size))
    name, ref = rr_name or t_name or ("", "")
    return Property(_clean_name(name), ref, rep, r.where if r else "", t.where if t else "")


def _clean_name(name: str) -> str:
    """'qlnrdg - Quillon Ridge' shows as 'Quillon Ridge': a short lowercase code before ' - ' is the PM system's
    property code. The cell reference still points at the full heading."""
    m = re.match(r"^\s*([a-z0-9]{2,10})\s+-\s+(.+)$", name)
    return m.group(2).strip() if m else name.strip()


def _dupes(props: list[Property], flags: list[Flag]) -> None:
    seen: dict[str, Property] = {}
    for p in props:
        k = _norm(p.name)
        if k and k in seen:
            flags.append(Flag("warning", "rent_roll", f"'{p.name}' appears twice ({seen[k].rr_from or seen[k].t12_from}; "
                              f"{p.rr_from or p.t12_from}). Both are in the portfolio; remove one if it's the same file twice.", p.name_ref))
        seen.setdefault(k, p)


def _row_label(row) -> str:
    f = [c for c in row if not c.is_empty]
    return _norm(f[0].text) if f and isinstance(f[0].value, str) else ""


def _rr_roll_up(s: Split, fname: str, props: list[Property]) -> list[Flag]:
    """The file's Grand Total row against its properties' own Total rows (or their unit rows) added up."""
    out: list[Flag] = []
    if s.shape == "one property":
        return out
    by_part = [(part, next((x for x in props if x.report.rent_roll and x.rr_from == f"{fname}, {part.how}"), None)) for part in s.parts]
    for grand in s.grand_rows:
        checked = 0
        for j, cell in enumerate(grand):
            if cell.number is None:
                continue
            totals = []
            for part, _ in by_part:
                row = next((r for r in reversed(part.grid) if _row_label(r) == "total" and j < len(r) and r[j].number is not None), None)
                totals.append(row[j] if row else None)
            if all(totals):
                ours, what = sum(c.number for c in totals), "the properties' own Total rows"
            else:
                field_ = _unit_field_at(by_part, cell.ref)
                if field_ is None:
                    continue
                ours = sum(getattr(u, field_) or 0 for _, p in by_part if p for u in p.report.rent_roll.units)
                what = "the properties' unit rows"
            checked += 1
            if abs(cell.number - ours) > 1.0:
                out.append(Flag("error", "rent_roll", f"{fname}: the file's grand total {cell.number:,.2f} ({cell.ref}) doesn't match "
                                f"{what} added up: {ours:,.2f}.", cell.ref))
            else:
                out.append(Flag("info", "rent_roll", f"{fname}: the grand total {cell.number:,.2f} ties to {what} added up.", cell.ref))
        if not checked:
            out.append(Flag("info", "rent_roll", f"{fname}: the grand total row has no column we could tie to the properties.", _first_ref([grand])))
    if s.roll_up is not None:
        from .rentroll import parse_rent_roll

        try:
            whole = parse_rent_roll(s.roll_up)
        except ValueError:
            whole = None
        if whole is not None:
            n = sum(len(p.report.rent_roll.units) for _, p in by_part if p)
            ref = _first_ref(s.roll_up)
            if len(whole.units) != n:
                out.append(Flag("error", "rent_roll", f"{fname}: '{s.roll_up_name}' lists {len(whole.units)} units, the properties {n}.", ref))
            else:
                out.append(Flag("info", "rent_roll", f"{fname}: '{s.roll_up_name}' unit count ties to the properties ({n}).", ref))
    return out


def _col(ref: str) -> str:
    return re.sub(r"\d+$", "", ref.split("!", 1)[-1])


def _unit_field_at(by_part, ref: str) -> str | None:
    """Which unit field (market rent, in-place rent, sq ft) every property read from the grand total cell's column."""
    col = _col(ref)
    found = set()
    for _, p in by_part:
        if not p or not p.report.rent_roll.units:
            return None
        u = p.report.rent_roll.units[0]
        found.add(next((f for f in ("market_rent", "rent", "sqft") if u.refs.get(f) and _col(u.refs[f]) == col), None))
    return found.pop() if len(found) == 1 and None not in found else None


T12_TIES = (("Total income", "income"), ("Total operating expenses", "expenses"), ("NOI", "NOI"))


def _t12_roll_up(s: Split, fname: str, props: list[Property], mapping) -> list[Flag]:
    """A Consolidated sheet or block against the properties' statements added up."""
    out: list[Flag] = []
    if s.roll_up is None:
        return out
    ref = _first_ref(s.roll_up)
    try:
        whole = parse_t12(s.roll_up, mapping=mapping)
    except ValueError as e:
        return [Flag("warning", "t12", f"{fname}: couldn't read '{s.roll_up_name}' to tie it out ({e}).", ref)]
    parts = [p for p in props if p.report.t12 and p.t12_from.startswith(f"{fname}, ")]
    if len(parts) != len(s.parts):
        return [Flag("warning", "t12", f"{fname}: '{s.roll_up_name}' wasn't tied out: not every property in the file was read.", ref)]
    P = whole.period
    for label, word in T12_TIES:
        mine = whole.result.metric(f"{label} ({P})") if any(m.name == f"{label} ({P})" for m in whole.result.metrics) else None
        theirs = [next((m.value for m in p.report.t12.result.metrics if m.name == f"{label} ({p.report.t12.period})"), None) for p in parts]
        if mine is None or any(v is None for v in theirs):
            continue
        ours = sum(theirs)
        if abs(mine - ours) > 1.0:
            out.append(Flag("error", "t12", f"{fname}: '{s.roll_up_name}' total {word} {mine:,.2f} doesn't match the properties added up: "
                            f"{ours:,.2f}. Its lines may be mapped differently, or a property is missing.", ref))
        else:
            out.append(Flag("info", "t12", f"{fname}: '{s.roll_up_name}' total {word} ({mine:,.2f}) ties to the properties added up.", ref))
    return out
