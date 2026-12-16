"""Fill your own Excel template: write our numbers into a copy of your model, touching nothing else.

How (see docs/TEMPLATES.md):
- Which cells: a map CSV (sheet,cell,key), or names already in the template (oyu_t12_noi pointing at an input cell).
- Only the mapped cells change. The file is edited as a zip: only the worksheet XML of the mapped sheets is
  rewritten, and inside it only the mapped cells. Every other part (charts, pivots, macros, styles, data
  validation, other sheets) is copied unchanged. A spreadsheet library would rewrite the whole file and could
  drop some of those.
- A mapped cell that holds a formula is skipped and flagged, unless overwrite_formulas is set. Inputs get values;
  the model's logic stays the user's.
- The template is never written. Output is new bytes for a new file.
- The output is marked to recalculate fully on open, so the template's own formulas pick up the new inputs.
- Values come from the same place as the Model Link tab (same keys), so a key that's blank for this deal is
  left empty and reported, never 0.
- Tables too: rr.<field> keys drop the rent roll one unit per row, t12.<field> keys drop the T-12 one line per row,
  each into a block of `rows` rows the map sets aside. t12m.<category> keys drop 12 monthly totals across a row.
  Cells in the block past the last unit or line are cleared (an old deal's numbers never linger); formulas in it
  are skipped and reported. A deal that doesn't fit the block is refused for that table, never cut short.
- The map can live in the template itself, on a sheet called "OYU Map" (same columns as the CSV), so the user maps
  once and every deal reuses it. `oyu/fill_suggest.py` drafts a map from the template's own labels.
"""

from __future__ import annotations

import csv
import io
import posixpath
import re
import zipfile
from dataclasses import dataclass, field
from datetime import date, datetime
from typing import Any, Callable, NamedTuple
from xml.sax.saxutils import escape

from openpyxl.utils import column_index_from_string, get_column_letter

MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_CELL_REF = re.compile(r"^\$?([A-Z]{1,3})\$?(\d+)$")


class MapEntry(NamedTuple):
    sheet: str
    cell: str
    key: str
    rows: int | None = None  # table keys (rr. / t12.): how many rows the template sets aside, from `cell` down


CLEAR = object()  # write an empty cell (keeps its format): a table block's rows past this deal's last unit / line
TABLE_DOWN = ("rr.", "t12.")  # one value per row, downward, `rows` rows
ACROSS = "t12m."  # one value per month, to the right, always 12 cells


@dataclass
class FillResult:
    data: bytes
    written: list[tuple[str, str, str, Any]] = field(default_factory=list)  # (sheet, cell, key, value)
    skipped: list[tuple[str, str, str, str]] = field(default_factory=list)  # (sheet, cell, key, why)
    cleared: list[tuple[str, str, str]] = field(default_factory=list)  # (sheet, cell, key): old values cleared inside a table block
    problems: list[tuple[str, str]] = field(default_factory=list)  # (severity, message): a whole table refused, a short statement

    def skip_lines(self) -> list[str]:
        """Skipped cells, one line per sheet + key + reason (a 500-row block of formulas is one line, not 500)."""
        groups: dict[tuple[str, str, str], list[str]] = {}
        for s, c, k, why in self.skipped:
            groups.setdefault((s, k, why), []).append(c)
        out = []
        for (s, k, why), cells in groups.items():
            where = f"{s}!{cells[0]}" if len(cells) == 1 else f"{s}!{cells[0]}..{cells[-1]} ({len(cells)} cells)"
            out.append(f"{where} ({k}): {why}")
        return out

    def report(self) -> str:
        lines = [f"Wrote {len(self.written)} cell(s)." + (f" Emptied {len(self.cleared)} cell(s) inside the mapped table blocks (blank for that unit or line, or past the last one)." if self.cleared else "")]
        lines += [f"  {sev}: {msg}" for sev, msg in self.problems]
        lines += [f"  skipped {line}" for line in self.skip_lines()]
        return "\n".join(lines)


def link_values(report) -> dict[str, Any]:
    """key -> value, exactly as on the Model Link tab (None when blank for this deal)."""
    from .workbook import _link_rows, build

    book = build(report)
    out = {}
    for key, _desc, get in _link_rows(book.ctx):
        _ref, v, _fmt = get()
        out[key] = None if v == "" else v
    return out


def _status_word(u) -> str:
    from .workbook import STATUS_WORD

    return STATUS_WORD.get(u.status, u.status)


# Rent roll columns: key -> (what it is, value for one unit). Same reading as the Rent Roll (clean) tab.
# No resident names: a model doesn't need them, and the filled file travels further than ours.
RR_FIELDS: dict[str, tuple[str, Callable]] = {
    "unit": ("Unit", lambda u: u.unit),
    "floorplan": ("Floorplan / unit type", lambda u: u.floorplan or None),
    "beds": ("Bedrooms (studio = 0)", lambda u: u.beds),
    "baths": ("Bathrooms", lambda u: u.baths),
    "sqft": ("Square feet", lambda u: u.sqft),
    "market_rent": ("Market rent (monthly)", lambda u: u.market_rent),
    "rent": ("In-place (lease) rent (monthly)", lambda u: u.rent),
    "loss_to_lease": ("Loss-to-lease (market - in-place, occupied units)",
                      lambda u: (u.market_rent - u.rent) if u.status == "occupied" and u.rent and u.market_rent else None),
    "status": ("Status: Occupied / Vacant / Non-revenue / Unknown (after your review fixes)", _status_word),
    "occupied": ("1 if occupied, 0 if vacant or non-revenue, blank if unknown",
                 lambda u: None if u.status == "unknown" else int(u.status == "occupied")),
    "status_in_file": ("Status as printed in the file", lambda u: u.raw_status or None),
    "lease_start": ("Lease start", lambda u: u.lease_start),
    "lease_end": ("Lease end", lambda u: u.lease_end),
    "move_in": ("Move-in date", lambda u: u.move_in),
    "month_to_month": ("Yes if month-to-month", lambda u: "Yes" if u.month_to_month else None),
    "notice": ("Notice / pre-lease / eviction, as the status words say", lambda u: u.lease_state or None),
    "lease_kind": ("New or Renewal", lambda u: u.lease_kind or None),
    "prior_rent": ("Prior lease rent", lambda u: u.prior_rent),
    "concession": ("Recurring monthly concession", lambda u: u.concession),
    "effective_rent": ("Effective rent (in-place less concession, occupied)", lambda u: u.effective_rent if u.status == "occupied" else None),
    "other_charges": ("Other monthly charges (pet, parking, ...)", lambda u: u.other_charges if u.charges else None),
    "balance": ("Balance owed (+) / prepaid (-)", lambda u: u.balance),
    "subsidy": ("Subsidy / program, as in the file", lambda u: u.subsidy or None),
    "finish": ("Renovated / Classic", lambda u: u.finish or None),
    "source_row": ("Where the unit is in the rent roll file", lambda u: u.row_ref),
}


def _t12_fields() -> dict[str, tuple[str, Callable]]:
    from .coa import CATEGORY_NAMES

    f: dict[str, tuple[str, Callable]] = {
        "label": ("Line item, as in the file", lambda it: it.label),
        "account": ("Account number", lambda it: it.account or None),
        "category": ("Our category name (or NOT MAPPED)", lambda it: CATEGORY_NAMES[it.category] if it.category else "NOT MAPPED"),
        "category_key": ("Our category key (payroll, taxes, ...)", lambda it: it.category or None),
        "section": ("Income / expense section the file put it in", lambda it: it.section or None),
    }
    for i in range(12):
        f[f"m{i + 1:02d}"] = (f"Month {i + 1} (oldest first)", (lambda n: lambda it: it.months[n] if n < len(it.months) else CLEAR)(i))
    f["total"] = ("Sum of the months", lambda it: it.total)
    f["file_total"] = ("The file's own total column", lambda it: it.file_total)
    f["source_row"] = ("Where the line is in the T-12 file", lambda it: it.row_ref)
    return f


T12_FIELDS = _t12_fields()


def table_keys() -> list[tuple[str, str]]:
    """Every rr. / t12. / t12m. key with what it is, for docs, the map helper and the web page."""
    from .coa import CATEGORIES

    out = [(f"rr.{k}", d) for k, (d, _) in RR_FIELDS.items()]
    out += [(f"t12.{k}", d) for k, (d, _) in T12_FIELDS.items()]
    out += [("t12m.months", "Month labels, across 12 cells")]
    out += [(f"t12m.{k}", f"{n}, each month across 12 cells") for k, n, _ in CATEGORIES]
    out += [("t12m.total_income", "Total income, each month"), ("t12m.total_opex", "Total operating expenses, each month"),
            ("t12m.noi", "NOI, each month")]
    return out


def table_values(report) -> dict[str, Any]:
    """rr. / t12. keys -> one value per unit / line; t12m. keys -> one value per month. None = no such file in this deal."""
    from .coa import CATEGORIES, CATEGORY_GROUP

    out: dict[str, Any] = {}
    units = report.rent_roll.units if report.rent_roll else None
    for k, (_d, get) in RR_FIELDS.items():
        out[f"rr.{k}"] = None if units is None else [get(u) for u in units]
    t = report.t12
    for k, (_d, get) in T12_FIELDS.items():
        out[f"t12.{k}"] = None if t is None else [get(it) for it in t.items]
    if t is None:
        out["t12m.months"] = None
        for k, _n, _g in CATEGORIES:
            out[f"t12m.{k}"] = None
        out["t12m.total_income"] = out["t12m.total_opex"] = out["t12m.noi"] = None
        return out
    n = len(t.month_labels)

    def monthly(keep) -> list[float]:
        return [round(sum(it.months[i] for it in t.items if keep(it)), 2) for i in range(n)]

    out["t12m.months"] = list(t.month_labels)
    for k, _n, _g in CATEGORIES:
        out[f"t12m.{k}"] = monthly(lambda it, k=k: it.category == k)
    inc = monthly(lambda it: bool(it.category) and CATEGORY_GROUP[it.category] == "income")
    exp = monthly(lambda it: bool(it.category) and CATEGORY_GROUP[it.category] == "expense")
    out["t12m.total_income"], out["t12m.total_opex"] = inc, exp
    out["t12m.noi"] = [round(a - b, 2) for a, b in zip(inc, exp)]
    return out


def deal_values(report) -> dict[str, Any]:
    """Everything a map can point at: the Model Link keys plus the table keys."""
    return {**link_values(report), **table_values(report)}


def load_fill_map(data: bytes | str, name: str = "fill map") -> list[MapEntry]:
    """Read a map CSV: header sheet,cell,key and, for table keys, rows. Other columns (a note, why) are ignored.
    Raises ValueError naming the row for anything it can't read."""
    text = data.decode("utf-8-sig") if isinstance(data, bytes) else data
    rows = list(csv.reader(io.StringIO(text)))
    head = [c.strip().lower() for c in rows[0]] if rows else []
    if head[:3] != ["sheet", "cell", "key"]:
        raise ValueError(f"{name}: the first row must be: sheet,cell,key (and rows, for rent roll / T-12 tables)")
    rcol = head.index("rows") if "rows" in head else None
    out: list[MapEntry] = []
    for i, row in enumerate(rows[1:], start=2):
        if not any(c.strip() for c in row):
            continue
        if len(row) < 3 or not all(c.strip() for c in row[:3]):
            raise ValueError(f"{name} row {i}: needs sheet, cell and key.")
        sheet, cell, key = (c.strip() for c in row[:3])
        m = _CELL_REF.match(cell.upper())
        if not m:
            raise ValueError(f"{name} row {i}: '{cell}' isn't a single cell like D6.")
        raw = row[rcol].strip() if rcol is not None and rcol < len(row) else ""
        n = None
        if key.startswith(TABLE_DOWN):
            if not raw:
                raise ValueError(f"{name} row {i}: {key} fills one row per unit or line; say how many rows your template sets aside (the rows column).")
            if not raw.isdigit() or not 1 <= int(raw) <= 100_000:
                raise ValueError(f"{name} row {i}: rows must be a whole number from 1 to 100000, not '{raw}'.")
            n = int(raw)
        elif raw:
            raise ValueError(f"{name} row {i}: rows only goes with rr. and t12. keys (a table), not {key}.")
        out.append(MapEntry(sheet, f"{m.group(1)}{m.group(2)}", key, n))
    return out


def map_to_csv(entries, notes: dict[int, str] | None = None) -> str:
    """A map as CSV (what load_fill_map reads). notes: entry index -> a why column, for a drafted map."""
    buf = io.StringIO()
    w = csv.writer(buf, lineterminator="\n")
    w.writerow(["sheet", "cell", "key", "rows"] + (["why"] if notes is not None else []))
    for i, e in enumerate(entries):
        e = MapEntry(*e)
        w.writerow([e.sheet, e.cell, e.key, e.rows or ""] + ([notes.get(i, "")] if notes is not None else []))
    return buf.getvalue()


MAP_SHEET_NAME = "OYU Map"


def map_from_template(template: bytes) -> list[MapEntry] | None:
    """The map kept inside the template, on a sheet called "OYU Map" (same columns as the CSV). None if there isn't one."""
    from openpyxl import load_workbook

    try:
        wb = load_workbook(io.BytesIO(template), read_only=True, data_only=True)
    except Exception:  # noqa: BLE001 - not readable here; fill_template gives the plain error
        return None
    try:
        ws = next((wb[n] for n in wb.sheetnames if n.strip().lower() == MAP_SHEET_NAME.lower()), None)
        if ws is None:
            return None
        buf = io.StringIO()
        w = csv.writer(buf, lineterminator="\n")
        for row in ws.iter_rows(values_only=True):
            vals = ["" if v is None else (str(int(v)) if isinstance(v, float) and v.is_integer() else str(v)) for v in row]
            w.writerow(vals)
    finally:
        wb.close()
    return load_fill_map(buf.getvalue(), f"the {MAP_SHEET_NAME} sheet")


# ---------- the zip / XML side ----------

def _attrs(tag: str) -> dict[str, str]:
    return dict(re.findall(r'([\w:]+)="([^"]*)"', tag))


def _sheet_paths(z: zipfile.ZipFile) -> dict[str, str]:
    """Sheet name -> path of its XML part inside the zip."""
    wb = z.read("xl/workbook.xml").decode("utf-8")
    rels = z.read("xl/_rels/workbook.xml.rels").decode("utf-8")
    targets = {}
    for rel in re.findall(r"<Relationship\b[^>]*>", rels):
        a = _attrs(rel)
        t = a.get("Target", "")
        targets[a.get("Id")] = t.lstrip("/") if t.startswith("/") else posixpath.normpath(posixpath.join("xl", t))
    out = {}
    for tag in re.findall(r"<(?:\w+:)?sheet\b[^>]*>", wb):
        a = _attrs(tag)
        rid = next((v for k, v in a.items() if k.endswith(":id")), None)
        if a.get("name") is not None and rid in targets:
            out[_unescape(a["name"])] = targets[rid]
    return out


def _unescape(s: str) -> str:
    return s.replace("&lt;", "<").replace("&gt;", ">").replace("&quot;", '"').replace("&apos;", "'").replace("&amp;", "&")


def _defined_name_targets(z: zipfile.ZipFile) -> dict[str, tuple[str, str]]:
    """oyu_<key> names in the template that point at one cell: key -> (sheet, cell)."""
    wb = z.read("xl/workbook.xml").decode("utf-8")
    out = {}
    for name, ref in re.findall(r'<(?:\w+:)?definedName\b[^>]*name="(oyu_[^"]+)"[^>]*>([^<]*)</(?:\w+:)?definedName>', wb):
        m = re.match(r"^(?:'((?:[^']|'')+)'|([^'!]+))!(\$?[A-Z]{1,3}\$?\d+)$", _unescape(ref).strip())
        if m:
            sheet = (m.group(1) or "").replace("''", "'") or m.group(2)
            cell = m.group(3).replace("$", "")
            out[name[len("oyu_"):]] = (sheet, cell)
    return out


def _col_row(cell: str) -> tuple[int, int]:
    m = _CELL_REF.match(cell)
    return column_index_from_string(m.group(1)), int(m.group(2))


def _excel_serial(d: date) -> int:
    return (d - date(1899, 12, 30)).days


def _value_xml(ref: str, style: str | None, v: Any) -> str:
    s = f' s="{style}"' if style is not None else ""
    if v is CLEAR or v is None:
        return f'<c r="{ref}"{s}/>'
    if isinstance(v, datetime):
        v = v.date()
    if isinstance(v, date):
        return f'<c r="{ref}"{s}><v>{_excel_serial(v)}</v></c>'
    if isinstance(v, bool):
        return f'<c r="{ref}"{s} t="b"><v>{int(v)}</v></c>'
    if isinstance(v, (int, float)):
        return f'<c r="{ref}"{s}><v>{repr(float(v)) if isinstance(v, float) else v}</v></c>'
    return f'<c r="{ref}"{s} t="inlineStr"><is><t xml:space="preserve">{escape(str(v))}</t></is></c>'


DATE_BUILTIN_FMTS = set(range(14, 23)) | {45, 46, 47}


class _Styles:
    """Just enough of styles.xml to give a date a date format when the template's cell has none.
    Only ever appends a cell format; existing ones are never changed."""

    def __init__(self, xml: str | None):
        self.xml = xml
        self.changed = False
        self._date_for: dict[str | None, str] = {}

    def _xfs(self) -> tuple[re.Match, list[str]] | None:
        m = re.search(r"<cellXfs\b[^>]*>(.*?)</cellXfs>", self.xml or "", re.S)
        if not m:
            return None
        return m, re.findall(r"<xf\b[^>]*?(?:/>|>.*?</xf>)", m.group(1), re.S)

    def is_date(self, style: str | None) -> bool:
        found = self._xfs()
        if style is None or not found or int(style) >= len(found[1]):
            return False
        fmt = int(_attrs(found[1][int(style)].split(">")[0]).get("numFmtId", "0"))
        if fmt in DATE_BUILTIN_FMTS:
            return True
        code = re.search(rf'<numFmt\b[^>]*numFmtId="{fmt}"[^>]*formatCode="([^"]*)"', self.xml or "")
        return bool(code and re.search(r"[dmy]", re.sub(r'"[^"]*"|\[[^\]]*\]', "", code.group(1).lower())))

    def date_style(self, style: str | None) -> str | None:
        """A style index that shows a date: the cell's own if it already does, else a copy of it with a date format."""
        if self.is_date(style):
            return style
        if style in self._date_for:
            return self._date_for[style]
        found = self._xfs()
        if not found:
            return style  # no style table to add to; the date shows as a number and is reported
        m, xfs = found
        base = xfs[int(style)] if style is not None and int(style) < len(xfs) else '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
        head, _, rest = base.partition(">") if not base.endswith("/>") or base.count(">") > 1 else (base[:-2], "", "")
        head = re.sub(r'\s(numFmtId|applyNumberFormat)="[^"]*"', "", head.rstrip("/").rstrip())
        new_xf = head + ' numFmtId="14" applyNumberFormat="1"' + ((">" + rest) if rest else "/>")
        inner = m.group(1) + new_xf
        block = re.sub(r'count="\d+"', f'count="{len(xfs) + 1}"', self.xml[m.start(): m.start(1)], count=1) + inner + "</cellXfs>"
        self.xml = self.xml[: m.start()] + block + self.xml[m.end():]
        self.changed = True
        self._date_for[style] = str(len(xfs))
        return self._date_for[style]


_ROW = re.compile(r'<row\b[^>]*?\br="(\d+)"[^>]*?(?:/>|>.*?</row>)', re.S)
_CELL = re.compile(r'<c\b[^>]*?\br="([A-Z]+\d+)"[^>]*?(?:/>|>.*?</c>)', re.S)


def _merged(xml: str) -> list[tuple[int, int, int, int]]:
    """Merged ranges on the sheet as (first col, first row, last col, last row)."""
    out = []
    for ref in re.findall(r'<mergeCell\b[^>]*\bref="([A-Z]+\d+):([A-Z]+\d+)"', xml):
        (c1, r1), (c2, r2) = _col_row(ref[0]), _col_row(ref[1])
        out.append((c1, r1, c2, r2))
    return out


def _inside_merge(ref: str, merges: list[tuple[int, int, int, int]]) -> str | None:
    """The merged range a cell is hidden under (inside it but not its top-left cell), else None."""
    c, r = _col_row(ref)
    for c1, r1, c2, r2 in merges:
        if c1 <= c <= c2 and r1 <= r <= r2 and (c, r) != (c1, r1):
            return f"{get_column_letter(c1)}{r1}:{get_column_letter(c2)}{r2}"
    return None


def _set_cells(xml: str, cells: dict[str, Any], overwrite: bool, styles: _Styles | None = None) -> tuple[str, list[str], list[str]]:
    """Write values into sheet XML. Returns (new xml, cells changed, cells skipped because they hold a formula).
    A CLEAR value empties a cell that has a value and keeps its format; an already-empty cell isn't counted."""
    if re.search(r"<\w+:worksheet\b", xml):
        raise ValueError("This template's sheet XML uses a namespace prefix we don't edit yet; nothing was written.")
    written, formulas = [], []
    if "<sheetData/>" in xml:
        xml = xml.replace("<sheetData/>", "<sheetData></sheetData>")
    start = xml.index("<sheetData")
    body_start = xml.index(">", start) + 1
    body_end = xml.index("</sheetData>")
    body = xml[body_start:body_end]
    by_row: dict[int, dict[str, Any]] = {}
    for ref, v in cells.items():
        by_row.setdefault(_col_row(ref)[1], {})[ref] = v
    # Parse the rows once: a block of hundreds of rows must not rescan the sheet for each one.
    pieces: list[str] = []  # the body as row elements and whatever sits between them, in order
    row_at: dict[int, int] = {}  # row number -> index in pieces
    pos = 0
    for m in _ROW.finditer(body):
        if m.start() > pos:
            pieces.append(body[pos:m.start()])
        row_at[int(m.group(1))] = len(pieces)
        pieces.append(m.group(0))
        pos = m.end()
    tail = body[pos:]
    new_rows: dict[int, str] = {}

    def cell_xml(ref: str, style: str | None, v: Any) -> str:
        if isinstance(v, (date, datetime)) and styles is not None:
            style = styles.date_style(style)
        return _value_xml(ref, style, v)

    for r in sorted(by_row):
        want = by_row[r]
        if r not in row_at:
            vals = {ref: v for ref, v in want.items() if v is not CLEAR}
            if vals:
                new_rows[r] = f'<row r="{r}">' + "".join(cell_xml(ref, None, v) for ref, v in sorted(vals.items(), key=lambda kv: _col_row(kv[0])[0])) + "</row>"
                written += list(vals)
            continue
        row_xml = pieces[row_at[r]]
        if row_xml.endswith("/>"):
            row_xml = row_xml[:-2] + "></row>"
        open_end = row_xml.index(">") + 1
        row_tag = _attrs(row_xml[:open_end])
        inner = row_xml[open_end:-len("</row>")]
        found = {x.group(1): x for x in _CELL.finditer(inner)}
        edits: list[tuple[int, int, str]] = []  # (start, end, replacement) in inner
        for ref, v in sorted(want.items(), key=lambda kv: _col_row(kv[0])[0]):
            cm = found.get(ref)
            if cm is not None:
                old = cm.group(0)
                if "<f" in old and not overwrite:
                    formulas.append(ref)
                    continue
                if v is CLEAR and not re.search(r"<v>|<is>|<f", old):
                    continue  # already empty
                style = _attrs(old[: old.index(">") + 1]).get("s")
                edits.append((cm.start(), cm.end(), cell_xml(ref, style, v)))
            else:
                if v is CLEAR:
                    continue
                col = _col_row(ref)[0]
                after = next((x for x in found.values() if _col_row(x.group(1))[0] > col), None)
                at = after.start() if after else len(inner)
                # A cell with no style of its own takes the row's style, if the row has one.
                row_style = row_tag.get("s") if row_tag.get("customFormat") == "1" else None
                edits.append((at, at, cell_xml(ref, row_style, v)))
            written.append(ref)
        # Last edit first, so earlier offsets stay right; two inserts at one spot keep column order.
        for _i, (a, b, rep) in sorted(enumerate(edits), key=lambda e: (e[1][0], e[1][1], e[0]), reverse=True):
            inner = inner[:a] + rep + inner[b:]
        pieces[row_at[r]] = row_xml[:open_end] + inner + "</row>"
    if new_rows:
        # Put each new row before the first existing row below it.
        out, pending = [], sorted(new_rows.items())
        index_row = {i: r for r, i in row_at.items()}
        for i, piece in enumerate(pieces):
            if i in index_row:
                while pending and pending[0][0] < index_row[i]:
                    out.append(pending.pop(0)[1])
            out.append(piece)
        out += [x for _, x in pending]
        pieces = out
    return xml[:body_start] + "".join(pieces) + tail + xml[body_end:], written, formulas


def _full_calc_on_load(wb_xml: str) -> str:
    m = re.search(r"<calcPr\b[^>]*/>", wb_xml)
    if m:
        tag = m.group(0)
        tag2 = re.sub(r'\sfullCalcOnLoad="[^"]*"', "", tag)[:-2].rstrip() + ' fullCalcOnLoad="1"/>'
        return wb_xml.replace(tag, tag2)
    m = re.search(r"<calcPr\b[^>]*>", wb_xml)
    if m:
        tag = m.group(0)
        tag2 = re.sub(r'\sfullCalcOnLoad="[^"]*"', "", tag)[:-1].rstrip() + ' fullCalcOnLoad="1">'
        return wb_xml.replace(tag, tag2)
    # calcPr comes after definedNames and before the elements that follow it; before </workbook> is safe when nothing follows.
    for anchor in ("<oleSize", "<customWorkbookViews", "<pivotCaches", "<smartTagPr", "<smartTagTypes", "<webPublishing",
                   "<fileRecoveryPr", "<webPublishObjects", "<extLst", "</workbook>"):
        i = wb_xml.find(anchor)
        if i != -1:
            return wb_xml[:i] + '<calcPr fullCalcOnLoad="1"/>' + wb_xml[i:]
    return wb_xml


def _cells_of(e: MapEntry) -> list[str]:
    """Every cell one map row covers: one cell, `rows` cells down, or 12 cells across."""
    col, row = _col_row(e.cell)
    if e.key.startswith(TABLE_DOWN) and e.rows:
        return [f"{get_column_letter(col)}{row + i}" for i in range(e.rows)]
    if e.key.startswith(ACROSS):
        return [f"{get_column_letter(col + i)}{row}" for i in range(12)]
    return [e.cell]


FAMILY = {"rr.": "rent roll", "t12.": "T-12"}


def fill_template(template: bytes, values: dict[str, Any], fill_map: list[tuple] | None = None,
                  overwrite_formulas: bool = False) -> FillResult:
    """New .xlsx/.xlsm bytes: the template with the mapped cells filled. The template bytes are not changed.
    Which cells: fill_map if given, else the template's own "OYU Map" sheet, else its oyu_<key> names."""
    try:
        z = zipfile.ZipFile(io.BytesIO(template))
    except zipfile.BadZipFile as e:
        raise ValueError("The template isn't an .xlsx or .xlsm file (an old .xls has to be saved as .xlsx first).") from e
    with z:
        if "xl/workbook.xml" not in z.namelist():
            raise ValueError("The template isn't an Excel workbook (no xl/workbook.xml inside).")
        sheets = _sheet_paths(z)
        targets = [MapEntry(*t) for t in (fill_map or [])]
        if not targets:
            targets = map_from_template(template) or []
        if not targets:
            targets = [MapEntry(s, c, k) for k, (s, c) in _defined_name_targets(z).items()]
            if not targets:
                raise ValueError("No fill map given, the template has no OYU Map sheet, and no oyu_ names pointing at single cells. "
                                 "Give a map (sheet,cell,key), add an OYU Map sheet, or name your input cells oyu_<key>.")
        # The map's own geometry first: two rows writing one cell is a mistake in the map, so nothing is written.
        owner: dict[tuple[str, str], str] = {}
        for e in targets:
            for c in _cells_of(e):
                other = owner.get((e.sheet, c))
                if other is not None:
                    raise ValueError(f"Two rows of the map write {e.sheet}!{c} ({other} and {e.key}). Fix the map; nothing was written.")
                owner[(e.sheet, c)] = e.key
        result = FillResult(b"")
        # A table that doesn't fit its block is refused whole (every column of it), never cut short.
        refused: set[str] = set()
        for e in targets:
            fam = next((f for f in TABLE_DOWN if e.key.startswith(f)), None)
            v = values.get(e.key)
            if fam and isinstance(v, list) and len(v) > (e.rows or 0) and fam not in refused:
                what = "units" if fam == "rr." else "T-12 lines"
                refused.add(fam)
                result.problems.append(("error", f"This deal has {len(v)} {what}, but the map sets aside {e.rows} rows at {e.sheet}!{e.cell} ({e.key}). "
                                                 f"Nothing from the {FAMILY[fam]} table was written; make that block bigger in the map (rows) and in your template."))
        short = set()
        per_part: dict[str, dict[str, tuple[str, Any]]] = {}
        merges: dict[str, list] = {}
        for e in targets:
            sheet, cell, key = e.sheet, e.cell, e.key
            if key not in values:
                result.skipped.append((sheet, cell, key, "unknown key; see the Model Link tab or docs/TEMPLATES.md for the list"))
                continue
            if sheet not in sheets:
                result.skipped.append((sheet, cell, key, "no sheet with that name in the template"))
                continue
            fam = next((f for f in TABLE_DOWN if key.startswith(f)), None)
            if fam in refused:
                result.skipped.append((sheet, cell, key, f"{FAMILY[fam]} table doesn't fit the rows set aside; nothing written (see above)"))
                continue
            v = values[key]
            if v is None:
                why = {"rr.": "no rent roll in this deal", "t12.": "no T-12 in this deal", ACROSS: "no T-12 in this deal"}.get(fam or (ACROSS if key.startswith(ACROSS) else ""), "blank for this deal (not in these files)")
                result.skipped.append((sheet, cell, key, f"{why}; left as it was"))
                continue
            part = sheets[sheet]
            if part not in merges:
                merges[part] = _merged(z.read(part).decode("utf-8"))
            cells = _cells_of(e)
            if isinstance(v, list):
                months = len(values.get("t12m.months") or [])
                if (key.startswith(ACROSS) or re.match(r"t12\.m\d\d$", key)) and 0 < months < 12:
                    short.add(months)
                vals = [(v[i] if i < len(v) else CLEAR) for i in range(len(cells))]
                vals = [CLEAR if x is None else x for x in vals]
            else:
                vals = [v]
            for c, x in zip(cells, vals):
                hidden = _inside_merge(c, merges[part])
                if hidden:
                    if x is not CLEAR:
                        result.skipped.append((sheet, c, key, f"inside merged cells {hidden}; only the top-left cell of a merge shows a value"))
                    continue
                per_part.setdefault(part, {})[c] = (key, x)
        if any(e.key.startswith(("t12.", ACROSS)) for e in targets) and isinstance(values.get("t12.category_key"), list):
            loose = [(lab, tot) for lab, cat, tot in zip(values["t12.label"], values["t12.category_key"], values["t12.total"])
                     if not cat or cat.startswith("unmapped")]
            if loose:
                names = ", ".join(f"{lab} ({tot:,.2f})" for lab, tot in loose[:5]) + (" ..." if len(loose) > 5 else "")
                result.problems.append(("warning", f"{len(loose)} T-12 line(s) have no category yet: {names}. A model that adds up by category "
                                                   "leaves them out. Pick a category on the review screen, then fill again."))
        for n in sorted(short):
            result.problems.append(("warning", f"The operating statement has {n} months, not 12. Monthly cells past month {n} were emptied, "
                                               "and its totals are for those months only (not a year)."))
        new_parts: dict[str, bytes] = {}
        styles = _Styles(z.read("xl/styles.xml").decode("utf-8") if "xl/styles.xml" in z.namelist() else None)
        for part, cells in per_part.items():
            xml = z.read(part).decode("utf-8")
            sheet = next(s for s, p in sheets.items() if p == part)
            new_xml, written, formulas = _set_cells(xml, {c: kv[1] for c, kv in cells.items()}, overwrite_formulas, styles)
            new_parts[part] = new_xml.encode("utf-8")
            for c in written:
                if cells[c][1] is CLEAR:
                    result.cleared.append((sheet, c, cells[c][0]))
                else:
                    result.written.append((sheet, c, cells[c][0], cells[c][1]))
            blocked: dict[str, list[str]] = {}
            for c in formulas:
                key, v = cells[c]
                result.skipped.append((sheet, c, key, "holds a formula in your template; not overwritten"))
                if v is not CLEAR and key.startswith(TABLE_DOWN + (ACROSS,)):
                    blocked.setdefault(key, []).append(c)
            for key, cs in blocked.items():
                # A table with a hole in it adds up wrong: say so loudly, don't just list it.
                result.problems.append(("error", f"{len(cs)} cell(s) for {key} on {sheet} hold a formula in your template ({', '.join(cs[:5])}{' ...' if len(cs) > 5 else ''}), "
                                                 "so those values are missing from the table. Move the formula out of the mapped rows, or map a clear block."))
        if styles.changed:
            new_parts["xl/styles.xml"] = styles.xml.encode("utf-8")  # one date format appended; nothing existing changed
        new_parts["xl/workbook.xml"] = _full_calc_on_load(z.read("xl/workbook.xml").decode("utf-8")).encode("utf-8")
        drop_calc_chain = overwrite_formulas and any(result.written)
        out = io.BytesIO()
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as w:
            for info in z.infolist():
                if drop_calc_chain and info.filename == "xl/calcChain.xml":
                    continue  # stale after a formula was replaced; Excel rebuilds it
                data = new_parts.get(info.filename)
                if data is None:
                    data = z.read(info.filename)
                    if drop_calc_chain and info.filename in ("[Content_Types].xml", "xl/_rels/workbook.xml.rels"):
                        data = re.sub(rb"<(?:Override|Relationship)\b[^>]*calcChain[^>]*/>", b"", data)
                w.writestr(info, data)
        result.data = out.getvalue()
    return result
