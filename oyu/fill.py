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
"""

from __future__ import annotations

import csv
import io
import posixpath
import re
import zipfile
from dataclasses import dataclass, field
from datetime import date, datetime
from typing import Any
from xml.sax.saxutils import escape

from openpyxl.utils import column_index_from_string

MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_CELL_REF = re.compile(r"^\$?([A-Z]{1,3})\$?(\d+)$")


@dataclass
class FillResult:
    data: bytes
    written: list[tuple[str, str, str, Any]] = field(default_factory=list)  # (sheet, cell, key, value)
    skipped: list[tuple[str, str, str, str]] = field(default_factory=list)  # (sheet, cell, key, why)

    def report(self) -> str:
        lines = [f"Wrote {len(self.written)} cell(s)."]
        lines += [f"  skipped {s}!{c} ({k}): {why}" for s, c, k, why in self.skipped]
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


def load_fill_map(data: bytes | str, name: str = "fill map") -> list[tuple[str, str, str]]:
    """Read a map CSV: header sheet,cell,key. Raises ValueError naming the row for anything it can't read."""
    text = data.decode("utf-8-sig") if isinstance(data, bytes) else data
    rows = list(csv.reader(io.StringIO(text)))
    if not rows or [c.strip().lower() for c in rows[0][:3]] != ["sheet", "cell", "key"]:
        raise ValueError(f"{name}: the first row must be: sheet,cell,key")
    out = []
    for i, row in enumerate(rows[1:], start=2):
        if not any(c.strip() for c in row):
            continue
        if len(row) < 3 or not all(c.strip() for c in row[:3]):
            raise ValueError(f"{name} row {i}: needs sheet, cell and key.")
        sheet, cell, key = (c.strip() for c in row[:3])
        m = _CELL_REF.match(cell.upper())
        if not m:
            raise ValueError(f"{name} row {i}: '{cell}' isn't a single cell like D6.")
        out.append((sheet, f"{m.group(1)}{m.group(2)}", key))
    return out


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


def _set_cells(xml: str, cells: dict[str, Any], overwrite: bool, styles: _Styles | None = None) -> tuple[str, list[str], list[str]]:
    """Write values into sheet XML. Returns (new xml, cells written, cells skipped because they hold a formula)."""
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

    def cell_xml(ref: str, style: str | None, v: Any) -> str:
        if isinstance(v, (date, datetime)) and styles is not None:
            style = styles.date_style(style)
        return _value_xml(ref, style, v)

    for r in sorted(by_row):
        want = by_row[r]
        m = next((x for x in _ROW.finditer(body) if int(x.group(1)) == r), None)
        if m is None:
            new_cells = "".join(cell_xml(ref, None, v) for ref, v in sorted(want.items(), key=lambda kv: _col_row(kv[0])[0]))
            after = next((x for x in _ROW.finditer(body) if int(x.group(1)) > r), None)
            pos = after.start() if after else len(body)
            body = body[:pos] + f'<row r="{r}">{new_cells}</row>' + body[pos:]
            written += list(want)
            continue
        row_xml = m.group(0)
        if row_xml.endswith("/>"):
            row_xml = row_xml[:-2] + "></row>"
        open_end = row_xml.index(">") + 1
        inner = row_xml[open_end:-len("</row>")]
        for ref, v in sorted(want.items(), key=lambda kv: _col_row(kv[0])[0]):
            cm = next((x for x in _CELL.finditer(inner) if x.group(1) == ref), None)
            if cm is not None:
                old = cm.group(0)
                if "<f" in old and not overwrite:
                    formulas.append(ref)
                    continue
                style = _attrs(old[: old.index(">") + 1]).get("s")
                inner = inner[: cm.start()] + cell_xml(ref, style, v) + inner[cm.end():]
            else:
                col = _col_row(ref)[0]
                after = next((x for x in _CELL.finditer(inner) if _col_row(x.group(1))[0] > col), None)
                pos = after.start() if after else len(inner)
                # A cell with no style of its own takes the row's style, if the row has one.
                row_style = _attrs(row_xml[:open_end]).get("s") if _attrs(row_xml[:open_end]).get("customFormat") == "1" else None
                inner = inner[:pos] + cell_xml(ref, row_style, v) + inner[pos:]
            written.append(ref)
        body = body[: m.start()] + row_xml[:open_end] + inner + "</row>" + body[m.end():]
    return xml[:body_start] + body + xml[body_end:], written, formulas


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


def fill_template(template: bytes, values: dict[str, Any], fill_map: list[tuple[str, str, str]] | None = None,
                  overwrite_formulas: bool = False) -> FillResult:
    """New .xlsx/.xlsm bytes: the template with the mapped cells filled. The template bytes are not changed."""
    try:
        z = zipfile.ZipFile(io.BytesIO(template))
    except zipfile.BadZipFile as e:
        raise ValueError("The template isn't an .xlsx or .xlsm file (an old .xls has to be saved as .xlsx first).") from e
    with z:
        if "xl/workbook.xml" not in z.namelist():
            raise ValueError("The template isn't an Excel workbook (no xl/workbook.xml inside).")
        sheets = _sheet_paths(z)
        targets = list(fill_map or [])
        if not targets:
            targets = [(s, c, k) for k, (s, c) in _defined_name_targets(z).items()]
            if not targets:
                raise ValueError("No fill map given, and the template has no oyu_ names pointing at single cells. "
                                 "Give a map (sheet,cell,key) or name your input cells oyu_<key>.")
        result = FillResult(b"")
        per_part: dict[str, dict[str, tuple[str, Any]]] = {}
        for sheet, cell, key in targets:
            if key not in values:
                result.skipped.append((sheet, cell, key, f"unknown key; see the Model Link tab for the list"))
                continue
            if sheet not in sheets:
                result.skipped.append((sheet, cell, key, "no sheet with that name in the template"))
                continue
            v = values[key]
            if v is None:
                result.skipped.append((sheet, cell, key, "blank for this deal (not in these files); left as it was"))
                continue
            per_part.setdefault(sheets[sheet], {})[cell] = (key, v)
        new_parts: dict[str, bytes] = {}
        styles = _Styles(z.read("xl/styles.xml").decode("utf-8") if "xl/styles.xml" in z.namelist() else None)
        for part, cells in per_part.items():
            xml = z.read(part).decode("utf-8")
            sheet = next(s for s, p in sheets.items() if p == part)
            new_xml, written, formulas = _set_cells(xml, {c: kv[1] for c, kv in cells.items()}, overwrite_formulas, styles)
            new_parts[part] = new_xml.encode("utf-8")
            for c in written:
                result.written.append((sheet, c, cells[c][0], cells[c][1]))
            for c in formulas:
                result.skipped.append((sheet, c, cells[c][0], "holds a formula in your template; not overwritten"))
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
