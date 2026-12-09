"""Build tests/fixtures/pdf/: our own synthetic properties printed as PDF reports.

Each PDF is the same data as an existing synthetic file (Larkspur Flats in samples/, Juniper Court in
tests/fixtures/edge/), laid out the way property-management systems print reports: a title block, numbers
with commas and two decimals, negatives in parentheses, dates as MM/DD/YYYY, the column header repeated on
every page, "Page 1 of 2" footers, and (for one Juniper file) a header that wraps onto two lines.
These are approximations of a generic printed report, not copies of any vendor's layout.

Because the data is the same, the right answers are the ones already in samples/expected.json and
tests/fixtures/edge/expected.json; expected.json here just says which is which.

Also builds image-only.pdf: a page with drawn shapes and no text, standing in for a scanned report, which the
reader must refuse rather than guess at.

Needs reportlab (pip install -e ".[dev]"). Source cells are read with openpyxl/csv, not with our parser.
"""

from __future__ import annotations

import csv
import json
from datetime import date, datetime
from pathlib import Path

from openpyxl import load_workbook
from reportlab import rl_config
from reportlab.lib.pagesizes import landscape, letter
from reportlab.pdfbase.pdfmetrics import stringWidth
from reportlab.pdfgen.canvas import Canvas

rl_config.invariant = 1  # same bytes every run (no timestamps or random ids)

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "tests" / "fixtures" / "pdf"
FONT, BOLD = "Helvetica", "Helvetica-Bold"
PRINTED = "Printed 12/01/2026 9:14 AM"  # fixed, so the files don't change between runs


def xlsx_rows(path: Path) -> list[list]:
    wb = load_workbook(path, data_only=True)
    rows = [list(r) for r in wb.worksheets[0].iter_rows(values_only=True)]
    wb.close()
    return rows


def csv_rows(path: Path) -> list[list]:
    with path.open(newline="", encoding="utf-8-sig") as f:
        return [[v if v != "" else None for v in r] for r in csv.reader(f)]


def fmt(v, money: bool, parens: bool) -> str:
    """How a printed report shows a value."""
    if v is None:
        return ""
    if isinstance(v, (datetime, date)):
        return v.strftime("%m/%d/%Y")
    if isinstance(v, str):
        try:  # dates in the CSV are ISO text
            return datetime.strptime(v, "%Y-%m-%d").strftime("%m/%d/%Y")
        except ValueError:
            pass
        try:
            v = float(v)
        except ValueError:
            return v
    if isinstance(v, (int, float)):
        if not money:
            return f"{v:.0f}" if float(v).is_integer() else f"{v:.2f}"
        if v < 0 and parens:
            return f"({-v:,.2f})"
        return f"{v:,.2f}"
    return str(v)


class Report:
    """Draws a table over as many pages as it needs. Columns listed in `right` are right-aligned."""

    def __init__(self, path: Path, pagesize, size: float, titles: list[str], header: list[list[str]],
                 right: set[int], money: set[int], parens: bool = False, rows_per_page: int = 25,
                 top_block: list[list[str]] | None = None):
        self.path, self.pagesize, self.size = path, pagesize, size
        self.titles, self.header, self.right, self.money, self.parens = titles, header, right, money, parens
        self.rows_per_page, self.top_block = rows_per_page, top_block or []

    def widths(self, body: list[list[str]]) -> list[float]:
        n = max(len(r) for r in self.header + body + self.top_block)
        w = [0.0] * n
        for r in self.header + body + self.top_block:
            for i, t in enumerate(r):
                w[i] = max(w[i], stringWidth(t, BOLD, self.size))
        return [x + 2.2 * self.size for x in w]  # about 6 spaces between columns

    def build(self, raw_body: list[list]) -> None:
        body = [[fmt(v, i in self.money, self.parens) for i, v in enumerate(r)] for r in raw_body]
        widths = self.widths(body)
        pages = [body[i:i + self.rows_per_page] for i in range(0, len(body), self.rows_per_page)] or [[]]
        W, H = self.pagesize
        c = Canvas(str(self.path), pagesize=self.pagesize, invariant=1)
        lead = self.size * 1.6
        for p_no, chunk in enumerate(pages, start=1):
            y = H - 40
            for i, t in enumerate(self.titles):  # title block, repeated on every page
                c.setFont(BOLD if i == 0 else FONT, self.size + (3 if i == 0 else 1))
                c.drawString(36, y, t)
                y -= lead * 1.3
            if p_no == 1:
                for r in self.top_block:  # a summary block printed only on page 1
                    self.row(c, r, widths, y, FONT)
                    y -= lead
                y -= lead * 0.5
            for r in self.header:
                self.row(c, r, widths, y, BOLD)
                y -= lead
            c.line(36, y + lead * 0.6, 36 + sum(widths), y + lead * 0.6)
            for r in chunk:
                is_total = any("total" in t.lower() for t in r if t)
                self.row(c, r, widths, y, BOLD if is_total else FONT)
                y -= lead
            c.setFont(FONT, self.size - 1)
            c.drawString(36, 24, PRINTED)
            c.drawRightString(W - 36, 24, f"Page {p_no} of {len(pages)}")
            c.showPage()
        c.save()

    def row(self, c: Canvas, r: list[str], widths: list[float], y: float, font: str) -> None:
        c.setFont(font, self.size)
        x = 36.0
        for i, t in enumerate(r):
            if t:
                if i in self.right:
                    c.drawRightString(x + widths[i] - 2.2 * self.size, y, t)
                else:
                    c.drawString(x, y, t)
            x += widths[i]


def drop_blank(rows: list[list]) -> list[list]:
    return [r for r in rows if any(v not in (None, "") for v in r)]


def larkspur_rent_roll() -> None:
    rows = xlsx_rows(ROOT / "samples" / "larkspur-flats-rent-roll.xlsx")
    header_idx = next(i for i, r in enumerate(rows) if r and r[0] == "Unit")
    header = [str(v) for v in rows[header_idx]]
    body = drop_blank(rows[header_idx + 1:])
    Report(OUT / "larkspur-rent-roll.pdf", letter, 7.5, [str(rows[0][0]), str(rows[1][0])], [header],
           right={2, 5, 6}, money={5, 6}).build(body)


def larkspur_t12() -> None:
    rows = xlsx_rows(ROOT / "samples" / "larkspur-flats-t12.xlsx")
    header_idx = next(i for i, r in enumerate(rows) if r and r[0] == "Account")
    header = [str(v) for v in rows[header_idx]]
    body = drop_blank(rows[header_idx + 1:])
    n = len(header)
    Report(OUT / "larkspur-t12.pdf", landscape(letter), 6.0, [str(rows[0][0]), str(rows[1][0])], [header],
           right=set(range(2, n)), money=set(range(2, n)), parens=True, rows_per_page=22).build(body)


def juniper_subtotals() -> None:
    """Recap block on page 1 only, building and plan subtotals, and a header that wraps onto two lines."""
    rows = xlsx_rows(ROOT / "tests" / "fixtures" / "edge" / "juniper-subtotals.xlsx")
    header_idx = next(i for i, r in enumerate(rows) if r and r[0] == "Bldg")
    top = [[fmt(v, False, False) for v in r] for r in drop_blank(rows[1:header_idx])]
    wrap = {"Market Rent": ("Market", "Rent"), "Lease From": ("Lease", "From"), "Lease To": ("Lease", "To")}
    h1 = [wrap.get(str(v), ("", str(v)))[0] for v in rows[header_idx]]
    h2 = [wrap.get(str(v), ("", str(v)))[1] for v in rows[header_idx]]
    body = drop_blank(rows[header_idx + 1:])
    Report(OUT / "juniper-subtotals.pdf", letter, 8.0, [str(rows[0][0]), "Rent Roll with Lease Charges"], [h1, h2],
           right={3, 5, 6}, money={5, 6}, rows_per_page=14, top_block=top).build(body)


def juniper_future_residents() -> None:
    rows = csv_rows(ROOT / "tests" / "fixtures" / "edge" / "juniper-future-residents.csv")
    Report(OUT / "juniper-future-residents.pdf", letter, 8.0, ["Juniper Court (synthetic)", "Rent Roll Detail"],
           [[str(v) for v in rows[0]]], right={2, 4, 5}, money={4, 5}).build(drop_blank(rows[1:]))


def image_only() -> None:
    c = Canvas(str(OUT / "image-only.pdf"), pagesize=letter, invariant=1)
    c.setFillGray(0.85)
    for i in range(30):  # grey bars where text would be on a scanned page
        c.rect(36, 720 - i * 20, 300 + (i * 37) % 200, 8, stroke=0, fill=1)
    c.showPage()
    c.save()


def main() -> None:
    OUT.mkdir(parents=True, exist_ok=True)
    larkspur_rent_roll()
    larkspur_t12()
    juniper_subtotals()
    juniper_future_residents()
    image_only()
    expected = {
        "note": "Same data as the files named in 'source'; right answers are in 'answers' (built by make_samples.py / make_edge_samples.py).",
        "files": {
            "larkspur-rent-roll.pdf": {"kind": "rent_roll", "source": "samples/larkspur-flats-rent-roll.xlsx", "answers": "samples/expected.json#rent_roll"},
            "larkspur-t12.pdf": {"kind": "t12", "source": "samples/larkspur-flats-t12.xlsx", "answers": "samples/expected.json#t12"},
            "juniper-subtotals.pdf": {"kind": "rent_roll", "source": "tests/fixtures/edge/juniper-subtotals.xlsx", "answers": "tests/fixtures/edge/expected.json"},
            "juniper-future-residents.pdf": {"kind": "rent_roll", "source": "tests/fixtures/edge/juniper-future-residents.csv", "answers": "tests/fixtures/edge/expected.json"},
            "image-only.pdf": {"kind": "refused", "source": None, "answers": None},
        },
    }
    (OUT / "expected.json").write_text(json.dumps(expected, indent=2) + "\n")
    print(f"Wrote {len(expected['files'])} PDFs to {OUT}")


if __name__ == "__main__":
    main()
