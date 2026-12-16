"""The "Broker vs Actual" tab: what the offering memo says, next to what your rent roll and T-12 say.

Broker numbers are values read from the OM (blue, with page and line). "Your files" are live links to the Summary
and Operating Statement tabs (green). Differences are formulas. Nothing here feeds the model's inputs: the broker's
asking price is shown, not typed into Quick Underwrite for you.
"""

from __future__ import annotations

from copy import copy

from openpyxl.utils import get_column_letter

from .om import ACTUAL_HEADER, PROJECTED_HEADER, OfferingMemo
from .workbook import (
    COUNT,
    GREY,
    MONEY,
    NAVY,
    OS_SHEET,
    Book,
    Ctx,
    _font,
    _header_row,
    _print_setup,
    _title_block,
    _widths,
    q,
)

OM_SHEET = "Broker vs Actual"
PCT2 = "0.00%"

# (OM fact key, label, number format, Summary metric to compare with or None)
FACT_ROWS = [
    ("units", "Units", COUNT, "Total units"),
    ("occupancy", "Occupancy", "0.0%", "Physical occupancy"),
    ("rentable_sf", "Rentable sq ft", COUNT, "Total rentable sq ft"),
    ("year_built", "Year built", "0", None),
    ("price", "Asking price", MONEY, None),
    ("price_per_unit", "Price per unit", MONEY, None),
    ("price_per_sf", "Price per sq ft", '#,##0.00', None),
    ("cap_in_place", "In-place cap rate (broker)", PCT2, None),
    ("cap_pro_forma", "Pro forma cap rate (broker)", PCT2, None),
]
# Broker financial line -> Operating Statement row key (None: OMs group these differently, so no like-for-like)
LINE_ROWS = [("gpr", "gpr"), ("vacancy", None), ("other_income", "other_income"), ("income", "income"), ("taxes", "taxes"),
             ("insurance", "insurance"), ("expense", "expense"), ("noi", "noi")]


def broker_tab(book: Book, ctx: Ctx) -> None:
    om: OfferingMemo = ctx.report.om  # type: ignore[assignment]
    ws = book.sheet(OM_SHEET, grid=False)
    _title_block(book, ws, ctx, f"Broker vs actual (offering memo: {om.name})", 6)
    ws.cell(row=5, column=1, value="Blue = as printed in the OM (page and line in the last column). Green = your files. "
            "Broker numbers never change your model; type the price on Quick Underwrite if you use it.").font = _font(GREY, italic=True)
    rep, sm = ctx.report, ctx.summary_cell
    metric_val = {m.name: m.value for _, m in rep.metrics}
    conflicted = {f.message.split("values for ")[1].split(":")[0] for f in rep.flags if f.source == "om" and "different values for" in f.message}

    r = 7
    _header_row(ws, r, ["What the OM says", "Broker (OM)", "Your files", "Difference", "Where in the OM", "Your files' source"], text_cols={1, 5, 6})
    r += 1
    price_cell = None
    for key, label, fmt, metric in FACT_ROWS:
        f = om.facts.get(key)
        if f is None and label.lower() not in conflicted and key not in ("price", "units", "occupancy"):
            continue
        ws.cell(row=r, column=1, value=label)
        if f is not None:
            book.value(ws, r, 2, f.value, fmt)
            ws.cell(row=r, column=5, value=f.ref).font = _font(GREY)
            if key == "price":
                price_cell = f"$B${r}"
        else:
            note = "Two different values in the OM: see Flags" if label.lower() in conflicted else "Not found in the OM"
            ws.cell(row=r, column=5, value=note).font = _font(GREY, italic=True)
        ref = sm.get(metric) if metric else None
        if ref:
            book.formula(ws, r, 3, f'IF({ref}="","",{ref})', metric_val.get(metric), fmt)
            ws.cell(row=r, column=6, value=f"Summary: {metric}").font = _font(GREY)
            if f is not None and metric_val.get(metric) is not None:
                book.formula(ws, r, 4, f'IF(OR(B{r}="",C{r}=""),"",B{r}-C{r})', f.value - metric_val[metric],
                             "+0.0%;-0.0%;0.0%" if "%" in fmt else '+#,##0;-#,##0;0')
        r += 1
    t = rep.t12
    if t and price_cell and "noi" in ctx.os_row and ctx.os_t12_col:
        noi_ref = f"{q(OS_SHEET)}!${ctx.os_t12_col}${ctx.os_row['noi']}"
        noi_v = ctx.os_vals.get("noi", (None, None))[0]
        ws.cell(row=r, column=1, value=f"Cap rate on asking price, your {t.annual} NOI")
        book.formula(ws, r, 3, f"IF(N({price_cell})=0,\"\",{noi_ref}/{price_cell})", (noi_v / om.facts["price"].value) if noi_v is not None else None, PCT2)
        ws.cell(row=r, column=6, value="Operating Statement NOI / the OM's asking price").font = _font(GREY)
        r += 1

    if om.lines:
        r += 1
        ws.cell(row=r, column=1, value="Broker's financials vs your cleaned operating statement").font = _font(NAVY, True)
        r += 1
        cols = om.columns
        actual = om.actual_column()
        yours = f"Your {t.annual}" if t else "Your T-12"
        head = ["Line"] + cols + [yours] + ([f"{actual} less yours"] if actual and t else []) + ["Where in the OM"]
        _header_row(ws, r, head, text_cols={1, len(head)})
        r += 1
        n = len(cols)
        for key, os_key in LINE_ROWS:
            ol = om.lines.get(key)
            if ol is None:
                continue
            ws.cell(row=r, column=1, value=f"{ol.label} (OM: {ol.printed})" if ol.printed.lower() != ol.label.lower() else ol.label)
            for i, c in enumerate(cols):
                if c in ol.values:
                    book.value(ws, r, 2 + i, ol.values[c][0], MONEY)
            yc = 2 + n
            if t and os_key and os_key in ctx.os_row and ctx.os_t12_col:
                ref = f"{q(OS_SHEET)}!${ctx.os_t12_col}${ctx.os_row[os_key]}"
                yv = ctx.os_vals.get(os_key, (None, None))[0]
                book.formula(ws, r, yc, ref, yv, MONEY)
                if actual:
                    ac = get_column_letter(2 + cols.index(actual))
                    yl = get_column_letter(yc)
                    bv = ol.values.get(actual, (None, ""))[0]
                    book.formula(ws, r, yc + 1, f'IF(OR({ac}{r}="",{yl}{r}=""),"",{ac}{r}-{yl}{r})',
                                 (bv - yv) if (bv is not None and yv is not None) else None, '+#,##0;-#,##0;0')
            elif t:
                ws.cell(row=r, column=yc, value="OMs group these differently").font = _font(GREY, italic=True)
            ws.cell(row=r, column=len(head), value=sorted({v[1] for v in ol.values.values()})[0]).font = _font(GREY)
            if key in ("income", "noi", "expense"):
                for col in range(1, len(head)):
                    cell = ws.cell(row=r, column=col)
                    f = copy(cell.font)
                    f.bold = True
                    cell.font = f
            r += 1
        r += 1
        kinds = [f"{c}: {'history' if ACTUAL_HEADER.search(c) and not PROJECTED_HEADER.search(c) else 'projection'}" for c in cols]
        ws.cell(row=r, column=1, value="Columns as the OM labels them (" + "; ".join(kinds) + "). Expenses as printed (positive). "
                "Broker figures are not adjusted or re-mapped; compare totals, since OMs group lines their own way.").font = _font(GREY, italic=True)
    _widths(ws, [44, 18, 18, 18, 30, 34] + [18] * 3)
    _print_setup(ws)
