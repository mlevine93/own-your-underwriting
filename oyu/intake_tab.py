"""The "Quotes and Bills" tab: what a tax bill, insurance quote or loan quote says, next to the input it belongs in.

Values are read from the document (blue, with page and line). "Your input now" is a live link to the input cell
(green) and "Matches?" says whether what you typed agrees. Nothing is typed in for you: a current owner's tax bill
isn't your post-sale tax, and a quote isn't a commitment, so the choice stays yours.
"""

from __future__ import annotations

from .intake import Document
from .workbook import (
    DB,
    GREY,
    MONEY,
    NAVY,
    PF_SHEET,
    SU,
    UW_SHEET,
    Book,
    Ctx,
    _font,
    _header_row,
    _print_setup,
    _title_block,
    _widths,
    q,
)

DOC_SHEET = "Quotes and Bills"

# fact key -> (sheet, row, the label printed in column A of that row, number format, match tolerance)
TARGETS: dict[str, tuple[str, int, str, str, float]] = {
    "total_tax": (UW_SHEET, 11, "Real estate taxes, year 1 ($)", MONEY, 1),
    "millage": (UW_SHEET, 15, "Tax reassessment: millage (tax $ per $1,000 assessed)", "0.0000", 1e-4),
    "premium": (UW_SHEET, 12, "Insurance, year 1 ($)", MONEY, 1),
    "loan_amount": (UW_SHEET, 7, "Loan amount", MONEY, 1),
    "rate": (UW_SHEET, 8, "Interest rate (annual)", "0.000%", 1e-6),
    "amort_years": (UW_SHEET, 9, "Amortization (years)", "0", 0.01),
    "max_ltv": (UW_SHEET, 40, "Lender max loan-to-value", "0.00%", 1e-6),
    "min_dscr": (UW_SHEET, 41, "Lender min DSCR", '0.00"x"', 1e-4),
    "min_debt_yield": (UW_SHEET, 42, "Lender min debt yield", "0.00%", 1e-6),
    "io_years": (PF_SHEET, DB + 1, "Interest-only years", "0", 0.01),
    "spread": (PF_SHEET, DB + 2, "Floating rate: spread over the index", "0.000%", 1e-6),
    "fee": (PF_SHEET, SU + 1, "Loan fees (% of loan)", "0.00%", 1e-6),
}
FORMATS = {"tax_year": "0", "assessed_value": MONEY, "market_value": MONEY, "tax_rate_pct": "0.0000%", "tiv": MONEY,
           "deductible": MONEY, "term_years": "0.##"}
NOTES = {
    "total_tax": "The current owner's bill. After a sale the county may reassess: compare rows 14-15 on Quick Underwrite",
    "tax_rate_pct": "As a % of assessed value. x 1,000 = the millage for Quick Underwrite row 15",
    "rate": "Fixed rate. A floating loan goes in the spread and index rows on the Pro Forma debt schedule",
    "term_years": "No input for this: the model sells at your hold period (Pro Forma C12)",
}


def docs_tab(book: Book, ctx: Ctx) -> None:
    docs: list[Document] = ctx.report.docs  # type: ignore[assignment]
    ws = book.sheet(DOC_SHEET, grid=False)
    _title_block(book, ws, ctx, "Quotes and bills (tax bill, insurance quote, loan quote)", 6)
    ws.cell(row=5, column=1, value="Blue = as printed in the document (page and line in column C). Green = the input cell now. "
            "Nothing here is typed into your model: type a value in its input cell if you use it.").font = _font(GREY, italic=True)
    r = 7
    for doc in docs:
        ws.cell(row=r, column=1, value=f"{doc.title}: {doc.name}").font = _font(NAVY, True)
        r += 1
        _header_row(ws, r, ["What it says", "Value", "Where in the document", "Goes in", "Your input now", "Matches?"], text_cols={1, 3, 4, 6})
        r += 1
        if not doc.facts:
            ws.cell(row=r, column=1, value="Nothing read from this document: see Flags").font = _font(GREY, italic=True)
            r += 2
            continue
        for key, f in doc.facts.items():
            tgt = TARGETS.get(key)
            fmt = tgt[3] if tgt else FORMATS.get(key, "0.00%" if f.note == "% of insured value" else MONEY)
            ws.cell(row=r, column=1, value=f.label)
            book.value(ws, r, 2, f.value, None if isinstance(f.value, str) else fmt)
            ws.cell(row=r, column=3, value=f.ref + (f" ({f.note})" if f.note else "")).font = _font(GREY)
            if tgt and not isinstance(f.value, str):
                sheet, row, label, _, tol = tgt
                ref = f"{q(sheet)}!$B${row}"
                ws.cell(row=r, column=4, value=f"{sheet} B{row}: {label}")
                book.formula(ws, r, 5, f'IF({ref}="","",{ref})', "", fmt)
                book.formula(ws, r, 6, f'IF(E{r}="","not typed yet",IF(ABS(B{r}-E{r})<={tol},"yes","no"))', "not typed yet")
            elif key in NOTES:
                ws.cell(row=r, column=4, value=NOTES[key]).font = _font(GREY, italic=True)
            if tgt and key in NOTES:
                ws.cell(row=r, column=7, value=NOTES[key]).font = _font(GREY, italic=True)
            r += 1
        r += 1
    _widths(ws, [36, 18, 34, 52, 16, 14, 60])
    _print_setup(ws)
