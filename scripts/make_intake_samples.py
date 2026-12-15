"""Build synthetic diligence documents for the intake reader (oyu/intake.py) into tests/fixtures/intake/.

larkspur-tax-bill.pdf, larkspur-insurance-quote.pdf, larkspur-loan-quote.pdf (fixed rate) and
larkspur-floating-term-sheet.pdf (SOFR + spread, term in months) for the made-up Larkspur Flats, plus
tax-bill-conflict.pdf (two different totals), and narrative-loan-quote.pdf (a lender letter with the terms only in
sentences: the rules reader finds nothing, so it tests the optional AI reader in oyu/intake_ai.py). Invented layouts, not copies of any county's, carrier's or lender's form.
Answers go in expected.json, written from the constants below. Needs reportlab (pip install -e ".[dev]").
"""

from __future__ import annotations

import json
from pathlib import Path

from reportlab import rl_config
from reportlab.lib.pagesizes import letter
from reportlab.pdfgen.canvas import Canvas

rl_config.invariant = 1
ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "tests" / "fixtures" / "intake"
FONT, BOLD = "Helvetica", "Helvetica-Bold"
W, H = letter
NOTE = "Synthetic test file for Own Your Underwriting. Not a real property, bill, quote or offer."

TAX = [  # (printed label, printed value, key, value)
    ("Tax Year", "2026", "tax_year", 2026),
    ("Parcel ID", "00-1234-5678", "parcel", "00-1234-5678"),
    ("Market Value", "$9,850,000", "market_value", 9850000),
    ("Assessed Value", "$5,417,500", "assessed_value", 5417500),
    ("Millage Rate", "21.5810", "millage", 21.581),
    ("Total Tax Due", "$116,914.97", "total_tax", 116914.97),
]
INSURANCE = [
    ("Policy Period", "01/01/2027 to 01/01/2028", "policy_period", "01/01/2027 to 01/01/2028"),
    ("Total Insured Value", "$7,920,000", "tiv", 7920000),
    ("All Other Perils Deductible", "$25,000", "deductible", 25000),
    ("Named Storm Deductible", "2%", "wind_deductible", 0.02),
    ("Annual Premium", "$41,250", "premium", 41250),
]
LOAN = [
    ("Loan Amount", "$6,500,000", "loan_amount", 6500000),
    ("Interest Rate", "6.150%", "rate", 0.0615),
    ("Interest-Only Period", "2 years", "io_years", 2),
    ("Amortization", "30 years", "amort_years", 30),
    ("Loan Term", "10 years", "term_years", 10),
    ("Maximum LTV", "65%", "max_ltv", 0.65),
    ("Minimum DSCR", "1.25x", "min_dscr", 1.25),
    ("Minimum Debt Yield", "8.00%", "min_debt_yield", 0.08),
    ("Origination Fee", "1.00%", "fee", 0.01),
]
FLOATING = [
    ("Loan Amount", "$6,800,000", "loan_amount", 6800000),
    ("Index", "30-day Term SOFR", "index", "30-day Term SOFR"),
    ("Interest Rate", "SOFR + 2.75%", None, None),  # floating: no fixed rate is read
    ("Spread", "275 bps", "spread", 0.0275),
    ("Loan Term", "36 months", "term_years", 3),
    ("Interest-Only Period", "36 months", "io_years", 3),
]
NARRATIVE_TEXT = [  # one sentence per printed line; numbers only inside sentences
    "Dear Borrower,",
    "We are pleased to offer a first mortgage loan of $6,500,000 secured by Larkspur Flats.",
    "The loan carries a fixed rate of 6.150% for its full 10 year term.",
    "Payments are interest only for the first 24 months, then amortize on a 30 year schedule.",
    "This letter is not a commitment to lend.",
]
NARRATIVE = {"loan_amount": 6500000, "rate": 0.0615, "term_years": 10, "io_years": 2, "amort_years": 30}


def letter_doc(path: Path) -> None:
    c = Canvas(str(path), pagesize=letter, invariant=1)
    c.setFont(BOLD, 18)
    c.drawString(72, H - 72, "Sample Lender Quote Letter")
    c.setFont(FONT, 11)
    y = H - 120
    for line in NARRATIVE_TEXT:
        c.drawString(72, y, line)
        y -= 18
    c.setFont(FONT, 8)
    c.drawString(72, 48, NOTE)
    c.showPage()
    c.save()


def doc(path: Path, title: str, rows) -> None:
    c = Canvas(str(path), pagesize=letter, invariant=1)
    c.setFont(BOLD, 18)
    c.drawString(72, H - 72, title)
    c.setFont(FONT, 11)
    c.drawString(72, H - 96, "Larkspur Flats (sample data)")
    y = H - 140
    for label, printed, *_ in rows:
        c.drawString(72, y, label)
        c.drawRightString(460, y, printed)
        y -= 20
    c.drawString(72, y - 20, "Figures are estimates and subject to change.")
    c.setFont(FONT, 8)
    c.drawString(72, 48, NOTE)
    c.showPage()
    c.save()


def main() -> None:
    OUT.mkdir(parents=True, exist_ok=True)
    doc(OUT / "larkspur-tax-bill.pdf", "Sample County Property Tax Bill", TAX)
    doc(OUT / "larkspur-insurance-quote.pdf", "Property Insurance Quote", INSURANCE)
    doc(OUT / "larkspur-loan-quote.pdf", "Loan Quote (fixed rate)", LOAN)
    doc(OUT / "larkspur-floating-term-sheet.pdf", "Term Sheet (floating rate bridge loan)", FLOATING)
    doc(OUT / "tax-bill-conflict.pdf", "Sample County Property Tax Bill (corrected)",
        TAX + [("Total Tax Due", "$118,200.00", "total_tax", 118200.0)])
    letter_doc(OUT / "narrative-loan-quote.pdf")
    pick = lambda rows: {k: v for _, _, k, v in rows if k}
    expected = {
        "larkspur-tax-bill.pdf": pick(TAX),
        "larkspur-insurance-quote.pdf": pick(INSURANCE),
        "larkspur-loan-quote.pdf": pick(LOAN),
        "larkspur-floating-term-sheet.pdf": pick(FLOATING),
        "tax-bill-conflict.pdf": {"total_tax_conflict": [116914.97, 118200.0]},
        "narrative-loan-quote.pdf": NARRATIVE,
    }
    (OUT / "expected.json").write_text(json.dumps(expected, indent=2) + "\n")
    print(f"Wrote {OUT}")


if __name__ == "__main__":
    main()
