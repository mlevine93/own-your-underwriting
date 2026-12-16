"""Build tests/fixtures/om/: synthetic offering memorandums (OMs) for the rules-only OM reader (oyu/om.py).

Our own made-up broker package for the Larkspur Flats sample, laid out the way OMs usually are: a cover, a
property overview with labeled facts and a narrative paragraph, and a financial summary table with an "as
reported" T-12 column and a Year 1 pro forma column. The broker's numbers differ from the sample T-12 on purpose
(expenses printed 10,000 lower, occupancy higher) so the Broker vs Actual tab has gaps to show.

conflict.pdf has two different asking prices and a pro forma column that doesn't foot, to test the warnings.
Not a copy of any real OM or any broker's layout. Answers go in expected.json, written from the constants below.

Needs reportlab (pip install -e ".[dev]").
"""

from __future__ import annotations

import json
from pathlib import Path

from reportlab import rl_config
from reportlab.lib.pagesizes import letter
from reportlab.pdfgen.canvas import Canvas

rl_config.invariant = 1

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "tests" / "fixtures" / "om"
FONT, BOLD = "Helvetica", "Helvetica-Bold"
W, H = letter

PROPERTY = "Larkspur Flats (sample data)"
FACTS = [  # (printed label, printed value, key, value)
    ("Units", "48", "units", 48),
    ("Year Built", "1998", "year_built", 1998),
    ("Rentable Square Feet", "45,200", "rentable_sf", 45200),
    ("Occupancy", "91.7%", "occupancy", 0.917),
    ("Asking Price", "$10,250,000", "price", 10250000),
    ("Price per Unit", "$213,542", "price_per_unit", 213542),
    ("In-Place Cap Rate", "4.86%", "cap_in_place", 0.0486),
    ("Pro Forma Cap Rate", "6.18%", "cap_pro_forma", 0.0618),
]
COLS = ["T-12 (as reported)", "Year 1 Pro Forma"]
LINES = [  # (printed label, key, T-12, Year 1). Income less expenses = NOI in both columns.
    ("Gross Potential Rent", "gpr", 1030624, 1098000),
    ("Vacancy & Credit Loss", "vacancy", -117390, -54900),
    ("Other Income", "other_income", 52133, 60000),
    ("Effective Gross Income", "income", 965367, 1103100),
    ("Real Estate Taxes", "taxes", 114380, 118000),
    ("Insurance", "insurance", 38528, 36000),
    ("Total Operating Expenses", "expense", 467451, 470000),
    ("Net Operating Income", "noi", 497916, 633100),
]

NARRATIVE_TEXT = [
    "Sample Realty Advisors is pleased to present this 48-unit community, built in 1998 on a quiet street.",
    "The property is currently 91.7% occupied and is offered at $10,250,000.",
    "Broker estimates are not guaranteed. Buyers should verify all information.",
]
NARRATIVE = {"units": 48, "year_built": 1998, "occupancy": 0.917, "price": 10250000}


def money(v: float) -> str:
    return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"


def cover(c: Canvas, subtitle: str = "Offering Memorandum") -> None:
    c.setFont(BOLD, 26)
    c.drawString(72, H - 200, PROPERTY)
    c.setFont(FONT, 16)
    c.drawString(72, H - 230, subtitle)
    c.setFont(FONT, 10)
    c.drawString(72, H - 260, "Exclusively offered by Sample Realty Advisors (fictional)")
    c.drawString(72, 72, "Synthetic test file for Own Your Underwriting. Not a real property or a real offering.")
    c.showPage()


def overview(c: Canvas, facts) -> None:
    c.setFont(BOLD, 16)
    c.drawString(72, H - 72, "Property Overview")
    y = H - 110
    c.setFont(FONT, 11)
    for label, shown, *_ in facts:
        c.drawString(72, y, label)
        c.drawRightString(360, y, shown)
        y -= 20
    y -= 16
    # Narrative: numbers in sentences must NOT be read as facts (48-unit, 2019, 95% are not on labeled lines).
    for t in ("Larkspur Flats is a 48-unit garden-style community with three floorplans. The seller renovated",
              "12 interiors in 2019 and believes rents can reach 95% of market after a light value-add program.",
              "Broker estimates are not guaranteed. Buyers should verify all information."):
        c.drawString(72, y, t)
        y -= 15
    c.showPage()


def financials(c: Canvas, cols, lines) -> None:
    c.setFont(BOLD, 16)
    c.drawString(72, H - 72, "Financial Summary")
    y = H - 110
    c.setFont(BOLD, 10)
    for i, h in enumerate(cols):
        c.drawRightString(400 + i * 130, y, h)
    y -= 20
    for label, _, *vals in lines:
        bold = label.startswith(("Effective", "Total", "Net"))
        c.setFont(BOLD if bold else FONT, 10)
        c.drawString(72, y, label)
        for i, v in enumerate(vals):
            c.drawRightString(400 + i * 130, y, money(v))
        y -= 18
    c.setFont(FONT, 8)
    c.drawString(72, y - 20, "T-12 as reported by the seller. Pro forma reflects broker assumptions.")
    c.showPage()


def main() -> None:
    OUT.mkdir(parents=True, exist_ok=True)
    c = Canvas(str(OUT / "larkspur-flats-om.pdf"), pagesize=letter, invariant=1)
    cover(c)
    overview(c, FACTS)
    financials(c, COLS, LINES)
    # A summary page repeating the price with the same value: not a conflict.
    c.setFont(BOLD, 16)
    c.drawString(72, H - 72, "Investment Summary")
    c.setFont(FONT, 11)
    c.drawString(72, H - 110, "Asking Price")
    c.drawRightString(360, H - 110, "$10,250,000")
    c.showPage()
    c.save()

    c = Canvas(str(OUT / "conflict.pdf"), pagesize=letter, invariant=1)
    cover(c, "Offering Memorandum (conflicting draft)")
    overview(c, [("Units", "48"), ("Asking Price", "$10,250,000")])
    bad = [(lab, k, t, (y + 5000 if k == "noi" else y)) for lab, k, t, y in LINES]  # pro forma NOI off by 5,000
    financials(c, COLS, bad)
    c.setFont(FONT, 11)
    c.drawString(72, H - 110, "Asking Price")
    c.drawRightString(360, H - 110, "$9,900,000")
    c.showPage()
    c.save()

    # Narrative only: the facts sit inside sentences, so the rules reader (line-start labels) finds none of them.
    # This is the AI reader's test file (tests/test_om_ai.py); its answers are the NARRATIVE constants.
    c = Canvas(str(OUT / "narrative.pdf"), pagesize=letter, invariant=1)
    cover(c, "Confidential Offering Memorandum")
    c.setFont(BOLD, 16)
    c.drawString(72, H - 72, "The Opportunity")
    c.setFont(FONT, 11)
    for i, t in enumerate(NARRATIVE_TEXT):
        c.drawString(72, H - 110 - 18 * i, t)
    c.showPage()
    c.save()

    expected = {
        "larkspur-flats-om.pdf": {
            "pages": 4,
            "facts": {k: v for _, _, k, v in FACTS},
            "columns": COLS,
            "lines": {k: dict(zip(COLS, vals)) for _, k, *vals in LINES},
        },
        "conflict.pdf": {"price_conflict": [10250000, 9900000], "pro_forma_noi_off_by": 5000},
        "narrative.pdf": {"pages": 2, "facts": NARRATIVE},
    }
    (OUT / "expected.json").write_text(json.dumps(expected, indent=2) + "\n")
    print(f"Wrote {OUT}")


if __name__ == "__main__":
    main()
