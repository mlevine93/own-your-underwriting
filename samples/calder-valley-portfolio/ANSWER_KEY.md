# Calder Valley Portfolio: answer key

Fictional sample prepared for Own Your Underwriting. Every property, person, company and number in it is made up.

Three fictional garden communities sold together. Every number below comes from `scripts/make_portfolio_samples.py`, not from our parser.

## What's in the package

- `calder-valley-rent-roll-quillon-brannock.xlsx`: Quillon Ridge and Brannock Court in ONE rent roll. Each property starts with a `Property: <code> - <name>` row and ends with a `Total <code>` row; a `Grand Total` row closes the file.
- `calder-valley-rent-roll-tessaly.csv`: Tessaly Gardens from a different system: a Property column on every row, status codes (O, NTV, V, M), money as text.
- `calder-valley-t12-owner-package.xlsx`: a cover sheet, one 12-month statement per property on its own sheet (GL accounts, section subtotals, NOI, capex and mortgage interest below NOI), and a Consolidated sheet that adds them up.

## Per property

| Property | Units | Occupied | Market rent / mo | In-place rent / mo (occupied) | Total income (T-12) | Operating expenses | NOI (T-12) | Below NOI |
|---|---|---|---|---|---|---|---|---|
| Quillon Ridge | 120 | 111 | 162,040.00 | 148,085.00 | 1,861,800.59 | 739,479.02 | 1,122,321.57 | 329,790.00 |
| Brannock Court | 64 | 60 | 72,880.00 | 67,310.00 | 840,853.88 | 360,444.20 | 480,409.68 | 161,796.36 |
| Tessaly Gardens | 88 | 82 | 123,440.00 | 113,635.00 | 1,419,659.67 | 573,656.05 | 846,003.62 | 256,324.12 |
| **Portfolio** | **272** | **253** | **358,360.00** | **329,030.00** | **4,122,314.14** | **1,673,579.27** | **2,448,734.87** | |

## What the tool should do

- Split the combined rent roll into Quillon Ridge and Brannock Court, and tie its Grand Total to the two properties' totals.
- Name Tessaly Gardens from its Property column.
- Read one statement per sheet, skip the cover, and tie the Consolidated sheet's income, expenses and NOI to the three properties added up.
- Pair each rent roll with its statement by property name, then underwrite each property and roll them up.
- Keep capex and mortgage interest below NOI on every statement.

Other shapes of the same data, for tests, are in `tests/fixtures/portfolio/` (all three in one CSV with a Property column; all three statements stacked on one sheet; a combined rent roll whose Grand Total is $100 off).
