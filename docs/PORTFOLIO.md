# Portfolio deals

Several properties bought together, each with its own rent roll and T-12. Each property is underwritten on its own,
exactly like a one-property deal, and then rolled up into one portfolio workbook. Self-host and command line only for now.

## Run it

```bash
oyu-portfolio --rent-roll "calder-valley-rent-roll-quillon-brannock.xlsx" \
              --rent-roll "calder-valley-rent-roll-tessaly.csv" \
              --t12 "calder-valley-t12-owner-package.xlsx" \
              --name "Calder Valley Portfolio"
```

- `--rent-roll` / `--t12`: repeat for each file. A file may hold one property or several.
- `--pair RENT_ROLL T12`: pair two files by hand when the names don't match (each must hold one property).
- `--no-property-workbooks`: by default each property's full one-property workbook is written next to the portfolio one.
- `--as-of`, `--mapping`, `--thresholds`: same as `oyu`.

Self-host web app: the "Portfolio deal" link on the home page (`/portfolio`) takes up to 12 files and returns a zip
with the portfolio workbook and each property's workbook. With a workspace folder on, "Save to my deals" saves the
portfolio workbook like any other deal. The hosted app doesn't have this page yet.

## Files with several properties in them

A property-management export often holds the whole portfolio. These shapes are split by property (`oyu/split.py`):

- `Property: <code> - <name>` heading rows, each block closed by a `Total <code>` row
- a Property column on every row
- one sheet per property (a cover sheet is skipped)

Every cell keeps its original reference (`file.xlsx Rent Roll!G41`), so each number still traces to the file.
The seller's own roll-ups are tie-outs, like a total row on a one-property file:

- a rent roll's `Grand Total` row must equal the properties' totals added up
- a `Consolidated` statement must equal the properties' income, expenses and NOI added up

A gap is an error flag naming the cell. Nothing is changed to make it tie.

## Pairing rent rolls with T-12s

By the property name the files print (loosely: "qlnrdg - Quillon Ridge" pairs with "Quillon Ridge Apartments"), never by
the order you uploaded them. Two files with no names pair only when they're the only two. Anything the names can't pair
is left on its own with a warning, and you can pair it by hand.

## The portfolio workbook

- Summary and Deal Summary: the same row labels as a one-property workbook, so the IC memo, deck and saved deals read it.
- Portfolio: one column per property plus a Portfolio column: units, occupancy, rents, income, expenses, NOI.
  Type the portfolio price (B6) and loan (B7). They're split by NOI share, or by units if B8 says `Units`.
  Type a property's own price in row 35 and only the rest is split. A property with negative NOI gets no NOI share;
  type its price. Rows 45-46 check the split adds back to what you typed.
- Pro Forma: each property's T-12 NOI grown by your income and expense growth (blank = flat), added up, one loan on the
  whole portfolio, a sale at your exit cap at the end of the hold, IRR and equity multiple. Blank until there's a price
  and an exit cap.
- P1 Rent Roll, P1 T-12, ...: what was read from each property's files, one row per unit or line, each with its cell.
  Change a T-12 line's category and every total above it moves.
- Flags (with a Property column) and Sources.

Nothing is assumed: no market data, no default growth, no made-up price.

## Sample

`samples/calder-valley-portfolio/` (built by `scripts/make_portfolio_samples.py`): three fictional properties in three
export shapes, with `expected.json` and `ANSWER_KEY.md`. More shapes of the same data are in `tests/fixtures/portfolio/`.
Tested in `tests/test_portfolio.py`.

## Not yet

- The hosted app and the try-it page
- Properties with different hold periods or separate loans per property
- More than 25 properties in one workbook
