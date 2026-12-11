# Getting the numbers into your own model

Most acquisitions teams have their own underwriting model. The goal is that our numbers land in it without
retyping, and without us touching anything else in that file.

## Today: the Model Link tab

Every workbook we produce ends with a **Model Link** tab. It lists the key outputs, one per row:

| Key | What it is | Value | Name to use in your model |
| --- | --- | --- | --- |
| `units` | Total units | 48 | `oyu_units` |
| `t12_noi` | NOI, T-12 | 487,916 | `oyu_t12_noi` |
| ... | | | |

Three things make it safe to build on:

- **Fixed rows.** The same key is on the same row on every deal, whatever the rent roll or T-12 looked like.
  A key with nothing behind it (no T-12 uploaded, no subsidized units) is left blank, never 0 and never a guess.
- **Excel names.** Each value cell has a workbook name, `oyu_` plus the key (`oyu_t12_noi`, `oyu_t3a_noi`,
  `oyu_physical_occupancy`, `oyu_t12_payroll` ...).
- **Live.** The values are formulas back to the Summary and Operating Statement, so a re-mapped line flows through.
- **Short statements stay honest.** On a 3-11 month statement (year-to-date, short history) every `t12_*` key is
  blank, so a model pointed at `oyu_t12_noi` never shows six months as a year. The `annualized_*` keys
  (`annualized_noi`, `annualized_total_income`, `annualized_total_opex`, `annualized_net_rental_income`) carry
  the months x 12/n, and `statement_months` says how many months there were. On a full T-12 they equal the
  `t12_*` values, so a template that wants a number either way can point at `annualized_noi` and check
  `statement_months`.

Two ways to use it:

1. **Data-drop tab (recommended).** Add a tab to your template (call it `OYU Drop`) with the same rows. Each
   deal: copy column C of Model Link, Paste Special > Values into the same column of `OYU Drop`. Point your
   model's input cells at `OYU Drop`. Because the rows never move, the paste lands right every time, and your
   model has no links to another file.
2. **Live link.** With both files open, type `=underwriting.xlsx!oyu_t12_noi` in your model. Excel keeps the
   link and updates it when our file changes. Good for a quick look; external links are easy to break when files
   move, so most teams prefer option 1.

Keys added Dec 2026, after `t3a_noi`: `t12_net_rental_income`, `t3a_net_rental_income`, `leased_pct`, `exposure_pct`, `notice_units`,
`preleased_units`, `month_to_month_leases`, `holdover_leases`, `market_rent_psf`, `in_place_rent_psf`, `recent_leases`,
`recent_lease_avg_rent`, `balances_owed`.

The full key list is the first column of the Model Link tab. Keys only get added at the end, never renamed or
moved, so a template built today keeps working.

## Fill your own template (`--fill`)

Write our numbers straight into a copy of your model. On the web page it's the "Fill your own model" box under the
review; on the command line:

```
oyu rent-roll.xlsx t12.xlsx --fill my-model.xlsx --fill-map my-map.csv
```

That writes `my-model (filled).xlsx` next to the template (or the file you give with `--out`). The map is a small
CSV you write once per template, with any key from the Model Link tab:

```
sheet,cell,key
Inputs,D6,property_name
Inputs,D7,rent_roll_as_of
Inputs,D12,units
Inputs,D20,t12_noi
Inputs,D21,t3a_noi
```

A template whose input cells already have names matching ours (`oyu_t12_noi` pointing at one cell) needs no map.

What it does, and why this way:

- **Only the mapped cells change.** The file is edited as a zip: the mapped sheets' XML is edited at just those
  cells, and every other part (charts, pivot tables, macros, data validation, other sheets) is copied unchanged.
  Rewriting the whole file with a spreadsheet library would quietly drop some of those. Tested byte for byte.
- **Your cell formats stay.** A number goes into the cell with the cell's own format. The one exception: a date
  going into a cell with no date format gets a date format added (one new entry appended to the styles; nothing
  existing changes), so it doesn't show as 46356.
- **Never overwrite a formula.** A mapped cell that holds a formula is skipped and listed, unless you pass
  `--overwrite-formulas`.
- **Never the original.** The template is read, never written; `--out` can't be the template.
- **Blank stays blank.** A key with nothing behind it for this deal (no T-12, no subsidized units) is left as it was
  and listed, never written as 0. Unknown keys and sheet names that don't exist are listed too.
- **Excel recalculates on open** (the file is marked for a full recalculation), so your model's own formulas pick
  up the new inputs. Tested by recalculating a filled template in LibreOffice.
- **Nothing is kept.** On the web, the template is read in memory like the rent roll and T-12, and never stored.

Not yet: templates that store their sheet XML with a namespace prefix (rare; refused with a message, nothing
written), monthly T-12 keys by category (`t12_m01_payroll` ...), and a "save this map" button on the web app.
