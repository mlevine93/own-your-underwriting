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
oyu --suggest-map my-model.xlsx          # draft the map from your template's labels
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

## The whole rent roll and T-12, not just totals

Most models have a rent roll tab and a T-12 tab the analyst pastes into. The map can point at those too. Add a
`rows` column: how many rows your template sets aside for the block.

```
sheet,cell,key,rows
Rent Roll,A4,rr.unit,400
Rent Roll,B4,rr.floorplan,400
Rent Roll,E4,rr.rent,400
Rent Roll,F4,rr.status,400
T12 Drop,A3,t12.label,200
T12 Drop,B3,t12.category,200
T12 Drop,C3,t12.m01,200
Historicals,B9,t12m.payroll,
Historicals,B5,t12m.months,
```

- `rr.<field>`: one unit per row, from that cell down. Fields: unit, floorplan, beds, baths, sqft, market_rent, rent,
  loss_to_lease, status (Occupied / Vacant / Non-revenue / Unknown, after your review fixes), occupied (1 / 0),
  status_in_file, lease_start, lease_end, move_in, month_to_month, notice, lease_kind, prior_rent, concession,
  effective_rent, other_charges, balance, subsidy, finish, source_row. No resident names: a model doesn't need them.
- `t12.<field>`: one T-12 line per row. Fields: label, account, category (our category name, the same words as the
  Operating Statement, so a `SUMIF` on them works), category_key, section, m01 to m12 (oldest month first), total,
  file_total, source_row.
- `t12m.<category>`: that category's 12 monthly totals, across 12 cells from the mapped one. Also `t12m.months`
  (the statement's month names), `t12m.total_income`, `t12m.total_opex`, `t12m.noi`.

How a block is filled, and what it refuses to do:

- **Old deals never linger.** Rows past this deal's last unit or line are emptied (formats kept). So a 216-unit deal
  after a 300-unit deal leaves no stale units at the bottom.
- **Too big is refused, not cut short.** A deal with more units (or lines) than the block's rows gets an error and
  nothing from that table is written. A rent roll silently missing its last 16 units is worse than no rent roll.
- **Formulas stay, loudly.** A formula inside a block is never overwritten. If one sits where a unit's value should
  go, that's an error naming the cells, because the table now has a hole.
- **Merged cells.** A mapped cell hidden inside a merge (not its top-left cell) is skipped and listed.
- **A map that writes one cell twice** is refused before anything is written.
- **Lines with no category yet** get a warning naming them: a model that adds up by category would leave them out.
- **Short statements.** A 6-month statement fills 6 months; months 7-12 are emptied and you get a warning.

## Map once: the map helper and where a map lives

- **Draft it.** `oyu --suggest-map our-model.xlsx` (or "Draft a map from my template" on the web page) reads your
  template's labels and writes a draft map: "Total Units" next to D6 becomes `Inputs,D6,units`; a header row
  "Unit # / Unit Type / SF / Market Rent / Lease Rent / Status" becomes the `rr.` block, down to the row above your
  Total row; a column headed T-12 or T-3 next to "Payroll" becomes `t12_payroll` / `t3a_payroll`; rows under a run
  of month headings become `t12m.` rows. Columns headed Year 1 / Pro Forma / Budget are yours and left alone, and a
  cell holding a formula is never proposed. Each line says why (the label it came from); judgment calls (a column
  with no T-12 heading, a block with no visible end) say CHECK. It's a draft: look it over before you use it.
- **Keep it.** Three ways, pick one:
  1. Save the CSV next to your template and pass it with `--fill-map` (or pick it on the web page).
  2. On the web page, "Save this map on this computer" keeps it in your browser (cell addresses only, no deal
     data); next deal, pick it from the Map list.
  3. Paste it into a sheet called `OYU Map` inside your template (same columns). Then the template carries its
     own map and needs nothing else: `oyu rr.xlsx t12.xlsx --fill our-model.xlsx`.
- Order when more than one is there: the map you give, then the `OYU Map` sheet, then `oyu_` names.

Tested on four made-up firm layouts (`scripts/make_template_samples.py`, `tests/fixtures/templates/`): inputs + rent
roll tab + T-12 drop + formula summary; a one-page model with T12 / T3 / Pro Forma columns; a category-by-month
history; a template carrying its own `OYU Map` sheet. Larkspur Flats and Wrenfield Commons (216 units) go into
them, LibreOffice recalculates the firm's own formulas, and the results are checked against the samples' answer
keys (`tests/test_fill_tables.py`).

Not yet: templates that store their sheet XML with a namespace prefix (rare; refused with a message, nothing
written); growing an Excel Table (ListObject) to fit a bigger block (size the block in the template instead);
and saving maps in the hosted app's account (the browser keeps them for now).
