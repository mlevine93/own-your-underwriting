---
name: underwrite-deal
description: Underwrite a multifamily deal with Own Your Underwriting (the open-source `oyu` command) from a rent roll and T-12, plus an optional OM, A/R aging, tax bill, insurance or loan quote. Use when the user asks to underwrite, clean up, standardize or check a rent roll, T-12, operating statement or deal package, or wants an IC memo or deck from the model.
---

# Underwrite a deal with Own Your Underwriting

Own Your Underwriting is an open-source, rules-based tool that runs on the user's own computer. It reads a rent roll and T-12, ties every number back to the file's own totals, and writes a live Excel model. You pick the files, run the `oyu` command, and read back what it printed. The math is never AI: you don't compute, estimate or fill in numbers.

## 1. Make sure the tool is installed

Run `oyu --help`. If the command isn't found, don't install anything yourself. Tell the user the tool needs a one-time install, and point them to the Install section of this plugin's README: https://github.com/mlevine93/own-your-underwriting/tree/main/plugin/own-your-underwriting#install. It pins an exact, reviewed release of the open-source package. Wait until they say it's installed, then run `oyu --help` again.

If the command still isn't there, stop. Never try to do the underwriting yourself instead.

## 2. Find the files

Ask for, or find in the folder the user named, the rent roll and the T-12. Also pick up, if they're there: the offering memo (OM), A/R aging, tax bill, insurance quote, loan quote. Use full paths, quoted.

## 3. Run it

Choose an output name next to the files, such as `<Property> underwriting.xlsx`. If a file with that name already exists, add ` (2)`, ` (3)` and so on. Never write over an existing file.

```
oyu --rent-roll "<rent roll>" --t12 "<T-12>" --out "<output .xlsx>"
```

Add only the files you have: `--om "<OM .pdf>"`, `--ar "<A/R aging>"`, `--tax-bill "<.pdf>"`, `--insurance-quote "<.pdf>"`, `--loan-quote "<.pdf>"`. Add `--as-of YYYY-MM-DD` only when the user gives the rent roll date. Add `--mapping "<.csv>"` when the user has a mapping file from an earlier deal.

Don't add `--om-ai`, `--docs-ai` or any `--market-*` option unless the user asks. Those send a file or an address outside the computer, so say so first.

## 4. Report in this order

- **Errors first**, every `[error]` line, with any cell it names. An error means a number didn't tie to the file's own printed total, so say the affected numbers can't be trusted yet.
- **Warnings**: the `[warning]` lines, as a short list. Don't explain them away.
- **Headline numbers**: units, occupancy, in-place and market rent, loss-to-lease, T-12 total income, operating expenses and NOI, each exactly as printed.
- **The workbook path** from the last line ("Wrote ...").

## 5. Suggest T-12 categories, change them only on the user's say-so

The rules match keywords, so a line can land in the wrong category with no warning. If you can open the workbook, read every line on its `T-12 (mapped)` tab (each has its category); otherwise work from the unmapped lines in the warnings. Then show the user one short table: line, amount, category now, your suggestion, and why in a few words. Suggest a category for every unmapped line, plus any other line whose category looks wrong for what its name says. If the name alone doesn't tell you, ask instead of picking. Say these are your suggestions, not the tool's, and ask which to apply.

For the lines the user approves:

1. Run `oyu --export-mapping "<folder>/mapping.csv"` (pick a new name if it exists). It writes the built-in rules as `type,match,category`.
2. Add one row per line the user approved: `line,<exact line label>,<category key>`. `line` rows win over everything. The category keys are: `gpr`, `loss_to_lease`, `vacancy`, `concessions`, `bad_debt`, `non_revenue_units`, `other_income`, `payroll`, `repairs`, `turnover`, `contract_services`, `utilities`, `marketing`, `general_admin`, `management_fee`, `taxes`, `insurance`, `one_time`, `below_line`.
3. Run step 3 again with `--mapping` and a new output name, and show which numbers changed, as printed.

Tell the user to keep the mapping file for the next deal from the same manager or software.

## 6. IC memo and deck

The user types price, loan terms and growth in the workbook's yellow cells and saves it in Excel first. Then run:

```
oyu-report "<workbook .xlsx>"
```

It writes a Word memo, a Markdown memo and a PowerPoint deck next to the workbook. Blank numbers come back as a dash: say which inputs they need. The thesis and market sections are for the deal team to write.

## Rules

- Quote numbers exactly as the tool printed them. No new totals, no rounding into new figures, no per-unit math the tool didn't print.
- If a number isn't in the output, say it isn't there.
- Never suggest a purchase price, cap rate, rent growth or loan term as if it came from the files.
- Files stay on this computer. Without the options in step 3 that the user asked for, the tool sends nothing anywhere.
