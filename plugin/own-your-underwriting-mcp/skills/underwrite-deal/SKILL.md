---
name: underwrite-deal
description: Underwrite a multifamily deal with Own Your Underwriting from a rent roll and T-12 (plus optional OM, A/R aging, tax bill, insurance or loan quote). Use when the user asks to underwrite, clean up, standardize or check a rent roll, T-12, operating statement or deal package, or wants an IC memo or deck from the model.
---

# Underwrite a deal with Own Your Underwriting

The `own-your-underwriting` MCP server runs our rules-based tool on the user's own computer. You pick the files and read back what the tool produced. The math is never AI: you don't compute, estimate or fill in numbers.

## Steps

1. Find the files. Ask for (or find in the folder the user named) the rent roll and the T-12. Also pick up, if they are there: the offering memo (OM), A/R aging, tax bill, insurance quote, loan quote. Use full paths.
2. Call `underwrite_deal` with those paths. It writes "<Property> underwriting.xlsx" next to the files (never over an existing file) and returns a `deal_id`.
3. Report in this order:
   - Errors first, every one, with its cell. An error means a number didn't tie to the file's own printed total, so say the affected numbers can't be trusted yet.
   - Warnings, as a short list with cells. Don't explain them away.
   - The headline numbers (`headline`), each as the tool's `text` with its `basis`.
   - The workbook path.
4. When there's a T-12, call `review_flags` and read every line in `t12_lines`, not just the ones marked `needs_check`. The rules match keywords, so a line can land in the wrong category with no warning. Then show the user one short table: line, amount (`text`), cell, category now, your suggestion, and why in a few words.
   - Suggest a category from `categories` for every line that isn't mapped.
   - Add any other line whose category looks wrong for what its name says.
   - Leave out lines that look right. If the name alone doesn't tell you, say so and ask instead of picking.
   - Say these are your suggestions, not the tool's, and ask which to apply (all, some or none).
5. Call `remap_lines` only with the lines and unit statuses the user approved, then show `changed` (before and after, as returned).
6. Offer `save_mapping` so the next deal from the same manager or software maps the same way (pass it back as `mapping_csv`).
7. For an IC memo and deck: the user types price, loan terms and growth in the workbook's yellow cells and saves it in Excel first. Then call `make_ic_memo` with the workbook path. Blank numbers come back as a dash: say which inputs they need. The thesis and market sections are for the deal team to write.

## Rules

- Quote numbers exactly as returned (`text`), with their cell or basis. No new totals, no rounding into new figures, no per-unit math the tool didn't return.
- If a number isn't in a result, say it isn't there.
- Never suggest a purchase price, cap rate, rent growth or loan term as if it came from the files.
- Files stay on this computer. The tool sends nothing anywhere.

## If the tools are missing

The server is the `oyu-mcp` command from the Own Your Underwriting Python package. Ask the user to install it once with `pip install "own-your-underwriting[mcp]"` (or from their copy of the code: `pip install -e ".[mcp]"`), then restart Claude.
