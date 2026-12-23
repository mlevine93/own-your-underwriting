# Own Your Underwriting for Claude (MCP server version)

Underwrite a multifamily deal from its rent roll and T-12 (plus the offering memo, A/R aging, tax bill, insurance or loan quote if you have them). Claude picks the files and reads back the results. The numbers come from Own Your Underwriting's rules-based parser, never from AI: every number traces to the cell it came from, and anything that doesn't tie to the file's own totals is flagged as an error.

## What you get

- A live Excel model written next to your files (never over an existing file), with formulas back to the source data and a Sources tab.
- Errors first, then warnings, each with its cell.
- Suggested categories for T-12 lines that weren't recognized or look misfiled. Nothing changes until you approve it.
- Help fixing unit statuses, and saving that mapping for the next deal from the same property manager.
- An IC memo and deck from the workbook once you fill in price, loan terms and growth.

## Install

In Claude Code:

```
/plugin install own-your-underwriting-mcp --marketplace mlevine93/own-your-underwriting
```

This plugin runs a local MCP server, `oyu-mcp`, on your own computer. Install it first (Python 3.11 or newer):

```
pip install "own-your-underwriting[mcp] @ git+https://github.com/mlevine93/own-your-underwriting"
```

(It isn't on PyPI yet, so this installs straight from GitHub.) Then add this plugin in Claude. The skill `underwrite-deal` tells Claude how to use the tools.

## What it runs and sends

- It runs `oyu-mcp` on your computer. Files are read from the paths you give and the workbook is written next to them.
- Nothing is sent anywhere by the tool. Your files are not uploaded to Own Your Underwriting. Claude sees the results the tool returns (numbers, flags and cell references), as with any connector.

## Source and license

Open source under AGPL-3.0: https://github.com/mlevine93/own-your-underwriting. See LICENSE.
