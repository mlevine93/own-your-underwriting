# Own Your Underwriting for Claude

Underwrite a multifamily deal from its rent roll and T-12, plus the offering memo, A/R aging, tax bill, insurance or loan quote if you have them. Claude picks the files, runs Own Your Underwriting's open-source `oyu` command on your computer, and reads back the results. The numbers come from the tool's rules-based parser, never from AI: every number traces to the cell it came from, and anything that doesn't tie to the file's own totals is flagged as an error.

## What you get

- A live Excel model written next to your files (never over an existing file), with formulas back to the source data and a Sources tab.
- Errors first, then warnings.
- Help moving T-12 lines to the right category, saved as a mapping file you reuse on the next deal from the same property manager.
- An IC memo (Word and Markdown) and a deck (PowerPoint) from the workbook once you fill in price, loan terms and growth.

## Where it works

Claude Code and Cowork, where Claude can run commands on your computer.

## Install

In Claude Code:

```
/plugin install own-your-underwriting --marketplace mlevine93/own-your-underwriting
```

Then install the tool once yourself (Python 3.11 or newer). This pins one exact commit of the open-source code, so you get the version that was reviewed and nothing newer:

```
pip install "own-your-underwriting @ git+https://github.com/mlevine93/own-your-underwriting@136d11852fa8492f68f45bb30c6e02dae65d5743"
```

Check it worked with `oyu --help`. The plugin never installs anything itself. If the command is missing, Claude points you back here.

## What it runs and sends

- The plugin is one skill, `underwrite-deal`. It has no hooks, no scripts and no MCP server. It tells Claude which commands to run.
- The install above, which you run yourself, downloads that exact commit from GitHub and its dependencies from PyPI.
- `oyu` and `oyu-report` run on your computer. They read the files you name and write the workbook, memo and deck next to them. Your files aren't uploaded to Own Your Underwriting.
- Claude sees what the commands print (numbers, flags and the file paths), like any other command it runs for you.
- Only if you ask for them: `--om-ai` and `--docs-ai` send the PDF to Anthropic's API with your own key, and the `--market-*` options send an address or county code to U.S. government data services (Census, BLS, HUD, FRED). The skill tells Claude to say so before using them.

## Privacy

Your files stay on your computer and we keep nothing. Full policy: [PRIVACY.md](https://github.com/mlevine93/own-your-underwriting/blob/main/plugin/own-your-underwriting/PRIVACY.md).

## Source and license

Open source under AGPL-3.0: https://github.com/mlevine93/own-your-underwriting. See LICENSE.
