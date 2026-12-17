# Saved deals and the pipeline (opt-in workspace)

Off by default. With no workspace folder the app works exactly as before: files are read in memory and nothing is saved.

## Turn it on (self-host and the desktop app only)

- Desktop app, no command line: click "Save deals on this computer" at the top of the page, check the folder
  (it suggests Documents\Own Your Underwriting Deals) and press "Turn on saved deals". The app remembers the folder
  for the next launch, in a small settings file (%APPDATA%\Own Your Underwriting\settings.json on Windows,
  ~/.config/own-your-underwriting/settings.json elsewhere) that holds the folder path and nothing else.
  "Turn saved deals off" at the bottom of the deals page switches it off; the deals stay in the folder.
  If the remembered folder is gone (an unplugged drive), the app starts with saved deals off rather than making a new one.
- Desktop app from a command line: `oyu-app --workspace "C:\Users\you\Documents\OYU Deals"` (this run only)
- Web app: `OYU_WORKSPACE=~/oyu-deals uvicorn oyu.web:app`
- Command line: `oyu-deals --workspace ~/oyu-deals list` (or set `OYU_WORKSPACE`)

The hosted app never turns this on.

To share saved deals with your team (roles, comments, history, sign-in), see docs/TEAMS.md.

## What it does

- "Save to my deals" after a review saves the workbook those files make as a Screening deal.
- "Your deals" (`/deals`) lists every deal by stage: Screening, Underwriting, LOI sent, Under contract, Closed, Passed.
  Change a deal's stage, keep notes, save a new version of a deal's workbook, download any version, export the pipeline as CSV, delete.
- Compare: tick 2 to 4 deals and press "Compare". One row per line (units, occupancy, price, NOI, cap rates, loan,
  LTV, debt yield, hold, IRRs, cash-on-cash, exit cap, equity, breakeven), one column per deal's latest version, each
  number with its cell. Download it as a CSV, or `oyu-deals compare ID ID`.
- Each row shows the headline numbers from that deal's saved workbook: units, occupancy, price, price per unit, underwritten NOI,
  going-in cap rate, levered IRR, equity multiple, DSCR, flags. They are read from the Deal Summary tab by row label (the same way the IC memo reads them), and each keeps its cell: hover a number to see it.
- The roll-up adds up the Units and Price lines of active deals (Screening to Under contract). A deal with a blank line is counted as "no price yet", never as $0.

## What is saved, and where

Everything is in the workspace folder on your computer:

    deals.json              deals, stages, notes, and each version's headline numbers with their cells
    deals/<id>/v1.xlsx      the workbook you saved, one file per version
    activity.jsonl          history: who saved, moved, renamed, commented on or deleted which deal, and when (no numbers)

Only the finished workbook is kept. Your rent roll, T-12 and OM are still read in memory and never written to disk.
Delete removes the deal's entry and its folder for real; there is no trash.

## Rules the code keeps

- No number is typed or guessed: every saved number is the saved value of a Deal Summary cell, and the cell is stored next to it.
- A workbook without saved results (written by a program that doesn't calculate) is refused, so blanks are never kept in place of numbers. `oyu-deals add` recalculates it in LibreOffice first when LibreOffice is installed; the web app doesn't.
- The on/off switch exists only in the desktop app (`oyu-app` sets `OYU_DESKTOP=1`). `uvicorn oyu.web:app` and the hosted app never show it.
- Every request that changes a deal or the switch must carry the app's `X-OYU-Deals` header, so a form on another website can't add, change or delete deals on your computer.

## Before this goes on the hosted app

The hosted app and the public site say files are never stored. Saving deals there would change that promise, so it needs Mack's go, plus:

- Site copy: "Files never stored" becomes "Private mode never stores your files. Workspace saves only the deals you choose."
- docs/HOSTED.md and the hosted tests that check the database holds no dollars or property names (they stay for private mode, with a workspace version added).
- Privacy policy and terms drafts: a data-retention and deletion section (lawyer).
- Server-side storage, per-team access checks and encryption at rest, which this self-host version doesn't need.

Tested in `tests/test_deals.py`.
