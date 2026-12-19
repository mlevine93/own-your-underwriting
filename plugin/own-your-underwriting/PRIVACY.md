# Privacy policy: Own Your Underwriting plugin for Claude

Last updated: December 17, 2026

This covers the Own Your Underwriting plugin for Claude and the open-source `oyu` and `oyu-report` commands it runs. In short: your files stay on your computer, we keep nothing, and nothing is sent anywhere unless you turn on one of the two optional features below.

## What the plugin reads

- The files you point Claude at: rent rolls, T-12 operating statements, offering memos, A/R aging reports, tax bills, insurance quotes, loan quotes and mapping files. These can contain personal data, such as resident names, unit numbers and balances.
- It reads them on your own computer. They are not uploaded to Own Your Underwriting.

## What it writes

- An Excel workbook, and if you ask for them, an IC memo (Word and Markdown), a deck (PowerPoint) and a mapping file. They're saved next to your files or in the folder you choose. It never writes over an existing file.
- If you use the optional market data feature, the public data it downloads is cached on your computer (by default in `~/.cache/oyu/market`) so the next run doesn't download it again. You can turn that off with `--market-no-cache`.

## What we keep

Nothing. Own Your Underwriting runs no server for this plugin, has no accounts, sends no analytics and collects no usage data.

## What leaves your computer

By default, nothing goes to Own Your Underwriting or to anyone else. Two optional features send data only when you, or Claude at your request, turn them on:

- **AI document reader** (`--om-ai`, `--docs-ai`): sends the offering memo, tax bill, insurance quote or loan quote PDF to Anthropic's API with your own Anthropic API key. Anthropic's own terms and privacy policy apply to that request.
- **Public market data** (`--market-address`, `--market-county`): sends the property address to the U.S. Census geocoder to find its county and tract. Only county and tract codes go to the other public sources: U.S. Census, Bureau of Labor Statistics, HUD and the Federal Reserve Bank of St. Louis (FRED). With `--market-county`, no address leaves your computer.

## Installing

Installing the tool downloads the open-source package and its dependencies from GitHub and PyPI. Those sites' own privacy policies apply to the download.

## Claude

Claude sees what the commands print, such as numbers, warnings and file paths, like any other command it runs for you. Anthropic's terms and privacy policy cover how Claude handles your conversation.

## Children

The plugin is a professional tool for real estate underwriting and isn't meant for anyone under 18.

## Changes and contact

If this policy changes, the new version will be posted here with a new date. Questions: open an issue at https://github.com/mlevine93/own-your-underwriting/issues.
