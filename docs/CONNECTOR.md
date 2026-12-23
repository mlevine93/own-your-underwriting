# Use it from Claude or ChatGPT (oyu-mcp)

`oyu-mcp` lets Claude or ChatGPT run Own Your Underwriting for you. You say "underwrite the deal in my Deals/Wrenfield folder" and you get the same workbook, flags and tie-outs as the web app. The AI picks the files and reads back what our rules produced. The math is never AI: every number in a result is the value our code computed, with the cells it came from.

It's an [MCP](https://modelcontextprotocol.io) server, built on the official MCP Python SDK (`mcp` 2.3, pinned).

## In simple English

- Claude Code, Cowork and Claude Desktop: install once, add the plugin (or the server), and ask Claude in plain words. Files stay on your computer.
- ChatGPT: it only talks to servers on the internet, so it needs a tunnel to your computer for now. Fine for testing with made-up files; the real ChatGPT version comes with the hosted app.
- Error flags (a number that didn't tie to the file's own total) always come first, and the AI is told to show them before anything else.

## Install

```bash
pip install -e ".[mcp]"     # from your copy of the code; adds the oyu-mcp command
```

## Tools

| Tool | What it does |
|---|---|
| `underwrite_deal` | Rent roll and/or T-12 file paths in (plus optional offering memo, A/R aging, tax bill, insurance quote, loan quote, a saved mapping CSV, an as-of date). Writes "<Property> underwriting.xlsx" next to the files, never over an existing file ("... (2).xlsx" instead). Returns a `deal_id`, errors first, then warnings, tie-outs, headline numbers and every metric, each with `text` (as shown in the app) and `basis` (how it was computed and from which cells) |
| `review_flags` | Every error and warning with its cell, every T-12 line with its category (`needs_check` marks the ones the rules weren't sure about), rent roll units with a status it couldn't read, and the category keys. The assistant suggests categories from this; nothing changes until you approve |
| `remap_lines` | The user's choices (T-12 line -> category, unit -> occupied / vacant / non_revenue). Reruns the deal, rewrites its workbook, and returns the headline numbers that changed, before and after |
| `save_mapping` | Saves the mapping in use (built-in rules plus the user's choices) as a CSV for the next deal from the same manager or software |
| `make_ic_memo` | IC memo (Word, Markdown) and deck (PowerPoint) from a workbook, after the user typed price, loan and growth in the yellow cells and saved it. Same as `oyu-report`. Blanks come back as a dash |
| `underwrite_attached` | ChatGPT mode only (`--http`): the same as `underwrite_deal` for files attached in the chat |

Deals live in the server's memory for the session (so `remap_lines` can rerun them). Nothing is stored anywhere else, and nothing is sent anywhere: the files are read where they are.

The AI options (`--om-ai`, `--docs-ai`) aren't exposed here. The assistant you're talking to can read an OM itself; our rules reader still does the numbers.

## Claude Code and Cowork: the plugin

There are two plugins:

- `plugin/own-your-underwriting/`: the one listed in Claude's plugin directory. One `underwrite-deal` skill that has Claude run the `oyu` and `oyu-report` commands (installing the package first, with the user's OK). No MCP server or hooks, because the directory accepts plugins that start a program on the user's computer only from Verified organizations.
- `plugin/own-your-underwriting-mcp/`: the server plus an `underwrite-deal` skill that tells Claude the order: errors first, quote numbers as returned, suggest T-12 categories, and remap only what you approve. Install it from this repo.

This repo is also a plugin marketplace with both:

```bash
claude plugin marketplace add /path/to/own-your-underwriting
claude plugin install own-your-underwriting-mcp@own-your-underwriting
```

Or try it for one session: `claude --plugin-dir plugin/own-your-underwriting-mcp`.

The MCP plugin starts `oyu-mcp`, so install the package first (above).

Without the plugin, add just the server: `claude mcp add own-your-underwriting -- oyu-mcp`.

## Claude Desktop

Settings > Developer > Edit config, then add:

```json
{ "mcpServers": { "own-your-underwriting": { "command": "oyu-mcp" } } }
```

Use the full path to `oyu-mcp` if Claude Desktop can't find it (`where oyu-mcp` on Windows, `which oyu-mcp` on Mac).

## ChatGPT (developer mode)

ChatGPT connects only to MCP servers at a web address (Streamable HTTP or SSE), not to programs on your computer.

```bash
oyu-mcp --http --out-dir ~/Deals/out --allow-dir ~/Deals
```

- Serves `http://127.0.0.1:8765/mcp`, on this computer only.
- `underwrite_attached` takes files attached in the chat. ChatGPT passes each as a download link (`openai/fileParams`); the server reads it into memory and never writes it to disk. Only the finished workbook is saved, to `--out-dir`.
- The path tools only read files under `--allow-dir` folders (and `--out-dir`). With no `--allow-dir`, only attached files work.

To reach it from ChatGPT you need a tunnel (ngrok, Cloudflare Tunnel or similar) and `--public-host <tunnel host>`. There is no sign-in on this server, so anyone with that address can run the tools: test with made-up files only (the samples), and stop the server when you're done. The real ChatGPT version is the hosted app with accounts (v2, below).

Not verified yet: a live ChatGPT session against this server. The file schema follows OpenAI's Apps SDK reference (all four fields, `download_url` and `file_id` required) and is checked in `tests/test_connector.py`.

## What's next (v2, hosted)

The same tools served from the hosted app, with sign-in and plan limits, so they work in claude.ai chat and ChatGPT with no install. Needs: the hosted app live, sign-in (OAuth), and for file attachments in claude.ai a directory listing with approved file hosts. Those are public steps and wait for the legal gates.

## Tests

`tests/test_connector.py`: Larkspur Flats and the Wrenfield Commons package through the real MCP client (in-process, and once over stdio the way Claude Code starts it), a tie-out miss listed as an error first, never overwriting a workbook, remap + saved mapping on the next deal, the IC memo, folder limits in `--http` mode, and the ChatGPT file schema and in-memory download.
