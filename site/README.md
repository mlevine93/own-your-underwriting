# Landing page: ownyourunderwriting.com

A static page plus one serverless function for the waitlist. Deployed on Vercel with this folder as the project root.

- `index.html`, `styles.css`, `waitlist.js`: the page. Same design system as ownyouremail.io/welcome; only the accent color and the mark differ.
- `shots/`: screenshots of the real web app (retaken Dec 11, 2026) run on the synthetic Larkspur Flats sample. For the flag example, one T-12 line ("Parking Income") was renamed "Kiosk Revenue".
- `api/waitlist.js`: `POST /api/waitlist`. Stores name, email, company and role (plus the date) as one JSON file per email in a **private** Vercel Blob store. Nothing else: no IP, no user agent, and the body is never logged. Free on Vercel's Hobby plan (you're never billed there; Blob pauses if the monthly allowance runs out).
- `scripts/export-waitlist.mjs`: download the list as CSV (`BLOB_READ_WRITE_TOKEN=... npm run export-waitlist > waitlist.csv`). Don't commit the CSV.
- `try/`: the "try it in your browser" page (`/try/`). It runs the real parser (`../oyu`) in the visitor's browser with [Pyodide](https://pyodide.org) (Python compiled to WebAssembly), in a background thread (`worker.js`). Files are read from the visitor's disk into the tab's memory and never sent anywhere; every file the page loads comes from this site. `npm run build` (Vercel runs it on deploy) writes `try/vendor/`: Pyodide from the pinned npm package, our parser + openpyxl as `oyu-core.zip`, pdfminer.six as `oyu-pdf.zip` (wheels downloaded from PyPI at pinned versions, SHA-256 checked), and the Larkspur Flats sample. The build needs the whole repo, not just this folder. `vercel.json` allows `'wasm-unsafe-eval'` in the script policy, which WebAssembly needs; nothing else was loosened.
- The "try it" results show an early-access prompt (email only). It posts `{source: "try", email}` to `/api/waitlist`, stored as `waitlist/<hash>-try.json` so it never overwrites a full home-page sign-up; `export-waitlist` merges the two by email (`source` column).
- `npm test` runs the waitlist validation tests and, after `npm run build`, runs the parser under Pyodide against `samples/expected.json`.
- `node scripts/e2e-try.mjs` (after a build; needs Playwright) opens `/try/` in Chromium under the `vercel.json` headers and checks: sample numbers, a PDF pair, the workbook download, no request leaving the site, nothing POSTed, no CSP violations. `SHOTS=dir` also saves screenshots.

## Preview mode (until Gate 4)

The page is hidden from search engines three ways. Remove all three at launch:

1. `<meta name="robots" content="noindex, nofollow">` in `index.html`
2. the `X-Robots-Tag` header in `vercel.json`
3. `Disallow: /` in `robots.txt`

The Vercel project also has Vercel Authentication turned on for every deployment, so only people logged into the Vercel team (or holding a share link) can open it. ownyourunderwriting.com is **not** pointed at it yet.

## Before launch

- Prices are marked "Proposed pricing, not final". Update them and the tag once pricing is approved.
- The GitHub links go to a private repo until it's made public.
- Mack reviews the "Why I built it" text.
