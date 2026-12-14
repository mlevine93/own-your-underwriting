# Landing page: ownyourunderwriting.com

A static page plus one serverless function for the waitlist. Deployed on Vercel with this folder as the project root.

- `index.html`, `styles.css`, `waitlist.js`: the page. Same design system as ownyouremail.io/welcome; only the accent color and the mark differ.
- `shots/`: screenshots of the real web app (retaken Dec 11, 2026) run on the synthetic Larkspur Flats sample. For the flag example, one T-12 line ("Parking Income") was renamed "Kiosk Revenue".
- `api/waitlist.js`: `POST /api/waitlist`. Stores name, email, company and role (plus the date) as one JSON file per email in a **private** Vercel Blob store. Nothing else: no IP, no user agent, and the body is never logged. Free on Vercel's Hobby plan (you're never billed there; Blob pauses if the monthly allowance runs out).
- `scripts/export-waitlist.mjs`: download the list as CSV (`BLOB_READ_WRITE_TOKEN=... npm run export-waitlist > waitlist.csv`). Don't commit the CSV.
- `npm test` runs the waitlist validation tests.

## Preview mode (ended at launch)

Before launch the page was hidden from search engines three ways. All three were removed in the launch-day PR:

1. `<meta name="robots" content="noindex, nofollow">` in `index.html`
2. the `X-Robots-Tag` header in `vercel.json`
3. `Disallow: /` in `robots.txt`

The Vercel project also has Vercel Authentication turned on for every deployment, so only people logged into the Vercel team (or holding a share link) can open it. ownyourunderwriting.com is **not** pointed at it yet.

## Before launch

- Prices are marked "Proposed pricing, not final". Update them and the tag once pricing is approved.
- The GitHub links go to a private repo until it's made public.
- Mack reviews the "Why I built it" text.
