# Hosted version (v0.3): how it works and how to run it

Status: built and tested privately. Not deployed. Stripe runs in **test mode only**: the app refuses to start with a live key until Gate 4 is approved.

## In plain English

- Same tool as the self-host app, plus accounts, plans, limits and billing.
- Sign-up asks for name, email, company and role. Log-in is a one-time link by email, so there are no passwords to store or leak.
- Free: 3 deals a month. Pro: unlimited, plus a saved mapping. Team: unlimited, 5 seats, one shared mapping.
- A "deal" is one set of files. Reviewing, rechecking, re-mapping and downloading the same files again (within 6 hours) counts once. A file the tool can't read doesn't count.
- Uploaded files and the workbook are never stored: not on disk, not in the database, not in logs.
- Uploads are held in memory while they're processed, even large ones (the web framework's default would write anything over 1 MB to a temp file; `oyu/web.py` turns that off). Each file can be up to 15 MB (`OYU_MAX_UPLOAD_MB`); anything bigger gets a plain "too large" error before it's read. `tests/test_uploads.py` checks this.

## What's stored, and what isn't

| Stored | Never stored |
|---|---|
| Name, email, company, role, how they heard about us | Uploaded files, the output workbook |
| Team, plan, Stripe customer and subscription ids | File names |
| Deals run per team per month (a count) | Property names, tenants, unit numbers |
| Saved mapping, Pro and Team only: line-item label and category | Dollar amounts |
| Anonymous stats: day, event, plan, file type, row counts, lines mapped vs flagged, error and warning counts | Error messages (errors are logged by type only, since a message can quote a cell) |

Anonymous stats carry no user, team or timestamp (day only). `tests/test_hosted.py` checks that the database holds no property name, file name, line label (on Free) or dollar amount after a run.

Access logs are off (`--no-access-log`) because a request line can carry a one-time log-in link.

## Run it on your computer

```
pip install -e ".[dev,hosted]"
OYU_SIGNUPS_OPEN=1 uvicorn oyu.hosted.app:app --reload
```

Open http://127.0.0.1:8000, sign up, and the log-in link prints in the terminal (the `console` mail backend, local only). Data goes in `oyu-hosted-dev.db` (SQLite) in the folder you ran it from.

Admin commands (same env vars as the app):

```
oyu-admin waitlist                  # who's waiting
oyu-admin approve a@firm.com        # let them in and email a log-in link
oyu-admin set-plan a@firm.com pro   # comp a plan, e.g. for beta testers
oyu-admin stats                     # anonymous usage counts
```

## Settings (environment variables)

| Variable | What it does | Default |
|---|---|---|
| `OYU_APP` | Which app the Docker image runs: `oyu.web:app` (self-host) or `oyu.hosted.app:app` | `oyu.web:app` |
| `DATABASE_URL` or `OYU_DATABASE_URL` | Postgres on Railway; SQLite locally | `sqlite:///./oyu-hosted-dev.db` |
| `OYU_SECRET_KEY` | Signs log-in links and sessions. 32+ random characters in production | random per start (dev) |
| `OYU_BASE_URL` | Public URL, used in log-in links and Stripe redirects | `http://127.0.0.1:8000` |
| `OYU_PRODUCTION` | `1` turns on the production safety checks below | off |
| `OYU_SIGNUPS_OPEN` | `1` lets anyone in; otherwise sign-ups join the waitlist | off |
| `OYU_ALLOWLIST` | Comma-separated emails that skip the waitlist | none |
| `OYU_MAIL_BACKEND` | `console` (local), `resend` (production) | `console` |
| `OYU_MAIL_FROM`, `RESEND_API_KEY` | Sender address and key for Resend | none |
| `STRIPE_SECRET_KEY` | Must start with `sk_test_` until Gate 4 | none (billing off) |
| `STRIPE_WEBHOOK_SECRET` | From the Stripe webhook endpoint (`whsec_...`) | none |
| `STRIPE_PRICE_PRO`, `STRIPE_PRICE_TEAM` | Stripe price ids for the monthly plans | none |
| `OYU_FREE_RUNS_PER_MONTH` | Free tier limit | `3` |

With `OYU_PRODUCTION=1` the app refuses to start without a strong secret, an https base URL, Postgres and real email.

## Billing (Stripe, test mode)

- Upgrade buttons open Stripe Checkout. The customer portal handles card changes, plan changes and cancelling.
- The webhook (`POST /billing/webhook`) is the only thing that changes a plan. It checks Stripe's signature and ignores repeats. Events used: `checkout.session.completed`, `customer.subscription.created`, `.updated`, `.deleted`.
- Past-due keeps access while Stripe retries the card. Cancelled or unpaid drops the team to Free.

Setup in the Stripe dashboard (test mode):
1. Products: "Pro" with a $29/month price, "Team" with a $99/month price. Copy the two price ids.
2. Developers, API keys: copy the test secret key.
3. Developers, Webhooks: add an endpoint at `<OYU_BASE_URL>/billing/webhook` with the four events above. Copy its signing secret.
4. Settings, Billing, Customer portal: turn it on and allow cancelling and switching between the two prices.

For local testing, the Stripe CLI can forward events: `stripe listen --forward-to 127.0.0.1:8000/billing/webhook`.

## Deploying (waits for Gate 4)

Railway, one service from this repo's Dockerfile, plus a Railway Postgres database. Set `OYU_APP=oyu.hosted.app:app`, `OYU_PRODUCTION=1` and the variables above. Health check: `/health`. Nothing here has been deployed, and the domain isn't pointed.

## Known limits (v0.3 first cut)

- Tables are created on start-up. Before real users, add migrations (Alembic) so schema changes don't need a manual step.
- An existing account can't be moved into a team by invite yet; the person signs up fresh from the invite.
- Abuse limits: at most one log-in email a minute and 5 an hour per address (extra requests are dropped silently, so the page never reveals whether an account exists), and 30 sign-up or log-in posts an hour per IP address (then a plain 429). Constants are at the top of `oyu/hosted/app.py`. They're in memory, so they reset on restart. Fine for one server.
- The per-IP limit needs the visitor's real IP. The Docker image runs uvicorn with `--proxy-headers`, but uvicorn only trusts `X-Forwarded-For` from addresses in `FORWARDED_ALLOW_IPS` (default `127.0.0.1,::1`, uvicorn 0.54). On Railway, set `FORWARDED_ALLOW_IPS=*` (safe only because the app is reachable solely through Railway's proxy), or every visitor shares the proxy's IP and one busy minute locks out everyone. Check this at Gate 4.
- Privacy policy and terms are parked with the rest of the legal work and are required before launch.
