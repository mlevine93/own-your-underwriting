# Roadmap

## v0.1 (now)
- Rent roll and T-12 from Excel or CSV
- Standard chart of accounts with editable keyword rules
- Tie-outs, flags, and a Sources tab for every number
- CLI, one-page web app, Docker

## v0.2: real-file hardening (private beta)
- Done on synthetic files (Dec 2026): export-shape handling, multi-line charges, rent roll vs T-12 reconciliation, review screen, mapping files
- Run 10+ real (permissioned) rent rolls and T-12s from beta users; add a test fixture for every format that breaks (synthetic copy, never the real file)
- Yardi, RealPage, Entrata and AppFolio export presets
- Multi-line charge rent rolls (one unit, several charge rows)
- A review screen to fix flagged mappings and re-export

## v0.3: hosted version
- Built privately (Dec 2026), not deployed: sign-up (name, email, company, role) with email log-in links, waitlist, Free/Pro/Team limits, Stripe billing in test mode, saved mapping per team, anonymous usage stats, account deletion. See docs/HOSTED.md
- Before launch (Gate 4): Railway + Postgres, Resend email, Stripe live keys, privacy policy and terms, migrations

## Later
- Scanned PDFs (OCR): in (Dec 2026, local Tesseract, docs/SCANNED.md). The Windows app ships Tesseract (Dec 2026). Next: try real scans from beta testers. Text PDFs are in (Dec 2026)
- Map into a user's own Excel template
- Rent roll vs T-12 reconciliation by month
- Opt-in, anonymized benchmarks (needs legal review first)
