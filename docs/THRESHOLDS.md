# Warning thresholds

Every number that decides when a check warns lives in `oyu/thresholds.py`, and every one is one of two kinds:

- **source**: a published lender rule, cited by document and section.
- **default**: our own starting point. No published norm says "warn at this number", so we say so in the
  workbook (Sources tab, Reconciliation footnote) and let you change it.

Thresholds only decide when a flag shows. They never change a number in the workbook.

## Change them

- Command line: `oyu --export-thresholds my-thresholds.csv`, edit the `value` column, then
  `oyu rent-roll.xlsx t12.xlsx --thresholds my-thresholds.csv`.
- Web app: "download ours" next to "Your thresholds file", edit, upload it with your files.
- Values can be written as `0.04` or `4%`. A blank value (or `off`) turns off a check that can be turned off.
- When you change any, the Flags tab says which ones, and the Sources tab marks them "default (yours)".

## The list

| Key | Default | Basis | What it does |
|---|---|---|---|
| `recon_gpr_tolerance` | 5% | default | GPR check: rent roll market rent vs T-12 gross potential rent may differ by this share before it warns. |
| `recon_vacancy_tolerance_pts` | 5 pts | default | Vacancy check: rent roll vacant units vs T-12 last-month vacancy loss, in points of GPR. |
| `recon_non_revenue_tolerance_pts` | 3 pts | default | Non-revenue check: model/down/employee units on the rent roll vs the T-12 line, in points of GPR. |
| `recon_net_rent_tolerance` | 5% | default | Net rent check: rent roll in-place rent vs T-12 last-month net rental income. |
| `recon_big_gap_multiple` | 3x | default | A reconciliation gap this many times its tolerance is an error, not a warning. |
| `recon_close_share` | 80% | default | A check that passes but uses more than this share of its tolerance shows as CLOSE. |
| `agency_min_vacancy_collection_loss` | 5% | source | Info flag when the T-12's vacancy plus bad debt (collection loss) is under this share of GPR: an agency lender will underwrite at least this much. |
| `agency_min_physical_occupancy` | 85% | source | Info flag when rent roll physical occupancy is under this share: below the Fannie Mae minimum for a DUS loan. |
| `t12_bad_debt_warn_share` | off | default | Warn when bad debt is more than this share of GPR (T-12 and T-3 each). Off unless you set it. |
| `t12_t3_swing_share` | 50% | default | Warn when a line's last 3 months x 4 differs from its 12-month pace by more than this share (and the floor below). |
| `t12_t3_swing_floor_dollars` | $1,000 | default | ...and by more than this many dollars (or the share of income below, whichever is larger). |
| `t12_t3_swing_floor_income_share` | 1% | default | ...and by more than this share of total income (or the dollar floor above, whichever is larger). |
| `t12_odd_month_share` | 20% | default | Warn when a line is the same amount every month but one or two, and an odd month differs from that amount by more than this share (and the dollar floor above). |
| `om_tax_reassess_share` | 10% | default | Warn when an OM that prices a sale projects Year 1 taxes less than this share above the T-12's taxes. |
| `rr_rent_high_multiple` | 2x | default | Warn when an occupied unit's in-place rent is more than this multiple of its market rent. |
| `rr_rent_low_multiple` | 0.5x | default | Warn when an occupied unit's in-place rent is less than this multiple of its market rent. |
| `rr_concession_rent_share` | 50% | default | Warn when a unit's monthly concession is more than this share of its rent. |
| `rr_max_lease_months` | 36 months | default | Warn when a lease runs longer than this many months. |
| `rr_oldest_lease_year` | 1980 | default | Warn when a lease date is before this year. |
| `rr_future_lease_years` | 10 years | default | Warn when a lease date is more than this many years after the as-of date. |

## Sources

- Freddie Mac Multifamily Seller/Servicer Guide, Chapter 17, Section 17.2(k) "Vacancy/collection loss":
  "The vacancy and collection loss rate used in underwriting may not be less than 5 percent."
  <https://mf.freddiemac.com/docs/chapters/mf_guide_ch_17.pdf>
- Fannie Mae Multifamily Selling and Servicing Guide, Part II, Chapter 1, Section 107.01 "Residential Occupancy":
  85% physical occupancy and 70% economic occupancy on the Commitment Date and for the 3 months before.
  <https://mfguide.fanniemae.com/node/3041>. We check physical occupancy only. Fannie counts only residents who
  have moved in and started paying (107.02), so its number can only be lower than ours. We don't check the 70%
  economic occupancy line because we haven't confirmed how the Guide defines it.

Both are info notes, not warnings: they don't mean the file is wrong, they tell you what a lender will do with it.
Lender guides change; check the current version before relying on either.

## Why bad debt has no default line

We found no published benchmark for "too much" bad debt. Any number we picked would be invented, so the check is
off until you set `t12_bad_debt_warn_share`. The Operating Statement shows bad debt as % of GPR for the T-12 and
the T-3 side by side, so a rising trend is visible either way.

## Not thresholds (fixed definitions)

These define a term rather than decide when to warn, so they aren't in the file:

- Tie-outs allow $1.00 for rounding (rent roll printed totals, T-12 Total Income / Total Operating Expenses / NOI).
- A move-in more than 31 days before the lease start is a renewal (`rentroll.RENEWAL_GAP_DAYS`).
- "Recent leases" means the last 90 days (`rentroll.RECENT_DAYS`; it's in metric names, so changing it would rename Model Link keys).
- An operating statement needs at least 3 month columns (`t12.MIN_MONTHS`).
