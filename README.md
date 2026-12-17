# The McKinley — Asset Management Dashboard

Investor-update dashboard (same build as the Linear and iLuminate dashboards), fed by the property's
OneDrive data-warehouse folder.

## Updating the data

1. Drop new exports into the OneDrive folder (`04 - 15-MF Data Warehouse/McKinley`), keeping a
   date in each file name (e.g. `Rent Roll (Charge Code)_2026.10.31.xlsx`, `McKinley T12_2026.10.xlsx`).
2. Double-click **`refresh.bat`**. It rebuilds `site/data.js`, commits it, and pushes to GitHub;
   Cloudflare Pages redeploys in about a minute.
   - `refresh.bat -NoPush` rebuilds without publishing (open `site/index.html` via a local server to preview).
3. Anything that needs a look (unmapped GL accounts, missing market rents, etc.) is printed by the
   script and listed under **Data notes** at the bottom of the dashboard.

| Dashboard section | Folder | What to drop in |
|---|---|---|
| Operating Performance, NOI, concessions, Pro Forma (Regent) | `02 - Property Financials/02 - Regent Financials/Operating Statement` | Entrata *Income Statement*, 12 trailing months, expanded by month, GL numbers shown, with a `Tags` column (`<Property> T12_YYYY.MM.xlsx`) |
| Occupancy, unit mix, loss to lease, trade-outs, retention | `02 - Property Financials/02 - Regent Financials/Rent Roll` | Entrata *Rent Roll (Charge Code)*, one per month-end — every file is used for trends |
| Delinquency, receivables (Overview) | `02 - Property Financials/02 - Regent Financials/Aged Receivables` | Entrata *Resident Aged Receivables*, weekly — current and former residents' balances by age |
| Budget Variance (Operating Performance); NOI vs. budget on the portfolio | `02 - Property Financials/04 - Budget` | `<Property> Budget <year> (Tagged).xlsx` — every line categorized by the GL Master Map (`Portfolio_Dashboard/scripts/budget.py`) |
| 6-week occupancy projection (Leasing & Occupancy) | `01 - Leasing/03 - Availability` | Entrata *Availability* report (Unit Status, Move-Out, Scheduled Move-In); the newest one is used when it is as recent as the latest rent roll, otherwise the rent roll |
| Floor Plans table — acquisition rent columns | `02 - Property Financials/02 - Regent Financials/ACQ Rents` | Workbook with a `Unit Code` / `Acq UW Rent` header row, one row per floor plan (codes match Entrata's) |
| Lease trade-outs (Leasing tab, Overview T30 tiles) | `02 - Property Financials/02 - Regent Financials/Trade-Outs` | Entrata *Lease Trade-out* report (year to date) — prior vs. current lease rent per lease |
| Resident retention (Leasing tab) | `02 - Property Financials/02 - Regent Financials/Retention` | Entrata *Resident Retention* report (year to date) — expirations by month and how they resolved |
| Leasing funnel, lead sources | `01 - Leasing/02 - Leasing Funnel Activity Log` | Entrata *Lead Source Attribution*; one export per calendar month gives a monthly funnel |
| Marketing Spend (Leasing tab) | `01 - Leasing/01 - ILS Subscription Costs` | Entrata *GL Details* for Internet Advertising (5512-000) — one file for the year or one per month (all files are read; duplicate lines are skipped). Apartments.com and Apartment List are shown at their monthly subscription: each month's flat invoice (partial-month proration lines left out; a new tier's first invoice is shown at the tier rate). Google Ads / Meta at what was charged. Accrual and reclass JEs are ignored; other vendors (SightMap, Kelsey AI, website) are left out and listed under Data notes |
| Market Comparables | `03 - Market Data/01 - Lease Comps/Hello Data` | HelloData *unit details* CSV |
| Pro Forma (seller columns) | `02 - Property Financials/01 - Seller Financials` | `*_Historical_Financials.xlsx` (Summary + Mapping template) |
| Pro Forma (competitor columns) | `02 - Property Financials/03 - Competitor Financials` | either a competitor `*_Historical_Financials.xlsx` (seller template — latest period shown) or a raw T12 export with a `Tags` column (e.g. `Seven Oaks Operating Statement --- T12 (Jul2026).xlsx`). Add the unit count under `competitors` in `config.json`, and a tab named after the competitor in the GL Crosswalk workbook to line its GLs up with Regent's |

The newest file (by the date in its name) wins for every folder except Rent Roll.

The full list of sources, cadence, history on file and open data questions is in `Portfolio_Dashboard/DATA_SOURCES.md`. Every refresh also flags any input older than its cadence (*Stale input* in the build output and the Data notes).

## Files

- `config.json` — property name, people, SOP targets, the Overview commentary callout, the data folder path and prior lease rents missing from the Trade-out report (`tradeOutOverrides`, e.g. a pre-takeover lease).
- **Tags column in the T12** — the Pro Forma groups each Regent GL row by the underwriting category in the T12's
  `Tags` column (same category names as the seller workbook's Mapping tab). Use `Excluded` or `Interest Expense`
  for rows that stay out of NOI and cash flow; amortization (8200-xxxx) is always excluded.
- **OneDrive `02 - Property Financials/Mapping/`** (folder set by `mappingFolder` in `config.json`):
  - `McKinley GL Crosswalk.xlsx` — **edit this.** Maps every seller GL to its Regent (Entrata) GL so the Pro Forma
    detail shows one row per Regent account with the seller's matching account(s) on the same row. Regent GL and
    Match have dropdowns; blank Regent GL = seller-only. The build warns if a mapped pair's tags differ or a seller
    GL is missing.
  - `McKinley Mapping Review.xlsx` — **don't edit; rebuilt on every refresh.** By-Regent-GL detail with tags and
    dollars for every column, a category tie-out, and the data notes.
- Categories — every GL takes its category from the GL Master Map (`Portfolio_Dashboard/mapping/gl_master_map.json`,
  written by `shared/am_core/gl_master.py`); the T12's Tags column is the cross-check. A GL the map doesn't hold yet
  gets a keyword guess and is listed in the build log until gl_master.py maps it.
- `scripts/build_data.py` — reads the data folder and writes `site/data.js`.
- `site/` — the published website (`index.html` + generated `data.js`). Cloudflare Pages serves this folder.

## Hosting

**Live dashboard:** https://mckinley-dashboard.pdevitt.workers.dev (sign in with a `@regentproperties.com` email)

GitHub repo `RegentProperties/McKinley_Dashboard` (private) → Cloudflare Worker `mckinley-dashboard`
(same setup as `linear-dashboard` and `iluminate-dashboard`). `wrangler.jsonc` serves the `site/` folder as static assets; every push
to `main` redeploys automatically. Cloudflare Access (Worker → Access tab) is set to **All traffic** with an
allow policy for the `regentproperties.com` email domain.
