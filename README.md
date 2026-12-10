# Financial Report Automate

**Goal:** automate the monotonous month-end close packet — the same
statements, same layout, every month — from any trial balance or statement
export, with an adjustable KPI grading scale and auto-written variance
analysis.

**Macro steps:**
1. Universal importer (`ingest.py`) sniffs the file layout — debit/credit
   columns, signed balances, or presentation-style positives, whatever the
   columns are called — and normalizes it.
2. Every account maps to a GL statement line via `gl_mapping.csv`
   (fuzzy name-matching fallback, flagged for review).
3. Each period (actuals, prior, budget) loads into a SQLite store (`db.py`);
   the Analysis tab's variance tables are produced by SQL
   (`sql/analysis_queries.sql`).
4. The builder emits a 10-tab Excel packet with live formulas: close
   checklist, raw input, adjustments/grading scale, dashboard, analysis,
   P&L, detailed P&L, balance sheet, cash flow, checks.
5. Optional prior period unlocks variance analysis + full SCF; optional
   budget unlocks budget-vs-actual.

**Versions:**
- **v1** — QBO trial balance → close packet with adjustable KPI grading scale.
- **v2** — universal importer (any statement format), fuzzy GL mapping,
  auto-analyzer (variance, narrative findings, red flags).
- **v3** — budget-vs-actual; SQLite analytical store with documented SQL
  queries, verified row-for-row against the Python engine.
- **v4** — Dashboard depth: headline results strip (revenue, net income,
  cash, each with a prior-period or budget comparison), units inside the
  number formats (mo / days / x), and a print-ready Dashboard that fits
  one page with all notes visible.
- **v5** — Debt Service Coverage as 12th dashboard KPI (EBIT / interest +
  scheduled principal, where scheduled principal is the current portion
  of long-term debt spread monthly), with red-flag rules, a narrative
  bullet, SQL parity, and the repo's first unit tests (`test_analyze.py`,
  9 tests).
- **v6** — Equity Ratio as 13th dashboard KPI (total equity / total
  assets — the first KPI to divide by total assets, built from current
  assets + net PP&E + other noncurrent assets), with red-flag rules
  below 30%, a narrative bullet, and SQL parity in both
  `analysis_queries.sql` and `db.py` (`kpi_inputs` now also returns
  total assets, equity, and the ratio). On a balanced sheet it must
  satisfy equity ratio = 1 / (1 + debt-to-equity); a test checks that
  identity, so the two solvency KPIs cross-validate each other
  (`test_analyze.py`, 16 tests).
- **v7** — Return on Assets as 14th dashboard KPI (net income / total
  assets — the earnings counterpart to the equity ratio, on the same
  denominator), with red-flag rules below 5% (high when negative), a
  narrative bullet, and SQL parity in both `analysis_queries.sql` and
  `db.py` (`kpi_inputs` now also returns net income and the ratio).
  It must satisfy the DuPont identity ROA = net margin x asset
  turnover, and ROA / equity ratio = return on equity, so it
  cross-checks the margin and solvency KPIs (`test_analyze.py`,
  24 tests). Equity Ratio bands on the Adjustments tab now display
  as percents like the other margin KPIs.
- **v8** — Return on Equity as 15th dashboard KPI (net income / total
  equity — the leverage-adjusted counterpart to return on assets),
  with red-flag rules below 8% (high when negative), a narrative
  bullet, and SQL parity in both `analysis_queries.sql` and `db.py`
  (`kpi_inputs` now also returns the ratio). It must satisfy
  ROE = ROA / equity ratio and the three-factor DuPont identity
  ROE = net margin x asset turnover x (assets / equity), so it
  cross-checks the margin, turnover, and solvency KPIs at once
  (`test_analyze.py`, 32 tests).
- **v9** — Asset Turnover as 16th dashboard KPI (revenue / total
  assets — the middle DuPont factor, previously only implied inside
  the ROA and ROE identities), with red-flag rules below 0.50x
  (high below 0.25x), a narrative bullet, and SQL parity in both
  `analysis_queries.sql` and `db.py` (`kpi_inputs` now also returns
  the ratio). It must satisfy ROA = net margin x asset turnover and
  the three-factor DuPont identity for ROE, so it separates earning
  a lot per sale from selling a lot per asset dollar
  (`test_analyze.py`, 40 tests).
- **v10** — Debt Ratio as 17th dashboard KPI (total liabilities / total
  assets — the creditor counterpart to the equity ratio), with red-flag
  rules above 70% (high above 80%), a narrative bullet, and SQL parity
  in both `analysis_queries.sql` and `db.py` (`kpi_inputs` now also
  returns the ratio). On a balanced sheet it must satisfy debt ratio +
  equity ratio = 1 and debt ratio = debt-to-equity / (1 +
  debt-to-equity), so it cross-checks both solvency KPIs
  (`test_analyze.py`, 48 tests).
- **v11** — Balance-sheet integrity in the analyzer: `kpis()` now
  returns the balance gap (total assets − liabilities − equity) and
  its share of assets, with a red flag when it exceeds $1 and 0.5%
  of assets (high above 5%) and a narrative bullet either way, plus
  SQL parity in `analysis_queries.sql` (query 3 columns and a
  red-flag query) and `db.py` (`kpi_inputs`). The solvency identities
  silently assumed a balanced sheet; now an unmapped or mis-signed
  line surfaces instead of distorting them (`test_analyze.py`,
  56 tests). Sample data balances to $0.
- **v12** — Cash Ratio as 18th dashboard KPI (cash / current
  liabilities — the strictest liquidity test, one notch below the
  quick ratio, which also counts receivables), with red-flag rules
  below 0.20 (high below 0.10), a narrative bullet, and SQL parity
  in both `analysis_queries.sql` and `db.py` (`kpi_inputs` now also
  returns the ratio). It must satisfy cash ratio = quick ratio −
  AR / current liabilities, so it cross-checks the quick ratio, and
  cash ratio x current liabilities must return the cash balance
  itself (`test_analyze.py`, 64 tests).

**Short results** (fictional "Acme Foods Co." sample data): net income
$123,800 on $849,500 revenue (14.6% margin); beat budget by 9.6%; dashboard
grades B/A/B/C/A/C/A/A/A/A/A/A/B/A/A/A/B/A on default bands; interest coverage 12.1x; cash
runway 7.1 months; days sales outstanding 7 days; cash conversion cycle
9 days (7 to collect + 9 of inventory − 7 to pay suppliers); quick ratio
1.82 (cash + receivables cover current liabilities without selling
inventory); cash ratio 0.86 ($167,300 of cash against $194,400 of
current liabilities — it checks against the quick ratio: 1.82 minus
the 0.96 receivables share of current liabilities = 0.86); debt service coverage 9.56x (earnings cover interest plus
scheduled principal 9.6 times over); equity ratio 43.3% ($297,500 of
equity on $686,500 of assets — creditors fund the other 56.7%, and it
checks against debt-to-equity: 1 / (1 + 1.31) = 43.3%); return on
assets 18.0% ($123,800 of net income on $686,500 of assets — it checks
against the DuPont identity: 14.6% net margin x 1.24x asset turnover
= 18.0%); return on equity 41.6% ($123,800 of net income on $297,500
of equity — it checks against return on assets / equity ratio:
18.0% / 43.3% = 41.6%); asset turnover 1.24x ($849,500 of revenue on
$686,500 of assets — it checks against the DuPont identity: 14.6%
net margin x 1.24x = 18.0% return on assets); debt ratio 56.7%
($389,000 of liabilities on $686,500 of assets — it checks against
the equity ratio: 56.7% + 43.3% = 100%, and against debt-to-equity:
1.31 / (1 + 1.31) = 56.7%); balance gap $0 (assets equal liabilities
plus equity, checked in the analyzer and in SQL); SCF reconciles to
the penny.

![KPI Dashboard](docs/dashboard.png)

Sample output: [docs/sample_packet.xlsx](docs/sample_packet.xlsx)
(the full 10-tab packet built from the fictional sample data).

## Quick start

```bash
pip install -r requirements.txt
python generate_financials.py \
    --input sample_input/trial_balance_sample.xlsx \
    --prior-tb sample_input/trial_balance_prior_sample.csv \
    --prior-label "December 2025" \
    --budget sample_input/budget_sample.csv \
    --budget-label "2026 Budget" \
    --period "January 2026" --company "Acme Foods Co." \
    --db packet.db
```

Then query the store yourself: `sqlite3 packet.db < sql/analysis_queries.sql`

| Flag | Description |
|---|---|
| `--input` | Any statement file, `.xlsx`/`.csv` — format auto-detected (required) |
| `--mapping` | Account → GL line CSV (default: `gl_mapping.csv`) |
| `--prior-tb` / `--prior-label` | Prior-period file — unlocks variance + full SCF |
| `--budget` / `--budget-label` | Budget file — unlocks budget-vs-actual |
| `--db` | Persist the SQLite store for ad-hoc SQL |
| `--output` | Output workbook path |

**Files:** `generate_financials.py` (packet builder) · `ingest.py`
(universal importer) · `analyze.py` (variance/KPI/flags/narrative) ·
`db.py` (SQLite store) · `sql/` (schema + documented queries) ·
`gl_mapping.csv` · `journal_entry_template.csv` (five recurring close areas:
broker commissions, co-man payroll + 11% tax, labor/overhead reallocation,
loan interest tie-out, prepaid amortization) · `sample_input/` (fictional
data only — no client data in this repo).

**Grading scale** (Adjustments tab, all editable): net margin A ≥ 10% ·
gross margin A ≥ 45% · opex ratio A ≤ 30% · current ratio A ≥ 2.0 ·
debt/equity A ≤ 1.0 · interest coverage A ≥ 5x · cash runway A ≥ 6 mo. ·
days sales outstanding A ≤ 45 days · cash conversion cycle A ≤ 30 days ·
quick ratio A ≥ 1.0 · debt service coverage A ≥ 1.50x ·
equity ratio A ≥ 50% · return on assets A ≥ 10% ·
return on equity A ≥ 15% · asset turnover A ≥ 1.00x ·
debt ratio A ≤ 50% · cash ratio A ≥ 0.50.
Change any band and the Dashboard re-scores live.
