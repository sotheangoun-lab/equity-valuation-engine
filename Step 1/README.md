# Equity Valuation Engine: Step 1, Data Pipeline

A reusable Python pipeline that turns any US-listed ticker into a **standardized, source-traced financial dataset** built from SEC EDGAR XBRL 10-K data. The dataset is ready to feed a standard Excel valuation model and a Power BI dashboard.

```
ticker ─► SEC EDGAR XBRL (companyfacts) ─► annual facts ─► fiscal calendar ─► dedupe / split-adjust
                                                                                  │
          FRED (DGS10) ─┐                    config/line_items.yaml ──► standard line items (IS/BS/CF)
   price (yfinance) ────┤                                                         │
                        └──────────────► quality checks ◄─────────────────────────┘
                                               │
                         DuckDB (data/equity.duckdb)  +  output/<TICKER>_financials.xlsx
```

**What you get for each company**

| Output | Contents |
|---|---|
| `output/<TICKER>_financials.xlsx` | Cover, IS, BS, CF, Supplemental, Market, Macro, QC, Data, Candidates |
| `data/equity.duckdb` | Every number with its XBRL tag, accession number, filing date and EDGAR link |
| QC report | Balance-sheet balance, cash-flow reconciliation, subtotals, EPS recompute, missing items |

---

## 1. Setup (VS Code, Windows / macOS / Linux)

```bash
git clone https://github.com/sotheangoun-lab/equity-valuation-engine.git
cd "equity-valuation-engine/Step 1"
python -m venv .venv
# Windows:  .venv\Scripts\activate      macOS/Linux:  source .venv/bin/activate
pip install -e ".[market,dev]"
copy .env.example .env        # macOS/Linux: cp .env.example .env
```

Edit `.env` and set **`SEC_USER_AGENT="Your Name your.email@domain.com"`**. The SEC blocks requests that don't identify the caller. `FRED_API_KEY` is optional; without it the pipeline uses FRED's public CSV download.

In VS Code, select the `.venv` interpreter (Ctrl/Cmd+Shift+P → *Python: Select Interpreter*). The Testing panel picks up `pytest` automatically.

## 2. Run

```bash
evp run CMG                    # Chipotle first
evp run COST HD                # then Costco and Home Depot
evp run CMG COST HD --years 5  # last 5 fiscal years instead of 10
evp tags CMG                   # tag-discovery report -> output/CMG_tag_report.xlsx
evp qc HD                      # print stored QC issues
```

If the `evp` command isn't on your PATH, use `python -m evpipe run CMG`. Other options: `--refresh` (bypass the 24h cache), `--offline` (cache only), `--no-market`, `--no-macro`, `--price CMG=55.20` (manual price override).

The console prints a QC summary for each ticker, plus any FAIL/WARN items.

## 3. How the numbers are built

**Source.** The source is SEC's XBRL `companyfacts` API, using forms 10-K, 10-K/A and 10-KT. Only US GAAP (`us-gaap`) and cover-page (`dei`) facts are used.

**Annual periods.** Durations of 340–380 days count as annual, which covers 52/53-week years at Costco and Home Depot. Quarterly facts disclosed inside a 10-K are ignored.

**Fiscal-year labels.** Every fact carries the `fy` of the *filing* it came from, not of the period it describes. The pipeline therefore labels each period end with the `fy` of the 10-K in which that period was the current year. Home Depot's year ended 2 Feb 2025 is **FY2024**, matching company and sell-side convention.

**Restatements.** One period appears in up to three 10-Ks. By default (`restatement_policy: latest`) the most recently filed value is used, so recast comparatives flow through. Switch to `original` in `config/settings.yaml` to use first-reported values. Restated values are marked in the cell comment.

**Stock splits.** Splits are detected automatically by comparing weighted-average shares for the same period across consecutive filings. Share counts and per-share data from older filings are then restated to the latest share basis. This matters for **CMG's 50-for-1 split (June 2024)**: without it, FY2016–FY2021 EPS would be on the old basis.

**Standard line items.** These are defined in `config/line_items.yaml`. Each item has an ordered list of XBRL tags, and for each year the first tag with a value wins. Every other tag that had a value is kept in the `Candidates` sheet / `line_item_candidates` table, so you can audit the choice.

**Sign convention.** Income-statement expenses are positive, as reported. Cash-flow outflows are negative (capex, buybacks, dividends, debt repaid), so the CF sums.

**Derived items.** Each derived value is written as a **live Excel formula**: gross profit and total liabilities when not reported, and EBITDA, FCF, total debt, net debt and operating NWC.

**Traceability.**
- Every reported cell (blue font) has a hover comment: tag, form, accession number, filing date.
- The `Data` sheet links each number to its EDGAR filing index.
- DuckDB keeps the full `raw_facts` audit trail.

### Quality checks

| Check | Fail level |
|---|---|
| Total assets = Total liabilities & equity | FAIL |
| CFO + CFI + CFF + FX = Net change in cash | FAIL |
| Current assets ≤ Total assets; current liabilities ≤ total liabilities | FAIL |
| Assets = Liabilities + Equity (when total liabilities is reported) | FAIL (gap is usually mezzanine equity) |
| Revenue − COGS = Gross profit; Pre-tax − Tax = Net income; NI incl. NCI − NCI = NI | WARN |
| Diluted EPS ≈ NI / diluted shares (±2% or $0.01) | WARN |
| Cash roll-forward; CF ending cash vs BS cash (restricted cash) | WARN / INFO |
| Required item missing (revenue, EBIT, pre-tax, tax, NI, EPS, cash, total assets, CFO, capex, …) | WARN |
| Revenue tag conflict (another revenue tag is >1% larger than the one chosen) | WARN |
| Sign sanity (revenue > 0, capex ≤ 0, …) | WARN |
| Optional item not reported; YoY moves >100%; split detected; fewer years than requested | INFO |

Tolerances are set in `settings.yaml`: the larger of 0.05% or $2m, which absorbs rounding in filings reported in $ millions.

## 4. Fixing a company's mapping (overrides)

XBRL tagging varies by company, and the standard map won't fit every income statement. The workflow:

1. Run `evp tags CMG`. This writes `output/CMG_tag_report.xlsx`, listing every tag the company used in its 10-Ks, with values by fiscal year and the line item (and priority) each tag feeds. Unmapped tags are sorted first.
2. Copy `config/overrides/_EXAMPLE.yaml` to `config/overrides/CMG.yaml` and use it to:
   - `prepend_tags` / `exclude_tags` for an item
   - add `extra_items` (e.g. CMG's *Food, beverage & packaging*, *Labor*, *Occupancy*)
   - replace a `derive` formula (e.g. build restaurant-level costs)
   - add `manual` values **with a source citation**, for anything only reported under a company-extension tag
3. Re-run `evp run CMG` and confirm the QC sheet is clean.

**What to expect on the first run** (worth checking in the tag report):
- **CMG.** There is no single cost-of-revenue line: restaurant costs are presented as separate lines. Gross profit will therefore be blank until you map those components. Restaurant-level margin is the metric that matters here.
- **COST.** `Revenues` (net sales + membership fees) is used as total revenue. To split out membership fee income, add it as an extra item. The special dividends will show up in DPS and dividends paid.
- **HD.** FY ends on the Sunday nearest 31 January, and some years are 53 weeks. Expect INFO flags for large YoY moves in goodwill/debt around acquisitions.

## 5. Database

`data/equity.duckdb` tables:

| Table | Key columns |
|---|---|
| `companies` | ticker, cik, name, sic, fiscal_year_end, first_fy, last_fy |
| `fiscal_periods` | ticker, fiscal_year, period_start, period_end, primary_accn |
| `line_items` | ticker, fiscal_year, item, value, method (reported/derived/manual), tag, accn, source_url |
| `line_item_candidates` | every tag that could have fed an item, with the chosen flag |
| `raw_facts` | all annual-report XBRL facts for the company (audit trail) |
| `filings` | accession, form, filing date, links to the index and primary document |
| `share_basis_changes` | detected splits and ratios |
| `market_data` | share_price, shares_outstanding, market_cap, share_price_fy_end |
| `macro_series` | FRED daily series (DGS10) |
| `qc_results` | every check, with status, expected / actual / difference |
| view `v_financials_wide` | one row per ticker × fiscal year, one column per item (for Power BI) |

```python
import duckdb
con = duckdb.connect("data/equity.duckdb", read_only=True)
con.sql("SELECT ticker, fiscal_year, revenue, operating_income, fcf FROM v_financials_wide").show()
con.sql("SELECT * FROM line_items WHERE ticker='CMG' AND item='revenue'").df()
```

Each run replaces that company's rows in one transaction, so re-running is always safe.

## 6. Excel layout contract (for the Step 2 model template)

- Sheets `IS`, `BS`, `CF`, `Supplemental`: **column A = item key**, column B = label, **row 5 = `FY2024`-style headers**, row 6 = period-end dates, data from row 7.
- The model template should pull by key and year, not by cell position, e.g.
  `=INDEX(Data_IS!$C$7:$L$80, MATCH("revenue", Data_IS!$A$7:$A$80, 0), MATCH("FY2024", Data_IS!$C$5:$L$5, 0))`
- Units are USD millions (configurable). Shares are in millions. Per-share data is in USD.
- Colors: **blue** = hard-coded from filing, **black** = formula, **yellow fill** = manual override.
- The `Data` sheet is an Excel Table (`tbl_data`) in long format, ready for Power Query / Power BI.

## 7. Project layout

```
config/
  settings.yaml          years, policies, tolerances, providers
  line_items.yaml        standard line-item map (tags, signs, derivations)
  overrides/             per-ticker overrides (<TICKER>.yaml)
src/evpipe/
  edgar.py               SEC client: ticker->CIK, companyfacts, submissions, cache, rate limit
  xbrl.py                parse facts, annual filter, fiscal calendar, dedupe, split detection
  mapping.py             tags -> standard items, derived items, manual overrides
  market.py              share price (yfinance -> Stooq), shares outstanding (dei)
  fred.py                FRED series + FY-end / FY-average summaries
  quality.py             quality checks
  db.py                  DuckDB schema and atomic per-company writes
  export.py              Excel data file
  pipeline.py            orchestration + tag report
  cli.py                 `evp` command
tests/                   offline tests on a synthetic EDGAR fixture (no network needed)
```

Run the tests with `pytest`. They use a synthetic companyfacts file that reproduces EDGAR's quirks:
- 52/53-week retailer years
- comparatives across filings
- a restatement
- a 50-for-1 split
- a tag change at ASC 606
- quarterly facts inside a 10-K
- no reported total liabilities

## 8. Known limitations

- **Company-extension tags are not in the companyfacts API.** Lines tagged only with an extension (e.g. `cmg:...`) need an override or a manual value.
- **No dimensional data.** The API carries no segment or product breakdowns. Use the 10-K text or full XBRL instance for those.
- **Share prices come from Yahoo via `yfinance` (unofficial), with Stooq as fallback.** Prices are split-adjusted, matching the split-adjusted share counts. For a published report, confirm the price against an official source and use `--price` if needed.
- **Partial-year shares outstanding.** Shares outstanding come from the latest cover page (`dei:EntityCommonStockSharesOutstanding`), whose date usually differs from the price date; both dates are shown. Multi-class companies are summed.
- **Mezzanine / redeemable NCI.** When total liabilities is derived, it includes any mezzanine equity or redeemable NCI.
- **10-K only.** The pipeline uses annual data, not LTM or quarterly. A 10-Q extension would be a natural next step.
