# Equity Valuation Engine (EVE)

[![tests](https://github.com/sotheangoun-lab/equity-valuation-engine/actions/workflows/tests.yml/badge.svg)](https://github.com/sotheangoun-lab/equity-valuation-engine/actions/workflows/tests.yml)

🌐 **Project website: [sotheangoun-lab.github.io/equity-valuation-engine](https://sotheangoun-lab.github.io/equity-valuation-engine/)**

A reusable, end-to-end equity research system built only on public data. Any US-listed company goes through the same four steps — **data → model → dashboard → report** — so every valuation uses the same definitions, the same checks and the same house style, and every number traces back to a 10-K filing.

```
 SEC EDGAR XBRL (10-K)  ─┐
 FRED (10-yr Treasury)  ─┼─► STEP 1  Python pipeline ──► DuckDB + <TICKER>_financials.xlsx
 Yahoo Finance (price)  ─┘          (standardize, split-adjust, QC)
                                               │  Power Query
                                               ▼
                         STEP 2  Excel model: 3-statement · DCF · reverse DCF · comps · scenarios
                                               │  tbl_output (one long table)
                               ┌───────────────┴───────────────┐
                               ▼                               ▼
              STEP 3  Power BI dashboard            STEP 4  Python report generator
              (any company, scenario slicers)       (~11-page initiation report, Word + PDF)
```

## Sample output — Costco (COST), initiation of coverage, 8 Dec 2026

**SELL, 12-month target $485** (price $1,086.81 on 25 Nov 2026). Probability-weighted DCF $476/share (Bear / Base / Bull $296 / $458 / $691; WACC 8.7%, terminal g 3.0%). The reverse DCF shows the price needs a 9.2% EBIT margin (ten-year best 3.85%) or 19.8% annual revenue growth for ten years.

📄 [Full report (PDF)](Step%204/reports/COST/COST_EVE_Report_20261208.pdf) · 📊 [Excel model](Step%202/Models/EVE_Model_COST_v2.xlsx) · 🧾 [Step 1 data file](Step%201/output/COST_financials.xlsx)

## Second company — Home Depot (HD), same template

**SELL, 12-month target $285** (price $361.26 on 25 Nov 2026; −18% expected total return). Probability-weighted DCF $273/share (Bear / Base / Bull $168 / $271 / $383; WACC 8.4%). A moderate valuation call: the price needs a margin recovery (16.5% EBIT margin vs a ten-year best of 15.27%) or 7.7% growth a year, and the Bull case sits above the price. Built from the Costco model by `new_company.py` and one YAML file of company inputs (`Step 2/companies/HD.yaml`).

📄 [Full report (PDF)](Step%204/reports/HD/HD_EVE_Report_20261208.pdf) · 📊 [Excel model](Step%202/Models/EVE_Model_HD_v2.xlsx)

**Power BI dashboard** — one template for every company (COST and HD in the same file); company, scenario (Bear / Base / Bull) and cash-policy slicers on every page. One rated target per cash policy; scenarios are shown as DCF values.

![COST valuation page of the Power BI dashboard](docs/img/dashboard.png)

**Investment report** — ~11 pages, generated from the saved model (click a page to open the PDF).

<p>
<a href="Step%204/reports/COST/COST_EVE_Report_20261208.pdf"><img src="docs/img/cost_report_p-01.png" width="32%"></a>
<a href="Step%204/reports/COST/COST_EVE_Report_20261208.pdf"><img src="docs/img/cost_report_p-02.png" width="32%"></a>
<a href="Step%204/reports/COST/COST_EVE_Report_20261208.pdf"><img src="docs/img/cost_report_p-03.png" width="32%"></a>
</p>

> Independent portfolio project built on public data. Not investment advice.

## The four steps

| Step | Tools | What it does | Key files |
|---|---|---|---|
| [1. Data pipeline](Step%201/) | Python, DuckDB, pytest | Pulls SEC XBRL company facts (10-K, 10-K/A), maps tags to ~80 standard line items, fixes fiscal-year labels, restates for splits, adds price and FRED rates, runs QC (balance sheet balances, cash-flow ties, EPS recompute). Company quirks live in YAML overrides, each tied to a 10-K line. | `src/evpipe/`, `config/line_items.yaml`, `config/overrides/` |
| [2. Excel model](Step%202/) | Excel, Power Query | 10-year 3-statement forecast with revolver and cash engine; CAPM WACC; FCFF DCF with value-driver terminal value; reverse DCF; peer comps (EV/EBITDA, EV/EBIT, P/E NTM); Bear / Base / Bull × three cash-return policies; ~80 integrity checks. | `Models/EVE_Model_COST_v2.xlsx`, `Models/EVE_Model_HD_v2.xlsx`, `new_company.py`, `companies/*.yaml` |
| [3. Dashboard](Step%203/) | Power BI, DAX | One template reads every saved model; company, scenario and cash-policy slicers; pages for overview, financials, valuation, comps and audit trail. | `EVE_Dashboard.pbix`, `EVE_Dashboard_Template.pbit`, `*.dax`, `*.pq` |
| [4. Report](Step%204/) | Python, python-docx, matplotlib | Builds a sell-side style initiation report from the saved model. Prose lives in YAML and refers to numbers only by `{token}`, so no number is ever typed by hand. | `eve_report.py`, `narratives/COST.yaml`, `narratives/HD.yaml` |

## Design principles
- **Traceable:** every historical number keeps its XBRL tag, accession number and EDGAR link; every report table carries a source line.
- **Reusable:** lookups by item key + fiscal year, never by cell position; a new company is a YAML file, not a new model.
- **Checked:** pipeline QC (0 FAIL on all 15 tickers run), model `MasterCheck`, and a report that refuses to build if checks fail.
- **Coverage so far:** COST and HD modelled; peers WMT, BJ, PSMT, TGT, DG, TJX, LOW, FND, TSCO, SITE, BLDR, SHW and CMG run through Step 1.

## Quick start
```bash
git clone https://github.com/sotheangoun-lab/equity-valuation-engine.git
cd "equity-valuation-engine/Step 1"
pip install -e ".[market,dev]"
cp .env.example .env            # set SEC_USER_AGENT="Your Name your@email"
evp run COST                    # -> output/COST_financials.xlsx + data/equity.duckdb
pytest -q
```
Then open the Step 2 model (Refresh All → F9 → Save), the Step 3 template, and run `python eve_report.py --model ...` in Step 4. Each step folder has its own README or build guide.

## Author
**Sothea Nguon, CFA** — former securities regulator (SERC, Cambodia), MBA candidate.

MIT License.
