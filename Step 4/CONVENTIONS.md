# Step 4 — Investment report: generator and conventions (v1.0, 2026-12-08)

Folder: `equity-valuation-pipeline\Step 4\`. One Python command turns a saved EVE model into a standard ~11-page initiation report (Word + PDF). Built and run on COST (`Step 2\Models\EVE_Model_COST_v2.xlsx`, ValDate 25 Nov 2026) → `Step 4\reports\COST\COST_EVE_Report_20261208.docx/.pdf`.

## 1. Run
```
cd "Step 4"
pip install -r requirements.txt          # openpyxl, pandas, matplotlib, python-docx, PyYAML, docx2pdf (optional)
python eve_report.py --model "..\Step 2\Models\EVE_Model_COST_v2.xlsx" --date 2026-12-08
python eve_report.py --model ... --list-tokens     # every {token}, its value and source
python eve_report.py --model ... --no-pdf
```
Before running: model open → F9 → Checks OK → Save → close (same rule as Power BI: the script reads saved values). The script stops if master_check ≠ 1 or the case grid is empty. PDF: docx2pdf (Microsoft Word) first, LibreOffice fallback.

## 2. Architecture
| File | Role |
|---|---|
| `eve_model.py` | Reads `tbl_output` (13 cols incl. cash_policy — the Power BI feed) + keyed rows (col A key) on Cover, Inputs, Market, WACC, Assumptions, DCF, RevDCF, Valuation, Checks, Comps |
| `eve_facts.py` | Every number the report quotes, computed once as Fact(value, text, source) |
| `eve_charts.py` | Matplotlib charts in the Power BI house palette (navy #1F3864, blue #2F5597, light #8EA9DB, gold #BF8F00, red #C00000) |
| `eve_docx.py` | python-docx layout helpers (US Letter, 0.75" margins, Arial; navy header tables, zebra rows, source lines) |
| `eve_report.py` | Sections, CLI, PDF |
| `narratives\<TICKER>.yaml` | The qualitative view only; numbers by `{token}`. `_TEMPLATE.yaml` for new companies |

## 3. Conventions (house rules)
- **No typed numbers in prose.** Narrative uses tokens (`{price}`, `{implied_margin}`, `{bull_g15}` …). A missing token is an error, not a blank.
- **Every table/chart has a source line**: "EVE model, <sheet §>", "SEC EDGAR 10-K via Step 1", "Yahoo Finance at ValDate".
- Units: $m in tables; $bn in prose/sidebar; negatives in parentheses; FY suffix A/E; margins 2 dp where the debate is in basis points (EBIT margin), else 1 dp.
- Forecasts = live case (Cover scenario + cash policy at save time). Save the model on **Base · Special dividends**.
- Assumption rationales come from Assumptions col D, with model-revision notes ("; was …") stripped.
- Rating rule read from the model (Valuation tp_rating label): BUY ≥ +15%, SELL ≤ −10% total return.
- Disclosure: independent portfolio project on public data; not investment advice. No holdings statement is generated.

## 4. Report structure (COST: 11 pages)
1. Front page — banner, headline, summary, 5 key points, key financials (3A + 3E), sidebar (rating, price/target/returns, valuation, market data, street, analyst)
2. Investment thesis — 3 pillars, market-vs-model lever table, catalysts, rating note
3. Valuation — target derivation, football field, scenario table
4. DCF — 10-year FCFF build, TV and equity bridge, WACC, WACC × g grid
5. Reverse DCF — lever table with read-across, two-lever grid (green ≥ price), least demanding combination
6. Scenarios — driver table with Bear/Bull rationale, scenario chart, 3 × 3 target grid
7. Comparables — table, P/E NTM bars, EV/EBIT vs ROIC scatter (no trend line)
8. Financials — 3 charts, IS / CF / BS summary 4A + 5E
9. Capital allocation (cash-policy comparison) + risks (upside to SELL; downside to business)
10–11. Appendices — A model integrity (hard checks, open warnings explained, info items), B methodology, C data sources (Market tab), D rating system and disclosures

## 5. COST check values (all reconcile to Step 3 §5 checks)
Price $1,086.81 · target $485 (−55% price, −52% total) · SELL · weighted DCF $475.85 (296 / 458 / 691) · consensus $1,088 (770–1,315, 36) · WACC 8.7% (rf 4.85%, ERP 4.41%, β 0.90, ke 8.81%) · g 3.0% · RONIC 25% · TV 65% · reverse DCF: WACC 5.4%, g 7.2%, EBIT margin 9.17% (model 3.90%, 10-yr best 3.85%), revenue CAGR 19.8% (model 6.4%, history 10.0%), RONIC→∞ $496 · least demanding two-lever combination 11.4% CAGR + 6.9% margin · P/E NTM 46.5x vs 23.2x (+100%), EV/EBITDA +143%, EV/EBIT +114% · FY2036E EPS 41.43 / 38.37 / 41.96 and ROE 14.3% / 26.7% / 26.7% (Accumulate / Special div. / Buybacks).
Warnings explained in Appendix A: `warn_assump_flags` (Base minimum cash 15 days vs 16–26 hist — floor for special dividends/revolver) and `warn_payout` (FY2027E catch-up special dividend, DPS $32.97).

## 6. New company
Save its model in `Step 2\Models` → copy `narratives\_TEMPLATE.yaml` to `<TICKER>.yaml` → write the view with tokens → run. Sections and tables adapt to the model (years, peers, scenarios, warnings are read, not hard-coded).

## 7. Known limits / backlog
- Front page has ~1.5" free at the bottom of the left column (room for a small chart later).
- `Comps` EV for the subject ($466bn) and DCF market EV ($467bn) differ slightly (share-count basis) — both are model values.
- The model file timestamp in Appendix A is the file's modified time (OneDrive can shift it vs the Power BI "Saved" column).