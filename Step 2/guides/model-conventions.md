# Step 2 — Model conventions

How every EVE model is laid out, formatted and checked. The same rules apply to every company, so the dashboard (Step 3) and the report generator (Step 4) can read any model without changes.

## Tabs

| Colour | Tabs | Purpose |
|---|---|---|
| Navy | Cover | Scenario, capital-allocation and cash-policy drop-downs; master check; key outputs; colour legend |
| Yellow | Inputs · Market · Assumptions | The only places to type: ticker, valuation date, weights, rating thresholds; market inputs; Bear / Base / Bull drivers |
| Grey | Data · Beta · CompsData | Query tables: Step 1 data, 60 monthly returns, peer data and prices |
| Blue | Hist_Analysis · IS · BS · CF · Schedules | 10 years of history and 10 forecast years |
| Green | WACC · DCF · RevDCF · Comps · Valuation | Cost of capital, DCF, reverse DCF, peer multiples, target and rating |
| Purple | CaseGrid · Output | 3 scenarios × 3 cash policies; `tbl_output` for Power BI and Step 4 |
| Red | Checks | Hard checks, warnings and information items |

## Formatting
- **Colour code:** blue font = reported value from the Step 1 pipeline · black = formula · green = link to another sheet or a query table · yellow fill = manual input. Key outputs (target, rating, WACC, DCF value per share) have a light-yellow fill.
- **Fonts and numbers:** Arial 10 pt; sheet title 14 pt navy. $ millions `#,##0_);(#,##0);"–"_)`; shares in millions to 1 dp; per-share values to 2 dp; percentages stored as fractions, shown to 1 dp; multiples `0.0"x"`.
- **Timeline tabs** (IS, BS, CF, Schedules, DCF): col A key · B label · C units · D note · E–N actuals · O–X forecast. Row 3 numeric fiscal year, row 4 A/E, row 5 header (navy for actuals, mid-blue for estimates), row 6 period end. Forecast columns have a light grey fill. Panes frozen at E7.
- **Rows:** section headers light blue, sub-headers grey, subtotals bold with a top rule, totals with a double rule. Status colours: OK green · CHECK red · WARN amber · INFO grey.

## Controls
- **Cover:** `ScenarioSelect` (Bear / Base / Bull), `CashPolicySelect` (Accumulate cash / Special dividends / Extra buybacks), `MasterCheck`, warning count.
- **Inputs:** `Ticker`, `SourcePath` (Step 1 output file), `ValDate`, scenario weights (25 / 50 / 25), excess-cash sweep, Blume beta adjustment, tax rate for WACC, DCF weight in the target (100%), rating thresholds (BUY ≥ +15%, SELL ≤ −10% expected total return).
- **Excel settings:** iterative calculation **on** (interest on cash is circular) and calculation **Automatic** (not "Automatic except data tables"), so the two data tables (Valuation §1 and CaseGrid) recalculate. Iteration is an application-wide setting: if another workbook was opened first with iteration off, Excel can save the model with it off.

## Data layer
- `PD_Data` (Power Query) loads `tbl_data` from the Step 1 output into `Data!A1`. Every historical cell is a lookup by key and fiscal year: `=IFERROR(INDEX(data_value, MATCH("<key>|"&<col>$3, data_k, 0)), 0)`. Missing data is fixed in the pipeline (Step 1 overrides), never typed into IS / BS / CF.
- **Market tab:** A key · B value used · C units · D as of · E source used · F manual value (yellow) · G manual as-of · H manual source. Column B uses the live query value when present and the manual value otherwise; column E says which ("Live:", "Manual:", "Regression:"). See [market-and-beta.md](market-and-beta.md).
- **Comps:** peer data from the same Step 1 pipeline. See [peer-comps.md](peer-comps.md).

## Forecast and valuation
- **Assumptions:** live rows read the selected scenario; Bear / Base / Bull blocks hold growth (flat to year 5, linear fade to year 10), gross margin, SG&A, capex, working-capital days, payout, buybacks, terminal growth and RONIC, each with a rationale in column D.
- **Schedules:** revenue, PP&E, working capital, leases, debt and interest (maturities from the 10-K), tax, equity, cash engine with revolver, and §9 — the three cash policies side by side.
- **DCF:** FCFF = NOPAT + D&A − capex ± ΔNWC; stock-based compensation treated as a cash cost; stub period from `ValDate` and mid-year discounting; terminal value by the value-driver formula NOPAT × (1 − g / RONIC) ÷ (WACC − g); operating leases stay inside EBIT and are not deducted as debt. WACC × g grid (±1 pt).
- **RevDCF:** solves WACC, terminal g, EBIT margin and revenue CAGR one at a time so the DCF equals the price; a two-lever grid of growth × margin.
- **Valuation:** §1 data table runs the whole model for Bear / Base / Bull; §2 probability-weighted value; §3 target = blended value × (1 + kₑ) − next-12-month DPS, rounded to $5, then expected total return and rating; §4 football field; §5 cash-policy recommendation.
- **One rated target.** The blended value is already probability-weighted, so the scenario does not move the target; the cash policy moves it only through the dividend deducted. Scenarios are reported as DCF values, not as targets.
- **CaseGrid:** a row-oriented data table (row input `CaseOverride`) recalculates the model once per scenario; the three cash policies come from Schedules §9. 290 forecast rows plus target / return / rating by policy.

## Checks
`MasterCheck` = 1 when every hard check passes. Sections: A historical integrity (balance sheet balances, cash-flow ties) · B inputs and assumptions · C forecast integrity · D reasonableness (warnings) · E information · F cost of capital · G DCF · H comps · I valuation · J reverse DCF and case grid. Warnings never affect the master check; each must be explained (Assumptions column D, or the report's Appendix A).

## Output
`tbl_output` (Output tab): one long table — ticker · val_date · section · metric · label · case · fiscal_year · period_type · value · text · unit · source · cash_policy. Sections: timeseries (actual + live forecast) · valuation · football_field · comps · case_grid. Power BI and the Step 4 report read only this table plus keyed rows, never cell positions.

**Before saving for Power BI / Step 4:** open → Data › Refresh All → F9 → Checks OK → save on **Base · Special dividends** (the published case) → close. Both read the saved (cached) values.

## Editing the workbook with code
`new_company.py` edits the .xlsx package directly (lxml), because openpyxl drops Power Query parts. Rules it follows:
- Never resize a query table (Excel drops tables that were resized outside Excel); new cells inherit the style of the cell above.
- Delete `calcChain.xml` whenever formulas change, and set `fullCalcOnLoad` — a stale calculation chain makes Excel "repair" the file. Excel can also write a calc chain with data-table cells in it; if a saved model opens with "Removed Records: Formula from /xl/calcChain.xml", nothing is lost — recalculate and save.
- Excel limits LibreOffice does not enforce: a text constant inside a formula ≤ 255 characters, a formula ≤ 8,192 characters.
- Verifying with LibreOffice: strip cached `<v>` values first (LibreOffice does not recalculate cells that carry Excel's cached values) and simulate data tables by hard-setting the scenario input. LibreOffice passing is necessary, not sufficient — open in Excel before publishing.
