# Step 3 — Power BI dashboard template: build guide (v3.4, 2026-12-09) — STEP 3 COMPLETE (COST + HD)

One Power BI file reads `tbl_output` from every saved model workbook in one folder and shows any company through one Company slicer, with Scenario (Bear / Base / Bull) and Cash policy slicers on every page. Files: `EVE_PowerBI_queries.pq` (Power Query), `EVE_PowerBI_measures.dax` (91 measures + 9 Comps measures from v3.2 + Audit Value and revised Status Line from v3.3), `EVE_PowerBI_theme.json` (house style). Deliverables: `Step 3\EVE_Dashboard.pbix` and `Step 3\EVE_Dashboard_Template.pbit`. Built for Power BI Desktop 2025 or later (needs DAX query view).

**Changes in v3.4 (2026-12-09) — second company (HD).** `EVE_PowerBI_measures.dax` regenerated from the exported .pbit (110 measures). Added: `FF Axis Min` / `FF Axis Max` (Overview › Valuation range › X-axis › Range › fx — the axis follows each company's prices), `Final FY Label`, `EPS Policy Title` / `ROE Policy Title` (Valuation chart titles › fx — FY2035E for HD, FY2036E for COST), `RevDCF Subtitle`, `EBIT Margin Final Year (Live)`, `Revenue CAGR Forecast (Live)`. Changed: `Audit Value` (x units at 2 dp below 10x, so beta shows 0.96x), `Status Line`, Comps premiums / headline. Removed: `Recommended Cash Policy Short`. Valuation page matrix: **one row per cash policy** (rows = 12-month target, Total return, Rating via *Switch values to rows*; visual filter scenario = Base; scenario slicer → Edit interactions › None). The target is blended value × (1 + ke) − next-12-month DPS and is probability-weighted, so a scenario × policy grid repeated the same row three times. Model & sources: Models in feed folder table ignores the Company slicer (Edit interactions › None) so it lists every model loaded; text box notes "One rated target; scenarios shown as DCF values, not targets." Check values HD: $361.26 · $285 · SELL · DCF $273 (168 / 271 / 383) · P/E NTM 23.2x vs 24.0x · consensus $376 (32). `EVE_Dashboard_Template.pbit` re-exported.

**Changes in v3.3 (2026-12-07):** Model & sources page built and checked (§5.5). Two measures (§3.8): `Audit Value` (formats fValuation[value] by its unit code) and a revised `Status Line` that ignores row selections / visual filters on fValuation — copy both into `EVE_PowerBI_measures.dax`. fValuation unit codes are `%`, `x`, `USD/sh`, `USD m`, `#`, `flag`, `code`, `code (1 buy, 0 hold, −1 sell)` (not `$` / `$m`). .pbix saved and .pbit exported and tested (§6). Troubleshooting notes on dynamic values in text boxes and hidden synced slicers.

**Changes in v3.2 (2026-12-07):** Comps page built and checked (§5.4). Nine Comps measures added (§3.7) — copy them into `EVE_PowerBI_measures.dax`. fComps `role` values are **Subject / Peer / Peer median** (not "Median"). Comps cards show multiples as callouts with "Median Nx · premium +N%" reference labels (no mixed % / x callouts). Troubleshooting note on find-and-replace in DAX query view.

**Changes in v3.1 (from the first build, 2026-12-06):** fFinancials derives actual rows for cash_and_sti, cash_returned and roe (§1.8); dPolicy gets a display column `Policy Short`; scenario / policy slicers are Button slicers (navy selected state); Valuation page cash-policy chart split into two bar charts (EPS and ROE scales differ); cost-of-capital and street cards split into two cards each; pixel layout for the Valuation page added; Case Return uses rule-based (not gradient) conditional formatting. **Copy the v3.1 fFinancials code (§1.8) into `EVE_PowerBI_queries.pq`** so the file on disk matches the .pbix.

## 0. Before you start
1. Create a folder for the Power BI feed, e.g. `D:\Projects\Equity Valuation Engine\Step 2\models`, and save the COST model there (e.g. `COST_Model.xlsx`). Only model workbooks go in this folder. If several versions of one company are there, the newest file (by date modified) is used.
2. In Excel: open the model, F9, check Checks section J is OK, **Save, then close it**. Power BI reads the values Excel saved, not the formulas — anything not recalculated and saved will not show.
3. The data-table cases (CaseGrid, Valuation §1) only exist as saved values, so always save after a recalculation.

## 1. Load the data (Power Query)
1. Power BI Desktop › Blank report › **Home › Transform data**.
2. **Manage Parameters › New**: Name `pModelFolder`, Type Text, Current value = your folder path (no trailing backslash).
3. For each block in `EVE_PowerBI_queries.pq` (in file order): **New Source › Blank Query › Advanced Editor** › paste › Done › rename exactly: `fnReadOutput`, `qOutputAll`, `fFinancials`, `fValuation`, `fFootball`, `fComps`, `fCaseValuation`, `dCompany`, `dYear`, `dMetric`, `dScenario`, `dPolicy` (skip the pModelFolder block — done in step 2).
4. Right-click `fnReadOutput` and `qOutputAll` › untick **Enable load** (staging only).
5. Privacy prompt for the folder: **Organizational** or tick "Ignore privacy levels". **Close & Apply**.
6. Expected rows with COST only: qOutputAll 1,494 · fFinancials **1,219** (220 actual + 29 derived + 870 grid + 100 live-only) · fValuation 41 · fFootball 9 · fComps 8 (1 Subject + 6 Peer + 1 Peer median) · fCaseValuation 9 · dYear 20 · dMetric 25.
7. **dPolicy display column (v3.1):** select dPolicy › Add Column › Custom column `Policy Short` (Text):
   `if [Policy] = "Accumulate cash" then "Accumulate" else if [Policy] = "Special dividends" then "Special div." else if [Policy] = "Extra buybacks" then "Buybacks" else [Policy]`.
   Never rename the `Policy` values themselves — measures match them against the fact tables' policy text. Filtering on `Policy Short` still filters the dPolicy row, so `SELECTEDVALUE(dPolicy[Policy])` keeps working.
8. **fFinancials v3.1 — derived actuals.** The model exports `cash_and_sti`, `cash_returned` and `roe` only in the forecast case grid, so the Financials matrix was blank for FY2017–FY2026 on those rows. fFinancials now derives them from the actuals: cash_and_sti = cash + short_term_investments; cash_returned = −(dividends_paid + buybacks) (positive, as in the forecast); roe = net_income ÷ average total_equity (same definition as the model forecast: FY2027 Base 10,035 ÷ avg(35,803, 30,800) = 30.1%). Rows get src = "derived", label / unit copied from the grid rows of the same metric, and are skipped if the model ever exports them itself. Source metric keys in the `K` step (COST Output names: cash, short_term_investments, dividends_paid, **buybacks**, net_income, total_equity). Verified 2026-12-06: Cash + ST 5,779 / 21,301 (FY2017 / FY2026); Cash returned 4,373 / 9,741 / 3,306 (FY2017 / FY2024 / FY2026); ROE 25.9% / 28.4% (FY2018 / FY2026), FY2017 blank (no prior equity). Row-count diagnosis: 1,219 OK · 1,209 dividend/buyback key wrong · 1,200 NI/equity key wrong · 1,190 cash key wrong.

```
// ---- fFinancials  (history + every scenario × cash-policy forecast) ------------------
// scenario: "Actual" for history, Bear/Base/Bull for forecasts.
// cash_policy: "All" for lines the policy does not change, else the policy name.
// src: actual | derived (history rows the model exports only as forecasts) |
//      grid (CaseGrid, all 9 cases) | live (lines only the live case has: cash, debt, CFO …)
// v3.1 (2026-12-06): derived actuals for cash_and_sti, cash_returned, roe.
let
    S      = qOutputAll,
    Act0   = Table.SelectRows(S, each [section] = "timeseries" and [period_type] = "A"),
    Act    = Table.AddColumn(Table.AddColumn(Table.TransformColumns(Act0, {{"cash_policy", each "All", type text}}),
               "scenario", each "Actual", type text), "src", each "actual", type text),
    Grid0  = Table.SelectRows(S, each [section] = "case_grid" and [period_type] = "E"),
    Grid   = Table.AddColumn(Table.AddColumn(Grid0, "scenario", each [case], type text), "src", each "grid", type text),
    GridM  = List.Buffer(List.Distinct(Grid0[metric])),
    Live0  = Table.SelectRows(S, each [section] = "timeseries" and [period_type] = "E" and not List.Contains(GridM, [metric])),
    Live   = Table.AddColumn(Table.AddColumn(Live0, "scenario", each [case], type text), "src", each "live", type text),

    // ---- v3.1 derived actuals --------------------------------------------------------
    // Source metric keys: edit here if your Output uses other names.
    K      = [cash = "cash", sti = "short_term_investments", div = "dividends_paid",
              bb = "buybacks", ni = "net_income", eq = "total_equity"],
    Need   = Record.FieldValues(K),
    ActS   = Table.SelectColumns(Table.SelectRows(Act, each List.Contains(Need, [metric])),
               {"ticker", "fiscal_year", "metric", "value"}),
    Piv    = Table.Buffer(Table.Pivot(ActS, Need, "metric", "value", List.Sum)),
    Calc   = Table.AddColumn(Piv, "new", each
               let
                   g    = (n) => Record.Field(_, Record.Field(K, n)),
                   z    = (v) => if v = null then 0 else v,
                   prev = Table.SelectRows(Piv, (x) => x[ticker] = [ticker] and x[fiscal_year] = [fiscal_year] - 1),
                   eqP  = if Table.IsEmpty(prev) then null else Record.Field(prev{0}, K[eq]),
                   cs   = if g("cash") = null then null else g("cash") + z(g("sti")),
                   cr   = if g("div") = null and g("bb") = null then null
                          else -(z(g("div")) + z(g("bb"))),
                   roe  = if g("ni") = null or g("eq") = null or eqP = null then null
                          else g("ni") / ((g("eq") + eqP) / 2)
               in
                   {[metric = "cash_and_sti",  value = cs],
                    [metric = "cash_returned", value = cr],
                    [metric = "roe",           value = roe]}),
    DRows  = Table.ExpandListColumn(Table.SelectColumns(Calc, {"ticker", "fiscal_year", "new"}), "new"),
    DLong  = Table.ExpandRecordColumn(DRows, "new", {"metric", "value"}),
    DVal   = Table.TransformColumnTypes(Table.SelectRows(DLong, each [value] <> null), {{"value", type number}}),
    DNew   = Table.RemoveColumns(Table.NestedJoin(DVal, {"ticker", "fiscal_year", "metric"},
               Table.SelectColumns(Act, {"ticker", "fiscal_year", "metric"}), {"ticker", "fiscal_year", "metric"},
               "ex", JoinKind.LeftAnti), {"ex"}),
    Meta   = Table.Distinct(Table.SelectColumns(Grid0, {"metric", "label", "unit"}), {"metric"}),
    DMeta  = Table.ExpandTableColumn(Table.NestedJoin(DNew, {"metric"}, Meta, {"metric"}, "m", JoinKind.LeftOuter),
               "m", {"label", "unit"}),
    Derived = Table.AddColumn(Table.AddColumn(Table.AddColumn(Table.AddColumn(DMeta,
               "period_type", each "A", type text),
               "scenario",    each "Actual", type text),
               "cash_policy", each "All", type text),
               "src",         each "derived", type text),
    // -----------------------------------------------------------------------------------

    All    = Table.Combine({Act, Derived, Grid, Live}),
    Keep   = Table.SelectColumns(All, {"ticker", "metric", "label", "unit", "fiscal_year", "period_type",
               "scenario", "cash_policy", "value", "src"}),
    Out    = Table.AddColumn(Keep, "is_actual", each [period_type] = "A", type logical)
in
    Out
```

## 2. Model view
1. Relationships (one-to-many, single direction): `dCompany[ticker]` → `[ticker]` in fFinancials, fValuation, fFootball, fComps, fCaseValuation · `dYear[fiscal_year]` → `fFinancials[fiscal_year]` · `dMetric[metric]` → `fFinancials[metric]`. **No relationships** for dScenario and dPolicy. Delete any relationship Power BI auto-detects between facts.
2. Sort by column: dYear `fy_label` by `fiscal_year` · dMetric `display_name` by `sort` · dScenario `Scenario` by `Sort` · dPolicy `Policy` and `Policy Short` by `Sort` · fFootball `label` by `sort` · fCaseValuation `scenario` by `scenario_sort`, `cash_policy` by `policy_sort`.
3. Column formats (fComps): ev_sales, ev_ebitda, ev_ebit, pe_lfy, pe_ntm `0.0"x"`; rev_growth, ebitda_margin, roic Percentage 1 dp; ev whole number. Measure `Case Target`: Currency, 0 dp. dCompany: val_date `d mmm yyyy`; file_modified `d mmm yyyy hh:mm`.
4. Hide from report view: fact `ticker` columns, `src`, all sort columns, `is_marker`. Note: `fComps[ticker]` is the **subject's** key (COST on every row) — never use it as the company label; use `fComps[company]`.

## 3. Measures
1. **Home › Enter data** › table name `_Measures`, one column `x` › Load.
2. **DAX query view** › paste `EVE_PowerBI_measures.dax` › **Update model with changes** › Run (F5). The test row should show COST, price 1,086.81, target 485 (with Special dividends saved as the live policy), SELL, weighted DCF 475.85, revenue FY2036E ≈ 565,995, P/E NTM ≈ 46.5x, implied WACC ≈ 5.4%.
3. Hide `_Measures[x]` — the table becomes a measure folder at the top of the Data pane.
4. Formats: Model view › Ctrl-click the measures listed at the end of the .dax file by group › Properties › Format.
5. Optional (v3.1): `Recommended Cash Policy Short = VAR p = [Recommended Cash Policy] RETURN COALESCE ( LOOKUPVALUE ( dPolicy[Policy Short], dPolicy[Policy], p ), p )`.
6. Note: `[Cash + STI]` and `[Cash Returned]` use the combined metric when present and fall back to summing parts. `[Fin Value]` is not additive across metrics (the old fallback returned dividends only) — with the derived actuals (§1.8) the fallback is no longer used for history.
7. **Comps measures (v3.2).** DAX query view syntax (DEFINE / MEASURE _Measures[…] / EVALUATE) — paste, Run, check, Update model. Each median reads the model's "Peer median" row (respects the Comps col AD include flags) and falls back to the median of the Peer rows if that row is missing.

```
DEFINE
    MEASURE _Measures[EV EBIT Peer Median] =
        COALESCE (
            CALCULATE ( MAX ( fComps[ev_ebit] ), fComps[role] = "Peer median" ),
            CALCULATE ( MEDIAN ( fComps[ev_ebit] ), fComps[role] = "Peer" ) )
    MEASURE _Measures[EV EBITDA Peer Median] =
        COALESCE (
            CALCULATE ( MAX ( fComps[ev_ebitda] ), fComps[role] = "Peer median" ),
            CALCULATE ( MEDIAN ( fComps[ev_ebitda] ), fComps[role] = "Peer" ) )
    MEASURE _Measures[EV EBITDA Subject] =
        CALCULATE ( MAX ( fComps[ev_ebitda] ), fComps[role] = "Subject" )
    MEASURE _Measures[EV EBIT Subject] =
        CALCULATE ( MAX ( fComps[ev_ebit] ), fComps[role] = "Subject" )
    MEASURE _Measures[EV EBITDA Premium] =
        VAR s = [EV EBITDA Subject]  VAR m = [EV EBITDA Peer Median]
        RETURN DIVIDE ( s - m, m )
    MEASURE _Measures[EV EBIT Premium] =
        VAR s = [EV EBIT Subject]  VAR m = [EV EBIT Peer Median]
        RETURN DIVIDE ( s - m, m )
    MEASURE _Measures[EV EBITDA Ref] =
        "Median " & FORMAT ( [EV EBITDA Peer Median], "0.0" ) & "x · premium "
            & FORMAT ( [EV EBITDA Premium], "+0%;-0%" )
    MEASURE _Measures[EV EBIT Ref] =
        "Median " & FORMAT ( [EV EBIT Peer Median], "0.0" ) & "x · premium "
            & FORMAT ( [EV EBIT Premium], "+0%;-0%" )
    MEASURE _Measures[PE NTM Ref] =
        "Median " & FORMAT ( [PE NTM Peer Median], "0.0" ) & "x · premium "
            & FORMAT ( [PE NTM Premium], "+0%;-0%" )
    MEASURE _Measures[Comps Headline] =
        SELECTEDVALUE ( dCompany[ticker] ) & " trades at "
            & FORMAT ( [PE NTM Premium], "+0%;-0%" )
            & " to the peer median on calendarized NTM EPS"
EVALUATE
SUMMARIZECOLUMNS ( dCompany[ticker],
    "EBITDA x", [EV EBITDA Subject], "EBITDA ref", [EV EBITDA Ref],
    "EBIT x", [EV EBIT Subject], "EBIT ref", [EV EBIT Ref], "PE ref", [PE NTM Ref] )
```
   (The .pbix built 2026-12-07 defines the two Premium measures with inline VARs rather than via the Subject measures — same result.) Formats: Subject and Peer Median measures `0.0"x"`; Premium measures custom `+0%;-0%;0%`; Ref and Headline measures are text. Check (COST): 32.48 / 39.92 · Median 13.4x · premium +143% · Median 18.6x · premium +114% (39.92 ÷ 18.61 − 1 = 1.145, shown +114%) · Median 23.2x · premium +100%.

8. **Model & sources measures (v3.3).** `Audit Value` formats each fValuation row by its unit code (one number format cannot show %, $/sh, $m and x together). `Status Line` replaces the original: it removes all filters on fValuation (row selections in the audit table, visual filters) and re-applies only the company, so it always finds the checks rows. It finds them by label, not metric key.

```
DEFINE
    MEASURE _Measures[Audit Value] =
        VAR v = MAX ( fValuation[value] )
        VAR u = MAX ( fValuation[unit] )
        RETURN
            IF ( ISBLANK ( v ), BLANK (),
                SWITCH ( TRUE (),
                    u = "%",           FORMAT ( v, "0.00%" ),
                    u = "x",           FORMAT ( v, "0.0" ) & "x",
                    u = "USD/sh",      FORMAT ( v, "#,##0.00" ),
                    u = "USD m",       FORMAT ( v, "#,##0" ),
                    u IN { "#", "flag" }, FORMAT ( v, "0" ),
                    LEFT ( u, 4 ) = "code", FORMAT ( v, "0" ),
                    FORMAT ( v, "#,##0.0000" ) ) )
    MEASURE _Measures[Status Line] =
        VAR t    = SELECTEDVALUE ( dCompany[ticker] )
        VAR chk  = CALCULATE ( MAX ( fValuation[value] ), REMOVEFILTERS ( fValuation ),
                       dCompany[ticker] = t, CONTAINSSTRING ( fValuation[label], "Model checks" ) )
        VAR warn = CALCULATE ( MAX ( fValuation[value] ), REMOVEFILTERS ( fValuation ),
                       dCompany[ticker] = t, CONTAINSSTRING ( fValuation[label], "Open warnings" ) )
        VAR f    = SELECTEDVALUE ( dCompany[model_file] )
        VAR d    = SELECTEDVALUE ( dCompany[file_modified] )
        RETURN
            "Model checks: " & IF ( chk = 1, "OK", "FAIL" )
            & " · open warnings: " & FORMAT ( warn, "0" )
            & " · model file: " & f
            & " (saved " & FORMAT ( d, "d mmm yyyy hh:mm" ) & ")"
EVALUATE
SUMMARIZECOLUMNS ( fValuation[metric], fValuation[case], fValuation[unit], "shown", [Audit Value] )
EVALUATE
{ CALCULATE ( [Status Line], dCompany[ticker] = "COST" ) }
```
   fValuation unit codes (COST model v2): `%`, `x`, `USD/sh`, `USD m`, `#`, `flag`, `code`, `code (1 buy, 0 hold, −1 sell)`. An unlisted code falls through to 4 dp — if a row shows 4 decimals, add its code to the SWITCH. Check (COST): share_price 1,086.81 · dcf_ev Bear 116,249 · scenario_weight 25.00% · WACC 8.70% · implied WACC 5.37% · P/E NTM 46.5x · rating −1 · master_check 1; Status Line "Model checks: OK · open warnings: 2 · model file: EVE_Model_COST_v2.xlsx (saved 4 Dec 2026 15:52)".

## 4. Theme and canvas
View › Themes › Browse for themes › `EVE_PowerBI_theme.json`. Canvas 16:9 (1280 × 720). Arial, navy #1F3864 titles, light page background.

## 5. Pages (left to right)
Shared header on every page (copy-paste): text box with dynamic value [Report Title] (14 pt bold navy), [Selection Label] (10 pt grey); slicers top-right — `dCompany[ticker]` dropdown single-select, `dScenario[Scenario]` and `dPolicy[Policy Short]` as **Button slicers**, single-select, 3 columns. Button slicer format: Apply settings to › State **Selected** › Button fill #1F3864, callout font white; State **Default** › fill white, font dark grey. The classic Tile slicer has no selected-state colour (it comes from the theme), so use the Button slicer. View › Sync slicers: sync all three across all pages **and tick Visible for every page** (recheck after changing a slicer's type or field, or after adding a page; use one Advanced-options group name per slicer if sync breaks).

**1 · Overview**
- KPI row (Card (new), 8 callouts): Price · Target · Upside to Target · Exp Total Return · Rating (callout font colour fx → Field value → [Rating Color]) · DCF Value Weighted · Consensus Target Mean · PE NTM (reference label: PE NTM Peer Median).
- Football field (Stacked bar chart): Y = fFootball[label]; X = [FF Low] then [FF Width]. Format › Bars › series FF Low: transparency 100 % (invisible offset); FF Width navy. Visual filter `is_marker` = False. Analytics › X-axis constant line fx = [Price] ("Price", red dashed) and fx = [Target] ("Target", navy). X-axis start 200.
- Scenario values (Clustered column): X = fValuation[case], Y = [DCF Value]; visual filters metric = dcf_value_ps and case in Bear, Base, Bull, Weighted; constant line fx = [Price].
- "What the price implies" (Card (new), 5 callouts with reference labels): Implied WACC vs WACC · Implied Terminal Growth vs Terminal Growth · Implied EBIT Margin vs EBIT Margin Final Year · Implied Revenue CAGR vs Revenue CAGR Forecast · Value at Infinite RONIC vs Price. Subtitle: "Reverse DCF on the live Base case: inputs needed to justify $X (not affected by scenario slicer)".
- Optional polish: KPI cards have an empty lower half — trim height ~40 px.

**2 · Financials**
- Line and clustered column: X = dYear[fy_label]; columns [Revenue] with column legend fFinancials[period_type] (A navy, E light blue); line [EBIT Margin].
- Line chart: [EPS], [DPS] by fy_label. Line and column: [FCFF] columns, [ROIC] line. Clustered column: [Cash + STI], [Cash Returned].
- Matrix: rows dMetric[grp] › dMetric[display_name]; columns dYear[fy_label]; values [Fin Value]. Lines that exist only for the live case (cash, debt, CFO, FCF, dividends, buybacks, NWC, assets, equity) show forecasts only for the live scenario / policy — by design. Cash + ST investments, Cash returned and ROE show history from the derived actuals (§1.8) — fixed 2026-12-06. The FY2027 cash drop (20,207 → 12,299, Base · Special div.) is the year-1 special-dividend catch-up (model warning warn_payout).

**3 · Valuation** (layout in px, canvas 1280 × 720, 20 px margin, 15 px gap)

| Visual | X | Y | W | H |
|---|---|---|---|---|
| Target matrix | 20 | 100 | 615 | 300 |
| Cost of capital card A (Rf, ERP, Beta, Ke, after-tax Kd) | 645 | 100 | 615 | 145 |
| Cost of capital card B (Equity weight, WACC, g, RONIC, TV share) | 645 | 255 | 615 | 145 |
| EPS by cash policy (bar) | 20 | 415 | 300 | 285 |
| ROE by cash policy (bar) | 335 | 415 | 300 | 285 |
| Street card A (Consensus Low / Mean / High, Analysts) | 645 | 415 | 615 | 135 |
| Street card B (Target vs Consensus, Upside to Consensus, Recommended Cash Policy) | 645 | 565 | 615 | 135 |

- Target matrix: rows fCaseValuation[scenario]; columns fCaseValuation[cash_policy]; values [Case Target], [Case Return], [Case Rating]; Switch values to rows; subtotals off; text 11 pt. Edit interactions: Scenario and Cash policy slicers → None (always shows all 9 cases). Conditional formatting on Case Return: Build › Values › Case Return ▾ › Conditional formatting › Background colour › **Rules**, all bounds as **Number** (not Percent — Percent means percentile of range): −1 to < −0.15 light red #F4CCCC · −0.15 to < 0.15 grey #EDEDED · 0.15 to ≤ 10 light green #D9EAD3. Font colour Off on Case Target. Optional polish: Format › Specific column › Case Rating › Alignment Right (text is left-aligned by default and looks shifted one column).
- Cost of capital: two Card (new) visuals of 5 callouts each (one card with Columns = 5 does not wrap reliably in every Desktop build).
- Cash-policy comparison: two clustered bar charts, Y = dPolicy[Policy Short], X = [EPS Final Year] and [ROE Final Year] respectively (one chart would hide ROE next to EPS). Edit interactions: Cash policy slicer → None on both; Scenario filters normally. Check: Bear + Buybacks EPS ≈ $29.71; Base FY2036E EPS 41.43 / 38.37 / 41.96 and ROE 14.3% / 26.7% / 26.7% (Accumulate / Special div. / Buybacks). Special div. and Buybacks show equal ROE but different EPS — correct (same cash out, buybacks also cut shares).
- Street vs model: two cards; rename fields for this visual to Consensus Low / Mean / High; Display units None on consensus callouts.

**4 · Comps** (built 2026-12-07; same header and grid as Valuation; fComps is not affected by the scenario / cash-policy slicers — dScenario / dPolicy are disconnected)

| Visual | X | Y | W | H |
|---|---|---|---|---|
| Comps table | 20 | 100 | 845 | 285 |
| P/E NTM card | 880 | 100 | 185 | 285 |
| EV multiples card | 1075 | 100 | 185 | 285 |
| P/E NTM bar | 20 | 400 | 615 | 300 |
| EV/EBIT vs ROIC scatter | 645 | 400 | 615 | 300 |

- **Comps table:** fComps[company], ev_ebitda, ev_ebit, pe_lfy, pe_ntm, rev_growth, ebitda_margin, roic — all **fComps columns, Don't summarize** (not the `_Measures` [ROIC] / [EBITDA Margin] measures — those ignore the table rows and repeat one value). Headers: company · EV/EBITDA · EV/EBIT · P/E LFY · P/E NTM · Rev growth · EBITDA margin · ROIC. Totals off (the Peer median row is in the data). Sort P/E NTM descending (matches the bar chart). Conditional formatting: P/E NTM background gradient white → #8EA9DB (not full navy — black text unreadable). 11 pt.
- **P/E NTM card** (Card (new), 1 callout): [PE NTM] renamed "P/E NTM"; reference label [PE NTM Ref], reference-label Title Off. Card title "P/E NTM vs peer median".
- **EV multiples card** (Card (new), 2 callouts): [EV EBITDA Subject] / [EV EBIT Subject] renamed EV/EBITDA / EV/EBIT; reference labels [EV EBITDA Ref] / [EV EBIT Ref], each applied only to its own callout (Format › Reference labels › Apply settings to), Title Off. Card title "EV multiples vs peer median". Design rule: callouts are multiples (x); premium and median go together in the reference label — never a % callout next to an x reference label.
- **P/E NTM bar** (clustered bar): Y = fComps[company], X = Max of pe_ntm, sorted descending; Bars colour fx → Field value → [Comps Bar Color] (subject navy, Peer median gold, peers light blue); data labels `0.0"x"`; title "P/E NTM, calendarized"; axis titles off; no constant line (the median is its own bar).
- **EV/EBIT vs ROIC scatter:** X = Max of roic, Y = Max of ev_ebit, Values = fComps[company]; visual filter **company is not Peer median** (Basic filtering, Select all, untick Peer median) — or drag fComps[role] into Filters on this visual and tick Subject + Peer (role is not in the visual, so it has no filter card until added). Category labels on. Y-axis 10–45, X-axis 0–0.9. Analytics › Y constant line fx = [EV EBIT Peer Median], grey #7F7F7F dashed, label "Peer median 18.6x". **No trend line** — peer regressions are n/m (R² 0.00–0.01, model Comps rows 45–46). Subtitle: "R² ≈ 0, no trend line · TJX ROIC inflated by net cash". 7 points expected; TJX alone at far right (~79% ROIC).
- Interactions: defaults (clicking a bar highlights the company in the table and scatter).
- Check (COST, ValDate 25 Nov 2026): COST 32.5x / 39.9x / 52.4x / 46.5x; Peer median 13.4x / 18.6x / 26.6x / 23.2x; growth COST 10.1%, median 5.0%; ROIC COST 42.4%, median 15.6%, TJX 78.8%; P/E NTM order COST, WMT, PSMT, TJX, median, BJ, TGT, DG.
- [Comps Headline] ("COST trades at +100% to the peer median on calendarized NTM EPS") is kept in the model for the report; not on the page.

**5 · Model & sources** (built 2026-12-07; duplicate the Comps page to keep the header, then delete its visuals; fValuation and dCompany are not affected by the scenario / cash-policy slicers)

| Visual | X | Y | W | H |
|---|---|---|---|---|
| Model status (text box) | 20 | 100 | 615 | 85 |
| Models in feed folder (table) | 20 | 195 | 615 | 90 |
| Method notes (text box) | 20 | 295 | 615 | 405 |
| Valuation audit table | 645 | 100 | 615 | 600 |

- **Model status:** a **text box**, not Card (new) (Card (new) callouts don't wrap). Format text box › General › Title On, "Model status". Insert the value: in the text box click **+ Value**, type `Status Line` in "How would you calculate this value" (it is a Q&A box — dragging from the Data pane does not work), name it "Status", Save. Clicking the value token later reopens its editor, so the warnings footnote is a **separate small text box** placed under it (9 pt grey italic, background off): "Warnings reviewed: one Base driver outside its 10-yr range (justified in Assumptions col D); year-1 payout > 150% of NI from the special-dividend catch-up." Fallback if Q&A won't take the measure: Card (legacy) with Callout value Word wrap On, category label Off.
- **Models in feed folder** (table): dCompany ticker, val_date, model_file, file_modified, Don't summarize; headers Ticker · Valuation Date · Model File · Saved; sort Saved descending; totals off. **Edit interactions: Company slicer → None** (lists every model in the folder — spots stale or duplicate files). Drag the Model File column wider to fill the visual (no fit-to-width option).
- **Valuation audit table:** fValuation[case], metric, label, [Audit Value] (renamed "Value"), text; headers Case · Metric · Label · Value · Text; sort Metric A→Z (Shift+click Case for a second sort on recent builds); 10 pt. Expect **41 rows**. Edit interactions: audit table and Models table → None on the Model status text box (belt-and-braces; the v3.3 Status Line already ignores fValuation selections).
- **Method notes** (text box, ~10 pt, bold navy subheads):
  - Valuation method: DCF on FCFF; stock-based compensation treated as a cash cost; stub period + mid-year discounting · Terminal value by value-driver formula: NOPAT × (1 − g / RONIC) ÷ (WACC − g) · Scenarios Bear / Base / Bull weighted 25 / 50 / 25 · 12-month target = blended value × (1 + kₑ) − next-12-month DPS.
  - Comparables: LFY multiples from 10-K data; operating leases excluded from EV · NTM EPS calendarized: w × FY1 + (1 − w) × FY2, w = share of FY1 remaining at the valuation date (aligns Aug-FYE COST with Jan-FYE peers) · Peer regressions not meaningful (R² ≈ 0); premium reported, not regression-adjusted.
  - Data: Financials: SEC EDGAR 10-K (US GAAP) via the Step 1 pipeline · History rows for Cash + STI, cash returned and ROE derived in Power Query from 10-K actuals (src = derived) · Prices and consensus: Yahoo Finance as of the model's valuation date · Scenario / cash-policy slicers do not affect this page.
- Check (COST): status "Model checks: OK · open warnings: 2 · model file: EVE_Model_COST_v2.xlsx (saved 4 Dec 2026 15:52)"; Models table 1 row, val_date 25 Nov 2026; audit values WACC 8.70%, implied WACC 5.37%, P/E NTM 46.5x, weighted DCF 475.85, rating −1 / SELL, cash_policy_rec 2 / Special dividends.
- The 2 open warnings are soft checks (do not affect the master check): `warn_assump_flags` (one Base driver outside its 10-yr historical range — justification in Assumptions col D) and `warn_payout` (dividends + buybacks > 150% of NI in year 1 — expected under Special dividends). Both must be explained in the Step 4 report.

## 6. Save
1. **Save state:** slicers COST · **Base** · **Special div.** (the live policy); open the **Overview** tab. The .pbix and .pbit reopen in the state they were saved in.
2. File › Save As › `Step 3\EVE_Dashboard.pbix` (with data).
3. File › Export › **Power BI template** › description "EVE dashboard: set pModelFolder to the folder of saved model workbooks" › `Step 3\EVE_Dashboard_Template.pbit` (no data).
4. **Test the template:** close Desktop › double-click the .pbit (or File › Open report › file type *.pbit) › enter pModelFolder (no trailing backslash) › Load › privacy Organizational. It opens as "Untitled". Check Overview $1,086.81 · $485 · SELL · $476 · 46.5x; then close without saving. **Tested OK 2026-12-07.**

## 7. Refresh workflow
Model change in Excel → F9 → check Checks → Save → close → Power BI **Home › Refresh**. New company: save its model in the same folder → Refresh → it appears in the Company slicer.

## 8. Troubleshooting
- Expression.Error on `value` type: a text value other than "" reached the value column — check Output for #N/A or text in col I (Checks chk_output_errors).
- Empty case grid / target matrix: the workbook was saved before the data tables recalculated (calculation must be Automatic, not "except data tables"); recalc, save, refresh.
- File in use: close the workbook in Excel before refreshing.
- Duplicate rows for a company: two files with different names for the same ticker — fine (newest wins); delete stale copies to speed refresh.
- Slicer shows "Select one company": the measures assume one company; set the Company slicer to single select.
- Conditional-formatting rule shows a red ⓘ: a bound is set to Percent; switch to Number.
- Card (new) values truncated ("4.…"): too many callouts per row — split into two cards or lower Columns. For a long text measure use a text box with a dynamic value (wraps) instead.
- History blank for Cash + ST / Cash returned / ROE, or Cash returned = dividends only: a key in fFinancials step `K` does not match the Output metric names (check the Act0 step's metric list; row count table in §1.8).
- DAX query view squiggles on a pasted measure: query view needs `DEFINE` / `MEASURE _Measures[Name] =` / `EVALUATE`, not Model-view syntax `Name = …`.
- Comps premium shows −1: the median lookup is blank (DIVIDE(s, blank) − 1). Check `EVALUATE VALUES ( fComps[role] )` — the median row is "Peer median". v3.2 measures use DIVIDE(s − m, m) and return blank instead.
- **Find-and-replace in DAX query view** is case-insensitive and whole-text by default: replacing "Median" also renames measures and turns `MEDIAN(` into invalid text. Tick Match case + Match whole word, or edit by hand. If a measure was renamed by accident (e.g. "EV EBIT Peer Peer median"), rename it back in the Data pane (references update) or delete it.
- Comps table shows the subject ticker on every row: the field is fComps[ticker] (subject key) — use fComps[company].
- Audit value shows 4 decimals: its unit code is not in the Audit Value SWITCH — `EVALUATE VALUES ( fValuation[unit] )` and add it.
- Status shows "FAIL · open warnings: (blank)" on the page but OK in query view: a row selected in the audit table (or a visual filter) is cross-filtering the status. Use the v3.3 Status Line (REMOVEFILTERS on fValuation) and set Edit interactions → None.
- A DAX query view result shows "…": the column is narrow — hover or widen it. Measures that need one company return blanks in query view without `CALCULATE ( …, dCompany[ticker] = "COST" )`.
- Text box dynamic value: + Value opens a Q&A box — type the measure name. Clicking an existing value token reopens its editor; add surrounding text in a separate text box.
- Synced slicers missing on a page but the subtitle follows them: View › Sync slicers › tick **Visible** for that page.

## Design notes
- dScenario / dPolicy are disconnected: measures read SELECTEDVALUE (default Base / the live policy saved in the model). fFinancials keeps history once (scenario "Actual", policy "All") and forecasts per scenario × policy; [Fin Value] = actual rows + the selected scenario rows with policy "All" or the selected policy.
- Targets come from fCaseValuation (scenario × policy) — they barely move across scenarios because the blended value is probability-weighted; the scenario slicer moves forecasts and the scenario DCF value.
- Comps: NTM P/E is the headline multiple (calendarized; removes the ~7-month gap between COST's Aug FYE and the Jan-FYE peers); LFY multiples are shown for reference. The COST premium (P/E NTM +100%, EV/EBITDA +143%, EV/EBIT +114%) is not explained by ROIC or growth across peers (R² ≈ 0) — only WMT trades near COST; report it as a premium for scale, consistency and defensiveness that the DCF must justify, not a regression-adjusted multiple.
- Model backlog: the next Excel model version should export actual timeseries rows for cash_and_sti, cash_returned and roe; the Power Query derivation then skips them automatically (anti-join) and stays as a safety net. Consider exporting stable metric keys for master_check / warnings so Status Line can match on metric rather than label.
- **Status (2026-12-07): Step 3 complete.** All five pages (Overview, Financials, Valuation, Comps, Model & sources) built in Power BI Desktop and checked against the model (price 1,086.81; target 485 / 510; weighted DCF 475.85; Bear + Buybacks FY2036E EPS 29.71; derived actuals per §1.8; comps per §5.4; audit per §5.5). `EVE_Dashboard.pbix` saved in Base · Special div. on Overview; `EVE_Dashboard_Template.pbit` exported and tested. Next: Step 4 — investment report.
- Key numbers for Step 4 (COST, priced 25 Nov 2026, Base · Special div.): price $1,086.81 · 12-m target $485 (−55%) · exp. total return −52% · SELL · weighted DCF $475.85 (Bear 296.20 / Base 458.32 / Bull 690.56) · consensus mean $1,088 (low 770 / high 1,315, 36 analysts) · WACC 8.7% (Rf 4.85%, ERP 4.41%, beta 0.90, Ke 8.81%) · g 3.0% · RONIC 25% · TV 64.6% of EV · reverse DCF: implied WACC 5.4%, implied g 7.2%, implied EBIT margin 9.2% (model 3.9%), implied revenue CAGR 19.8% (model 6.4%) · P/E NTM 46.5x vs peer median 23.2x (+100%).