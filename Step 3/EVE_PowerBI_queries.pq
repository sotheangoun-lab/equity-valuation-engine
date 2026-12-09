// =====================================================================================
// EVE — Step 3 Power BI template · Power Query (M) · v3.3 (2026-12-07) — matches EVE_Dashboard.pbix
// v3.3: dPolicy includes the Policy Short display column (was added by hand in the UI, guide §1.7).
// v3.1: fFinancials derived actuals (cash_and_sti, cash_returned, roe); unreadable files stop the refresh.
// Reads tbl_output from every model workbook in one folder (one company per file).
// For each query below: Home › Transform data › New Source › Blank Query › Advanced Editor
// › paste the block between the ---- lines › Done › rename the query exactly as its title.
// Load settings: fnReadOutput and qOutputAll → right-click › untick "Enable load".
// =====================================================================================


// ---- pModelFolder  (create with Home › Manage Parameters › New: Type = Text) ----------
// Current value: the folder that holds the saved model files, e.g.
//   D:\Projects\Equity Valuation Engine\Step 2\models
// (or paste this into a Blank Query and rename it pModelFolder)
"D:\Projects\Equity Valuation Engine\Step 2\models" meta [IsParameterQuery = true, Type = "Text", IsParameterQueryRequired = true]


// ---- fnReadOutput -------------------------------------------------------------------
(content as binary) as table =>
let
    Wb = Excel.Workbook(content, null, true),
    T  = Wb{[Item = "tbl_output", Kind = "Table"]}[Data]
in
    T


// ---- qOutputAll  (staging — Enable load OFF) ------------------------------------------
let
    Source   = Folder.Files(pModelFolder),
    Xlsx     = Table.SelectRows(Source, each Text.Lower([Extension]) = ".xlsx" and not Text.StartsWith([Name], "~$")),
    // v3.1: a file that cannot be opened (open in Excel, OneDrive still syncing) stops the refresh
    // with its name instead of silently loading 0 rows; workbooks without tbl_output are skipped
    Read     = Table.AddColumn(Xlsx, "r", each try fnReadOutput([Content])),
    Bad      = Table.SelectRows(Read, each [r][HasError] and [r][Error][Reason] <> "Expression.Error")[Name],
    Good     = Table.AddColumn(Table.SelectRows(Read, each not [r][HasError]), "t", each [r][Value]),
    Ok       = if not List.IsEmpty(Bad) then
                   error Error.Record("EVE: model file could not be read",
                       "Close it in Excel (or wait for OneDrive to sync), then refresh: " & Text.Combine(Bad, ", "))
               else if Table.IsEmpty(Good) then
                   error Error.Record("EVE: no model found",
                       "No workbook with a tbl_output table in " & pModelFolder)
               else Good,
    Files    = Table.SelectColumns(Ok, {"Name", "Date modified", "t"}),
    Cols     = {"ticker", "val_date", "section", "metric", "label", "case", "fiscal_year", "period_type",
                "value", "text", "unit", "source", "cash_policy"},
    Expanded = Table.ExpandTableColumn(Files, "t", Cols),
    // Excel writes formula blanks ("") as empty text — make them real nulls before typing
    NoBlank  = Table.ReplaceValue(Expanded, "", null, Replacer.ReplaceValue, Cols),
    Typed    = Table.Buffer(Table.TransformColumnTypes(NoBlank, {
                   {"ticker", type text}, {"section", type text}, {"metric", type text}, {"label", type text},
                   {"case", type text}, {"period_type", type text}, {"text", type text}, {"unit", type text},
                   {"source", type text}, {"cash_policy", type text}, {"value", type number},
                   {"fiscal_year", Int64.Type}, {"val_date", type date}})),
    // newest file per ticker wins, so older versions can stay in the folder
    Latest   = Table.Group(Typed, {"ticker"}, {{"keep_file", each
                   List.First(Table.Sort(Table.Distinct(Table.SelectColumns(_, {"Name", "Date modified"})),
                   {{"Date modified", Order.Descending}})[Name]), type text}}),
    Joined   = Table.NestedJoin(Typed, {"ticker", "Name"}, Latest, {"ticker", "keep_file"}, "k", JoinKind.Inner),
    Out      = Table.RemoveColumns(Joined, {"k"})
in
    Out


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

// ---- fValuation ----------------------------------------------------------------------
let
    V   = Table.SelectRows(qOutputAll, each [section] = "valuation"),
    Out = Table.SelectColumns(V, {"ticker", "metric", "label", "case", "value", "text", "unit"})
in
    Out


// ---- fFootball  (one row per bar: low / high / point / width) -------------------------
let
    Order = {"ff_52w", "ff_consensus", "ff_ev_ebitda", "ff_ev_ebit", "ff_pe", "ff_dcf_sens", "ff_dcf_scen", "ff_target", "ff_price"},
    F     = Table.SelectRows(qOutputAll, each [section] = "football_field"),
    Lbl   = Table.Group(F, {"ticker", "metric"}, {{"label", each List.First([label]), type text}}),
    P     = Table.Pivot(Table.SelectColumns(F, {"ticker", "metric", "case", "value"}), {"Low", "High", "Point"}, "case", "value", List.Max),
    J     = Table.NestedJoin(Lbl, {"ticker", "metric"}, P, {"ticker", "metric"}, "p", JoinKind.LeftOuter),
    E     = Table.ExpandTableColumn(J, "p", {"Low", "High", "Point"}, {"low", "high", "point"}),
    T     = Table.TransformColumnTypes(E, {{"low", type number}, {"high", type number}, {"point", type number}}),
    W     = Table.AddColumn(T, "width", each if [low] = null or [high] = null then null else [high] - [low], type number),
    Srt   = Table.AddColumn(W, "sort", each let i = List.PositionOf(Order, [metric]) in if i < 0 then 99 else i, Int64.Type),
    Mark  = Table.AddColumn(Srt, "is_marker", each List.Contains({"ff_target", "ff_price"}, [metric]), type logical)
in
    Mark


// ---- fComps  (one row per company in the peer table, multiples as columns) ------------
let
    Mets = {"ev", "rev_growth", "ebitda_margin", "roic", "ev_sales", "ev_ebitda", "ev_ebit", "pe_lfy", "pe_ntm"},
    C    = Table.SelectRows(qOutputAll, each [section] = "comps" and [case] <> null),
    Flag = Table.Group(C, {"ticker", "case"}, {{"flag", each List.Max(List.RemoveNulls([text])), type text}}),
    P    = Table.Pivot(Table.SelectColumns(Table.SelectRows(C, each List.Contains(Mets, [metric])),
               {"ticker", "case", "metric", "value"}), Mets, "metric", "value", List.Max),
    T    = Table.TransformColumnTypes(P, List.Transform(Mets, each {_, type number})),
    J    = Table.NestedJoin(T, {"ticker", "case"}, Flag, {"ticker", "case"}, "f", JoinKind.LeftOuter),
    E    = Table.ExpandTableColumn(J, "f", {"flag"}),
    R    = Table.RenameColumns(E, {{"case", "company"}}),
    Role = Table.AddColumn(R, "role", each
               if [company] = [ticker] then "Subject"
               else if [company] = "Peer median" then "Peer median"
               else if [flag] = "excluded" then "Excluded peer" else "Peer", type text)
in
    Role


// ---- fCaseValuation  (target / return / rating for every scenario × cash policy) ------
let
    V   = Table.SelectRows(qOutputAll, each [section] = "case_grid" and [period_type] = "V"),
    Num = Table.Pivot(Table.SelectColumns(Table.SelectRows(V, each [metric] <> "rating"),
              {"ticker", "case", "cash_policy", "metric", "value"}), {"target_price", "exp_total_return"}, "metric", "value", List.Max),
    Rat = Table.RenameColumns(Table.SelectColumns(Table.SelectRows(V, each [metric] = "rating"),
              {"ticker", "case", "cash_policy", "text"}), {{"text", "rating"}}),
    J   = Table.NestedJoin(Num, {"ticker", "case", "cash_policy"}, Rat, {"ticker", "case", "cash_policy"}, "r", JoinKind.LeftOuter),
    E   = Table.ExpandTableColumn(J, "r", {"rating"}),
    R   = Table.RenameColumns(E, {{"case", "scenario"}}),
    T   = Table.TransformColumnTypes(R, {{"target_price", type number}, {"exp_total_return", type number}, {"rating", type text}}),
    S1  = Table.AddColumn(T, "scenario_sort", each List.PositionOf({"Bear", "Base", "Bull"}, [scenario]) + 1, Int64.Type),
    Out = Table.AddColumn(S1, "policy_sort", each List.PositionOf({"Accumulate cash", "Special dividends", "Extra buybacks"}, [cash_policy]) + 1, Int64.Type)
in
    Out


// ---- dCompany ------------------------------------------------------------------------
let
    G = Table.Group(qOutputAll, {"ticker"}, {
            {"val_date", each List.Max([val_date]), type date},
            {"model_file", each List.First([Name]), type text},
            {"file_modified", each List.Max([#"Date modified"]), type datetime}})
in
    G


// ---- dYear ---------------------------------------------------------------------------
let
    Y  = List.Sort(List.Distinct(List.RemoveNulls(fFinancials[fiscal_year]))),
    T  = Table.TransformColumnTypes(Table.FromList(Y, Splitter.SplitByNothing(), {"fiscal_year"}), {{"fiscal_year", Int64.Type}}),
    L  = Table.AddColumn(T, "fy_label", each "FY" & Text.From([fiscal_year]), type text)
in
    L


// ---- dMetric  (display names, groups and order for the financial lines) ---------------
let
    Cat = #table(type table [metric = text, display = text, grp = text, sort = Int64.Type], {
        {"revenue", "Revenue", "Income statement", 1}, {"gross_profit", "Gross profit", "Income statement", 2},
        {"ebitda", "EBITDA", "Income statement", 3}, {"operating_income", "EBIT", "Income statement", 4},
        {"nopat", "NOPAT", "Income statement", 5}, {"net_income", "Net income", "Income statement", 6},
        {"eps_diluted", "Diluted EPS", "Per share", 10}, {"dps", "DPS (incl. special)", "Per share", 11},
        {"shares_diluted", "Diluted shares (m)", "Per share", 12},
        {"cfo", "Cash from operations", "Cash flow", 20}, {"capex", "Capex", "Cash flow", 21}, {"fcf", "Free cash flow", "Cash flow", 22},
        {"fcff", "FCFF", "Cash flow", 23}, {"dividends_paid", "Dividends paid", "Cash flow", 24}, {"buybacks", "Share buybacks", "Cash flow", 25},
        {"cash_returned", "Cash returned", "Cash flow", 26},
        {"cash", "Cash", "Balance sheet", 30}, {"short_term_investments", "Short-term investments", "Balance sheet", 31},
        {"cash_and_sti", "Cash + ST investments", "Balance sheet", 32}, {"net_working_capital", "Net working capital", "Balance sheet", 33},
        {"total_assets", "Total assets", "Balance sheet", 34}, {"total_debt", "Total debt (ex leases)", "Balance sheet", 35},
        {"total_equity", "Total equity", "Balance sheet", 36},
        {"roic", "ROIC", "Returns", 40}, {"roe", "ROE", "Returns", 41}}),
    Seen = Table.Distinct(Table.SelectColumns(fFinancials, {"metric", "unit"}), {"metric"}),
    J    = Table.NestedJoin(Seen, {"metric"}, Cat, {"metric"}, "c", JoinKind.LeftOuter),
    E    = Table.ExpandTableColumn(J, "c", {"display", "grp", "sort"}),
    Fill = Table.ReplaceValue(Table.ReplaceValue(E, null, "Other", Replacer.ReplaceValue, {"grp"}), null, 99, Replacer.ReplaceValue, {"sort"}),
    Out  = Table.AddColumn(Fill, "display_name", each if [display] = null then [metric] else [display], type text)
in
    Table.RemoveColumns(Out, {"display"})


// ---- dScenario  (slicer — no relationship) -------------------------------------------
#table(type table [Scenario = text, Sort = Int64.Type], {{"Bear", 1}, {"Base", 2}, {"Bull", 3}})


// ---- dPolicy  (slicer — no relationship) ---------------------------------------------
// Policy must match the fact tables' policy text exactly; Policy Short is for the button slicers.
// Model view: sort Policy and Policy Short by Sort.
#table(type table [Policy = text, Sort = Int64.Type, #"Policy Short" = text], {
    {"Accumulate cash", 1, "Accumulate"}, {"Special dividends", 2, "Special div."}, {"Extra buybacks", 3, "Buybacks"}})
