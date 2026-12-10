# Step 2 — Market data, consensus and beta (Power Query)

Live inputs come from Yahoo Finance through Power Query. Every query reads `Ticker` and `ValDate` from the workbook, so the same queries work for any company. If a query fails, the Market tab falls back to the yellow manual value and `Checks › info_market_manual` counts how many inputs are manual.

| Query | Type | Loads to | Returns |
|---|---|---|---|
| `fnYahooChart` | function | connection only | Daily or monthly prices for any ticker between two dates (chart endpoint, no cookie) |
| `pCookieFile` | parameter | connection only | Path to a local text file holding the Yahoo `A3` cookie |
| `fnYahooSummary` | function | connection only | quoteSummary record for a ticker (cookie + crumb) |
| `qConsensus` | table | connection only (appended inside `qMarket`) | Consensus target low / mean / high / median / number of analysts; EPS FY1 / FY2 |
| `qMarket` | table | `Market!K4` | share price, 10-yr yield (^TNX), 3-month T-bill (^IRX), 52-week high / low + the consensus rows |
| `qBeta` | table | `Beta!A1` | 61 month-start prices for the stock and ^GSPC (60 monthly returns) |
| `qCompsCons` | table | `CompsData!P1` | Consensus EPS FY1 / FY2, fiscal-year ends and analyst count for the subject and each peer |

## Setup (Excel for Windows)
1. Data › Get Data › Query Options › Current Workbook › Privacy › **Ignore the Privacy Levels** (the queries combine workbook cells with web data).
2. Data › Get Data › From Other Sources › **Blank Query** › Advanced Editor → paste each query → rename it exactly.
3. Close & Load To… › **Only Create Connection** for the functions, the parameter and `qConsensus`.
4. Load `qMarket` to `=Market!$K$4`, `qBeta` to `=Beta!$A$1`, `qCompsCons` to `=CompsData!$P$1` (Table › Existing worksheet). Load a table to empty cells only — loading over occupied cells shifts the sheet.
5. Web access to `query1` / `query2.finance.yahoo.com`: **Anonymous**.
6. Data › **Refresh All**. Market column E should read "Live: …" for the price, rates, 52-week range and consensus; Beta H5 = 60 returns.
7. To revalue: change `ValDate` → Refresh All. Update the equity risk premium monthly (Damodaran implied ERP).

## Yahoo cookie (needed for consensus only)
1. In a private browser window (signed out) open `finance.yahoo.com/quote/<TICKER>` → developer tools › Application › Cookies › `https://finance.yahoo.com` → copy the value of **A3**.
2. Save one line `A3=<value>` in a text file **outside the repository and outside any synced folder**, and point `pCookieFile` to it. Never commit or share it.
3. When Yahoo rejects it (401, "Invalid Crumb", "Invalid Cookie"), copy a fresh A3. A 429 is a rate limit — wait and retry.

## fnYahooChart
```
(ticker as text, startDate as date, endDate as date, interval as text) as table =>
let
    ToUnix = (d as date) as number =>
        Duration.TotalSeconds(DateTime.From(d) - #datetime(1970, 1, 1, 0, 0, 0)),
    Raw = Web.Contents(
        "https://query1.finance.yahoo.com",
        [
            RelativePath = "v8/finance/chart/" & Uri.EscapeDataString(ticker),
            Query = [
                period1 = Text.From(ToUnix(startDate)),
                period2 = Text.From(ToUnix(Date.AddDays(endDate, 1))),
                interval = interval,
                includeAdjustedClose = "true",
                events = "div,splits"
            ],
            Headers = [#"User-Agent" = "Mozilla/5.0"]
        ]
    ),
    Json = Json.Document(Raw),
    Result = Json[chart][result]{0},
    Stamps = Result[timestamp],
    Quote = Result[indicators][quote]{0},
    AdjList = try Result[indicators][adjclose]{0}[adjclose] otherwise Quote[close],
    Tbl = Table.FromColumns({Stamps, Quote[close], AdjList}, {"ts", "close", "adjclose"}),
    WithDate = Table.AddColumn(Tbl, "date",
        each Date.From(#datetime(1970, 1, 1, 0, 0, 0) + #duration(0, 0, 0, [ts])), type date),
    Clean = Table.SelectRows(WithDate, each [close] <> null),
    Out = Table.TransformColumnTypes(
        Table.SelectColumns(Clean, {"date", "close", "adjclose"}),
        {{"close", type number}, {"adjclose", type number}})
in
    Out
```

## pCookieFile
```
"C:\path\outside\the\repo\yahoo_cookie.txt" meta [IsParameterQuery = true, Type = "Text", IsParameterQueryRequired = true]
```

## fnYahooSummary
```
(ticker as text, modules as text) as record =>
let
    Cookie = Text.Trim(Text.FromBinary(File.Contents(pCookieFile))),
    Hdr    = [#"User-Agent" = "Mozilla/5.0", Cookie = Cookie],
    Crumb  = Text.Trim(Text.FromBinary(Web.Contents("https://query2.finance.yahoo.com",
                [RelativePath = "v1/test/getcrumb", Headers = Hdr]))),
    Raw    = Web.Contents("https://query2.finance.yahoo.com",
                [RelativePath = "v10/finance/quoteSummary/" & Uri.EscapeDataString(ticker),
                 Query = [modules = modules, crumb = Crumb],
                 Headers = Hdr]),
    Result = Json.Document(Raw)[quoteSummary][result]{0}
in
    Result
```

## qConsensus (subject; key / value shape — qMarket appends it)
```
let
    Ticker = Excel.CurrentWorkbook(){[Name = "Ticker"]}[Content]{0}[Column1],
    S      = fnYahooSummary(Ticker, "financialData,earningsTrend"),
    Fd     = S[financialData],
    Raw    = (f as text) as nullable number =>
                let v = Record.FieldOrDefault(Fd, f, null)
                in if v = null then null else Record.FieldOrDefault(v, "raw", null),
    Trend  = Record.FieldOrDefault(Record.FieldOrDefault(S, "earningsTrend", []), "trend", {}),
    EpsFor = (p as text) as nullable number =>
                let m = List.Select(Trend, each [period] = p)
                in if List.IsEmpty(m) then null
                   else Record.FieldOrDefault(Record.FieldOrDefault(m{0}[earningsEstimate], "avg", []), "raw", null),
    N      = Raw("numberOfAnalystOpinions"),
    AsOf   = Date.From(DateTime.LocalNow()),
    Src    = "Yahoo Finance consensus, " & (if N = null then "?" else Text.From(N)) & " analysts, at refresh",
    Out = #table(
        type table [key = text, value = number, units = text, as_of = date, source = text],
        {
            {"tp_consensus_low",    Raw("targetLowPrice"),    "$/sh", AsOf, Src},
            {"tp_consensus_mean",   Raw("targetMeanPrice"),   "$/sh", AsOf, Src},
            {"tp_consensus_high",   Raw("targetHighPrice"),   "$/sh", AsOf, Src},
            {"tp_consensus_median", Raw("targetMedianPrice"), "$/sh", AsOf, Src},
            {"tp_consensus_n",      N,                        "#",    AsOf, Src},
            {"eps_cons_fy1", EpsFor("0y"),  "$/sh", AsOf, "Yahoo earningsTrend, current FY avg estimate"},
            {"eps_cons_fy2", EpsFor("+1y"), "$/sh", AsOf, "Yahoo earningsTrend, next FY avg estimate"}
        })
in
    Out
```

## qMarket
```
let
    Ticker  = Excel.CurrentWorkbook(){[Name = "Ticker"]}[Content]{0}[Column1],
    ValDate = Date.From(Excel.CurrentWorkbook(){[Name = "ValDate"]}[Content]{0}[Column1]),
    Start   = Date.AddDays(ValDate, -14),
    LastOnOrBefore = (t as table) as record =>
        Table.Last(Table.Sort(Table.SelectRows(t, each [date] <= ValDate), {{"date", Order.Ascending}})),
    Px  = LastOnOrBefore(fnYahooChart(Ticker, Start, ValDate, "1d")),
    Tnx = LastOnOrBefore(fnYahooChart("^TNX", Start, ValDate, "1d")),
    Irx = LastOnOrBefore(fnYahooChart("^IRX", Start, ValDate, "1d")),
    Yr  = Table.SelectRows(fnYahooChart(Ticker, Date.AddDays(ValDate, -365), ValDate, "1d"), each [date] <= ValDate),
    Hi  = List.Max(Yr[close]),
    Lo  = List.Min(Yr[close]),
    ToRate = (v as number) as number => if v > 20 then v / 1000 else v / 100,
    Base = #table(
        type table [key = text, value = number, units = text, as_of = date, source = text],
        {
            {"share_price", Px[close], "$/sh", Px[date], "Yahoo Finance " & Ticker & " close"},
            {"rf_10y", ToRate(Tnx[close]), "%", Tnx[date], "Yahoo Finance ^TNX (CBOE 10-yr Treasury yield)"},
            {"tbill_3m", ToRate(Irx[close]), "%", Irx[date], "Yahoo Finance ^IRX (13-week T-bill)"},
            {"px_52w_high", Hi, "$/sh", Px[date], "Yahoo Finance " & Ticker & " max daily close, 12 months to ValDate"},
            {"px_52w_low", Lo, "$/sh", Px[date], "Yahoo Finance " & Ticker & " min daily close, 12 months to ValDate"}
        }),
    Empty = #table(type table [key = text, value = number, units = text, as_of = date, source = text], {}),
    Cons  = try Table.SelectColumns(Table.Buffer(qConsensus), {"key", "value", "units", "as_of", "source"}) otherwise Empty,
    Out   = Table.Combine({Base, Cons})
in
    Out
```
The `try … otherwise Empty` guard keeps qMarket loading its five market rows even when the consensus call fails — so a missing consensus usually means the cookie expired, not that qMarket is broken.

## qCompsCons (subject + peers)
```
let
    Ticker = Excel.CurrentWorkbook(){[Name = "Ticker"]}[Content]{0}[Column1],
    Peers  = List.Select(Excel.CurrentWorkbook(){[Name = "tbl_peers"]}[Content][ticker], each _ <> null and _ <> ""),
    All    = List.Distinct({Ticker} & Peers),
    GetOne = (t as text) as record =>
        let
            S     = try fnYahooSummary(t, "earningsTrend") otherwise [],
            Trend = Record.FieldOrDefault(Record.FieldOrDefault(S, "earningsTrend", []), "trend", {}),
            Pick  = (p as text) as record =>
                        let m = List.Select(Trend, each [period] = p) in if List.IsEmpty(m) then [] else m{0},
            Est   = (r as record, f as text) =>
                        Record.FieldOrDefault(Record.FieldOrDefault(Record.FieldOrDefault(r, "earningsEstimate", []), f, []), "raw", null),
            Fy1 = Pick("0y"), Fy2 = Pick("+1y")
        in
            [ticker = t,
             eps_fy1 = Est(Fy1, "avg"), fy1_end = Record.FieldOrDefault(Fy1, "endDate", null),
             eps_fy2 = Est(Fy2, "avg"), fy2_end = Record.FieldOrDefault(Fy2, "endDate", null),
             n_analysts = Est(Fy1, "numberOfAnalysts")],
    Tbl   = Table.FromRecords(List.Transform(All, GetOne)),
    Typed = Table.TransformColumnTypes(Tbl, {{"ticker", type text}, {"eps_fy1", type number}, {"fy1_end", type date},
                                             {"eps_fy2", type number}, {"fy2_end", type date}, {"n_analysts", Int64.Type}}),
    Out   = Table.AddColumn(Typed, "as_of", each Date.From(DateTime.LocalNow()), type date)
in
    Out
```

## qBeta
```
let
    Ticker     = Excel.CurrentWorkbook(){[Name = "Ticker"]}[Content]{0}[Column1],
    ValDate    = Date.From(Excel.CurrentWorkbook(){[Name = "ValDate"]}[Content]{0}[Column1]),
    EndMonth   = Date.AddMonths(Date.StartOfMonth(ValDate), -1),   // last complete month
    StartMonth = Date.AddMonths(EndMonth, -60),                    // 61 prices -> 60 returns
    Stock = fnYahooChart(Ticker, StartMonth, Date.EndOfMonth(EndMonth), "1mo"),
    Index = fnYahooChart("^GSPC", StartMonth, Date.EndOfMonth(EndMonth), "1mo"),
    Joined   = Table.NestedJoin(Stock, {"date"}, Index, {"date"}, "idx", JoinKind.Inner),
    Expanded = Table.ExpandTableColumn(Joined, "idx", {"adjclose"}, {"mkt_adjclose"}),
    Kept     = Table.SelectRows(Expanded, each [date] >= StartMonth and [date] <= EndMonth),
    Out      = Table.Sort(Table.SelectColumns(Kept, {"date", "adjclose", "mkt_adjclose"}), {{"date", Order.Ascending}})
in
    Out
```

## Method notes
- **Share price:** close on the last trading day on or before `ValDate`; 52-week range from the same daily closes.
- **Beta:** 60 monthly simple returns of dividend-adjusted closes against ^GSPC (the convention behind most published 5-year monthly betas), Blume-adjusted (0.67 × raw + 0.33). The regression replaces the manual beta once ≥ 36 returns exist.
- **Risk-free rate:** ^TNX tracks the 10-year Treasury within a few basis points; FRED DGS10 is the source of record. If they differ by more than ~5 bp, type DGS10 in the manual column.
- **Cost of debt:** risk-free rate + a market credit spread for the issuer's rating (e.g. FRED BAMLC0A3CA, ICE BofA Single-A US Corporate OAS, for an A-rated issuer), with the rating and its source recorded on the Market tab. An optional pre-tax override is available.
- **Consensus** is as of the refresh date, not `ValDate` (Market column D shows which). FY1 / FY2 follow each company's own fiscal year; the Comps tab calendarizes them to NTM before comparing companies.
- Yahoo endpoints are unofficial and can change or rate-limit. The model never depends on them: every live input has a manual fallback with a documented source.
