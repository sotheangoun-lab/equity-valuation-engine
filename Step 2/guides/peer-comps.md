# Step 2 — Peer comps

Peer financials come from the **same Step 1 pipeline** as the subject (US GAAP, latest 10-K, traceable to EDGAR), so subject and peers use identical definitions. Prices and consensus EPS come from Yahoo at `ValDate` through the queries in [market-and-beta.md](market-and-beta.md). The Comps tab reads everything by key.

| Query | Loads to | Returns |
|---|---|---|
| `qCompsData` | `CompsData!A1` | One row per ticker × item × year (`ticker|item|LFY` or `LFY-1`) from each peer's `<TICKER>_financials.xlsx` |
| `qCompsPx` | `CompsData!J1` | ticker, close on or before `ValDate`, as-of date |
| `qCompsCons` | `CompsData!P1` | consensus EPS FY1 / FY2 and fiscal-year ends (see market guide) |

## Peer selection
Peers are chosen for business similarity first and valuation relevance second, and the role of each peer is stated in the report. Tickers live in the yellow `tbl_peers` table on the Comps tab (up to 8) and in `companies/<TICKER>.yaml` for cloned models.

**Costco (COST, FYE Aug):** WMT Walmart · BJ BJ's Wholesale Club · PSMT PriceSmart · TGT Target · DG Dollar General · TJX TJX Companies.
- TJX is a *valuation-quality* peer (off-price, high ROIC, consistent growth, premium multiple), not a business peer.
- Rejected: KR (FY2025 EBIT margin depressed by one-offs → distorted multiples), ACI (same low-margin grocer issue), DLTR (discontinued operations after the Family Dollar sale), SFM (December year-end, specialty grocer).

**Home Depot (HD, FYE Jan):** LOW Lowe's · FND Floor & Decor · TSCO Tractor Supply · SITE SiteOne Landscape Supply · BLDR Builders FirstSource · SHW Sherwin-Williams.
- LOW is the closest business peer; FND and TSCO big-box specialty retail; SITE and BLDR the Pro-distribution channel that SRS and GMS brought into HD; SHW a valuation-quality peer.
- Watch: BLDR earnings halved in the housing downturn (inflated LFY P/E and EV/EBIT); LOW has negative book equity (ROE n/m); SHW and SITE are amortisation-heavy, so EV/EBITDA is the fairest multiple.
- Rejected: FERG (fiscal-year change leaves only a stale annual filing), GMS and BECN (acquired, no standalone filings), QXO (acquisition-driven), building-product manufacturers (suppliers, not retailers).

## Setup
1. Run the peers through Step 1: `evp run <PEER1> <PEER2> …`; check each QC sheet and add overrides in `config/overrides/<TICKER>.yaml` where needed. The files must sit in `Step 1/output` next to the subject's file (the query derives the folder from `SourcePath`).
2. In the model: Blank Query › Advanced Editor → paste `qCompsData`, then `qCompsPx` → rename exactly.
3. Close & Load To… › Only Create Connection; then Load To… › Table › `=CompsData!$A$1` and `=CompsData!$J$1`.
4. Close the peer `_financials.xlsx` files, then Refresh All. `Checks › H` (comps) should be OK.

## qCompsData
```
let
    Src     = Excel.CurrentWorkbook(){[Name = "SourcePath"]}[Content]{0}[Column1],
    Folder  = Text.BeforeDelimiter(Src, "\", {0, RelativePosition.FromEnd}),
    Peers   = Excel.CurrentWorkbook(){[Name = "tbl_peers"]}[Content],
    Tickers = List.Select(List.Transform(Peers[ticker], each if _ = null then "" else Text.Trim(Text.From(_))), each _ <> ""),
    Items   = {"revenue", "operating_income", "ebitda", "da", "net_income", "eps_diluted", "shares_diluted",
               "shares_outstanding_bs", "total_debt", "cash", "short_term_investments", "nci_equity",
               "total_equity", "income_tax", "pretax_income"},
    GetOne = (t as text) as table =>
        let
            Wb     = Excel.Workbook(File.Contents(Folder & "\" & t & "_financials.xlsx"), true),
            Tbl    = Wb{[Item = "tbl_data", Kind = "Table"]}[Data],
            Sel    = Table.SelectRows(Tbl, each List.Contains(Items, [item])),
            Keep   = Table.SelectColumns(Sel, {"item", "fiscal_year", "period_end", "value_scaled"}),
            Years  = List.Sort(List.Distinct(Keep[fiscal_year]), Order.Descending),
            Last2  = Table.SelectRows(Keep, each [fiscal_year] = Years{0} or (List.Count(Years) > 1 and [fiscal_year] = Years{1})),
            WithYr = Table.AddColumn(Last2, "yr", each if [fiscal_year] = Years{0} then "LFY" else "LFY-1", type text),
            WithT  = Table.AddColumn(WithYr, "ticker", each t, type text)
        in
            WithT,
    Parts = List.Transform(Tickers, each try GetOne(_) otherwise
                #table(type table [item = text, fiscal_year = number, period_end = date, value_scaled = number, yr = text, ticker = text],
                       {{"missing_file", null, null, null, "LFY", _}})),
    All   = Table.Combine(Parts),
    WithK = Table.AddColumn(All, "k", each [ticker] & "|" & [item] & "|" & [yr], type text),
    Out   = Table.TransformColumnTypes(
              Table.SelectColumns(WithK, {"k", "ticker", "item", "yr", "fiscal_year", "period_end", "value_scaled"}),
              {{"fiscal_year", Int64.Type}, {"period_end", type date}, {"value_scaled", type number}})
in
    Out
```

## qCompsPx
```
let
    ValDate = Date.From(Excel.CurrentWorkbook(){[Name = "ValDate"]}[Content]{0}[Column1]),
    Peers   = Excel.CurrentWorkbook(){[Name = "tbl_peers"]}[Content],
    Tickers = List.Select(List.Transform(Peers[ticker], each if _ = null then "" else Text.Trim(Text.From(_))), each _ <> ""),
    OnePx = (t as text) as list =>
        let
            Px  = try fnYahooChart(t, Date.AddDays(ValDate, -14), ValDate, "1d") otherwise null,
            Sel = if Px = null then null else Table.SelectRows(Px, each [date] <= ValDate),
            Row = if Sel = null or Table.RowCount(Sel) = 0 then null else Table.Last(Table.Sort(Sel, {{"date", Order.Ascending}}))
        in
            {t, if Row = null then null else Row[close], if Row = null then null else Row[date]},
    Out = #table(type table [ticker = text, price = number, as_of = date], List.Transform(Tickers, OnePx))
in
    Out
```

## Comps tab layout
- `tbl_peers` (yellow) A6:B13; subject label in B17.
- Main table: header row 16, subject row 17, peers 18–25. Columns: ticker · company · FYE · price · shares · market cap · debt · cash & STI · NCI · EV · revenue · growth · EBITDA · margin · EBIT · margin · net income · EPS · ROIC · EV/Sales · EV/EBITDA · EV/EBIT · P/E LFY · consensus EPS FY1 / FY2 · EPS NTM · **P/E NTM** · EPS growth · source · **include in stats (1/0, yellow)**.
- Statistics (rows 26–31) use included peers only: mean, median, 25th, 75th percentile, high, low; row 32 subject premium to the median.
- Implied value (rows 37–41): EV/EBITDA, EV/EBIT, P/E LFY and P/E NTM at the 25th / median / 75th percentile, bridged with the subject's own debt, cash and NCI → `CompsValueLow / Mid / High` for the football field.
- Regressions (rows 45–46): EV/EBIT on ROIC and on revenue growth. Reported as "n/m" when the slope is not positive or R² < 0.30 — with six or seven peers, a weak fit is the normal result, and the report then states the premium instead of regression-adjusting it.

## Method notes
- **NTM P/E is calendarized** so different fiscal year-ends compare on the same twelve months: w = share of FY1 remaining at `ValDate` = MAX(0, MIN(1, (FY1 end − ValDate) / 365)); EPS NTM = w × FY1 + (1 − w) × FY2 (FY1 alone if FY2 is missing and w ≥ 0.5). It is the headline multiple.
- **LFY multiples** use the latest 10-K and are not calendarized: for COST (August year-end) most peers end in January, about seven months apart; for HD the gap is about a month.
- **Operating leases** are excluded from EV and debt (EBITDA is after rent), consistent with the DCF; lease-heavy peers would look cheaper on EV/EBITDAR.
- **ROIC** in comps is on a financing basis (EBIT × (1 − 25%) ÷ (equity + debt − cash)), the same for subject and peers; it differs from the operating ROIC used in the DCF.
- Comps carry no weight in the 12-month target (DCF weight 100%); they cross-check the DCF and appear on the football field.
