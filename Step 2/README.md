# Step 2 — Excel valuation model

One standard Excel model per company: 3-statement forecast, DCF, reverse DCF, trading comps, Bear / Base / Bull scenarios and three cash-return policies. It reads the Step 1 output (`Step 1/output/<TICKER>_financials.xlsx`) through Power Query and writes one long table, `tbl_output`, that feeds the Power BI dashboard (Step 3) and the report generator (Step 4).

| File | What it is |
|---|---|
| `Models/EVE_Model_COST_v2.xlsx` | Costco (FYE Aug) — reference model used for the published report |
| `Models/EVE_Model_HD_v2.xlsx` | Home Depot (FYE Jan) — first company cloned with `new_company.py` |
| `new_company.py` | Clones the latest working model for a new ticker from a YAML of company inputs |
| `companies/<TICKER>.yaml` | Every company-specific input in one file — peers, manual market inputs with sources, Bear / Base / Bull drivers with rationale, debt maturities, special dividends, labels (`COST.yaml`, `HD.yaml`) |
| `guides/` | [Model conventions](guides/model-conventions.md) · [Market data, consensus and beta](guides/market-and-beta.md) (Power Query code) · [Peer comps](guides/peer-comps.md) (peer selection, queries, method) |

## Model map

| Tabs | Purpose |
|---|---|
| Cover · Inputs · Market · Beta | Controls (scenario, cash policy), valuation date, live price / consensus / beta queries |
| Data · Hist_Analysis | Step 1 data by key + fiscal year; 10-year margin, growth and return history |
| Assumptions · IS · BS · CF · Schedules | Live / Bear / Base / Bull drivers; 10-year forecast with revolver and cash engine |
| WACC · DCF · RevDCF | CAPM cost of capital; FCFF DCF (mid-year, value-driver terminal value); reverse DCF solvers |
| Comps · CompsData | Peer multiples (EV/EBITDA, EV/EBIT, P/E LFY and NTM) from the same Step 1 pipeline |
| Valuation · CaseGrid | Scenario-weighted value, 12-month target and rating; 3 scenarios × 3 cash policies |
| Checks · Output | ~80 integrity checks rolled into `MasterCheck`; `tbl_output` (1,494 rows) for Power BI and Step 4 |

## Conventions
- Lookups by item key + fiscal year, never by cell position. USD millions; shares in millions; per-share in USD.
- Colour code: blue = reported (pipeline), black = formula, green = link to another sheet or query, yellow fill = manual input (the only cells to type into).
- Iterative calculation on (interest on cash is circular) and calculation set to Automatic so both data tables recalculate.

## Add a company
```
python -m evpipe run HD                      # Step 1, from "Step 1"
cd "Step 2"
python new_company.py --source "Models\EVE_Model_COST_v2.xlsx" --config companies\HD.yaml --out "Models\EVE_Model_HD_v2.xlsx"
```
Then in Excel: point Inputs › SourcePath to your local Step 1 output, **Data › Refresh All → F9 → check Checks → Save**.

**Rebuild test (2026-12-09).** Each model can be regenerated from the other: `--source Models\EVE_Model_HD_v2.xlsx --config companies\COST.yaml` reproduces the published COST model — every timeseries, valuation, football-field and comps row in `tbl_output`, and all 290 CaseGrid rows in each of Bear / Base / Bull (DCF $296.20 / $458.32 / $690.56), match to machine precision; rebuilding HD from the COST model matches the saved HD model the same way. So a company's model is fully defined by the template plus its YAML file.
