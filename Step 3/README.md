# Step 3 — Power BI dashboard

One Power BI template reads `tbl_output` from every saved Step 2 model in a folder and shows any company through a Company slicer, with Scenario (Bear / Base / Bull) and Cash-policy slicers on every page.

| File | What it is |
|---|---|
| `EVE_Dashboard.pbix` | Working dashboard (COST and HD loaded; saved on COST · Base · Special div.) |
| `EVE_Dashboard_Template.pbit` | Empty template — open it and set `pModelFolder` to your models folder |
| `EVE_PowerBI_queries.pq` | Power Query (M) for every table |
| `EVE_PowerBI_measures.dax` | DAX measures (v3.4, 110 — regenerated from the .pbit) |
| `EVE_PowerBI_theme.json` | House-style theme |
| `BUILD_GUIDE.md` | Full build guide, expected row counts and troubleshooting |

Adding a company needs no dashboard change: save its model in `Step 2/Models` and press Refresh. Axis ranges, chart titles (final forecast year) and subtitles are measures, so they follow the selected company. The Valuation page shows one rated 12-month target per cash policy; scenarios appear as DCF values.
