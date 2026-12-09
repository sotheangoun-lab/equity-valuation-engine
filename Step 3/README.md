# Step 3 — Power BI dashboard

One Power BI template reads `tbl_output` from every saved Step 2 model in a folder and shows any company through a Company slicer, with Scenario (Bear / Base / Bull) and Cash-policy slicers on every page.

| File | What it is |
|---|---|
| `EVE_Dashboard.pbix` | Working dashboard (COST loaded) |
| `EVE_Dashboard_Template.pbit` | Empty template — open it and set `pModelFolder` to your models folder |
| `EVE_PowerBI_queries.pq` | Power Query (M) for every table |
| `EVE_PowerBI_measures.dax` | DAX measures |
| `EVE_PowerBI_theme.json` | House-style theme |
| `BUILD_GUIDE.md` | Full build guide, expected row counts and troubleshooting |
