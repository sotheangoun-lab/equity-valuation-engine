# EVE Step 4 — investment report generator

One command turns a saved EVE model into a standard ~11-page initiation report (Word + PDF).

```
cd "Step 4"
pip install -r requirements.txt
python eve_report.py --model "..\Step 2\Models\EVE_Model_COST_v2.xlsx" --date 2026-12-08
python eve_report.py --model "..\Step 2\Models\EVE_Model_HD_v2.xlsx" --date 2026-12-08
```

Published: [Costco — SELL, PT $485](reports/COST/COST_EVE_Report_20261208.pdf) · [Home Depot — SELL, PT $285](reports/HD/HD_EVE_Report_20261208.pdf). Conventions: [CONVENTIONS.md](CONVENTIONS.md).

Output: `reports\<TICKER>\<TICKER>_EVE_Report_<yyyymmdd>.docx` (+ `.pdf` via Word/docx2pdf or LibreOffice; `--no-pdf` to skip).

- **Numbers** come only from the model: `tbl_output` (the Power BI feed) plus keyed rows on Valuation, DCF, RevDCF, WACC, Assumptions, Market and Checks. Before running: open the model, F9, Checks OK, save, close. The script stops if the master check fails or the case grid is empty.
- **Words** come from `narratives\<TICKER>.yaml`. Prose refers to numbers by `{token}`; `--list-tokens` prints every token with its value and source. Never type a model number in the YAML.
- **New company:** save its model, copy `narratives\_TEMPLATE.yaml` to `<TICKER>.yaml`, write the view, run.

Files: `eve_model.py` (reader) · `eve_facts.py` (every quoted number + source) · `eve_charts.py` (house-style charts) · `eve_docx.py` (layout) · `eve_report.py` (sections, CLI).
