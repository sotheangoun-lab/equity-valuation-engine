"""Standardized Excel data file per company (feeds the Excel model template).

Layout contract for the model template (keep stable):
  * Sheets IS, BS, CF, Supplemental: column A = item key, column B = label,
    row 5 = fiscal-year headers ("FY2024"), row 6 = period-end dates, data from row 7.
  * Lookups: INDEX/MATCH on the key in col A and "FYxxxx" in row 5.
  * Sheet Data = long table (Excel Table "tbl_data") for Power Query / Power BI.
Formatting follows sell-side conventions: blue = hard-coded source data, black = formula,
yellow fill = manual input. Every reported cell carries a comment with its XBRL tag and accession number.
"""
from __future__ import annotations

from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

from .mapping import ItemMap

SHEETS = {"IS": "IS", "BS": "BS", "CF": "CF", "SUPP": "Supplemental"}
TITLES = {"IS": "Income Statement", "BS": "Balance Sheet", "CF": "Cash Flow Statement",
          "SUPP": "Supplemental Metrics (derived)"}
HEADER_ROW, DATE_ROW, FIRST_ROW = 5, 6, 7
SCALE = {"millions": 1e6, "thousands": 1e3, "units": 1.0}

NAVY = "1F3864"
BLUE = Font(name="Arial", size=10, color="0000FF")
BLACK = Font(name="Arial", size=10, color="000000")
BOLD = Font(name="Arial", size=10, bold=True)
GREY = Font(name="Arial", size=8, color="808080")
HDR = Font(name="Arial", size=10, bold=True, color="FFFFFF")
TITLE = Font(name="Arial", size=14, bold=True, color=NAVY)
HDR_FILL = PatternFill("solid", fgColor=NAVY)
MANUAL_FILL = PatternFill("solid", fgColor="FFF2CC")
THIN = Side(style="thin", color="BFBFBF")
NUM = '#,##0.0_);(#,##0.0);"–"_)'
PER_SHARE = '0.00_);(0.00);"–"_)'
STATUS_FILL = {"FAIL": "F4CCCC", "WARN": "FCE5CD", "INFO": "DDEBF7", "PASS": "D9EAD3"}
TOTAL_KEYS = {"revenue", "gross_profit", "operating_income", "pretax_income", "net_income", "total_current_assets",
              "total_assets", "total_current_liabilities", "total_liabilities", "total_equity",
              "total_liabilities_and_equity", "cfo", "cfi", "cff", "net_change_cash", "ebitda", "fcf", "net_debt"}


def _scale(unit: str, units: str) -> float:
    return 1.0 if unit == "USD/shares" else SCALE[units]


def _font(base: Font, bold: bool) -> Font:
    return Font(name=base.name, size=base.size, color=base.color, bold=bold)


def export_company(
    path: Path,
    company: dict,
    line_items: pd.DataFrame,
    candidates: pd.DataFrame,
    calendar: pd.DataFrame,
    market: pd.DataFrame,
    macro_summary: pd.DataFrame,
    qc: pd.DataFrame,
    item_map: ItemMap,
    units: str = "millions",
    cell_comments: bool = True,
) -> Path:
    wb = Workbook()
    wb.remove(wb.active)
    years = sorted(int(y) for y in calendar["fiscal_year"])
    unit_word = {"millions": "USD millions", "thousands": "USD thousands", "units": "USD"}[units]

    cover = wb.create_sheet("Cover")
    positions: dict[str, tuple[str, int]] = {}
    year_col = {fy: 3 + i for i, fy in enumerate(years)}

    # Pass 1: lay out every statement sheet so cross-sheet formula references are known.
    sheets = {}
    for st, name in SHEETS.items():
        ws = wb.create_sheet(name)
        sheets[st] = ws
        for r, item in enumerate(item_map.by_statement(st), start=FIRST_ROW):
            positions[item.key] = (name, r)

    vals = {(r.item, int(r.fiscal_year)): r for r in line_items.itertuples()}
    for st, ws in sheets.items():
        _statement_sheet(ws, st, company, years, year_col, calendar, item_map, vals, positions, units,
                         unit_word, cell_comments)

    _market_sheet(wb.create_sheet("Market"), company, market, units, unit_word)
    _macro_sheet(wb.create_sheet("Macro"), macro_summary, years)
    _qc_sheet(wb.create_sheet("QC"), qc)
    _data_sheet(wb.create_sheet("Data"), line_items, units)
    _candidates_sheet(wb.create_sheet("Candidates"), candidates)
    _cover_sheet(cover, company, years, calendar, qc, units, unit_word)

    for ws in wb.worksheets:
        ws.page_setup.orientation = "landscape"
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path


# --------------------------------------------------------------------------- sheets
def _header(ws, title: str, subtitle: str):
    ws["A1"] = title
    ws["A1"].font = TITLE
    ws["A2"] = subtitle
    ws["A2"].font = Font(name="Arial", size=9, italic=True, color="595959")


def _statement_sheet(ws, st, company, years, year_col, calendar, item_map, vals, positions, units, unit_word,
                     cell_comments):
    _header(ws, f"{company['name']} ({company['ticker']}) — {TITLES[st]}",
            f"{unit_word} except per-share data; shares in {units}. Source: SEC EDGAR XBRL (10-K). "
            "Blue = reported, black = formula, yellow = manual.")
    ws.cell(HEADER_ROW, 1, "key").font = HDR
    ws.cell(HEADER_ROW, 2, "Line item").font = HDR
    ws.cell(DATE_ROW, 1, "period_end").font = GREY
    ws.cell(DATE_ROW, 2, "Fiscal year ended").font = Font(name="Arial", size=9, italic=True)
    ends = dict(zip(calendar["fiscal_year"].astype(int), calendar["period_end"]))
    for c in range(1, 3 + len(years)):
        ws.cell(HEADER_ROW, c).fill = HDR_FILL
    for fy, c in year_col.items():
        h = ws.cell(HEADER_ROW, c, f"FY{fy}")
        h.font, h.alignment = HDR, Alignment(horizontal="right")
        d = ws.cell(DATE_ROW, c, ends[fy].to_pydatetime())
        d.number_format, d.font, d.alignment = "dd-mmm-yy", Font(name="Arial", size=9, italic=True), Alignment(horizontal="right")

    for item in item_map.by_statement(st):
        _, row = positions[item.key]
        is_total = item.key in TOTAL_KEYS
        ws.cell(row, 1, item.key).font = GREY
        lab = ws.cell(row, 2, item.label)
        lab.font = BOLD if is_total else BLACK
        if is_total:
            for c in range(2, 3 + len(years)):
                ws.cell(row, c).border = Border(top=THIN)
        scale = _scale(item.unit, units)
        for fy, c in year_col.items():
            r = vals.get((item.key, fy))
            if r is None:
                continue
            cell = ws.cell(row, c)
            if r.method == "derived" and item.derive and all(k in positions for k in item.derive["formula"]):
                cell.value = _formula(item.derive["formula"], positions, get_column_letter(c), ws.title)
                cell.font = _font(BLACK, is_total)
            else:
                cell.value = r.value / scale
                cell.font = _font(BLUE, is_total)
                if r.method == "manual":
                    cell.fill = MANUAL_FILL
                if cell_comments:
                    cell.comment = Comment(_wrap(r.source), "evpipe", width=320, height=90)
            cell.number_format = PER_SHARE if item.unit == "USD/shares" else NUM
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 42
    for c in year_col.values():
        ws.column_dimensions[get_column_letter(c)].width = 11
    ws.freeze_panes = ws.cell(FIRST_ROW, 3)
    ws.sheet_view.showGridLines = False


def _formula(formula: dict, positions: dict, col: str, this_sheet: str) -> str:
    parts = []
    for comp, coef in formula.items():
        sheet, row = positions[comp]
        ref = f"{col}{row}" if sheet == this_sheet else f"'{sheet}'!{col}{row}"
        term = ref if abs(coef) == 1 else f"{abs(coef)}*{ref}"
        parts.append(("-" if coef < 0 else "+") + term)
    return "=" + "".join(parts).lstrip("+")


def _wrap(text: str) -> str:
    return text.replace(" | ", "\n")


def _market_sheet(ws, company, market, units, unit_word):
    _header(ws, f"{company['ticker']} — Market data", "Share price, shares outstanding and market cap")
    m = market.set_index("metric") if not market.empty else pd.DataFrame()

    def get(metric):
        if m.empty or metric not in m.index:
            return None
        x = m.loc[[metric]]
        return x[x["fiscal_year"].isna()].iloc[-1] if x["fiscal_year"].isna().any() else None

    rows = [("Share price (USD)", "share_price", 1.0, PER_SHARE),
            (f"Shares outstanding ({units})", "shares_outstanding", SCALE[units], NUM)]
    ws.append([])
    for c, h in enumerate(["Metric", "Value", "As of", "Source", "Link"], start=1):
        x = ws.cell(4, c, h)
        x.font, x.fill = HDR, HDR_FILL
    r = 5
    for label, metric, scale, fmt in rows:
        rec = get(metric)
        ws.cell(r, 1, label).font = BLACK
        if rec is not None:
            v = ws.cell(r, 2, rec["value"] / scale)
            v.font, v.number_format = BLUE, fmt
            ws.cell(r, 3, pd.Timestamp(rec["as_of"]).to_pydatetime()).number_format = "dd-mmm-yy"
            ws.cell(r, 4, rec["source"])
            if isinstance(rec["source_ref"], str):
                ws.cell(r, 5, "filing").hyperlink = rec["source_ref"]
        r += 1
    ws.cell(r, 1, f"Market capitalisation ({unit_word})").font = BOLD
    mc = ws.cell(r, 2, '=IF(AND(ISNUMBER(B5),ISNUMBER(B6)),B5*B6,"")')
    mc.font, mc.number_format = _font(BLACK, True), NUM
    ws.cell(r, 4, "Formula: share price x shares outstanding")

    hist = market[market["metric"] == "share_price_fy_end"].sort_values("fiscal_year") if not market.empty else market
    r += 3
    ws.cell(r, 1, "Share price at fiscal year end").font = BOLD
    r += 1
    for c, h in enumerate(["Fiscal year", "Close (USD)", "Date", "Source"], start=1):
        x = ws.cell(r, c, h)
        x.font, x.fill = HDR, HDR_FILL
    for _, rec in hist.iterrows():
        r += 1
        ws.cell(r, 1, f"FY{int(rec['fiscal_year'])}")
        v = ws.cell(r, 2, rec["value"])
        v.font, v.number_format = BLUE, PER_SHARE
        ws.cell(r, 3, pd.Timestamp(rec["as_of"]).to_pydatetime()).number_format = "dd-mmm-yy"
        ws.cell(r, 4, rec["source"])
    for col, w in zip("ABCDE", (34, 14, 12, 70, 10)):
        ws.column_dimensions[col].width = w
    ws.sheet_view.showGridLines = False


def _macro_sheet(ws, summary, years):
    _header(ws, "Macro inputs (FRED)", "Yields in percent per annum. fy_end = last observation on/before FY end.")
    for c, h in enumerate(["Series", "Description", "Latest", "As of"] + [f"FY{y}" for y in years], start=1):
        x = ws.cell(4, c, h)
        x.font, x.fill = HDR, HDR_FILL
    r = 5
    for sid, g in summary.groupby("series_id"):
        latest = g[g["measure"] == "latest"].iloc[0]
        for measure in ("fy_end", "fy_average"):
            ws.cell(r, 1, f"{sid}_{measure}" if measure != "fy_end" else sid)
            ws.cell(r, 2, f"{latest['description']} — {'at FY end' if measure == 'fy_end' else 'FY average'}")
            if measure == "fy_end":
                v = ws.cell(r, 3, latest["value"])
                v.font, v.number_format = BLUE, "0.00"
                ws.cell(r, 4, pd.Timestamp(latest["as_of"]).to_pydatetime()).number_format = "dd-mmm-yy"
            vals = g[g["measure"] == measure].set_index("fiscal_year")["value"]
            for i, y in enumerate(years):
                if y in vals.index:
                    v = ws.cell(r, 5 + i, float(vals[y]))
                    v.font, v.number_format = BLUE, "0.00"
            r += 1
    if not summary.empty:
        ws.cell(r + 1, 1, "Source: " + summary["source"].iloc[0]).font = GREY
    ws.column_dimensions["A"].width = 18
    ws.column_dimensions["B"].width = 58
    ws.sheet_view.showGridLines = False


def _qc_sheet(ws, qc):
    _header(ws, "Quality checks", "FAIL = identity broken · WARN = review · INFO = context · PASS = OK")
    cols = ["status", "check", "fiscal_year", "expected", "actual", "difference", "message"]
    for c, h in enumerate(cols, start=1):
        x = ws.cell(4, c, h)
        x.font, x.fill = HDR, HDR_FILL
    for i, rec in enumerate(qc[cols].itertuples(index=False), start=5):
        for c, val in enumerate(rec, start=1):
            if isinstance(val, float) and pd.isna(val):
                val = None
            cell = ws.cell(i, c, val)
            if c in (4, 5, 6) and isinstance(val, (int, float)):
                cell.number_format = "#,##0.00" if abs(val) < 1000 else "#,##0"
    last = 4 + len(qc)
    for status, color in STATUS_FILL.items():
        ws.conditional_formatting.add(f"A5:A{max(last, 5)}", CellIsRule(operator="equal", formula=[f'"{status}"'],
                                                                         fill=PatternFill("solid", fgColor=color)))
    for col, w in zip("ABCDEFG", (8, 52, 11, 18, 18, 14, 90)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A5"
    ws.auto_filter.ref = f"A4:G{max(last, 5)}"


def _data_sheet(ws, li, units):
    cols = ["ticker", "fiscal_year", "period_end", "statement", "item", "label", "value", "value_scaled", "unit",
            "method", "taxonomy", "tag", "derivation", "accn", "form", "filed", "source_url", "source_note",
            "split_factor"]
    df = li.copy()
    df["value_scaled"] = df.apply(lambda r: r["value"] / _scale(r["unit"], units), axis=1)
    df = df[cols]
    ws.append(cols)
    for rec in df.itertuples(index=False):
        row = []
        for v in rec:
            if isinstance(v, pd.Timestamp):
                v = v.to_pydatetime() if pd.notna(v) else None
            elif v is pd.NaT or (isinstance(v, float) and pd.isna(v)):
                v = None
            row.append(v)
        ws.append(row)
    n = len(df) + 1
    url_col = cols.index("source_url") + 1
    for r in range(2, n + 1):
        c = ws.cell(r, url_col)
        if c.value:
            c.hyperlink = c.value
            c.font = Font(color="0563C1", underline="single")
        for k in ("period_end", "filed"):
            ws.cell(r, cols.index(k) + 1).number_format = "yyyy-mm-dd"
    if n > 1:
        t = Table(displayName="tbl_data", ref=f"A1:{get_column_letter(len(cols))}{n}")
        t.tableStyleInfo = TableStyleInfo(name="TableStyleLight9", showRowStripes=True)
        ws.add_table(t)
    ws.freeze_panes = "A2"


def _candidates_sheet(ws, cand):
    cols = ["fiscal_year", "item", "chosen", "priority", "taxonomy", "tag", "value", "value_reported", "accn",
            "form", "filed"]
    ws.append(cols)
    if cand.empty:
        return
    for rec in cand.sort_values(["item", "fiscal_year", "priority"])[cols].itertuples(index=False):
        ws.append([v.to_pydatetime() if isinstance(v, pd.Timestamp) else v for v in rec])
    t = Table(displayName="tbl_candidates", ref=f"A1:{get_column_letter(len(cols))}{len(cand) + 1}")
    t.tableStyleInfo = TableStyleInfo(name="TableStyleLight1", showRowStripes=True)
    ws.add_table(t)
    ws.freeze_panes = "A2"


def _cover_sheet(ws, company, years, calendar, qc, units, unit_word):
    _header(ws, f"{company['name']} ({company['ticker']})", "Standardized financial data file — evpipe")
    info = [
        ("Ticker", company["ticker"]), ("Company", company["name"]), ("CIK", company["cik"]),
        ("SIC", f"{company.get('sic') or ''} {company.get('sic_description') or ''}".strip()),
        ("Fiscal years", f"FY{years[0]}–FY{years[-1]} ({len(years)} years)" if years else "n/a"),
        ("Latest fiscal year end", calendar["period_end"].max().date().isoformat() if len(calendar) else "n/a"),
        ("Units", f"{unit_word}; shares in {units}; per-share data in USD"),
        ("Data source", "SEC EDGAR XBRL companyfacts API (10-K, US GAAP); FRED; market price provider"),
        ("Restatements", "Latest-filed value used for each period (recast comparatives)"
         if company.get("restatement_policy", "latest") == "latest" else "As originally reported"),
        ("Generated", datetime.now().strftime("%Y-%m-%d %H:%M")),
    ]
    r = 4
    for k, v in info:
        ws.cell(r, 1, k).font = BOLD
        ws.cell(r, 2, v)
        r += 1
    r += 1
    ws.cell(r, 1, "Quality check summary").font = BOLD
    for status in ("FAIL", "WARN", "INFO", "PASS"):
        r += 1
        c = ws.cell(r, 1, status)
        c.fill = PatternFill("solid", fgColor=STATUS_FILL[status])
        ws.cell(r, 2, int((qc["status"] == status).sum()) if not qc.empty else 0)
    r += 2
    ws.cell(r, 1, "Conventions").font = BOLD
    for line in (
        "Sign: income-statement expenses positive (as reported); cash-flow outflows negative.",
        "Blue font = value from filing; black = Excel formula (derived); yellow fill = manual override.",
        "Hover any blue cell for its XBRL tag, accession number and filing date. 'Data' sheet links to each filing.",
        "Share counts and per-share data restated to the latest share basis when a split is detected.",
        "Model template lookup: key in column A, 'FYyyyy' in row 5 of IS / BS / CF / Supplemental.",
    ):
        r += 1
        ws.cell(r, 1, "•")
        ws.cell(r, 2, line)
    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].width = 100
    ws.sheet_view.showGridLines = False
