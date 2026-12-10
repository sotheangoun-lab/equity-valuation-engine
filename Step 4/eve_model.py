"""EVE Step 4 — model reader.

Reads one saved EVE model workbook (values as last saved by Excel) and exposes:
  * tbl_output (Output sheet) as a DataFrame — the same feed Power BI reads
  * keyed lookups on the calculation sheets (column A = key), for the few report
    items that are not in tbl_output (scenario drivers, DCF grid, checks, ...)

Every accessor returns (value, source) or plain values with a documented source,
so each number in the report can be traced to a sheet / key.
"""
from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path

import openpyxl
from datetime import datetime
import pandas as pd
from openpyxl.utils import column_index_from_string, get_column_letter

OUTPUT_COLS = ["ticker", "val_date", "section", "metric", "label", "case", "fiscal_year",
               "period_type", "value", "text", "unit", "source", "cash_policy"]

KEYED_SHEETS = ["Cover", "Inputs", "Market", "IS", "WACC", "Assumptions", "DCF", "RevDCF",
                "Valuation", "Checks", "Comps"]


class ModelError(RuntimeError):
    pass


@dataclass
class Sheet:
    name: str
    cells: dict  # (row, col) -> value
    keys: dict = field(default_factory=dict)  # key in col A -> row number

    def v(self, row: int, col: str | int):
        c = column_index_from_string(col) if isinstance(col, str) else col
        return self.cells.get((row, c))

    def row_of(self, key: str) -> int:
        if key not in self.keys:
            raise ModelError(f"{self.name}: key '{key}' not found in column A")
        return self.keys[key]

    def k(self, key: str, col: str = "C"):
        """Value in column `col` of the row whose column-A key is `key`."""
        return self.v(self.row_of(key), col)

    def find(self, text: str, col: str = "B", contains: str | None = None) -> int:
        """First row whose column `col` starts with `text` (and contains `contains`)."""
        c = column_index_from_string(col)
        for (r, cc), val in sorted(self.cells.items()):
            if (cc == c and isinstance(val, str) and val.strip().startswith(text)
                    and (contains is None or contains in val)):
                return r
        raise ModelError(f"{self.name}: '{text}' not found in column {col}")

    def fy_columns(self, header_row: int) -> dict:
        """{fiscal_year: column_letter} from a 'FY (lookup row)' header row."""
        out = {}
        for (r, c), val in self.cells.items():
            if r == header_row and isinstance(val, (int, float)) and 1990 < val < 2100:
                out[int(val)] = get_column_letter(c)
        return dict(sorted(out.items()))


class Model:
    def __init__(self, path: str | Path):
        self.path = Path(path)
        if not self.path.exists():
            raise ModelError(f"Model file not found: {self.path}")
        wb = openpyxl.load_workbook(self.path, data_only=True, read_only=True)
        missing = [s for s in ["Output"] + KEYED_SHEETS if s not in wb.sheetnames]
        if missing:
            raise ModelError(f"Model is missing sheets: {missing}")
        self.out = self._read_output(wb["Output"])
        self.sheets = {s: self._read_sheet(wb[s]) for s in KEYED_SHEETS}
        wb.close()
        # local time of the machine running the report (pd.Timestamp(..., unit="s") would be UTC)
        self.modified = datetime.fromtimestamp(self.path.stat().st_mtime)
        self.ticker = str(self.out["ticker"].iloc[0])
        self.val_date = pd.Timestamp(self.out["val_date"].iloc[0])
        self._validate()

    # ---------------------------------------------------------------- loading
    @staticmethod
    def _read_output(ws) -> pd.DataFrame:
        rows = list(ws.iter_rows(values_only=True))
        hdr = next((i for i, r in enumerate(rows) if r and r[0] == "ticker"), None)
        if hdr is None:
            raise ModelError("Output sheet: header row (ticker | val_date | ...) not found")
        n = len(OUTPUT_COLS)
        data = [list(r[:n]) + [None] * (n - len(r[:n])) for r in rows[hdr + 1:] if r and r[0]]
        df = pd.DataFrame(data, columns=OUTPUT_COLS)
        df["value"] = pd.to_numeric(df["value"], errors="coerce")
        df["fiscal_year"] = pd.to_numeric(df["fiscal_year"], errors="coerce")
        return df

    @staticmethod
    def _read_sheet(ws) -> Sheet:
        cells, keys = {}, {}
        for row in ws.iter_rows():
            for c in row:
                if c.value is not None and hasattr(c, "column"):
                    cells[(c.row, c.column)] = c.value
                    if c.column == 1 and isinstance(c.value, str) and c.value not in keys:
                        keys[c.value.strip()] = c.row
        return Sheet(ws.title, cells, keys)

    def _validate(self):
        mc = self.val("master_check")
        if mc != 1:
            raise ModelError("Model master check is not OK — fix the Checks sheet before reporting.")
        if self.out[self.out.section == "case_grid"].empty:
            raise ModelError("Output has no case_grid rows: recalculate the data tables (F9), save, retry.")

    # ------------------------------------------------------------ tbl_output
    def val(self, metric: str, case=None, text=False):
        d = self.out[(self.out.section == "valuation") & (self.out.metric == metric)]
        if case is not None:
            d = d[d.case == case]
        if d.empty:
            raise ModelError(f"tbl_output valuation row '{metric}' / case {case} not found")
        return d["text"].iloc[0] if text else float(d["value"].iloc[0])

    def val_src(self, metric: str, case=None) -> str:
        d = self.out[(self.out.section == "valuation") & (self.out.metric == metric)]
        if case is not None:
            d = d[d.case == case]
        return str(d["source"].iloc[0])

    def ts(self, metric: str, fy: int):
        """Timeseries: actuals for history, live scenario / policy for forecasts."""
        d = self.out[(self.out.section == "timeseries") & (self.out.metric == metric)
                     & (self.out.fiscal_year == fy)]
        return None if d.empty else float(d["value"].iloc[0])

    def ts_years(self):
        d = self.out[self.out.section == "timeseries"]
        a = sorted(d[d.period_type == "A"].fiscal_year.dropna().astype(int).unique())
        e = sorted(d[d.period_type == "E"].fiscal_year.dropna().astype(int).unique())
        return a, e

    def live_case(self):
        d = self.out[(self.out.section == "timeseries") & (self.out.period_type == "E")]
        return str(d["case"].iloc[0]), str(d["cash_policy"].iloc[0])

    def grid(self, metric: str, case: str, policy: str | None = None, fy=None):
        d = self.out[(self.out.section == "case_grid") & (self.out.metric == metric)
                     & (self.out.case == case)]
        if policy is not None:
            d = d[d.cash_policy.isin([policy, "All"])]
        if fy is not None:
            d = d[d.fiscal_year == fy]
        return None if d.empty else float(d["value"].iloc[0])

    def football(self) -> pd.DataFrame:
        d = self.out[self.out.section == "football_field"]
        p = d.pivot_table(index=["metric", "label"], columns="case", values="value", aggfunc="first")
        order = list(dict.fromkeys(d.metric))
        p = p.reset_index().set_index("metric").loc[order].reset_index()
        return p

    def comps(self) -> pd.DataFrame:
        d = self.out[(self.out.section == "comps") & self.out.case.notna()]
        p = d.pivot_table(index="case", columns="metric", values="value", aggfunc="first")
        roles = {}
        for c in p.index:
            t = d[(d.case == c) & d.text.notna()].text
            roles[c] = ("Subject" if (not t.empty and str(t.iloc[0]).lower() == "subject")
                        else "Peer median" if c == "Peer median" else "Peer")
        p["role"] = pd.Series(roles)
        order = {"Subject": 0, "Peer": 1, "Peer median": 2}
        p = p.assign(_o=p.role.map(order)).sort_values(["_o", "pe_ntm"], ascending=[True, False])
        return p.drop(columns="_o")

    # ------------------------------------------------------------ sheets
    def s(self, name: str) -> Sheet:
        return self.sheets[name]
