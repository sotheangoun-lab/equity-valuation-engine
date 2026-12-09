"""DuckDB storage. Every company refresh replaces that company's rows atomically."""
from __future__ import annotations

from pathlib import Path

import duckdb
import pandas as pd

SCHEMA = """
CREATE TABLE IF NOT EXISTS companies (
    ticker VARCHAR PRIMARY KEY, cik VARCHAR, name VARCHAR, sic VARCHAR, sic_description VARCHAR,
    fiscal_year_end VARCHAR, exchanges VARCHAR, first_fy INTEGER, last_fy INTEGER, updated_at TIMESTAMP
);
CREATE TABLE IF NOT EXISTS fiscal_periods (
    ticker VARCHAR, fiscal_year INTEGER, period_start DATE, period_end DATE,
    primary_accn VARCHAR, primary_filed DATE, PRIMARY KEY (ticker, fiscal_year)
);
CREATE TABLE IF NOT EXISTS filings (
    ticker VARCHAR, cik VARCHAR, accn VARCHAR, form VARCHAR, filed DATE, report_date DATE,
    primary_document VARCHAR, index_url VARCHAR, document_url VARCHAR, PRIMARY KEY (ticker, accn)
);
-- every annual-report fact for the company, untouched (the audit trail behind line_items)
CREATE TABLE IF NOT EXISTS raw_facts (
    ticker VARCHAR, cik VARCHAR, taxonomy VARCHAR, tag VARCHAR, unit VARCHAR, period_start DATE,
    period_end DATE, value DOUBLE, accn VARCHAR, fy INTEGER, fp VARCHAR, form VARCHAR, filed DATE,
    frame VARCHAR
);
CREATE TABLE IF NOT EXISTS line_items (
    ticker VARCHAR, cik VARCHAR, fiscal_year INTEGER, period_start DATE, period_end DATE,
    statement VARCHAR, item_order INTEGER, item VARCHAR, label VARCHAR, value DOUBLE, unit VARCHAR,
    method VARCHAR,            -- reported | derived | manual
    taxonomy VARCHAR, tag VARCHAR, derivation VARCHAR, accn VARCHAR, form VARCHAR, filed DATE,
    source_url VARCHAR, source VARCHAR, source_note VARCHAR, value_reported DOUBLE,
    split_factor DOUBLE, restated BOOLEAN, n_filings INTEGER,
    PRIMARY KEY (ticker, fiscal_year, item)
);
CREATE TABLE IF NOT EXISTS line_item_candidates (
    ticker VARCHAR, cik VARCHAR, fiscal_year INTEGER, period_start DATE, period_end DATE, item VARCHAR,
    taxonomy VARCHAR, tag VARCHAR, priority INTEGER, value_reported DOUBLE, value DOUBLE, accn VARCHAR,
    form VARCHAR, filed DATE, chosen BOOLEAN
);
CREATE TABLE IF NOT EXISTS share_basis_changes (
    ticker VARCHAR, between_filed DATE, and_filed DATE, ratio DOUBLE, older_accn VARCHAR, newer_accn VARCHAR
);
CREATE TABLE IF NOT EXISTS market_data (
    ticker VARCHAR, fiscal_year INTEGER, as_of DATE, metric VARCHAR, value DOUBLE, unit VARCHAR,
    source VARCHAR, source_ref VARCHAR
);
CREATE TABLE IF NOT EXISTS macro_series (
    series_id VARCHAR, description VARCHAR, date DATE, value DOUBLE, source VARCHAR,
    PRIMARY KEY (series_id, date)
);
CREATE TABLE IF NOT EXISTS qc_results (
    ticker VARCHAR, fiscal_year INTEGER, "check" VARCHAR, status VARCHAR, expected DOUBLE,
    actual DOUBLE, difference DOUBLE, message VARCHAR, run_at TIMESTAMP
);
CREATE OR REPLACE VIEW v_qc_summary AS
    SELECT ticker, status, count(*) AS n FROM qc_results GROUP BY ALL ORDER BY ticker, status;
"""

COMPANY_TABLES = ["companies", "fiscal_periods", "filings", "raw_facts", "line_items", "line_item_candidates",
                  "share_basis_changes", "market_data", "qc_results"]


class Database:
    def __init__(self, path: Path | str):
        Path(path).parent.mkdir(parents=True, exist_ok=True)
        self.con = duckdb.connect(str(path))
        self.con.execute(SCHEMA)

    def close(self) -> None:
        self.con.close()

    def replace_company(self, ticker: str, frames: dict[str, pd.DataFrame]) -> None:
        """Delete all rows for `ticker` and insert the new frames, in one transaction."""
        self.con.execute("BEGIN TRANSACTION")
        try:
            for table in COMPANY_TABLES:
                self.con.execute(f"DELETE FROM {table} WHERE ticker = ?", [ticker])
            for table, df in frames.items():
                if df is None or df.empty:
                    continue
                self._insert(table, df)
            self.con.execute("COMMIT")
        except Exception:
            self.con.execute("ROLLBACK")
            raise
        self.refresh_views()

    def refresh_views(self) -> None:
        """v_financials_wide: one row per ticker x fiscal year, one column per line item.
        DuckDB views need explicit PIVOT values, so the view is rebuilt from the items present."""
        items = [r[0] for r in self.con.execute(
            "SELECT DISTINCT item FROM line_items ORDER BY item").fetchall()]
        if not items:
            return
        in_list = ", ".join("'" + i.replace("'", "''") + "'" for i in items)
        self.con.execute(f"""
            CREATE OR REPLACE VIEW v_financials_wide AS
            PIVOT (SELECT ticker, fiscal_year, item, value FROM line_items)
            ON item IN ({in_list}) USING first(value) GROUP BY ticker, fiscal_year
            ORDER BY ticker, fiscal_year""")

    def upsert_macro(self, macro: pd.DataFrame) -> None:
        if macro.empty:
            return
        for sid in macro["series_id"].unique():
            self.con.execute("DELETE FROM macro_series WHERE series_id = ?", [sid])
        self._insert("macro_series", macro)

    def _insert(self, table: str, df: pd.DataFrame) -> None:
        cols = [r[0] for r in self.con.execute(f"DESCRIBE {table}").fetchall()]
        df = df[[c for c in df.columns if c in cols]]
        self.con.register("_tmp_df", df)
        col_list = ", ".join(f'"{c}"' for c in df.columns)
        self.con.execute(f'INSERT INTO {table} ({col_list}) SELECT {col_list} FROM _tmp_df')
        self.con.unregister("_tmp_df")

    def query(self, sql: str, params: list | None = None) -> pd.DataFrame:
        return self.con.execute(sql, params or []).df()
