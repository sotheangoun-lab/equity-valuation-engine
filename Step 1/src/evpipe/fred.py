"""FRED macro series (default: DGS10, 10-year Treasury constant-maturity yield, % p.a.)."""
from __future__ import annotations

import io
import logging
from typing import Callable

import pandas as pd
import requests

log = logging.getLogger(__name__)

API_URL = "https://api.stlouisfed.org/fred/series/observations"
CSV_URL = "https://fred.stlouisfed.org/graph/fredgraph.csv?id={sid}&cosd={start}"

SeriesFetcher = Callable[[str, str], tuple[pd.DataFrame, str]]


def fetch_series(series_id: str, start: str, api_key: str | None = None) -> tuple[pd.DataFrame, str]:
    """Return (DataFrame[date, value], source description). Missing observations ('.') dropped."""
    if api_key:
        resp = requests.get(API_URL, params={"series_id": series_id, "api_key": api_key, "file_type": "json",
                                             "observation_start": start}, timeout=120)
        resp.raise_for_status()
        obs = resp.json()["observations"]
        df = pd.DataFrame(obs)[["date", "value"]]
        src = f"FRED API series {series_id}"
    else:
        url = CSV_URL.format(sid=series_id, start=start)
        resp = requests.get(url, timeout=120)
        resp.raise_for_status()
        df = pd.read_csv(io.StringIO(resp.text))
        df.columns = ["date", "value"]  # header is observation_date (or DATE), <series_id>
        src = f"FRED CSV {url}"
    df["date"] = pd.to_datetime(df["date"])
    df["value"] = pd.to_numeric(df["value"], errors="coerce")
    return df.dropna().reset_index(drop=True), src


def build_macro(series: dict[str, str], start: str, api_key: str | None = None,
                fetcher: SeriesFetcher | None = None) -> pd.DataFrame:
    """Long table: series_id, description, date, value, source."""
    frames = []
    for sid, desc in series.items():
        try:
            df, src = fetcher(sid, start) if fetcher else fetch_series(sid, start, api_key)
        except Exception as exc:  # noqa: BLE001
            log.warning("FRED %s unavailable: %s", sid, exc)
            continue
        df.insert(0, "series_id", sid)
        df.insert(1, "description", desc)
        df["source"] = src
        frames.append(df)
    cols = ["series_id", "description", "date", "value", "source"]
    return pd.concat(frames, ignore_index=True)[cols] if frames else pd.DataFrame(columns=cols)


def macro_summary(macro: pd.DataFrame, calendar: pd.DataFrame) -> pd.DataFrame:
    """Per series: latest value, plus value at each fiscal year end and fiscal-year average."""
    rows = []
    for sid, g in macro.groupby("series_id"):
        g = g.sort_values("date")
        last = g.iloc[-1]
        rows.append({"series_id": sid, "description": last["description"], "fiscal_year": None, "measure": "latest",
                     "as_of": last["date"], "value": last["value"], "source": last["source"]})
        for _, cal in calendar.iterrows():
            at = g[g["date"] <= cal["period_end"]]
            if at.empty:
                continue
            rows.append({"series_id": sid, "description": last["description"], "fiscal_year": int(cal["fiscal_year"]),
                         "measure": "fy_end", "as_of": at["date"].iloc[-1], "value": at["value"].iloc[-1],
                         "source": last["source"]})
            if pd.notna(cal["period_start"]):
                win = g[(g["date"] >= cal["period_start"]) & (g["date"] <= cal["period_end"])]
                if not win.empty:
                    rows.append({"series_id": sid, "description": last["description"],
                                 "fiscal_year": int(cal["fiscal_year"]), "measure": "fy_average",
                                 "as_of": cal["period_end"], "value": win["value"].mean(), "source": last["source"]})
    df = pd.DataFrame(rows, columns=["series_id", "description", "fiscal_year", "measure", "as_of", "value", "source"])
    df["fiscal_year"] = df["fiscal_year"].astype("Int64")
    return df
