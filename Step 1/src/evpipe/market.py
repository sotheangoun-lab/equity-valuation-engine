"""Market data: share price (yfinance -> Stooq fallback) and shares outstanding (EDGAR dei cover page)."""
from __future__ import annotations

import io
import logging
from datetime import date, timedelta
from typing import Callable

import pandas as pd
import requests

from .edgar import filing_index_url

log = logging.getLogger(__name__)

PriceFetcher = Callable[[str, date, date], tuple[pd.DataFrame, str]]


def latest_shares_outstanding(facts: pd.DataFrame, cik: str) -> dict | None:
    """Most recent dei:EntityCommonStockSharesOutstanding from any filing (10-K or 10-Q cover page)."""
    s = facts[(facts["taxonomy"] == "dei") & (facts["tag"] == "EntityCommonStockSharesOutstanding")]
    if s.empty:
        return None
    last_end = s["end"].max()
    rows = s[s["end"] == last_end].sort_values("filed")
    # Multiple share classes report one fact each per date; sum classes from the same filing.
    accn = rows.iloc[-1]["accn"]
    same = rows[rows["accn"] == accn]
    return {
        "value": float(same["val"].sum()), "as_of": last_end, "accn": accn, "form": same.iloc[-1]["form"],
        "filed": same.iloc[-1]["filed"], "url": filing_index_url(cik, accn),
        "n_classes": int(len(same)),
    }


# ------------------------------------------------------------------ price providers
def _yfinance(ticker: str, start: date, end: date) -> tuple[pd.DataFrame, str]:
    import yfinance as yf  # optional dependency

    h = yf.Ticker(ticker.replace(".", "-")).history(start=start, end=end + timedelta(days=1), auto_adjust=False)
    if h.empty:
        raise ValueError("no rows")
    df = h.reset_index()[["Date", "Close"]].rename(columns={"Date": "date", "Close": "close"})
    df["date"] = pd.to_datetime(df["date"]).dt.tz_localize(None).dt.normalize()
    return df, "Yahoo Finance via yfinance (close, split-adjusted, not dividend-adjusted)"


def _stooq(ticker: str, start: date, end: date) -> tuple[pd.DataFrame, str]:
    sym = ticker.lower().replace(".", "-") + ".us"
    url = f"https://stooq.com/q/d/l/?s={sym}&d1={start:%Y%m%d}&d2={end:%Y%m%d}&i=d"
    resp = requests.get(url, timeout=30)
    resp.raise_for_status()
    df = pd.read_csv(io.StringIO(resp.text))
    if "Close" not in df.columns or df.empty:
        raise ValueError(f"unexpected response: {resp.text[:80]!r}")
    df = df.rename(columns={"Date": "date", "Close": "close"})[["date", "close"]]
    df["date"] = pd.to_datetime(df["date"])
    return df, f"Stooq daily close ({url})"


PROVIDERS: dict[str, PriceFetcher] = {"yfinance": _yfinance, "stooq": _stooq}


def fetch_prices(ticker: str, start: date, end: date, providers: list[str]) -> tuple[pd.DataFrame, str]:
    errors = []
    for name in providers:
        try:
            df, src = PROVIDERS[name](ticker, start, end)
            return df.sort_values("date").reset_index(drop=True), src
        except Exception as exc:  # noqa: BLE001 - try next provider
            errors.append(f"{name}: {exc}")
            log.warning("Price provider %s failed for %s: %s", name, ticker, exc)
    raise RuntimeError("All price providers failed - " + "; ".join(errors))


def _close_on_or_before(prices: pd.DataFrame, d: pd.Timestamp) -> tuple[pd.Timestamp, float] | None:
    p = prices[prices["date"] <= d]
    if p.empty or (d - p["date"].iloc[-1]).days > 7:
        return None
    return p["date"].iloc[-1], float(p["close"].iloc[-1])


def build_market_data(
    ticker: str,
    cik: str,
    facts: pd.DataFrame,
    calendar: pd.DataFrame,
    providers: list[str],
    price_override: float | None = None,
    price_fetcher: PriceFetcher | None = None,
    today: date | None = None,
) -> pd.DataFrame:
    """Rows: ticker, fiscal_year, as_of, metric, value, unit, source, source_ref."""
    today = today or date.today()
    rows: list[dict] = []

    so = latest_shares_outstanding(facts, cik)
    if so:
        rows.append({"ticker": ticker, "fiscal_year": None, "as_of": so["as_of"], "metric": "shares_outstanding",
                     "value": so["value"], "unit": "shares",
                     "source": f"dei:EntityCommonStockSharesOutstanding, {so['form']} cover page"
                               + (f" ({so['n_classes']} classes summed)" if so["n_classes"] > 1 else ""),
                     "source_ref": so["url"]})

    start = (calendar["period_end"].min() - pd.Timedelta(days=10)).date() if not calendar.empty else today - timedelta(days=3650)
    prices, src = pd.DataFrame(columns=["date", "close"]), None
    try:
        prices, src = (price_fetcher(ticker, start, today) if price_fetcher
                       else fetch_prices(ticker, start, today, providers))
    except Exception as exc:  # noqa: BLE001
        log.warning("No price history for %s: %s", ticker, exc)

    if price_override is not None:
        rows.append({"ticker": ticker, "fiscal_year": None, "as_of": pd.Timestamp(today), "metric": "share_price",
                     "value": float(price_override), "unit": "USD", "source": "Manual override (--price)",
                     "source_ref": None})
    elif not prices.empty:
        last = prices.iloc[-1]
        rows.append({"ticker": ticker, "fiscal_year": None, "as_of": last["date"], "metric": "share_price",
                     "value": float(last["close"]), "unit": "USD", "source": src, "source_ref": None})

    price_row = next((r for r in rows if r["metric"] == "share_price"), None)
    if so and price_row:
        rows.append({"ticker": ticker, "fiscal_year": None, "as_of": price_row["as_of"], "metric": "market_cap",
                     "value": price_row["value"] * so["value"], "unit": "USD",
                     "source": f"share_price x shares_outstanding (shares as of {so['as_of'].date()})",
                     "source_ref": None})

    if not prices.empty:
        for _, cal in calendar.iterrows():
            hit = _close_on_or_before(prices, cal["period_end"])
            if hit:
                rows.append({"ticker": ticker, "fiscal_year": int(cal["fiscal_year"]), "as_of": hit[0],
                             "metric": "share_price_fy_end", "value": hit[1], "unit": "USD", "source": src,
                             "source_ref": None})
    df = pd.DataFrame(rows, columns=["ticker", "fiscal_year", "as_of", "metric", "value", "unit", "source",
                                     "source_ref"])
    df["fiscal_year"] = df["fiscal_year"].astype("Int64")
    return df
