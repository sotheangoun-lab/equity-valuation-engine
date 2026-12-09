"""SEC EDGAR client: ticker -> CIK, XBRL companyfacts, filing index.

Respects SEC fair-access rules: descriptive User-Agent, <= 10 requests/second,
local JSON cache so repeated runs don't re-download.
"""
from __future__ import annotations

import json
import logging
import time
from pathlib import Path
from typing import Any

import requests

log = logging.getLogger(__name__)

TICKERS_URL = "https://www.sec.gov/files/company_tickers.json"
FACTS_URL = "https://data.sec.gov/api/xbrl/companyfacts/CIK{cik}.json"
SUBMISSIONS_URL = "https://data.sec.gov/submissions/CIK{cik}.json"
SUBMISSIONS_FILE_URL = "https://data.sec.gov/submissions/{name}"
FILING_INDEX_URL = "https://www.sec.gov/Archives/edgar/data/{cik_int}/{accn_nodash}/{accn}-index.htm"


class EdgarError(RuntimeError):
    pass


def filing_index_url(cik: str, accn: str) -> str:
    return FILING_INDEX_URL.format(cik_int=int(cik), accn_nodash=accn.replace("-", ""), accn=accn)


def normalize_ticker(ticker: str) -> str:
    return ticker.strip().upper().replace(".", "-")


class EdgarClient:
    def __init__(
        self,
        user_agent: str,
        cache_dir: Path,
        requests_per_second: float = 8,
        cache_max_age_hours: float = 24,
        offline: bool = False,
        session: requests.Session | None = None,
    ):
        if not offline and ("@" not in user_agent or "example.com" in user_agent):
            raise EdgarError(
                "SEC requires a real User-Agent with your name and email. "
                "Set SEC_USER_AGENT in .env (see .env.example)."
            )
        self.cache_dir = Path(cache_dir)
        self.cache_dir.mkdir(parents=True, exist_ok=True)
        self.min_interval = 1.0 / max(requests_per_second, 0.1)
        self.max_age_s = cache_max_age_hours * 3600
        self.offline = offline
        self.session = session or requests.Session()
        self.session.headers.update({"User-Agent": user_agent, "Accept-Encoding": "gzip, deflate"})
        self._last_request = 0.0

    # ------------------------------------------------------------------ HTTP
    def _throttle(self) -> None:
        wait = self.min_interval - (time.monotonic() - self._last_request)
        if wait > 0:
            time.sleep(wait)
        self._last_request = time.monotonic()

    def _get_json(self, url: str, cache_name: str, refresh: bool = False) -> dict[str, Any]:
        path = self.cache_dir / cache_name
        fresh = path.exists() and (time.time() - path.stat().st_mtime) < self.max_age_s
        if path.exists() and (self.offline or (fresh and not refresh)):
            with open(path, "r", encoding="utf-8") as fh:
                return json.load(fh)
        if self.offline:
            raise EdgarError(f"Offline mode and no cached file {path}")

        for attempt in range(5):
            self._throttle()
            resp = self.session.get(url, timeout=30)
            if resp.status_code == 200:
                data = resp.json()
                with open(path, "w", encoding="utf-8") as fh:
                    json.dump(data, fh)
                return data
            if resp.status_code == 404:
                raise EdgarError(f"Not found on EDGAR: {url}")
            if resp.status_code in (403, 429, 500, 502, 503):
                backoff = 2 ** attempt
                log.warning("EDGAR %s on %s - retrying in %ss", resp.status_code, url, backoff)
                time.sleep(backoff)
                continue
            resp.raise_for_status()
        raise EdgarError(f"EDGAR request failed after retries: {url}")

    # --------------------------------------------------------------- lookups
    def lookup_ticker(self, ticker: str, refresh: bool = False) -> dict[str, str]:
        """Return {'ticker', 'cik' (10-digit), 'name'}."""
        data = self._get_json(TICKERS_URL, "company_tickers.json", refresh=refresh)
        t = normalize_ticker(ticker)
        for row in data.values():
            if str(row["ticker"]).upper() == t:
                return {"ticker": t, "cik": str(row["cik_str"]).zfill(10), "name": row["title"]}
        raise EdgarError(f"Ticker {ticker} not found in SEC company_tickers.json")

    def company_facts(self, cik: str, refresh: bool = False) -> dict[str, Any]:
        return self._get_json(FACTS_URL.format(cik=cik), f"companyfacts_CIK{cik}.json", refresh)

    def submissions(self, cik: str, refresh: bool = False, need_accns: set[str] | None = None) -> list[dict]:
        """Filing metadata (form, dates, primary document). Follows paginated history files
        only if some needed accession numbers are not in the 'recent' block."""
        try:
            sub = self._get_json(SUBMISSIONS_URL.format(cik=cik), f"submissions_CIK{cik}.json", refresh)
        except EdgarError as exc:
            log.warning("Submissions unavailable for %s: %s", cik, exc)
            return []
        blocks = [sub.get("filings", {}).get("recent", {})]
        rows = _flatten(blocks[0])
        have = {r["accessionNumber"] for r in rows}
        if need_accns and not need_accns <= have:
            for f in sub.get("filings", {}).get("files", []):
                try:
                    extra = self._get_json(SUBMISSIONS_FILE_URL.format(name=f["name"]), f["name"], refresh)
                except EdgarError:
                    continue
                rows.extend(_flatten(extra))
                if need_accns <= {r["accessionNumber"] for r in rows}:
                    break
        meta = {
            "name": sub.get("name"),
            "sic": sub.get("sic"),
            "sic_description": sub.get("sicDescription"),
            "fiscal_year_end": sub.get("fiscalYearEnd"),
            "exchanges": ",".join(sub.get("exchanges") or []),
        }
        for r in rows:
            r["_company"] = meta
        return rows


def _flatten(block: dict) -> list[dict]:
    keys = [k for k, v in block.items() if isinstance(v, list)]
    n = len(block.get("accessionNumber", []))
    return [{k: block[k][i] for k in keys} for i in range(n)]
