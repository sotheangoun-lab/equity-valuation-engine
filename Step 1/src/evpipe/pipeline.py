"""Orchestration: one function per company run, plus the tag-discovery report."""
from __future__ import annotations

import logging
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

import pandas as pd

from . import fred, market, xbrl
from .db import Database
from .edgar import EdgarClient, filing_index_url
from .export import export_company
from .mapping import load_fy_offset, load_item_map, standardize
from .quality import run_checks, summarize

log = logging.getLogger(__name__)


@dataclass
class RunResult:
    ticker: str
    excel_path: Path | None
    years: list[int]
    qc_summary: dict[str, int]
    qc: pd.DataFrame = field(repr=False)
    line_items: pd.DataFrame = field(repr=False)


def make_edgar(settings: dict, offline: bool = False) -> EdgarClient:
    s = settings["sec"]
    return EdgarClient(s["user_agent"], settings["_paths"]["cache_dir"], s.get("requests_per_second", 8),
                       s.get("cache_max_age_hours", 24), offline=offline)


def load_company_facts(edgar: EdgarClient, ticker: str, refresh: bool = False):
    company = edgar.lookup_ticker(ticker, refresh=refresh)
    facts_json = edgar.company_facts(company["cik"], refresh=refresh)
    company["name"] = facts_json.get("entityName") or company["name"]
    return company, xbrl.facts_to_frame(facts_json)


def run_company(
    ticker: str,
    settings: dict,
    edgar: EdgarClient,
    db: Database,
    *,
    years: int | None = None,
    refresh: bool = False,
    macro: pd.DataFrame | None = None,
    price_override: float | None = None,
    skip_market: bool = False,
    price_fetcher=None,
) -> RunResult:
    p = settings["pipeline"]
    years = years or p["years"]
    company, facts = load_company_facts(edgar, ticker, refresh)
    t, cik = company["ticker"], company["cik"]
    log.info("%s: CIK %s, %s facts", t, cik, f"{len(facts):,}")

    # 1. Annual facts, fiscal calendar, dedupe, split factors
    annual = xbrl.annual_facts(facts, p["annual_forms"], tuple(p["duration_days"]))
    fy_offset = load_fy_offset(settings["_paths"]["overrides_dir"], t)
    cal_all = xbrl.fiscal_calendar(annual, fy_offset)
    calendar = cal_all.tail(years).reset_index(drop=True)
    split_factors, split_events = xbrl.detect_splits(annual) if p.get("split_adjust", True) else ({}, [])
    deduped = xbrl.dedupe(annual, p.get("restatement_policy", "latest"))

    # 2. Standard line items
    item_map = load_item_map(settings["_paths"]["line_items"], settings["_paths"]["overrides_dir"], t)
    line_items, candidates = standardize(deduped, calendar, item_map, ticker=t, cik=cik,
                                         split_factors=split_factors)

    # 3. Filing metadata (source links)
    used_accns = set(line_items["accn"].dropna()) | set(calendar["primary_accn"].dropna())
    subs = edgar.submissions(cik, refresh=refresh, need_accns=used_accns)
    filings = _filings_frame(t, cik, subs, used_accns, annual)
    meta = subs[0]["_company"] if subs else {}
    company.update({k: meta.get(k) for k in ("sic", "sic_description", "fiscal_year_end", "exchanges")})
    company["restatement_policy"] = p.get("restatement_policy", "latest")

    # 4. Market data + macro
    if skip_market:
        mkt = pd.DataFrame(columns=["ticker", "fiscal_year", "as_of", "metric", "value", "unit", "source",
                                    "source_ref"])
    else:
        mkt = market.build_market_data(t, cik, facts, calendar, settings["market"]["price_providers"],
                                       price_override=price_override, price_fetcher=price_fetcher)
    macro = macro if macro is not None else pd.DataFrame(columns=["series_id", "description", "date", "value",
                                                                  "source"])
    macro_sum = fred.macro_summary(macro, calendar)

    # 5. Quality checks
    qc = run_checks(line_items, candidates, item_map, t, settings["qc"], years, split_events)
    qc["run_at"] = datetime.now()

    # 6. Persist
    raw = annual.rename(columns={"start": "period_start", "end": "period_end", "val": "value"})
    raw.insert(0, "ticker", t)
    raw.insert(1, "cik", cik)
    db.replace_company(t, {
        "companies": pd.DataFrame([{
            "ticker": t, "cik": cik, "name": company["name"], "sic": company.get("sic"),
            "sic_description": company.get("sic_description"), "fiscal_year_end": company.get("fiscal_year_end"),
            "exchanges": company.get("exchanges"),
            "first_fy": int(calendar["fiscal_year"].min()) if len(calendar) else None,
            "last_fy": int(calendar["fiscal_year"].max()) if len(calendar) else None,
            "updated_at": datetime.now()}]),
        "fiscal_periods": calendar.assign(ticker=t),
        "filings": filings,
        "raw_facts": raw,
        "line_items": line_items,
        "line_item_candidates": candidates,
        "share_basis_changes": pd.DataFrame([{**e, "ticker": t} for e in split_events]),
        "market_data": mkt,
        "qc_results": qc,
    })

    # 7. Excel
    out_dir: Path = settings["_paths"]["output_dir"]
    path = export_company(out_dir / f"{t}_financials.xlsx", company, line_items, candidates, calendar, mkt,
                          macro_sum, qc, item_map, units=settings["export"]["units"],
                          cell_comments=settings["export"].get("cell_comments", True))
    return RunResult(t, path, [int(y) for y in calendar["fiscal_year"]], summarize(qc), qc, line_items)


def _filings_frame(ticker, cik, subs, accns, annual) -> pd.DataFrame:
    by_accn = {s["accessionNumber"]: s for s in subs}
    rows = []
    for a in sorted(accns):
        s = by_accn.get(a, {})
        f = annual[annual["accn"] == a]
        doc = s.get("primaryDocument")
        rows.append({
            "ticker": ticker, "cik": cik, "accn": a, "form": s.get("form") or (f["form"].iloc[0] if len(f) else None),
            "filed": pd.to_datetime(s.get("filingDate") or (f["filed"].min() if len(f) else None)),
            "report_date": pd.to_datetime(s.get("reportDate")) if s.get("reportDate") else pd.NaT,
            "primary_document": doc, "index_url": filing_index_url(cik, a),
            "document_url": (f"https://www.sec.gov/Archives/edgar/data/{int(cik)}/{a.replace('-', '')}/{doc}"
                             if doc else None),
        })
    return pd.DataFrame(rows)


def load_macro(settings: dict, db: Database, fetcher=None) -> pd.DataFrame:
    m = settings["macro"]
    macro = fred.build_macro(m["fred_series"], m.get("start_date", "2005-01-01"), m.get("fred_api_key"),
                             fetcher=fetcher)
    db.upsert_macro(macro)
    if macro.empty:  # fall back to what's already stored
        macro = db.query("SELECT * FROM macro_series")
    return macro


def tag_report(ticker: str, settings: dict, edgar: EdgarClient, years: int | None = None,
               refresh: bool = False) -> Path:
    """Excel listing every tag the company used in 10-Ks, values by FY, and which line item uses it."""
    p = settings["pipeline"]
    years = years or p["years"]
    company, facts = load_company_facts(edgar, ticker, refresh)
    annual = xbrl.annual_facts(facts, p["annual_forms"], tuple(p["duration_days"]))
    calendar = xbrl.fiscal_calendar(annual, load_fy_offset(settings["_paths"]["overrides_dir"],
                                                           company["ticker"])).tail(years)
    deduped = xbrl.dedupe(annual, p.get("restatement_policy", "latest"))
    end_to_fy = dict(zip(calendar["period_end"], calendar["fiscal_year"].astype(int)))
    d = deduped[deduped["end"].isin(end_to_fy)].copy()
    d["fiscal_year"] = d["end"].map(end_to_fy)
    d["period"] = d["start"].isna().map({True: "instant", False: "duration"})

    item_map = load_item_map(settings["_paths"]["line_items"], settings["_paths"]["overrides_dir"],
                             company["ticker"])
    used = {}
    for it in item_map.items.values():
        for rank, (tax, tag) in enumerate(it.tags):
            used.setdefault((tax, tag), []).append(f"{it.key}#{rank + 1}")
    wide = d.pivot_table(index=["taxonomy", "tag", "unit", "period"], columns="fiscal_year", values="val",
                         aggfunc="first").reset_index()
    wide.columns = [f"FY{c}" if isinstance(c, (int,)) else c for c in wide.columns]
    wide.insert(4, "mapped_to", [", ".join(used.get((a, b), [])) for a, b in zip(wide["taxonomy"], wide["tag"])])
    wide = wide.sort_values(["mapped_to", "period", "tag"], key=lambda s: s.eq("") if s.name == "mapped_to" else s)

    out = settings["_paths"]["output_dir"] / f"{company['ticker']}_tag_report.xlsx"
    out.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(out, engine="openpyxl") as xw:
        wide.to_excel(xw, sheet_name="tags", index=False)
        ws = xw.sheets["tags"]
        ws.freeze_panes = "F2"
        ws.auto_filter.ref = ws.dimensions
        for col, w in zip("ABCDE", (10, 70, 12, 10, 34)):
            ws.column_dimensions[col].width = w
    return out
