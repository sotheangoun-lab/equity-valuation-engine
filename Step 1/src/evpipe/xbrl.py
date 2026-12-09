"""Parse SEC companyfacts JSON into tidy facts, build the fiscal calendar, dedupe and split-adjust.

Key EDGAR quirks handled here:
* A 10-K reports the current year AND comparatives; every fact carries the *filing's* `fy`,
  not the period's, and some filers changed their `fy` convention over time. Fiscal-year labels
  are therefore derived from the period END date with one offset per company, taken from its
  latest 10-K (override: `fiscal_year_offset` in config/overrides/<TICKER>.yaml).
* 52/53-week years (COST, HD) -> annual = duration within a configurable day window.
* Quarterly facts inside a 10-K (e.g. Q4 disclosures) are excluded by the duration window.
* The same period appears in up to 3 filings; `restatement_policy` picks latest vs. original.
* Stock splits (e.g. CMG 50-for-1 in 2024) restate share data only in filings after the split;
  older filings are rebased using factors detected from overlapping periods.
"""
from __future__ import annotations

import logging
from statistics import median

import pandas as pd

log = logging.getLogger(__name__)

FACT_COLUMNS = [
    "taxonomy", "tag", "unit", "start", "end", "val", "accn", "fy", "fp", "form", "filed", "frame",
]
SHARE_TAGS = (
    "WeightedAverageNumberOfDilutedSharesOutstanding",
    "WeightedAverageNumberOfSharesOutstandingBasic",
)


def facts_to_frame(companyfacts: dict) -> pd.DataFrame:
    rows = []
    for taxonomy, tags in (companyfacts.get("facts") or {}).items():
        for tag, body in tags.items():
            for unit, facts in (body.get("units") or {}).items():
                for f in facts:
                    rows.append((
                        taxonomy, tag, unit, f.get("start"), f.get("end"), f.get("val"), f.get("accn"),
                        f.get("fy"), f.get("fp"), f.get("form"), f.get("filed"), f.get("frame"),
                    ))
    df = pd.DataFrame(rows, columns=FACT_COLUMNS)
    if df.empty:
        return df
    for c in ("start", "end", "filed"):
        df[c] = pd.to_datetime(df[c], errors="coerce")
    df["val"] = pd.to_numeric(df["val"], errors="coerce")
    df["fy"] = pd.to_numeric(df["fy"], errors="coerce").astype("Int64")
    df["duration_days"] = (df["end"] - df["start"]).dt.days
    return df.dropna(subset=["end", "val", "accn"]).reset_index(drop=True)


def annual_facts(df: pd.DataFrame, forms: list[str], duration_days: tuple[int, int]) -> pd.DataFrame:
    """Facts from annual reports: instants, plus durations that span roughly one year."""
    lo, hi = duration_days
    sub = df[df["form"].isin(forms)]
    is_instant = sub["start"].isna()
    is_annual = sub["duration_days"].between(lo, hi)
    return sub[is_instant | is_annual].reset_index(drop=True)


def _fallback_fy(end: pd.Timestamp) -> int:
    # Retailers' 52/53-week years ending in January / first days of Feb belong to the prior FY label
    # (HD's year ended 2 Feb 2025 is "fiscal 2024"). Used only when no filing labels any period.
    if end.month == 1 or (end.month == 2 and end.day <= 10):
        return end.year - 1
    return end.year


def _anchor_year(end: pd.Timestamp) -> int:
    """Calendar year of the period end, shifted 10 days back so 52/53-week years that end on
    1-10 January (Saturday nearest 31 Dec) keep the December year."""
    return (end - pd.Timedelta(days=10)).year


def fiscal_calendar(annual: pd.DataFrame, fy_offset: int | None = None) -> pd.DataFrame:
    """One row per fiscal year: fiscal_year, period_start, period_end, primary_accn, primary_filed.

    Fiscal-year labels are derived from the period END date with one rule per company:
        fiscal_year = anchor_year(period_end) + offset
    where offset is 0 for companies that name the year by its end (WMT, TJX, COST) and -1 for
    those that name it by its start (HD, TGT, KR). The offset is taken from the company's most
    recent original 10-K (its current naming), unless `fy_offset` is given (per-ticker override
    `fiscal_year_offset`). Older filings' DocumentFiscalYearFocus is ignored because some filers
    changed it over time (KR labelled two different years 2024; TJX ran one year behind until 2021).
    """
    dur = annual[annual["start"].notna()]
    if dur.empty:
        return pd.DataFrame(columns=["fiscal_year", "period_start", "period_end", "primary_accn", "primary_filed"])

    # Current period of each filing = latest annual end date it reports.
    cur = dur.loc[dur["end"] == dur.groupby("accn")["end"].transform("max")]
    per_accn = (
        cur.groupby("accn")
        .agg(period_end=("end", "max"), fy=("fy", lambda s: s.dropna().mode().iloc[0] if s.notna().any() else pd.NA),
             filed=("filed", "min"), form=("form", "first"))
        .reset_index()
    )
    # Prefer the original 10-K over amendments for the primary filing of a period.
    per_accn["is_amend"] = per_accn["form"].str.endswith("/A")
    per_accn = per_accn.sort_values(["period_end", "is_amend", "filed"])
    labelled = per_accn.drop_duplicates("period_end", keep="first")

    if fy_offset is None:
        src = labelled[labelled["fy"].notna() & ~labelled["is_amend"]]
        if src.empty:
            src = labelled[labelled["fy"].notna()]
        if len(src):
            last = src.sort_values(["period_end", "filed"]).iloc[-1]
            fy_offset = int(last["fy"]) - _anchor_year(last["period_end"])
            if fy_offset not in (-1, 0, 1):
                log.warning("Unusual fiscal-year offset %s from filing %s; using the date rule", fy_offset,
                            last["accn"])
                fy_offset = None
        if fy_offset is None:
            last_end = labelled["period_end"].max()
            fy_offset = _fallback_fy(last_end) - _anchor_year(last_end)

    starts = dur.groupby("end")["start"].agg(lambda s: s.mode().iloc[0])
    primary = {r["period_end"]: r for _, r in labelled.iterrows()}
    cal: dict[int, dict] = {}
    for end in sorted(set(dur["end"])):
        fy = _anchor_year(end) + fy_offset
        r = primary.get(end)
        if r is not None and pd.notna(r["fy"]) and int(r["fy"]) != fy:
            log.info("Period ended %s: filing %s tags fy=%s, labelled FY%s by the company rule",
                     end.date(), r["accn"], int(r["fy"]), fy)
        if fy in cal:
            # Two annual periods in one label year (should not happen with the 10-day anchor):
            # keep the one that is a filing's current period, else the later one.
            prev = cal[fy]
            if prev["primary_accn"] is not None and r is None:
                continue
            log.warning("Two period ends map to FY%s; keeping %s over %s", fy, end.date(),
                        prev["period_end"].date())
        cal[fy] = {"fiscal_year": fy, "period_end": end,
                   "primary_accn": r["accn"] if r is not None else None,
                   "primary_filed": r["filed"] if r is not None else pd.NaT}

    out = pd.DataFrame(list(cal.values()))
    out["period_start"] = out["period_end"].map(starts)
    return out.sort_values("fiscal_year").reset_index(drop=True)[
        ["fiscal_year", "period_start", "period_end", "primary_accn", "primary_filed"]
    ]


def detect_splits(annual: pd.DataFrame, threshold: float = 0.05) -> tuple[dict[str, float], list[dict]]:
    """Detect share-basis changes between consecutive filings.

    Returns ({accn: factor to multiply that filing's share counts to reach the latest basis},
             [split events]).
    """
    sh = annual[annual["tag"].isin(SHARE_TAGS) & annual["start"].notna()]
    if sh.empty:
        return {}, []
    filings = sh.groupby("accn")["filed"].min().sort_values()
    accns = list(filings.index)
    ratios: list[float] = []
    events: list[dict] = []
    for older, newer in zip(accns[:-1], accns[1:]):
        a = sh[sh["accn"] == older].set_index(["tag", "start", "end"])["val"]
        b = sh[sh["accn"] == newer].set_index(["tag", "start", "end"])["val"]
        a = a[~a.index.duplicated()]
        b = b[~b.index.duplicated()]
        common = a.index.intersection(b.index)
        rs = [b[k] / a[k] for k in common if a[k]]
        r = median(rs) if rs else 1.0
        if abs(r - 1) > threshold:
            r = _snap_ratio(r)
            events.append({"between_filed": str(filings[older].date()), "and_filed": str(filings[newer].date()),
                           "ratio": r, "older_accn": older, "newer_accn": newer})
        else:
            r = 1.0
        ratios.append(r)
    factors: dict[str, float] = {accns[-1]: 1.0}
    cum = 1.0
    for i in range(len(accns) - 2, -1, -1):
        cum *= ratios[i]
        factors[accns[i]] = cum
    for e in events:
        log.info("Share-basis change detected (x%s) between filings %s and %s",
                 e["ratio"], e["between_filed"], e["and_filed"])
    return factors, events


def _snap_ratio(r: float) -> float:
    def snap(x: float) -> float:
        s = round(x * 2) / 2
        return s if abs(s - x) / x < 0.02 else round(x, 4)
    return snap(r) if r >= 1 else 1 / snap(1 / r)


def dedupe(annual: pd.DataFrame, policy: str = "latest") -> pd.DataFrame:
    """One value per (taxonomy, tag, unit, start, end), choosing the latest or original filing."""
    keep = "last" if policy == "latest" else "first"
    df = annual.sort_values(["filed", "accn"]).copy()
    df["_start"] = df["start"].fillna(pd.Timestamp(0))
    n_filings = df.groupby(["taxonomy", "tag", "unit", "_start", "end"])["accn"].transform("nunique")
    df["n_filings"] = n_filings
    # A value that differs between filings for the same period = restated / recast.
    n_vals = df.groupby(["taxonomy", "tag", "unit", "_start", "end"])["val"].transform(
        lambda s: s.round(0).nunique())
    df["restated"] = n_vals > 1
    out = df.drop_duplicates(["taxonomy", "tag", "unit", "_start", "end"], keep=keep)
    return out.drop(columns="_start").reset_index(drop=True)
