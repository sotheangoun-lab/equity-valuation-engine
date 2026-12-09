"""Quality checks on the standardized financials.

Status levels:
  FAIL  hard accounting identity broken (balance sheet, cash-flow reconciliation)
  WARN  soft identity off, required item missing, implausible sign, revenue-tag conflict
  INFO  context worth knowing (optional items missing, derived totals, restricted cash, splits, big YoY moves)
  PASS  check performed and satisfied
"""
from __future__ import annotations

import pandas as pd

from .mapping import ItemMap


class _QC:
    def __init__(self, ticker: str, rel_tol: float, abs_tol: float):
        self.ticker, self.rel_tol, self.abs_tol = ticker, rel_tol, abs_tol
        self.rows: list[dict] = []

    def add(self, check, fy, status, expected=None, actual=None, message=""):
        diff = (actual - expected) if (expected is not None and actual is not None) else None
        self.rows.append({"ticker": self.ticker, "fiscal_year": fy, "check": check, "status": status,
                          "expected": expected, "actual": actual, "difference": diff, "message": message})

    def tie(self, check, fy, expected, actual, fail_status="FAIL", rel_tol=None, abs_tol=None, message=""):
        tol = max(self.abs_tol if abs_tol is None else abs_tol,
                  (rel_tol if rel_tol is not None else self.rel_tol) * abs(expected))
        ok = abs(actual - expected) <= tol
        self.add(check, fy, "PASS" if ok else fail_status, expected, actual,
                 message if not ok else "")


def run_checks(line_items: pd.DataFrame, candidates: pd.DataFrame, item_map: ItemMap, ticker: str,
               qc_cfg: dict, years_requested: int, split_events: list[dict] | None = None) -> pd.DataFrame:
    q = _QC(ticker, qc_cfg.get("rel_tol", 0.0005), qc_cfg.get("abs_tol_usd", 2e6))
    if line_items.empty:
        q.add("Data available", None, "FAIL", message="No standardized line items produced")
        return pd.DataFrame(q.rows)

    v = line_items.pivot_table(index="fiscal_year", columns="item", values="value", aggfunc="first")
    method = line_items.pivot_table(index="fiscal_year", columns="item", values="method", aggfunc="first")
    years = sorted(v.index)

    def g(fy, k):
        return v.at[fy, k] if k in v.columns and pd.notna(v.at[fy, k]) else None

    def reported(fy, k):
        return k in method.columns and method.at[fy, k] == "reported"

    # ---------------- coverage ----------------
    if len(years) < years_requested:
        q.add("Fiscal-year coverage", None, "INFO", years_requested, len(years),
              f"{len(years)} of {years_requested} requested fiscal years available in XBRL data")
    gaps = [y for y in range(years[0], years[-1] + 1) if y not in years]
    if gaps:
        q.add("Fiscal-year sequence", None, "WARN", message=f"Missing fiscal years: {gaps}")
    for e in split_events or []:
        q.add("Share-basis change (split)", None, "INFO", message=(
            f"x{e['ratio']:g} between filings dated {e['between_filed']} and {e['and_filed']}; "
            "earlier share counts and per-share data restated to latest basis"))

    for fy in years:
        # ---------------- balance sheet ----------------
        ta, tle = g(fy, "total_assets"), g(fy, "total_liabilities_and_equity")
        if ta is not None and tle is not None:
            q.tie("BS: Total assets = Total liabilities & equity", fy, ta, tle)
        tl, te = g(fy, "total_liabilities"), g(fy, "total_equity")
        if ta is not None and tl is not None and te is not None:
            if reported(fy, "total_liabilities"):
                q.tie("BS: Total assets = Liabilities + Equity", fy, ta, tl + te,
                      message="Gap usually = mezzanine/temporary equity or redeemable NCI")
            else:
                q.add("BS: Total liabilities derived", fy, "INFO",
                      message="No reported total liabilities; derived as L&E - total equity")
        for sub, tot, name in (("total_current_assets", "total_assets", "Current assets <= Total assets"),
                               ("total_current_liabilities", "total_liabilities",
                                "Current liabilities <= Total liabilities")):
            s, t = g(fy, sub), g(fy, tot)
            if s is not None and t is not None:
                q.add(f"BS: {name}", fy, "PASS" if s <= t + q.abs_tol else "FAIL", t, s)
        ce, nci = g(fy, "common_equity"), g(fy, "nci_equity") or 0.0
        if ce is not None and te is not None and reported(fy, "total_equity"):
            q.tie("BS: Parent equity + NCI = Total equity", fy, te, ce + nci, fail_status="WARN")

        # ---------------- income statement ----------------
        rev, cogs, gp = g(fy, "revenue"), g(fy, "cost_of_revenue"), g(fy, "gross_profit")
        if rev is not None and cogs is not None and gp is not None and reported(fy, "gross_profit"):
            q.tie("IS: Revenue - Cost of revenue = Gross profit", fy, gp, rev - cogs, fail_status="WARN")
        pti, tax = g(fy, "pretax_income"), g(fy, "income_tax")
        ni, ni_all, nci_inc = g(fy, "net_income"), g(fy, "net_income_incl_nci"), g(fy, "nci_income")
        consolidated = ni_all if ni_all is not None else (ni + (nci_inc or 0.0) if ni is not None else None)
        if pti is not None and tax is not None and consolidated is not None:
            q.tie("IS: Pre-tax income - Tax = Net income (consolidated)", fy, consolidated, pti - tax,
                  fail_status="WARN", message="Gap usually = equity-method income or discontinued operations")
        if ni is not None and ni_all is not None:
            q.tie("IS: NI incl. NCI - NCI = NI to common", fy, ni, ni_all - (nci_inc or 0.0), fail_status="WARN")
        eps, shs = g(fy, "eps_diluted"), g(fy, "shares_diluted")
        if eps is not None and shs and ni is not None:
            q.tie("IS: Diluted EPS ~ NI / diluted shares", fy, eps, ni / shs, fail_status="WARN",
                  rel_tol=qc_cfg.get("eps_rel_tol", 0.02), abs_tol=0.01,
                  message="Check participating securities / preferred dividends / split adjustment")

        # ---------------- cash flow ----------------
        cfo, cfi, cff, fx = g(fy, "cfo"), g(fy, "cfi"), g(fy, "cff"), g(fy, "fx_effect") or 0.0
        fx += g(fy, "other_cash_change") or 0.0   # e.g. held-for-sale cash reclass (override extra item)
        nc = g(fy, "net_change_cash")
        if None not in (cfo, cfi, cff, nc) and reported(fy, "net_change_cash"):
            incl, excl = cfo + cfi + cff + fx, cfo + cfi + cff
            target = incl if abs(incl - nc) <= abs(excl - nc) else excl
            q.tie("CF: CFO + CFI + CFF + FX = Net change in cash", fy, nc, target)
        end_cash, prev = g(fy, "cash_end_cf"), g(fy - 1, "cash_end_cf") if (fy - 1) in v.index else None
        if end_cash is not None and prev is not None and nc is not None:
            q.tie("CF: Cash roll-forward (prior end + change = end)", fy, end_cash, prev + nc, fail_status="WARN")
        bs_cash = g(fy, "cash")
        if end_cash is not None and bs_cash is not None:
            d = end_cash - bs_cash
            q.add("CF vs BS cash (restricted cash / held-for-sale)", fy,
                  "PASS" if abs(d) <= q.abs_tol else "INFO", bs_cash, end_cash,
                  "" if abs(d) <= q.abs_tol else "CF ending cash includes restricted cash or other balances")

        # ---------------- signs ----------------
        for k, cond, text in (("revenue", lambda x: x > 0, "Revenue should be positive"),
                              ("total_assets", lambda x: x > 0, "Total assets should be positive"),
                              ("capex", lambda x: x <= 0, "Capex should be an outflow (negative)"),
                              ("dividends_paid", lambda x: x <= 0, "Dividends paid should be negative"),
                              ("buybacks", lambda x: x <= 0, "Buybacks should be negative")):
            x = g(fy, k)
            if x is not None and not cond(x):
                q.add(f"Sign: {k}", fy, "WARN", actual=x, message=text)

    # ---------------- revenue tag conflicts ----------------
    if not candidates.empty:
        rc = candidates[candidates["item"] == "revenue"]
        for fy, grp in rc.groupby("fiscal_year"):
            chosen = grp[grp["chosen"]]
            if chosen.empty:
                continue
            cv = chosen["value"].iloc[0]
            bigger = grp[grp["value"] > cv * 1.01]
            if not bigger.empty:
                alt = bigger.sort_values("value").iloc[-1]
                q.add("Revenue tag conflict", int(fy), "WARN", cv, alt["value"],
                      f"Chosen {chosen['tag'].iloc[0]}; {alt['tag']} is larger - check which is total revenue")

    # ---------------- missing items ----------------
    for key, item in item_map.items.items():
        have = set(line_items.loc[line_items["item"] == key, "fiscal_year"])
        miss = [y for y in years if y not in have]
        if not miss:
            continue
        if item.required:
            for y in miss:
                q.add(f"Missing required: {key}", y, "WARN",
                      message=f"'{item.label}' not found under tags {[t for _, t in item.tags]}; "
                              "run `evp tags` and add an override")
        elif item.statement != "SUPP":
            q.add(f"Missing optional: {key}", None, "INFO",
                  message=f"'{item.label}' not reported for FY {miss[0]}-{miss[-1]} ({len(miss)} yrs)"
                  if len(miss) > 1 else f"'{item.label}' not reported for FY{miss[0]}")

    # ---------------- big YoY moves ----------------
    thr = qc_cfg.get("yoy_change_flag", 1.0)
    for k in ("revenue", "operating_income", "net_income", "total_assets", "cfo"):
        if k not in v.columns:
            continue
        s = v[k].dropna()
        for (y0, a), (y1, b) in zip(s.items(), list(s.items())[1:]):
            if a and abs(b / a - 1) > thr and y1 == y0 + 1:
                q.add(f"YoY move: {k}", int(y1), "INFO", a, b, f"{(b / a - 1):+.0%} vs prior year - confirm")

    out = pd.DataFrame(q.rows)
    order = {"FAIL": 0, "WARN": 1, "INFO": 2, "PASS": 3}
    out["_o"] = out["status"].map(order)
    return out.sort_values(["_o", "check", "fiscal_year"], na_position="first").drop(columns="_o").reset_index(drop=True)


def summarize(qc: pd.DataFrame) -> dict[str, int]:
    return {s: int((qc["status"] == s).sum()) for s in ("FAIL", "WARN", "INFO", "PASS")}
