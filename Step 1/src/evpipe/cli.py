"""Command line interface.

  evp run CMG COST HD            pull, standardize, QC, store, export
  evp tags CMG                   tag-discovery report (for building overrides)
  evp qc CMG                     print stored QC results
"""
from __future__ import annotations

import argparse
import logging
import sys

from .config import load_settings
from .db import Database
from .edgar import EdgarError
from .pipeline import load_macro, make_edgar, run_company, tag_report


def _parse_prices(items: list[str] | None) -> dict[str, float]:
    out = {}
    for s in items or []:
        t, _, v = s.partition("=")
        out[t.strip().upper()] = float(v)
    return out


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(prog="evp", description="Equity valuation data pipeline (SEC EDGAR XBRL)")
    ap.add_argument("--config", help="path to settings.yaml (default: config/settings.yaml)")
    ap.add_argument("-v", "--verbose", action="store_true")
    sub = ap.add_subparsers(dest="cmd", required=True)

    r = sub.add_parser("run", help="run the pipeline for one or more tickers")
    r.add_argument("tickers", nargs="+")
    r.add_argument("--years", type=int, help="fiscal years to keep (default from settings, 10)")
    r.add_argument("--refresh", action="store_true", help="ignore the local EDGAR cache")
    r.add_argument("--offline", action="store_true", help="use cached EDGAR files only (no network)")
    r.add_argument("--no-market", action="store_true", help="skip share price / market cap")
    r.add_argument("--no-macro", action="store_true", help="skip FRED download (reuse stored series)")
    r.add_argument("--price", action="append", metavar="TICKER=PRICE", help="manual share price override")

    t = sub.add_parser("tags", help="list every XBRL tag a company used in its 10-Ks")
    t.add_argument("ticker")
    t.add_argument("--years", type=int)
    t.add_argument("--refresh", action="store_true")

    q = sub.add_parser("qc", help="show stored QC results")
    q.add_argument("ticker")
    q.add_argument("--all", action="store_true", help="include PASS rows")

    args = ap.parse_args(argv)
    logging.basicConfig(level=logging.DEBUG if args.verbose else logging.INFO,
                        format="%(asctime)s %(levelname)-7s %(message)s", datefmt="%H:%M:%S")
    for noisy in ("urllib3", "yfinance", "peewee"):
        logging.getLogger(noisy).setLevel(logging.WARNING)
    settings = load_settings(args.config)

    try:
        if args.cmd == "run":
            edgar = make_edgar(settings, offline=args.offline)
            db = Database(settings["_paths"]["db"])
            macro = None if not args.no_macro else db.query("SELECT * FROM macro_series")
            if macro is None:
                macro = load_macro(settings, db)
            prices = _parse_prices(args.price)
            failures = 0
            for tk in args.tickers:
                try:
                    res = run_company(tk, settings, edgar, db, years=args.years, refresh=args.refresh,
                                      macro=macro, price_override=prices.get(tk.upper()),
                                      skip_market=args.no_market)
                except Exception as exc:  # noqa: BLE001 - keep going with the other tickers
                    failures += 1
                    logging.exception("%s failed: %s", tk, exc)
                    continue
                s = res.qc_summary
                print(f"\n{res.ticker}: FY{res.years[0]}-FY{res.years[-1]} | QC  FAIL {s['FAIL']}  WARN {s['WARN']}"
                      f"  INFO {s['INFO']}  PASS {s['PASS']}\n  -> {res.excel_path}")
                issues = res.qc[res.qc["status"].isin(["FAIL", "WARN"])]
                for rec in issues.head(15).itertuples():
                    fy = f"FY{int(rec.fiscal_year)}" if rec.fiscal_year == rec.fiscal_year and rec.fiscal_year else ""
                    print(f"     {rec.status:4} {fy:7} {rec.check}  {rec.message}")
                if len(issues) > 15:
                    print(f"     ... {len(issues) - 15} more in the QC sheet")
            print(f"\nDatabase: {settings['_paths']['db']}")
            db.close()
            return 1 if failures else 0

        if args.cmd == "tags":
            edgar = make_edgar(settings)
            print(tag_report(args.ticker, settings, edgar, args.years, args.refresh))
            return 0

        if args.cmd == "qc":
            db = Database(settings["_paths"]["db"])
            sql = "SELECT status, fiscal_year, \"check\", message FROM qc_results WHERE ticker = ?"
            if not args.all:
                sql += " AND status <> 'PASS'"
            df = db.query(sql, [args.ticker.upper()])
            print(df.to_string(index=False) if not df.empty else "No QC results stored for this ticker.")
            return 0
    except EdgarError as exc:
        print(f"EDGAR error: {exc}", file=sys.stderr)
        return 2
    return 0


if __name__ == "__main__":
    sys.exit(main())
