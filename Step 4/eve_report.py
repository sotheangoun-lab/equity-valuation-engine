"""EVE Step 4 — standard investment report generator.

Usage (from the Step 4 folder):
    python eve_report.py --model "..\\Step 2\\Models\\EVE_Model_COST_v2.xlsx"
    python eve_report.py --model ... --narrative narratives\\COST.yaml --out reports --no-pdf
    python eve_report.py --model ... --list-tokens        # every {token} the narrative can use

Reads the saved model (values as last saved by Excel: F9, check, save, close first),
builds charts, and writes <TICKER>_EVE_Report_<yyyymmdd>.docx (+ .pdf when Word or
LibreOffice is available). Numbers come only from the model; the narrative YAML holds
the qualitative view and refers to numbers by {token}.
"""
from __future__ import annotations

import argparse
import re
import datetime as dt
import shutil
import subprocess
import sys
from pathlib import Path

import yaml

import eve_charts as ch
from eve_docx import (GREY_TXT, NAVY, PALE, RATING_COLOR, SIDEBAR, bullet, drop_leading_empty, heading,
                      image, layout_grid, new_document, page_break, para, set_cell, shade, source, table)
from eve_facts import bn, build_facts, dcf_grid, mult, num, pct, revdcf_grid, usd
from eve_model import Model, ModelError

HOUSE = "EVE Research"
DISCLAIMER_SHORT = ("Independent portfolio project built on public data (SEC EDGAR, Yahoo Finance). "
                    "Not investment advice. See disclosures on the last page.")


# ------------------------------------------------------------------ narrative
class _Tokens(dict):
    def __init__(self, facts):
        super().__init__()
        self.facts = facts

    def __missing__(self, key):
        if key in self.facts:
            return str(self.facts[key])
        raise KeyError(f"Narrative token {{{key}}} is not a model fact (see --list-tokens)")


def load_narrative(path, facts):
    raw = yaml.safe_load(Path(path).read_text(encoding="utf-8"))
    tok = _Tokens(facts)

    def fill(x):
        if isinstance(x, str):
            return " ".join(x.split()).format_map(tok)
        if isinstance(x, list):
            return [fill(i) for i in x]
        if isinstance(x, dict):
            return {k: fill(v) for k, v in x.items()}
        return x
    return fill(raw)


# ------------------------------------------------------------------ report
class Report:
    def __init__(self, model: Model, narrative_path, out_dir: Path, report_date: dt.date):
        self.m = model
        self.F = build_facts(model)
        self.N = load_narrative(narrative_path, self.F)
        if self.N.get("ticker") and self.N["ticker"] != model.ticker:
            raise ModelError(f"Narrative is for {self.N['ticker']}, model is {model.ticker}")
        self.out = out_dir
        self.date = report_date
        self.img = out_dir / "charts"
        self.img.mkdir(parents=True, exist_ok=True)
        self.hist, self.fcst = model.ts_years()
        self.src_main = (f"EVE model ({model.path.name}), valuation date {self.F['val_date']}; "
                         f"SEC EDGAR 10-K via Step 1 pipeline; Yahoo Finance.")

    def f(self, k):
        return str(self.F[k])

    # -------------------------------------------------------------- build
    def build(self):
        N, F = self.N, self.F
        date_txt = f"{self.date.day} {self.date:%B %Y}"
        self.doc = new_document(f"{HOUSE}  |  {N['company']} ({self.m.ticker})",
                                f"{N['report_type']}  |  {date_txt}", DISCLAIMER_SHORT)
        self.charts()
        self.front_page(date_txt)
        page_break(self.doc)
        self.thesis()
        page_break(self.doc)
        self.valuation()
        self.dcf()
        self.reverse_dcf()
        self.scenarios()
        self.comps()
        self.financials()
        self.capital_allocation()
        self.risks()
        self.appendix()
        name = f"{self.m.ticker}_EVE_Report_{self.date:%Y%m%d}.docx"
        path = self.out / name
        self.doc.save(path)
        return path

    # -------------------------------------------------------------- charts
    def charts(self):
        m, F, P = self.m, self.F, self.img
        self.c = {}
        self.c["ff"] = ch.football_field(m.football(), F["price"].value, F["target"].value, P / "football.png")
        self.c["ff_small"] = ch.football_field(m.football(), F["price"].value, F["target"].value,
                                               P / "football_small.png", w=4.6, h=2.55)
        vals = {c: F[f"dcf_{c.lower()}"].value for c in ["Bear", "Base", "Bull", "Weighted"]}
        wts = {c: F[f"w_{c.lower()}"].value for c in ["Bear", "Base", "Bull"]}
        self.c["scen"] = ch.scenario_bars(vals, wts, F["price"].value, P / "scenarios.png")
        yrs = self.hist + self.fcst
        g = lambda k: [m.ts(k, y) for y in yrs]  # noqa: E731
        rev, ebit = g("revenue"), g("operating_income")
        sm = dict(w=2.45, h=2.05)
        self.c["rev"] = ch.revenue_margin(yrs, rev, [e / r for e, r in zip(ebit, rev)], len(self.hist),
                                          P / "revenue.png", **sm)
        self.c["eps"] = ch.eps_dps(yrs, g("eps_diluted"), g("dps"), len(self.hist), P / "eps.png", **sm)
        y2 = yrs[1:]
        self.c["fcff"] = ch.fcff_roic(y2, [m.ts("fcff", y) for y in y2], [m.ts("roic", y) for y in y2],
                                      len(self.hist) - 1, P / "fcff.png", **sm)
        comps = m.comps()
        self.c["pe"] = ch.pe_ntm_bars(comps, P / "pe_ntm.png")
        self.c["sc"] = ch.ebit_roic_scatter(comps, P / "ev_ebit_roic.png", r2=F["r2_roic"].value)
        V = m.s("Valuation")
        r_eps, r_roe = V.row_of("cp_eps"), V.row_of("cp_roe")
        names = [V.v(V.row_of("cp_eps") - 1, c) for c in "CDE"]
        self.cp_names = names
        self.c["cp"] = ch.cash_policy_bars(names, [V.v(r_eps, c) for c in "CDE"], [V.v(r_roe, c) for c in "CDE"],
                                           P / "cash_policy.png")

    # -------------------------------------------------------------- page 1
    def front_page(self, date_txt):
        N, F, doc = self.N, self.F, self.doc
        # banner
        cells = layout_grid(doc, [4.6, 2.4])
        for c in cells:
            shade(c, NAVY)
        set_cell(cells[0], f"{HOUSE.upper()}   |   US EQUITY RESEARCH   |   {N['report_type'].upper()}",
                 8, True, "FFFFFF", fill=NAVY)
        set_cell(cells[1], date_txt, 8, True, "FFFFFF", "right", fill=NAVY)
        para(doc, f"{N['company']} ({N['exchange']}: {self.m.ticker})", 17, NAVY, True, before=8, after=0)
        para(doc, N["sector"], 8.5, GREY_TXT, after=4)
        para(doc, N["headline"], 13, "262626", True, after=6)

        left, right = layout_grid(doc, [4.62, 2.38])
        # left: summary + key points + key financials
        para(left, N["summary"], 9.5, after=6, align="justify")
        for kp in N["key_points"]:
            bullet(left, kp, 9)
        drop_leading_empty(left)
        para(left, "Key financials and valuation", 9.5, NAVY, True, before=4, after=2, keep_next=True)
        self.key_fin_table(left)
        source(left, f"EVE model; P/E and EV/EBITDA at {F['price']} ({F['val_date']}). "
                     f"Forecasts: {F['live_case']} case, {F['live_policy'].text.lower()} cash policy.")

        # right: sidebar
        shade(right, SIDEBAR)
        rc = RATING_COLOR.get(F["rating"].value, NAVY)
        para(right, "Rating", 8, GREY_TXT, before=4, after=0)
        para(right, F["rating"].text, 22, rc, True, after=2)
        rows = [("Price (" + F["val_date"].text + ")", F["price"].text),
                ("12-month price target", F["target"].text),
                ("Price return to target", F["price_return"].text),
                ("Dividend yield (NTM)", F["div_yield_ntm"].text),
                ("Expected total return", F["tsr"].text)]
        self.kv(right, rows, bold_last=True)
        para(right, "Valuation", 8.5, NAVY, True, before=6, after=1)
        self.kv(right, [("DCF value, prob.-weighted", F["dcf_weighted"].text),
                        ("Bear / Base / Bull", f"{F['dcf_bear']} / {F['dcf_base'].text[1:]} / {F['dcf_bull'].text[1:]}"),
                        ("WACC / terminal g", f"{F['wacc1']} / {F['terminal_g']}"),
                        ("Price-implied WACC", F["implied_wacc"].text),
                        ("Price / fair value", F["price_to_value"].text)])
        para(right, "Market data", 8.5, NAVY, True, before=6, after=1)
        self.kv(right, [("Market cap", F["mkt_cap"].text), ("Enterprise value", F["mkt_ev"].text),
                        (F["net_cash_label"].text + " (FY" + str(self.hist[-1]) + ")", F["net_cash"].text),
                        ("Diluted shares", F["shares_dil"].text),
                        ("52-week range", f"{F['px_52w_low']} – {F['px_52w_high']}"),
                        ("P/E NTM / peers", f"{F['pe_ntm']} / {F['pe_ntm_med']}"),
                        ("Credit rating", F["credit_rating"].text)])
        para(right, "Street", 8.5, NAVY, True, before=6, after=1)
        self.kv(right, [("Consensus target (mean)", F["cons_mean"].text),
                        ("Range (" + F["cons_n"].text + " analysts)", f"{F['cons_low']} – {F['cons_high']}"),
                        ("Our target vs consensus", F["tp_vs_cons"].text),
                        ("Consensus EPS NTM", F["eps_cons_ntm"].text)])
        para(right, "Analyst", 8.5, NAVY, True, before=6, after=1)
        para(right, N["analyst"], 8, after=0)
        para(right, HOUSE, 7.5, GREY_TXT, after=4)
        drop_leading_empty(right)
        for c in (left, right):
            pass

    def kv(self, cell, rows, bold_last=False):
        t = cell.add_table(rows=len(rows), cols=2)
        from eve_docx import _fixed_layout
        _fixed_layout(t, [1.38, 0.88])
        for i, (k, v) in enumerate(rows):
            b = bold_last and i == len(rows) - 1
            set_cell(t.rows[i].cells[0], k, 7.5, b, "404040")
            set_cell(t.rows[i].cells[1], v, 7.5, True, NAVY if not b else RATING_COLOR.get(self.F["rating"].value),
                     "right")
        return t

    def key_fin_table(self, cell):
        m, F = self.m, self.F
        yrs = self.hist[-3:] + self.fcst[:3]
        price = F["price"].value
        hdr = [f"$m / FYE {F['fye_month']}"] + [f"FY{y}{'A' if y in self.hist else 'E'}" for y in yrs]

        def row(label, fn):
            return [label] + [fn(y) for y in yrs]
        ts = m.ts
        rows = [
            row("Revenue", lambda y: num(ts("revenue", y))),
            row("  growth", lambda y: pct(ts("revenue", y) / ts("revenue", y - 1) - 1, 1)),
            row("EBIT", lambda y: num(ts("operating_income", y))),
            row("  EBIT margin", lambda y: pct(ts("operating_income", y) / ts("revenue", y), 2)),
            row("Diluted EPS ($)", lambda y: f"{ts('eps_diluted', y):.2f}"),
            row("DPS incl. special ($)", lambda y: f"{ts('dps', y):.2f}"),
            row("FCFF", lambda y: num(ts("fcff", y))),
            row("ROIC", lambda y: pct(ts("roic", y), 1)),
            row("P/E at current price", lambda y: mult(price / ts("eps_diluted", y))),
            row("EV/EBITDA at current EV", lambda y: mult(F["mkt_ev"].value / ts("ebitda", y))),
        ]
        table(cell, hdr, rows, [1.32] + [0.55] * 6, size=7, italic_rows=(1, 3))

    # -------------------------------------------------------------- thesis
    def thesis(self):
        N, F, doc = self.N, self.F, self.doc
        heading(doc, "Investment thesis")
        para(doc, N["thesis_intro"], align="justify")
        for t in N["thesis"]:
            heading(doc, t["title"], 2)
            para(doc, t["body"], align="justify")
        heading(doc, "What the price implies — market versus model", 2)
        R = self.m.s("RevDCF")
        rows = []
        for key, name, dp in [("rd_wacc", "WACC", 1), ("rd_g", "Terminal growth (perpetual)", 1),
                              ("rd_margin", f"EBIT margin {F['fy_last']} and terminal", 2),
                              ("rd_cagr", f"Revenue CAGR FY{self.hist[-1]}–{F['fy_last'].text[2:]}", 1)]:
            r = R.row_of(key)
            mdl, imp, anc = R.v(r, "C"), R.v(r, "D"), R.v(r, "F")
            rows.append([name, pct(mdl, dp), pct(imp, dp), pct(imp - mdl, 1, sign=True).replace("%", " pt"),
                         pct(anc, dp) if anc is not None else "–"])
        rr = R.row_of("rd_ronic")
        rows.append(["Value per share with RONIC → ∞", usd(R.v(rr, "C")), usd(R.v(rr, "D")),
                     pct(R.v(rr, "E"), 0, sign=True), "–"])
        table(doc, ["Lever (one at a time, rest at Base)", "Model", "Implied by price", "Change needed",
                    "History / anchor"], rows, [2.6, 0.95, 1.15, 1.15, 1.15])
        source(doc, "EVE model, RevDCF §2 (bisection solver on the live DCF). Anchors: 10-yr Treasury for WACC "
                    "and g; best EBIT margin and revenue CAGR of the last ten fiscal years (10-K).")
        heading(doc, "Catalysts", 2)
        for c in N["catalysts"]:
            bullet(doc, c)
        para(doc, N["bear_view_note"], 8.5, GREY_TXT, italic=True, before=4)

    # -------------------------------------------------------------- valuation
    def valuation(self):
        N, F, doc, m = self.N, self.F, self.doc, self.m
        V = m.s("Valuation")
        heading(doc, "Valuation: 12-month target " + F["target"].text)
        para(doc, N["valuation_commentary"], align="justify")
        rows = [
            ["Probability-weighted DCF value", F["dcf_weighted"].text, "Valuation §2"],
            ["Comps value (peer median, reference only)", F["comps_value"].text, "Valuation §3"],
            ["Weight on DCF", F["w_dcf"].text, "Inputs"],
            ["Blended intrinsic value today", F["blended"].text, "Valuation §3"],
            ["× (1 + cost of equity)", "× " + f"{1 + F['ke'].value:.4f}", f"ke {F['ke']} (WACC tab)"],
            ["− Dividends per share, next 12 months", "− " + F["dps_ntm"].text, f"{F['fy1']} incl. special"],
            ["12-month price target (rounded to $5)", F["target"].text, "Valuation §3"],
            ["Current share price", F["price"].text, f"Yahoo close, {F['val_date']}"],
            ["Price return / dividend yield", f"{F['price_return']} / {F['div_yield_ntm']}", ""],
            ["Expected 12-month total return → rating", f"{F['tsr']} → {F['rating']}",
             str(V.k("tp_rating", "B")).replace("Rating ", "")],
        ]
        table(doc, ["Target price derivation", "Value", "Source / note"], rows, [3.3, 1.3, 2.4],
              align=["left", "right", "left"], bold_rows=(6, 9))
        source(doc, self.src_main)
        heading(doc, "Football field — value per share", 2)
        image(doc, self.c["ff"], 6.9)
        source(doc, "EVE model, Valuation §4. Comps bars: peer 25th–75th percentile multiples × "
                    f"{self.m.ticker} "
                    f"{F['lfy']} metrics. DCF sensitivity: WACC ±1 pt × terminal g ±1 pt. White tick = point "
                    "estimate.")
        heading(doc, "Scenario values", 2)
        rows = []
        for i, c in [(1, "Bear"), (2, "Base"), (3, "Bull")]:
            r = V.row_of(f"scen|{i}")
            rows.append([c, F[f"w_{c.lower()}"].text, usd(V.v(r, "C")), bn(V.v(r, "D")),
                         pct(V.v(r, "E"), 0, sign=True), pct(V.v(r, "F"), 0), pct(V.v(r, "G"), 1),
                         pct(V.v(r, "H"), 1), f"{V.v(r, 'I'):.2f}"])
        rows.append(["Weighted", "100%", F["dcf_weighted"].text, "", F["dcf_weighted_up"].text, "", "", "", ""])
        table(doc, ["Scenario", "Weight", "Value/sh", "EV", "vs price", "TV % EV",
                    f"Rev CAGR {self.hist[-1] % 100}–{self.fcst[-1] % 100}E", f"EBIT mgn {F['fy_last']}",
                    f"EPS {F['fy1']}"], rows, [0.85, 0.6, 0.75, 0.75, 0.7, 0.7, 0.95, 0.85, 0.85],
              bold_rows=(3,))
        source(doc, "EVE model, Valuation §1 (full model recalculated per scenario with an Excel data table) "
                    "and §2.")

    # -------------------------------------------------------------- DCF
    def dcf(self):
        F, doc, m = self.F, self.doc, self.m
        D = m.s("DCF")
        page_break(doc)
        heading(doc, f"DCF — {F['live_case']} case")
        para(doc, self.N["dcf_commentary"], align="justify")
        cols = D.fy_columns(3)
        yrs = self.fcst
        hdr = ["$m"] + [f"{y % 100}E" for y in yrs]
        lines = [("revenue", "Revenue", "n"), ("ebit", "EBIT", "n"), ("ebit_margin", "  EBIT margin", "p2"),
                 ("nopat", "NOPAT", "n"), ("da", "+ D&A", "n"), ("capex", "− Capex", "n"),
                 ("chg_nwc", "± Working capital", "n"), ("fcff", "FCFF", "n"),
                 ("reinv_rate", "  Reinvestment rate", "p0"), ("roic", "  ROIC (opening IC)", "p0"),
                 ("year_frac", "Share of year (stub)", "p0"), ("df", "Discount factor", "x3"),
                 ("pv_fcff", "PV of FCFF", "n")]
        rows = []
        for key, lab, fm in lines:
            r = D.row_of(key)
            vals = [D.v(r, cols[y]) for y in yrs]
            fmt = {"n": lambda v: num(v), "p2": lambda v: pct(v, 2), "p0": lambda v: pct(v, 0),
                   "x3": lambda v: f"{v:.3f}"}[fm]
            rows.append([lab] + [fmt(v) if v is not None else "" for v in vals])
        table(doc, hdr, rows, [1.45] + [0.555] * len(yrs), size=6.8, bold_rows=(7, 12),
              italic_rows=(2, 8, 9))
        source(doc, f"EVE model, DCF §1–2 ({F['live_case']} case). FCFF = NOPAT + D&A − capex ± ΔNWC; SBC not "
                    "added back; stub period from the valuation date, mid-year discounting.")

        left, right = layout_grid(doc, [3.45, 3.55])
        para(left, "Terminal value and equity bridge", 9.5, NAVY, True, after=2)
        k = lambda key: D.k(key, "E")  # noqa: E731
        rows = [["WACC / terminal g / RONIC", f"{pct(k('wacc'), 1)} / {pct(k('g'), 1)} / {pct(k('ronic'), 0)}"],
                ["NOPAT FY" + str(self.fcst[-1] + 1) + "E", num(k("nopat_t1"))],
                ["Reinvestment rate g ÷ RONIC", pct(k("reinv_t"), 0)],
                ["Terminal value", num(k("tv"))],
                ["PV of FCFF " + F["fy_range"].text, num(k("sum_pv_fcff"))],
                ["PV of terminal value", num(k("pv_tv"))],
                ["Enterprise value", num(k("ev"))],
                ["+ Cash and ST investments", num(k("cash"))],
                ["− Debt (leases excluded)", num(k("debt"))],
                ["− Non-controlling interests", num(-k("nci") if k("nci") else 0)],
                ["Equity value", num(k("equity"))],
                ["Diluted shares (m)", f"{k('shares'):,.1f}"],
                ["Value per share", usd(k("value_ps"), 2)],
                ["Implied terminal EV/EBITDA", mult(k("tv_ev_ebitda"))]]
        table(left, None, rows, [2.25, 1.1], size=7.2, bold_rows=(6, 10, 12))
        drop_leading_empty(left)
        para(right, "Cost of capital", 9.5, NAVY, True, after=2)
        W = m.s("WACC")
        wk = lambda key: W.k(key, "C")  # noqa: E731
        rows = [["Risk-free rate (10-yr UST)", pct(wk("rf"), 2)], ["Equity risk premium", pct(wk("erp"), 2)],
                ["Beta raw / adjusted", f"{wk('beta_raw'):.2f} / {wk('beta'):.2f}"],
                ["Cost of equity", pct(wk("ke"), 2)],
                ["Pre-tax cost of debt (rf + spread)", pct(wk("kd_pre"), 2)],
                ["After-tax cost of debt", pct(wk("kd"), 2)],
                ["Equity / debt weight", f"{pct(wk('w_e'), 1)} / {pct(wk('w_d'), 1)}"],
                ["WACC (used, rounded)", pct(wk("wacc_rounded"), 1)]]
        table(right, None, rows, [2.45, 1.0], size=7.2, bold_rows=(3, 7))
        drop_leading_empty(right)
        source(doc, "EVE model, DCF §3–4 and WACC tab. Balance sheet at the latest 10-K "
                    f"({F['lfy']}); market inputs at {F['val_date']}.")

        para(doc, "Sensitivity — value per share, WACC × terminal growth", 9.5, NAVY, True, before=4, after=2,
             keep_next=True)
        g = dcf_grid(m)
        price = F["price"].value
        rows, fills = [], {}
        for i, (w, vals) in enumerate(zip(g["wacc"], g["values"])):
            rows.append([pct(w, 1)] + [usd(v) for v in vals])
            for j, v in enumerate(vals):
                if j == len(vals) // 2 and i == len(g["wacc"]) // 2:
                    fills[(i, j + 1)] = PALE
        table(doc, ["WACC \\ g"] + [pct(x, 1) for x in g["g"]], rows, [1.2] + [0.9] * 5, fills=fills,
              zebra=False, first_bold=True)
        hi = max(max(r) for r in g["values"])
        source(doc, f"EVE model, DCF §6 ({F['live_case']} case, RONIC held). No cell reaches the "
                    f"{F['price']} share price (highest {usd(hi)}). Shaded = base case.")
        para(doc, self.N["wacc_commentary"], align="justify")

    # -------------------------------------------------------------- reverse DCF
    def reverse_dcf(self):
        F, doc, m = self.F, self.doc, self.m
        R = m.s("RevDCF")
        page_break(doc)
        heading(doc, "Reverse DCF — what has to be true at " + F["price0"].text)
        para(doc, self.N["reverse_dcf_intro"], align="justify")
        rows = []
        for key, name, dp in [("rd_wacc", "WACC", 1), ("rd_g", "Terminal growth", 1),
                              ("rd_margin", "EBIT margin (every year)", 2), ("rd_cagr", "Revenue CAGR", 1)]:
            r = R.row_of(key)
            rows.append([name, pct(R.v(r, "C"), dp), pct(R.v(r, "D"), dp), str(R.v(r, "G") or "")])
        table(doc, ["Lever", "Model", "Implied", "Read-across"], rows, [1.5, 0.65, 0.7, 4.15],
              align=["left", "right", "right", "left"], size=7.2)
        source(doc, "EVE model, RevDCF §2. Each lever solved alone by bisection; everything else at the live case.")

        para(doc, "Two levers together — value per share ($)", 9.5, NAVY, True, before=4, after=2, keep_next=True)
        g = revdcf_grid(m)
        price = F["price"].value
        hdr = ["Rev CAGR ↓ · EBIT margin →"] + [pct(x, 1) for x in g["margin"]]
        rows, fills = [], {}
        for i, (cg, vals) in enumerate(zip(g["cagr"], g["values"])):
            rows.append([pct(cg, 1)] + [usd(v) for v in vals])
            for j, v in enumerate(vals):
                if v is not None and v >= price:
                    fills[(i, j + 1)] = "D9EAD3"
        fills[(0, 1)] = PALE
        table(doc, hdr, rows, [1.6] + [0.9] * len(g["margin"]), fills=fills, zebra=False, first_bold=True)
        source(doc, f"EVE model, RevDCF §3. Green = at or above the {F['price']} price; shaded = model "
                    "(no uplift). Uplifts apply to every forecast year and the terminal year.")
        para(doc, f"The least demanding combination on the grid is **{F['combo_cagr']} revenue growth a year "
                  f"for ten years with a {F['combo_margin']} EBIT margin** — against {F['hist_cagr']} growth "
                  f"and a best margin of {F['best_margin']} over the last ten years. Each +1 pt of margin in "
                  f"every year is worth {F['margin_value_pt']} per share; growth on its own is worth less, "
                  "because growth needs reinvestment.", align="justify")

    # -------------------------------------------------------------- scenarios
    def scenarios(self):
        F, doc, m = self.F, self.doc, self.m
        A = m.s("Assumptions")
        page_break(doc)
        heading(doc, "Scenarios")
        para(doc, self.N["scenario_commentary"], align="justify")
        drivers = [("rev_growth", "Revenue growth, yrs 1–5 / yr 10", 1, True),
                   ("gross_margin", "Gross margin, yrs 1–5 / yr 10", 1, True),
                   ("sga_pct", "SG&A % revenue, yrs 1–5 / yr 10", 1, True),
                   ("capex_pct_rev", "Capex % revenue, yrs 1–5 / yr 10", 1, True),
                   ("regular_div_payout", "Regular dividend payout", 0, False),
                   ("buyback_pct_ni", "Buybacks % net income", 0, False),
                   ("terminal_g", "Terminal growth", 1, False),
                   ("ronic", "RONIC (terminal)", 1, False)]
        rows = []
        for key, lab, dp, two in drivers:
            r = [lab]
            for i in (1, 2, 3):
                y, z = A.k(f"{key}|{i}", "Y"), A.k(f"{key}|{i}", "Z")
                r.append(f"{pct(y, dp)} / {pct(z, dp)}" if two and z is not None else pct(y, dp))
            r.append(_clean_rationale(A.k(f"{key}|1", "D")))
            r.append(_clean_rationale(A.k(f"{key}|3", "D")))
            rows.append(r)
        table(doc, ["Driver", "Bear", "Base", "Bull", "Bear rationale", "Bull rationale"], rows,
              [1.55, 0.72, 0.72, 0.72, 1.65, 1.65], align=["left", "right", "right", "right", "left", "left"],
              size=6.6)
        source(doc, "EVE model, Assumptions (scenario blocks; col D rationale). Fade: flat to year 5, linear "
                    "to year 10.")
        left, right = layout_grid(doc, [3.45, 3.55])
        image(left, self.c["scen"], 3.35)
        drop_leading_empty(left)
        para(right, "12-month target, total return and rating by cash policy", 8.5, NAVY, True, after=2)
        pols = self.cp_names
        live = "Base"  # published target = live Base case (save the model on Base)
        g = m.out[(m.out.section == "case_grid") & (m.out.case == live)]

        def cell(metric, p, text=False):
            d = g[(g.metric == metric) & (g.cash_policy == p)]
            if d.empty:
                return "–"
            return str(d["text"].iloc[0]) if text else float(d["value"].iloc[0])

        rec = F["cp_rec"].text.lower()
        short = [p.replace(" cash", "").replace("Special dividends", "Special div.")
                 .replace("Extra buybacks", "Buybacks") for p in pols]
        rows = [["12-month target"] + [usd(cell("target_price", p)) for p in pols],
                ["Total return"] + [pct(cell("exp_total_return", p), 0, sign=True) for p in pols],
                ["Rating"] + [cell("rating", p, text=True) for p in pols]]
        hdr = [""] + [f"{s} ★" if p.lower() == rec else s for p, s in zip(pols, short)]
        table(right, hdr, rows, [1.0, 0.85, 0.85, 0.85], size=7.2)
        para(right, "One rated target: blended value × (1 + kₑ) − next-12-month DPS. The blended value is "
                    "already probability-weighted across Bear / Base / Bull, so the scenario does not move "
                    "the target; the cash policy moves it only through the dividend deducted (a special "
                    "dividend lowers the target, not the total return). Scenario ranges are in the chart "
                    "and the Scenario values table. ★ = recommended policy.",
             7.5, GREY_TXT, italic=True, before=3)
        drop_leading_empty(right)
        source(doc, "EVE model, Valuation §3 and CaseGrid §2 (live Base case; cash policies from Schedules §9).")

    # -------------------------------------------------------------- comps
    def comps(self):
        F, doc, m = self.F, self.doc, self.m
        page_break(doc)
        heading(doc, "Comparables")
        para(doc, self.N["comps_commentary"] + " " + self.N["thesis"][2]["body"], align="justify")
        c = m.comps()
        rows, bold = [], []
        for i, (name, r) in enumerate(c.iterrows()):
            rows.append([name, bn(r.ev), pct(r.rev_growth, 1), pct(r.ebitda_margin, 1), pct(r.roic, 1),
                         mult(r.ev_sales, 2), mult(r.ev_ebitda), mult(r.ev_ebit), mult(r.pe_lfy), mult(r.pe_ntm)])
            if r.role != "Peer":
                bold.append(i)
        table(doc, ["Company", "EV", "Rev growth", "EBITDA mgn", "ROIC", "EV/Sales", "EV/EBITDA", "EV/EBIT",
                    "P/E LFY", "P/E NTM"], rows, [0.9, 0.75, 0.68, 0.72, 0.62, 0.62, 0.7, 0.62, 0.62, 0.62],
              bold_rows=tuple(bold), size=7.2)
        source(doc, "EVE model, Comps (Step 1 pipeline 10-K data for each peer; Yahoo Finance prices and "
                    f"consensus at {F['val_date']}). LFY = last fiscal year; EV excludes operating leases. "
                    "ROIC on a financing basis (differs from the operating ROIC used in the DCF).")
        left, right = layout_grid(doc, [3.5, 3.5])
        image(left, self.c["pe"], 3.4)
        image(right, self.c["sc"], 3.4)
        drop_leading_empty(left)
        drop_leading_empty(right)
        if F["reg_meaningful"].value:
            note = (f"EVE model, Comps. Peer regressions of EV/EBIT on ROIC and growth: {F['r2_text']}; see the "
                    "model's Comps §regression for the fitted multiple.")
        else:
            note = (f"EVE model, Comps. Peer regressions of EV/EBIT on ROIC and growth are not meaningful "
                    f"({F['r2_text']}, below the 0.30 threshold), so no trend line is drawn and the premium is "
                    "reported, not regression-adjusted.")
        source(doc, note)

    # -------------------------------------------------------------- financials
    def financials(self):
        F, doc, m = self.F, self.doc, self.m
        page_break(doc)
        heading(doc, "Financials")
        para(doc, self.N["financials_commentary"], align="justify")
        a, b, c = layout_grid(doc, [2.33, 2.33, 2.34])
        for cell, k in [(a, "rev"), (b, "eps"), (c, "fcff")]:
            image(cell, self.c[k], 2.25)
            drop_leading_empty(cell)
        source(doc, "SEC EDGAR 10-K (actuals, navy) via the Step 1 pipeline; EVE model forecasts (light blue), "
                    f"{F['live_case']} case.")
        yrs = self.hist[-4:] + self.fcst[:5]
        ts = m.ts
        hdr = ["$m"] + [f"{y % 100}{'A' if y in self.hist else 'E'}" for y in yrs]
        g = lambda k, y: ts(k, y) / ts(k, y - 1) - 1  # noqa: E731
        lines = [
            ("Income statement", None),
            ("Revenue", lambda y: num(ts("revenue", y))),
            ("  growth", lambda y: pct(g("revenue", y), 1)),
            ("Gross profit", lambda y: num(ts("gross_profit", y))),
            ("  gross margin", lambda y: pct(ts("gross_profit", y) / ts("revenue", y), 1)),
            ("EBITDA", lambda y: num(ts("ebitda", y))),
            ("EBIT", lambda y: num(ts("operating_income", y))),
            ("  EBIT margin", lambda y: pct(ts("operating_income", y) / ts("revenue", y), 2)),
            ("Net income", lambda y: num(ts("net_income", y))),
            ("Diluted shares (m)", lambda y: f"{ts('shares_diluted', y):,.1f}"),
            ("Diluted EPS ($)", lambda y: f"{ts('eps_diluted', y):.2f}"),
            ("DPS incl. special ($)", lambda y: f"{ts('dps', y):.2f}"),
            ("Cash flow", None),
            ("Cash from operations", lambda y: num(ts("cfo", y))),
            ("Capex", lambda y: num(-abs(ts("capex", y)))),
            ("Free cash flow", lambda y: num(ts("fcf", y))),
            ("FCFF (SBC as cash cost)", lambda y: num(ts("fcff", y))),
            ("Dividends paid", lambda y: num(ts("dividends_paid", y))),
            ("Share buybacks", lambda y: num(ts("buybacks", y))),
            ("Balance sheet and returns", None),
            ("Cash + ST investments", lambda y: num(ts("cash", y) + (ts("short_term_investments", y) or 0))),
            ("Total debt (ex leases)", lambda y: num(ts("total_debt", y))),
            ("Net working capital", lambda y: num(ts("net_working_capital", y))),
            ("Total equity", lambda y: num(ts("total_equity", y))),
            ("ROIC", lambda y: pct(ts("roic", y), 1)),
        ]
        rows, sect, ital, bold = [], [], [], []
        for i, (lab, fn) in enumerate(lines):
            if fn is None:
                rows.append([lab])
                sect.append(i)
                continue
            rows.append([lab] + [fn(y) for y in yrs])
            if lab.startswith("  "):
                ital.append(i)
            if lab in ("Revenue", "EBIT", "Diluted EPS ($)", "FCFF (SBC as cash cost)"):
                bold.append(i)
        table(doc, hdr, rows, [1.6] + [0.6] * len(yrs), size=6.8, section_rows=tuple(sect),
              italic_rows=tuple(ital), bold_rows=tuple(bold), zebra=False)
        source(doc, f"SEC EDGAR 10-K via the Step 1 pipeline (A); EVE model (E), {F['live_case']} case, "
                    f"{F['live_policy'].text.lower()} cash policy. Fiscal years end in {F['fye_month']} (52/53-week "
                    f"calendar); 53-week years: {F['weeks53']}.")

    # -------------------------------------------------------------- capital allocation
    def capital_allocation(self):
        F, doc, m = self.F, self.doc, self.m
        V = m.s("Valuation")
        page_break(doc)
        heading(doc, f"Capital allocation: recommended policy — {F['cp_rec'].text.lower()}")
        para(doc, self.N["cash_policy_commentary"], align="justify")
        r = {k: V.row_of(k) for k in ["cp_eps", "cp_returned", "cp_cash", "cp_shares", "cp_roe"]}
        rows = [["Diluted EPS " + F["fy_last"].text + " ($)"] + [f"{V.v(r['cp_eps'], c):.2f}" for c in "CDE"],
                ["Cumulative cash returned " + F["fy_range"].text] + [num(V.v(r["cp_returned"], c)) for c in "CDE"],
                ["Cash + ST investments " + F["fy_last"].text] + [num(V.v(r["cp_cash"], c)) for c in "CDE"],
                ["Diluted shares " + F["fy_last"].text + " (m)"] + [f"{V.v(r['cp_shares'], c):,.1f}" for c in "CDE"],
                ["ROE " + F["fy_last"].text] + [pct(V.v(r["cp_roe"], c), 1) for c in "CDE"]]
        table(doc, ["$m, Base case"] + self.cp_names, rows, [2.8, 1.4, 1.4, 1.4])
        source(doc, "EVE model, Valuation §5 and Schedules §9. DCF value is unaffected by the policy "
                    "(FCFF is before financing).")
        image(doc, self.c["cp"], 6.6)

    # -------------------------------------------------------------- risks
    def risks(self):
        N, doc = self.N, self.doc
        heading(doc, "Risks to our rating")
        heading(doc, "Upside risks (the shares do not fall to fair value)", 2)
        for r in N["risks_upside"]:
            bullet(doc, r)
        heading(doc, "Downside risks to the business", 2)
        para(doc, "These would lower fair value further; they are risks to the company, not to a SELL rating.",
             8.5, GREY_TXT, italic=True)
        for r in N["risks_downside"]:
            bullet(doc, r)

    # -------------------------------------------------------------- appendix
    def appendix(self):
        F, doc, m = self.F, self.doc, self.m
        C = m.s("Checks")
        page_break(doc)
        heading(doc, "Appendix A — Model integrity")
        n_hard = n_hard_ok = 0
        warns, infos = [], []
        for (r, c), v in sorted(C.cells.items()):
            if c != 7 or not isinstance(v, str):
                continue
            status = C.v(r, "F")
            if v == "Hard":
                n_hard += 1
                n_hard_ok += status == "OK"
            elif v == "Soft" and status == "WARN":
                warns.append(r)
            elif v == "Info":
                infos.append(r)
        para(doc, f"Master check **{C.k('MASTER CHECK', 'B')}**: {n_hard_ok} of {n_hard} hard checks pass "
                  f"(historical integrity of the 10-K data, three-statement balance, DCF and comps mechanics, "
                  f"Power BI feed). {len(warns)} soft warning{'s are' if len(warns) != 1 else ' is'} open and explained "
                  f"below; {'they do' if len(warns) != 1 else 'it does'} not affect the master check.")
        expl = {
            "warn_assump_flags": self._flag_text(),
            "warn_payout": (f"Expected: under the {F['live_policy'].text.lower()} policy, {F['fy1']} pays out the cash "
                            "accumulated above the minimum in one catch-up special dividend "
                            f"(DPS {F['dps_fy1']}); later years return to normal payout."),
        }
        rows = [[C.v(r, "B"), C.v(r, "C"), num(C.v(r, "D")), expl.get(C.v(r, "B"), str(C.v(r, "H") or ""))]
                for r in warns]
        if rows:
            table(doc, ["Warning", "Check", "Count", "Explanation"], rows, [1.25, 2.3, 0.5, 2.95],
                  align=["left", "left", "right", "left"], size=7.2)
        rows = [[C.v(r, "B"), C.v(r, "C"), _fmt_check(C.v(r, "D"))] for r in infos]
        para(doc, "Information items (simplifications documented in the model)", 9, NAVY, True, before=6,
             after=2, keep_next=True)
        table(doc, ["Item", "Description", "Value"], rows, [1.5, 4.6, 0.9], align=["left", "left", "right"],
              size=7)
        source(doc, f"EVE model, Checks tab ({m.path.name}, saved {m.modified:%d %b %Y %H:%M}).")

        heading(doc, "Appendix B — Methodology")
        for t in [
            "**DCF.** FCFF from a three-statement model (IS, BS, CF and schedules), ten forecast years, stub "
            "period from the valuation date and mid-year discounting. SBC treated as a cash cost; operating "
            "leases kept inside EBIT and excluded from debt.",
            "**Terminal value.** Value-driver formula: NOPAT × (1 − g / RONIC) ÷ (WACC − g). The Bear case "
            "sets RONIC = WACC (no value creation on new investment).",
            f"**Scenarios and target.** Bear / Base / Bull weighted {F['weights']}. Target = blended value × "
            "(1 + ke) − next-12-month DPS, rounded to $5.",
            "**Reverse DCF.** Each lever (WACC, terminal g, EBIT margin, revenue growth) solved by bisection "
            "so that the DCF equals the share price, with everything else at the live case; a two-lever grid "
            "shows combinations.",
            "**Comparables.** LFY multiples from 10-K data (operating leases excluded from EV). NTM P/E "
            "calendarized: w × FY1 + (1 − w) × FY2, w = share of FY1 remaining at the valuation date.",
            "**Cost of capital.** CAPM with the 10-yr Treasury, Damodaran implied ERP and a 60-month "
            "regression beta (Blume-adjusted); cost of debt = rf + market credit spread; market-value weights.",
        ]:
            bullet(doc, t, 8.5)

        heading(doc, "Appendix C — Data sources")
        Mk = m.s("Market")
        rows = []
        for key in ["share_price", "shares_out", "rf_10y", "erp", "beta_raw", "credit_spread", "px_52w_high",
                    "px_52w_low", "tp_consensus_mean", "credit_rating"]:
            try:
                r = Mk.row_of(key)
            except ModelError:
                continue
            v, u, d, s = Mk.v(r, "B"), Mk.v(r, "C"), Mk.v(r, "D"), Mk.v(r, "E")
            if u == "%":
                vt = pct(v, 2)
            elif u == "$/sh":
                vt = usd(v, 2)
            elif isinstance(v, (int, float)):
                vt = f"{v:,.2f}"
            else:
                vt = str(v)
            rows.append([key, vt, d.strftime("%d %b %Y") if hasattr(d, "strftime") else "", str(s)])
        rows.insert(0, ["financials", "FY" + str(self.hist[0]) + "–FY" + str(self.hist[-1]), "",
                        "SEC EDGAR companyfacts (XBRL, US GAAP 10-K) via the Step 1 pipeline"])
        table(doc, ["Input", "Value", "As of", "Source"], rows, [1.3, 1.0, 0.85, 3.85],
              align=["left", "right", "left", "left"], size=7)
        source(doc, "EVE model, Market tab.")

        heading(doc, "Appendix D — Rating system and disclosures")
        V = m.s("Valuation")
        rule = re.search(r"\((.*)\)", str(V.k("tp_rating", "B")))
        rule = rule.group(1).replace("-", "−") if rule else str(V.k("tp_rating", "B"))
        para(doc, f"**Rating system.** {rule}, based on the expected 12-month total return "
                  "(price return to target plus next-12-month dividend yield).", 8.5)
        para(doc, "**Disclosures.** This report was produced by an independent, individual portfolio project "
                  "(the Equity Valuation Engine) using only public data. It is not issued by a broker-dealer or "
                  "investment adviser, is not a solicitation or a recommendation to buy or sell any security, "
                  "and has not been reviewed by any regulator. Figures are model outputs as of the valuation date and will change with new "
                  "data. Past performance is not indicative of future results.", 8, GREY_TXT)
        para(doc, f"Generated by eve_report.py from {m.path.name} on {self.date:%d %b %Y}.", 7, GREY_TXT,
             italic=True)

    def _flag_text(self):
        A = self.m.s("Assumptions")
        out = []
        for key, r in A.keys.items():
            if key.endswith("|2") and A.v(r, "AF") == "outside hist":
                base = key[:-2]
                lr = A.row_of(base)
                lo, hi = A.v(lr, "AD"), A.v(lr, "AE")
                val = A.v(r, "Y")
                u = A.v(r, "C")
                f = (lambda v: f"{v:.0f} {u}") if u == "days" else (lambda v: pct(v, 1))
                out.append(f"{A.v(r, 'B')}: {f(val)} vs 10-yr range {f(lo)}–{f(hi)}. "
                           f"Justification (Assumptions col D): {A.v(r, 'D')}")
        return " ".join(out) or "See Assumptions col D."


def _clean_rationale(t):
    """Assumptions col D notes, minus model-revision history ('; was 9% → 5%') and labels."""
    if not t:
        return ""
    t = re.sub(r"\s*[;.]?\s*was [^;]*$", "", str(t))
    t = re.sub(r"^(Stronger bull|Bull|Bear):\s*", "", t)
    return t.strip().rstrip(";,")


def _fmt_check(v):
    if isinstance(v, float) and not v.is_integer():
        return pct(v, 1) if abs(v) < 1 else f"{v:,.2f}"
    return str(v) if not isinstance(v, float) else f"{v:,.0f}"


# ------------------------------------------------------------------ PDF
def to_pdf(docx_path: Path) -> Path | None:
    pdf = docx_path.with_suffix(".pdf")
    try:  # Word on Windows / macOS
        from docx2pdf import convert  # type: ignore
        convert(str(docx_path), str(pdf))
        if pdf.exists():
            return pdf
    except Exception:
        pass
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    for cand in [r"C:\Program Files\LibreOffice\program\soffice.exe"]:
        if not exe and Path(cand).exists():
            exe = cand
    if exe:
        subprocess.run([exe, "--headless", "--convert-to", "pdf", "--outdir", str(docx_path.parent),
                        str(docx_path)], check=False, capture_output=True, timeout=180)
        if pdf.exists():
            return pdf
    return None


def main(argv=None):
    here = Path(__file__).resolve().parent
    ap = argparse.ArgumentParser(description="EVE Step 4 — investment report generator")
    ap.add_argument("--model", required=True, help="Saved EVE model workbook (.xlsx)")
    ap.add_argument("--narrative", help="Narrative YAML (default: narratives/<TICKER>.yaml)")
    ap.add_argument("--out", default=str(here / "reports"), help="Output folder (a <TICKER> subfolder is used)")
    ap.add_argument("--date", help="Report date YYYY-MM-DD (default: today)")
    ap.add_argument("--no-pdf", action="store_true")
    ap.add_argument("--list-tokens", action="store_true", help="Print every narrative {token} and exit")
    a = ap.parse_args(argv)
    try:
        model = Model(a.model)
        if a.list_tokens:
            for k, f in build_facts(model).items():
                print(f"{{{k}}}".ljust(24), str(f.text)[:60].ljust(62), f.source)
            return 0
        nar = Path(a.narrative) if a.narrative else here / "narratives" / f"{model.ticker}.yaml"
        if not nar.exists():
            raise ModelError(f"No narrative file: {nar} (copy narratives/_TEMPLATE.yaml)")
        out = Path(a.out) / model.ticker
        out.mkdir(parents=True, exist_ok=True)
        d = dt.date.fromisoformat(a.date) if a.date else dt.date.today()
        path = Report(model, nar, out, d).build()
        print(f"Word: {path}")
        if not a.no_pdf:
            pdf = to_pdf(path)
            print(f"PDF:  {pdf}" if pdf else "PDF:  skipped (install docx2pdf with Word, or LibreOffice)")
    except (ModelError, KeyError) as e:
        print(f"ERROR: {e}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
