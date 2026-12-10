"""EVE Step 4 — facts: every number the report quotes, computed once from the model.

`build_facts(model)` returns a dict of {key: Fact}. Narrative text refers to facts by
key ({price}, {target} ...), so prose and tables always show the model's numbers.
"""
from __future__ import annotations

from dataclasses import dataclass

from eve_model import Model


# ------------------------------------------------------------------ formatting
def usd(x, dp=0):
    if x is None:
        return "n/a"
    s = f"{abs(x):,.{dp}f}"
    return f"-${s}" if x < 0 else f"${s}"


def num(x, dp=0, paren=True):
    if x is None:
        return "–"
    if abs(x) < 0.5 * 10 ** -dp:
        return "–"
    s = f"{abs(x):,.{dp}f}"
    return f"({s})" if (x < 0 and paren) else (f"-{s}" if x < 0 else s)


def pct(x, dp=1, sign=False):
    if x is None:
        return "n/a"
    s = f"{x * 100:+.{dp}f}%" if sign else f"{x * 100:.{dp}f}%"
    return s.replace("-", "−")


def mult(x, dp=1):
    return "n/a" if x is None else f"{x:.{dp}f}x"


def bn(x, dp=0):
    return "–" if x is None or x != x else f"${x / 1000:,.{dp}f}bn"


def pct_s(x):
    """0 dp when the percentage is whole, else 1 dp (e.g. 25%, 8.7%)."""
    return pct(x, 0 if abs(x * 100 - round(x * 100)) < 1e-6 else 1)


def pts(x, dp=1):
    return f"{x * 100:+.{dp}f} pt".replace("-", "−")


@dataclass
class Fact:
    value: object
    text: str
    source: str

    def __str__(self):
        return self.text


def build_facts(m: Model) -> dict:
    F = {}

    def add(key, value, text, source):
        F[key] = Fact(value, text, source)

    V = m.s("Valuation")
    W = m.s("WACC")
    D = m.s("DCF")
    R = m.s("RevDCF")
    Mk = m.s("Market")
    case, policy = m.live_case()
    hist, fcst = m.ts_years()
    lfy, fy1, fy_last = hist[-1], fcst[0], fcst[-1]

    add("ticker", m.ticker, m.ticker, "Output")
    add("val_date", m.val_date, f"{m.val_date.day} {m.val_date:%b %Y}", "Inputs (ValDate)")
    add("live_case", case, case, "Cover")
    add("live_policy", policy, policy, "Cover")
    add("lfy", lfy, f"FY{lfy}", "Output")
    add("fy1", fy1, f"FY{fy1}E", "Output")
    add("fy_last", fy_last, f"FY{fy_last}E", "Output")
    add("fy_range", None, f"FY{fy1}E–FY{fy_last}E", "Output")

    # ---- price, target, rating
    price = m.val("share_price")
    tp = m.val("target_price")
    tsr = m.val("exp_total_return")
    rating = m.val("rating", text=True)
    add("price", price, usd(price, 2), "Market: Yahoo Finance close at ValDate")
    add("price0", price, usd(price), "Market")
    add("target", tp, usd(tp), "Valuation §3")
    add("rating", rating, rating, "Valuation §3 (BUY ≥ +15%, SELL ≤ −10% total return)")
    add("tsr", tsr, pct(tsr, 0, sign=True), "Valuation §3")
    pr = V.k("tp_ret_price")
    add("price_return", pr, pct(pr, 0, sign=True), "Valuation §3")
    dy = V.k("tp_ret_div")
    add("div_yield_ntm", dy, pct(dy, 1), "Valuation §3")
    dps_ntm = V.k("tp_dps")
    add("dps_ntm", dps_ntm, usd(dps_ntm, 2), "Valuation §3 (FY1 DPS incl. special)")
    add("ke", m.val("cost_of_equity"), pct(m.val("cost_of_equity"), 2), "WACC")
    prem = V.k("tp_premium")
    add("premium_to_value", prem, pct(prem, 0), "Valuation §3")
    add("price_to_value", price / m.val("blended_value_ps"), mult(price / m.val("blended_value_ps")), "derived")

    # ---- DCF
    for c in ["Bear", "Base", "Bull", "Weighted"]:
        v = m.val("dcf_value_ps", c)
        add(f"dcf_{c.lower()}", v, usd(v), f"Valuation §1–2 ({c})")
        add(f"dcf_{c.lower()}_up", v / price - 1, pct(v / price - 1, 0, sign=True), "derived")
        add(f"dcf_{c.lower()}_gap", 1 - v / price, pct(1 - v / price, 0), "derived: shortfall vs price")
        if c != "Weighted":
            add(f"w_{c.lower()}", m.val("scenario_weight", c), pct(m.val("scenario_weight", c), 0), "Inputs")
            ev = m.val("dcf_ev", c)
            add(f"ev_{c.lower()}", ev, bn(ev), "Valuation §1")
    blended = m.val("blended_value_ps")
    add("blended", blended, usd(blended, 2), "Valuation §3")
    w_dcf = V.k("tp_wdcf")
    add("w_dcf", w_dcf, pct(w_dcf, 0), "Inputs")
    add("comps_value", V.k("tp_comps"), usd(V.k("tp_comps")), "Valuation §3 (peer median)")
    for k in ["wacc", "rf", "erp", "kd_after_tax", "w_e"]:
        add(k, m.val(k), pct(m.val(k), 2 if k != "w_e" else 1), m.val_src(k))
    add("wacc1", m.val("wacc"), pct(m.val("wacc"), 1), "WACC")
    add("beta", m.val("beta"), f"{m.val('beta'):.2f}", "WACC (Blume-adjusted regression)")
    add("beta_raw", W.k("beta_raw"), f"{W.k('beta_raw'):.2f}", "Beta tab: 60 monthly returns")
    add("kd_pre", W.k("kd_pre"), pct(W.k("kd_pre"), 2), "WACC")
    add("terminal_g", m.val("terminal_g"), pct(m.val("terminal_g"), 1), "DCF (live)")
    add("ronic", m.val("ronic"), pct(m.val("ronic"), 0), "DCF (live)")
    add("tv_share", m.val("tv_share"), pct(m.val("tv_share"), 0), "DCF (live)")
    add("tv_ev_ebitda", D.k("tv_ev_ebitda", "E"), mult(D.k("tv_ev_ebitda", "E")), "DCF §3")
    add("tv_ev_nopat", D.k("tv_ev_nopat", "E"), mult(D.k("tv_ev_nopat", "E")), "DCF §3")
    add("mkt_ev", D.k("mkt_ev", "E"), bn(D.k("mkt_ev", "E")), "DCF §5")
    add("mkt_cap", W.k("e_mv"), bn(W.k("e_mv")), "WACC (price × diluted shares)")
    add("shares_dil", W.k("shares_dil"), f"{W.k('shares_dil'):,.1f}m", "WACC")
    nc = D.k("cash", "E") + D.k("debt", "E")
    add("net_cash", nc, bn(abs(nc), 1), "DCF §4")
    add("net_cash_label", None, "Net cash" if nc >= 0 else "Net debt", "DCF §4")
    add("mkt_ev_ebitda_fy1", D.k("mkt_ev_ebitda", "E"), mult(D.k("mkt_ev_ebitda", "E")), "DCF §5")
    add("mkt_pe_fy1", D.k("mkt_pe", "E"), mult(D.k("mkt_pe", "E")), "DCF §5")
    add("iv_pe_fy1", D.k("mult_pe", "E"), mult(D.k("mult_pe", "E")), "DCF §5")
    add("iv_ev_ebitda_fy1", D.k("mult_ev_ebitda", "E"), mult(D.k("mult_ev_ebitda", "E")), "DCF §5")
    add("credit_rating", Mk.k("credit_rating", "B"), str(Mk.k("credit_rating", "B")), "Market (DBRS Morningstar)")

    # ---- reverse DCF
    for key, k2, dp in [("implied_wacc", "wacc", 1), ("implied_g", "terminal_g", 1)]:
        add(key, m.val(key), pct(m.val(key), dp), "RevDCF §2")
    add("implied_margin", m.val("implied_ebit_margin"), pct(m.val("implied_ebit_margin"), 1), "RevDCF §2")
    add("model_margin", R.k("rd_margin", "C"), pct(R.k("rd_margin", "C"), 2), "RevDCF §2")
    add("best_margin", R.k("rd_margin", "F"), pct(R.k("rd_margin", "F"), 2), "RevDCF §2 anchor")
    add("implied_cagr", m.val("implied_rev_cagr"), pct(m.val("implied_rev_cagr"), 1), "RevDCF §2")
    add("model_cagr", R.k("rd_cagr", "C"), pct(R.k("rd_cagr", "C"), 1), "RevDCF §2")
    add("hist_cagr", R.k("rd_cagr", "F"), pct(R.k("rd_cagr", "F"), 1), f"RevDCF §2 anchor (last ten fiscal years to FY{lfy})")
    add("value_ronic_inf", m.val("value_ronic_inf"), usd(m.val("value_ronic_inf")), "RevDCF §2")
    add("margin_value_pt", R.k("rd_margin_sens", "C"), usd(R.k("rd_margin_sens", "C")), "RevDCF §4")
    add("rd_ev_mult", R.k("rd_ev", "E"), mult(R.k("rd_ev", "E")), "RevDCF §1")

    # ---- market / street
    add("px_52w_low", m.football().set_index("metric").loc["ff_52w", "Low"], "", "Market")
    F["px_52w_low"].text = usd(F["px_52w_low"].value)
    hi = m.football().set_index("metric").loc["ff_52w", "High"]
    add("px_52w_high", hi, usd(hi), "Market")
    add("low_to_value", F["px_52w_low"].value / blended, mult(F["px_52w_low"].value / blended), "derived")
    ff = m.football().set_index("metric")
    cm = ff.loc["ff_consensus", "Point"]
    add("cons_mean", cm, usd(cm), "Market: Yahoo Finance consensus")
    add("cons_low", ff.loc["ff_consensus", "Low"], usd(ff.loc["ff_consensus", "Low"]), "Market")
    add("cons_high", ff.loc["ff_consensus", "High"], usd(ff.loc["ff_consensus", "High"]), "Market")
    add("cons_n", m.val("tp_consensus_n"), f"{m.val('tp_consensus_n'):.0f}", "Market")
    add("tp_vs_cons", tp / cm - 1, pct(tp / cm - 1, 0, sign=True), "derived")
    add("eps_cons_ntm", m.val("eps_cons_ntm"), usd(m.val("eps_cons_ntm"), 2), "Market / Comps")
    add("pe_ntm", m.val("pe_ntm"), mult(m.val("pe_ntm")), "Comps")
    add("pe_ntm_med", m.val("pe_ntm_peer_median"), mult(m.val("pe_ntm_peer_median")), "Comps")
    pp = m.val("pe_ntm") / m.val("pe_ntm_peer_median") - 1
    add("pe_ntm_prem", pp, pct(pp, 0, sign=True), "derived")

    comps = m.comps()
    subj = comps[comps.role == "Subject"].iloc[0]
    med = comps[comps.role == "Peer median"].iloc[0]
    for k in ["ev_ebitda", "ev_ebit", "pe_lfy"]:
        add(f"{k}_subj", subj[k], mult(subj[k]), "Comps")
        add(f"{k}_med", med[k], mult(med[k]), "Comps")
        add(f"{k}_prem", subj[k] / med[k] - 1, pct(subj[k] / med[k] - 1, 0, sign=True), "derived")
    for k in ["roic", "rev_growth", "ebitda_margin"]:
        add(f"{k}_subj", subj[k], pct(subj[k], 1), "Comps")
        add(f"{k}_med", med[k], pct(med[k], 1), "Comps")
    add("n_peers", int((comps.role == "Peer").sum()), str(int((comps.role == "Peer").sum())), "Comps")
    peers = comps[comps.role == "Peer"].index.tolist()
    add("peer_list", peers, ", ".join(peers), "Comps")

    # ---- financial history and forecast (live case)
    def ts(k, y):
        return m.ts(k, y)
    rev_l, ebit_l = ts("revenue", lfy), ts("operating_income", lfy)
    add("rev_lfy", rev_l, bn(rev_l, 0), "10-K via Step 1")
    add("ebit_margin_lfy", ebit_l / rev_l, pct(ebit_l / rev_l, 2), "derived (10-K)")
    add("eps_lfy", ts("eps_diluted", lfy), usd(ts("eps_diluted", lfy), 2), "10-K")
    add("roic_lfy", ts("roic", lfy), pct(ts("roic", lfy), 0), "Hist_Analysis")
    rev_h0 = ts("revenue", hist[0])
    cagr_h = (rev_l / rev_h0) ** (1 / (lfy - hist[0])) - 1
    add("rev_cagr_hist", cagr_h, pct(cagr_h, 1), f"derived FY{hist[0]}–FY{lfy} (10-K)")
    margins = [ts("operating_income", y) / ts("revenue", y) for y in hist]
    add("ebit_margin_min", min(margins), pct(min(margins), 2), "derived")
    add("ebit_margin_max", max(margins), pct(max(margins), 2), "derived")
    add("eps_fy1", ts("eps_diluted", fy1), usd(ts("eps_diluted", fy1), 2), f"IS ({case})")
    eps_g = ts("eps_diluted", fy1) / ts("eps_diluted", lfy) - 1
    add("eps_fy1_g", eps_g, pct(eps_g, 0, sign=True), "derived")
    add("dps_fy1", ts("dps", fy1), usd(ts("dps", fy1), 2), f"Schedules ({policy})")
    add("rev_last", ts("revenue", fy_last), bn(ts("revenue", fy_last)), "IS")
    add("ebit_margin_last", ts("operating_income", fy_last) / ts("revenue", fy_last),
        pct(ts("operating_income", fy_last) / ts("revenue", fy_last), 2), "IS")
    add("roic_last", ts("roic", fy_last), pct(ts("roic", fy_last), 0), "DCF")

    # ---- capital allocation (Valuation §5)
    add("cp_rec", m.val("cash_policy_rec", text=True), m.val("cash_policy_rec", text=True), "Valuation §5")
    add("bb_value", V.k("cp_bb_value"), usd(V.k("cp_bb_value"), 2), "Valuation §5")
    add("cash_mult", V.k("cp_cash_mult"), mult(V.k("cp_cash_mult")), "Valuation §5")
    add("cp_why", V.k("cp_why"), str(V.k("cp_why")), "Valuation §5")

    # ---- scenario drivers (Assumptions col Y = yrs 1–5, col Z = yr 10)
    A = m.s("Assumptions")
    for i, s in [(1, "bear"), (2, "base"), (3, "bull")]:
        for key, k, col, dp in [("g15", "rev_growth", "Y", 1), ("g10", "rev_growth", "Z", 1),
                                ("gm", "gross_margin", "Y", 1), ("gm10", "gross_margin", "Z", 1),
                                ("sga", "sga_pct", "Y", 1), ("sga10", "sga_pct", "Z", 1),
                                ("tg", "terminal_g", "Y", 1), ("ronic", "ronic", "Y", None)]:
            v = A.k(f"{k}|{i}", col)
            add(f"{s}_{key}", v, pct_s(v) if dp is None else pct(v, dp), f"Assumptions {k}|{i} col {col}")
        r = V.row_of(f"scen|{i}")
        add(f"{s}_margin_last", V.v(r, "H"), pct(V.v(r, "H"), 1), "Valuation §1")
        add(f"{s}_cagr", V.v(r, "G"), pct(V.v(r, "G"), 1), "Valuation §1")
    add("weights", None, " / ".join(f"{m.val('scenario_weight', c) * 100:.0f}" for c in ["Bear", "Base", "Bull"]),
        "Inputs")

    # ---- reverse DCF two-lever grid: least demanding combination (smallest total uplift, pts)
    g = revdcf_grid(m)
    best = None
    for j, mu in enumerate(g["margin_uplift"]):
        for i, gu in enumerate(g["growth_uplift"]):
            if g["values"][i][j] is not None and g["values"][i][j] >= price:
                tot = gu + mu
                if best is None or tot < best[0]:
                    best = (tot, g["cagr"][i], g["margin"][j])
                break
    if best:
        add("combo_cagr", best[1], pct(best[1], 1), "RevDCF §3")
        add("combo_margin", best[2], pct(best[2], 1), "RevDCF §3")
    else:
        add("combo_cagr", None, "beyond the grid", "RevDCF §3")
        add("combo_margin", None, "beyond the grid", "RevDCF §3")

    # ---- WACC sensitivity per 0.5 pt (DCF §6 grid, centre column)
    sg = dcf_grid(m)
    ci = len(sg["g"]) // 2
    col = [row[ci] for row in sg["values"]]
    mid = len(col) // 2
    up, dn = col[mid - 1] - col[mid], col[mid] - col[mid + 1]
    step = abs(sg["wacc"][1] - sg["wacc"][0])
    add("wacc_step", step, f"{step * 100:.1f} pt", "DCF §6")
    add("wacc_step_value", (dn, up), f"${min(up, dn):.0f}–{max(up, dn):.0f}", "DCF §6")

    # ---- comps regressions (Comps rows reg_roic / reg_growth: slope C, R² E)
    Cs = m.s("Comps")
    for key, nm in [("reg_roic", "roic"), ("reg_growth", "growth")]:
        r2 = Cs.k(key, "E")
        add(f"r2_{nm}", r2, f"{r2:.2f}" if isinstance(r2, (int, float)) else "n/m", f"Comps {key}")
    r2s = [F["r2_roic"].value, F["r2_growth"].value]
    r2max = max(x for x in r2s if isinstance(x, (int, float))) if any(isinstance(x, (int, float)) for x in r2s) else None
    add("r2_text", r2max, ("R² " + " / ".join(F[f"r2_{n}"].text for n in ("roic", "growth")) + " (ROIC / growth)"),
        "Comps §regression")
    add("reg_meaningful", r2max is not None and r2max >= 0.30, "", "Comps (threshold R² 0.30)")

    # ---- fiscal calendar (IS row 6 period ends, Assumptions row 8 weeks)
    IS = m.s("IS")
    yc = IS.fy_columns(3)
    ends = [IS.v(6, yc[y]) for y in hist if hasattr(IS.v(6, yc[y]), "strftime")]
    months = [d.strftime("%b") for d in ends]
    fm = max(set(months), key=months.count) if months else ""
    add("fye_month", fm, fm, "IS row 6 (most common period-end month)")
    A8 = m.s("Assumptions")
    ac = A8.fy_columns(3)
    long_years = [y for y in sorted(ac) if A8.v(8, ac[y]) == 53]
    add("weeks53", long_years, ", ".join(f"FY{y}{'E' if y > lfy else ''}" for y in long_years) or "none",
        "Assumptions row 8")

    # ---- checks
    add("warnings_n", m.val("warnings"), f"{m.val('warnings'):.0f}", "Checks")
    return F


def dcf_grid(m: Model) -> dict:
    """DCF §6 sensitivity: WACC (rows) × terminal g (columns)."""
    D = m.s("DCF")
    r0 = D.find("WACC \\ g")
    cols = ["E", "F", "G", "H", "I"]
    gs = [D.v(r0, c) for c in cols]
    waccs, vals = [], []
    r = r0 + 1
    while isinstance(D.v(r, "D"), (int, float)):
        waccs.append(D.v(r, "D"))
        vals.append([D.v(r, c) for c in cols])
        r += 1
    return {"g": gs, "wacc": waccs, "values": vals}


def revdcf_grid(m: Model) -> dict:
    """RevDCF §3: growth uplift (rows) × EBIT-margin uplift (columns)."""
    R = m.s("RevDCF")
    r0 = R.find("Revenue CAGR", contains="↓")  # header row: C = 'Growth uplift', D.. = margin uplifts
    cols = []
    c = 4
    while isinstance(R.v(r0, c), (int, float)):
        cols.append(c)
        c += 1
    mu = [R.v(r0, c) for c in cols]
    margins = [R.v(r0 + 1, c) for c in cols]
    gu, cagr, vals = [], [], []
    r = r0 + 2
    while isinstance(R.v(r, "C"), (int, float)):
        gu.append(R.v(r, "C"))
        cagr.append(R.v(r, "B"))
        vals.append([R.v(r, c) for c in cols])
        r += 1
    return {"margin_uplift": mu, "margin": margins, "growth_uplift": gu, "cagr": cagr, "values": vals}
