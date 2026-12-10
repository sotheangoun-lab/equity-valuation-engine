"""EVE Step 4 — charts in the EVE house style (same palette as the Power BI theme)."""
from __future__ import annotations

from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
from matplotlib.ticker import FuncFormatter, MaxNLocator  # noqa: E402

NAVY, BLUE, LIGHT, GREY, GREEN, GOLD, RED = ("#1F3864", "#2F5597", "#8EA9DB", "#A6A6A6",
                                             "#70AD47", "#BF8F00", "#C00000")
PALE = "#D9E1F2"
TEXT = "#262626"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Arial", "Liberation Sans", "DejaVu Sans"],
    "font.size": 8, "axes.titlesize": 9, "axes.titleweight": "bold", "axes.titlecolor": NAVY,
    "axes.titlelocation": "left", "axes.edgecolor": GREY, "axes.labelcolor": TEXT,
    "xtick.color": TEXT, "ytick.color": TEXT, "axes.spines.top": False, "axes.spines.right": False,
    "axes.grid": True, "grid.color": "#E7E6E6", "grid.linewidth": 0.6, "axes.axisbelow": True,
    "legend.frameon": False, "legend.fontsize": 7.5, "savefig.dpi": 220,
})

usd_fmt = FuncFormatter(lambda v, _: f"${v:,.0f}")
pct_fmt = FuncFormatter(lambda v, _: f"{v * 100:.0f}%")
bn_fmt = FuncFormatter(lambda v, _: f"${v / 1000:,.0f}bn")


def _thin_ticks(ax, labels, every=3):
    idx = list(range(0, len(labels), every))
    ax.set_xticks(idx)
    ax.set_xticklabels([f"FY{labels[i]}" for i in idx])


def _save(fig, path: Path):
    fig.savefig(path, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return path


def football_field(ff, price, target, path, w=6.9, h=2.9):
    """ff: DataFrame from Model.football() — rows with Low / High / Point."""
    bars = ff[~ff.metric.isin(["ff_price", "ff_target"])].iloc[::-1]
    fig, ax = plt.subplots(figsize=(w, h))
    y = range(len(bars))
    colors = [GREY if m == "ff_52w" else GOLD if m == "ff_consensus" else LIGHT if m.startswith("ff_ev") or m == "ff_pe"
              else NAVY for m in bars.metric]
    ax.barh(list(y), bars.High - bars.Low, left=bars.Low, color=colors, height=0.56)
    ax.scatter(bars.Point, list(y), marker="|", s=180, color="white", linewidths=1.6, zorder=3)
    for i, (_, r) in enumerate(bars.iterrows()):
        ax.text(r.Low - 12, i, f"${r.Low:,.0f}", va="center", ha="right", fontsize=7)
        ax.text(r.High + 12, i, f"${r.High:,.0f}", va="center", ha="left", fontsize=7)
    ax.set_yticks(list(y))
    ax.set_yticklabels([l.replace(" (25th–75th pct)", "").replace(" (point = probability-weighted)", "")
                        .replace(" (live scenario)", "") for l in bars.label], fontsize=7.5)
    ax.axvline(price, color=RED, ls="--", lw=1.1)
    ax.axvline(target, color=NAVY, ls="-", lw=1.1)
    top = len(bars) - 0.35
    ax.text(price, top, f" Price ${price:,.0f}", color=RED, fontsize=7.5, va="bottom", fontweight="bold")
    ax.text(target, top, f"Target ${target:,.0f} ", color=NAVY, fontsize=7.5, va="bottom", ha="right",
            fontweight="bold")
    ax.xaxis.set_major_formatter(usd_fmt)
    lo = min(bars.Low.min(), target) - 90
    ax.set_xlim(max(0, lo), max(bars.High.max(), price) + 110)
    ax.grid(axis="y", visible=False)
    ax.set_ylim(-0.6, len(bars) - 0.1)
    return _save(fig, path)


def scenario_bars(vals: dict, weights: dict, price, path, w=3.35, h=2.5):
    fig, ax = plt.subplots(figsize=(w, h))
    names = list(vals)
    c = [LIGHT, NAVY, BLUE, GOLD][: len(names)]
    b = ax.bar(names, [vals[n] for n in names], color=c, width=0.6)
    for rect, n in zip(b, names):
        lab = f"${vals[n]:,.0f}" + (f"\n{weights[n] * 100:.0f}% wt" if n in weights else "")
        ax.text(rect.get_x() + rect.get_width() / 2, rect.get_height() + 15, lab, ha="center", va="bottom",
                fontsize=7)
    ax.axhline(price, color=RED, ls="--", lw=1.1)
    ax.text(len(names) - 0.5, price + 15, f"Price ${price:,.0f}", color=RED, ha="right", fontsize=7.5,
            fontweight="bold")
    ax.yaxis.set_major_formatter(usd_fmt)
    ax.set_ylim(0, price * 1.18)
    ax.set_title("DCF value per share by scenario")
    ax.grid(axis="x", visible=False)
    return _save(fig, path)


def revenue_margin(years, rev, margin, n_hist, path, w=3.35, h=2.5):
    fig, ax = plt.subplots(figsize=(w, h))
    cols = [NAVY] * n_hist + [LIGHT] * (len(years) - n_hist)
    ax.bar([str(y)[2:] for y in years], rev, color=cols, width=0.7)
    ax.yaxis.set_major_formatter(bn_fmt)
    ax2 = ax.twinx()
    ax2.plot([str(y)[2:] for y in years], margin, color=GOLD, marker="o", ms=2.5, lw=1.4)
    ax2.yaxis.set_major_formatter(FuncFormatter(lambda v, _: f"{v * 100:.1f}%"))
    ax2.set_ylim(0, max(margin) * 1.6)
    ax2.grid(False)
    ax2.spines["right"].set_visible(True)
    ax.set_title("Revenue and EBIT margin (line)")
    _thin_ticks(ax, [str(y)[2:] for y in years])
    ax.tick_params(axis="x", labelsize=7)
    ax.grid(axis="x", visible=False)
    return _save(fig, path)


def eps_dps(years, eps, dps, n_hist, path, w=3.35, h=2.5):
    fig, ax = plt.subplots(figsize=(w, h))
    x = [str(y)[2:] for y in years]
    ax.plot(x, eps, color=NAVY, marker="o", ms=2.5, lw=1.5, label="Diluted EPS")
    ax.bar(x, dps, color=[LIGHT if i < n_hist else PALE for i in range(len(x))], width=0.6,
           label="DPS (incl. special)")
    ax.axvline(n_hist - 0.5, color=GREY, ls=":", lw=1)
    ax.yaxis.set_major_formatter(usd_fmt)
    ax.legend(loc="upper left", fontsize=6.5)
    ax.set_title("EPS and DPS ($/share)")
    _thin_ticks(ax, x)
    ax.tick_params(axis="x", labelsize=7)
    ax.grid(axis="x", visible=False)
    return _save(fig, path)


def fcff_roic(years, fcff, roic, n_hist, path, w=3.35, h=2.5):
    fig, ax = plt.subplots(figsize=(w, h))
    x = [str(y)[2:] for y in years]
    ax.bar(x, fcff, color=[NAVY if i < n_hist else LIGHT for i in range(len(x))], width=0.7)
    ax.yaxis.set_major_locator(MaxNLocator(nbins=4, steps=[1, 2, 5, 10]))
    ax.yaxis.set_major_formatter(bn_fmt)
    ax2 = ax.twinx()
    ax2.plot(x, roic, color=GOLD, marker="o", ms=2.5, lw=1.4)
    ax2.yaxis.set_major_formatter(pct_fmt)
    ax2.set_ylim(0, max(r for r in roic if r is not None) * 1.3)
    ax2.grid(False)
    ax2.spines["right"].set_visible(True)
    ax.set_title("FCFF and ROIC (line)")
    _thin_ticks(ax, x)
    ax.tick_params(axis="x", labelsize=7)
    ax.grid(axis="x", visible=False)
    return _save(fig, path)


def pe_ntm_bars(comps, path, w=3.35, h=2.6):
    d = comps.sort_values("pe_ntm")
    fig, ax = plt.subplots(figsize=(w, h))
    cols = [NAVY if r == "Subject" else GOLD if r == "Peer median" else LIGHT for r in d.role]
    ax.barh(d.index, d.pe_ntm, color=cols, height=0.62)
    for i, v in enumerate(d.pe_ntm):
        ax.text(v + 0.6, i, f"{v:.1f}x", va="center", fontsize=7)
    ax.set_xlim(0, d.pe_ntm.max() * 1.18)
    ax.set_title("P/E NTM, calendarized consensus")
    ax.grid(axis="y", visible=False)
    ax.xaxis.set_major_formatter(FuncFormatter(lambda v, _: f"{v:.0f}x"))
    return _save(fig, path)


def ebit_roic_scatter(comps, path, w=3.35, h=2.6, r2=None):
    d = comps[comps.role != "Peer median"]
    med = comps[comps.role == "Peer median"].ev_ebit.iloc[0]
    fig, ax = plt.subplots(figsize=(w, h))
    for name, r in d.iterrows():
        c = NAVY if r.role == "Subject" else BLUE
        ax.scatter(r.roic, r.ev_ebit, color=c, s=28 if r.role == "Subject" else 18, zorder=3)
        ax.annotate(name, (r.roic, r.ev_ebit), xytext=(4, 3), textcoords="offset points", fontsize=7,
                    color=c, fontweight="bold" if r.role == "Subject" else "normal")
    ax.axhline(med, color=GREY, ls="--", lw=1)
    ax.text(ax.get_xlim()[1] if False else d.roic.max() * 1.02, med + 0.6, f"Peer median {med:.1f}x",
            fontsize=7, color="#7F7F7F", ha="right")
    ax.xaxis.set_major_formatter(pct_fmt)
    ax.yaxis.set_major_formatter(FuncFormatter(lambda v, _: f"{v:.0f}x"))
    ax.set_xlabel("ROIC (financing basis)")
    ax.set_title("EV/EBIT LFY vs ROIC" + (f" — R² {r2:.2f}" if isinstance(r2, (int, float)) else ""))
    ax.set_xlim(0, d.roic.max() * 1.12)
    return _save(fig, path)


def cash_policy_bars(names, eps, roe, path, w=6.9, h=2.0):
    fig, (a1, a2) = plt.subplots(1, 2, figsize=(w, h))
    c = [LIGHT, NAVY, BLUE]
    a1.barh(names, eps, color=c, height=0.6)
    for i, v in enumerate(eps):
        a1.text(v + 0.4, i, f"${v:.2f}", va="center", fontsize=7)
    a1.set_xlim(0, max(eps) * 1.2)
    a1.set_title("Diluted EPS, final forecast year")
    a1.xaxis.set_major_formatter(usd_fmt)
    a2.barh(names, roe, color=c, height=0.6)
    for i, v in enumerate(roe):
        a2.text(v + 0.004, i, f"{v * 100:.1f}%", va="center", fontsize=7)
    a2.set_xlim(0, max(roe) * 1.25)
    a2.set_title("ROE, final forecast year")
    a2.xaxis.set_major_formatter(pct_fmt)
    a2.set_yticklabels([])
    for a in (a1, a2):
        a.grid(axis="y", visible=False)
        a.invert_yaxis()
    fig.tight_layout(w_pad=1.5)
    return _save(fig, path)
