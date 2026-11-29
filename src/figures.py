"""Report figures (PNG) from the results/ CSVs.   python -m src.figures  -> results/figures/"""
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.dates as mdates

from .config import RESULTS, TEST_START
from .evaluation import load_features, strategy_returns, portfolio
from .extensions import strategy_book

OUT = RESULTS / "figures"
OUT.mkdir(exist_ok=True)

# reference categorical palette (fixed order) and text tokens
C = ["#2a78d6", "#eb6834", "#1baf7a", "#eda100", "#e87ba4", "#008300"]
INK, INK2, GRID, SURF = "#0b0b0b", "#52514e", "#e4e3df", "#fcfcfb"

plt.rcParams.update({
    "font.family": "DejaVu Sans", "font.size": 10, "axes.edgecolor": GRID, "axes.labelcolor": INK2,
    "xtick.color": INK2, "ytick.color": INK2, "axes.grid": True, "grid.color": GRID,
    "grid.linewidth": 0.8, "axes.spines.top": False, "axes.spines.right": False,
    "figure.facecolor": SURF, "axes.facecolor": SURF, "savefig.facecolor": SURF,
    "axes.titlesize": 12, "axes.titleweight": "bold", "axes.titlecolor": INK, "axes.titlelocation": "left",
    "lines.linewidth": 2,
})


SHORT = {}
short = lambda n: SHORT.get(n, n)


def _label_end(ax, x, y, text, color):
    ax.annotate(text, (x, y), xytext=(6, 0), textcoords="offset points", va="center",
                fontsize=9, color=INK, fontweight="bold")
    ax.plot([x], [y], "o", color=color, ms=4)


def _shade_test(ax):
    ax.axvspan(pd.Timestamp(TEST_START), ax.get_xlim()[1] if False else pd.Timestamp("2026-12-31"),
               color="#f1f0ec", zorder=0, lw=0)
    ax.text(pd.Timestamp(TEST_START), 1.0, "  test period", transform=ax.get_xaxis_transform(),
            va="top", fontsize=8.5, color=INK2)


def fig_cumulative(f, book):
    fig, ax = plt.subplots(figsize=(8.6, 4.4))
    _shade_test(ax)
    for i, name in enumerate(["Macro momentum", "Carry", "Trend", "Macro+carry+trend"]):
        s = portfolio(strategy_returns(f, book[name]))["net"].dropna()
        cum = 100 * s.cumsum()
        ax.plot(cum.index, cum.values, color=C[i], label=name)
        _label_end(ax, cum.index[-1], cum.values[-1], name, C[i])
    ax.axhline(0, color=INK2, lw=0.8)
    ax.set_title("Real-time macro momentum lost money for two decades; carry did the work")
    ax.set_ylabel("Cumulative net return, % (10% vol target)")
    ax.set_xlim(pd.Timestamp("2000-01-01"), pd.Timestamp("2029-12-31"))
    ax.xaxis.set_major_locator(mdates.YearLocator(4))
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%Y"))
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    fig.tight_layout()
    fig.savefig(OUT / "fig1_cumulative_signals.png", dpi=200)
    plt.close(fig)


def fig_sharpe_dots(f, book):
    rows = []
    for name, pos in book.items():
        s = portfolio(strategy_returns(f, pos))["net"].dropna()
        pre, post = s[s.index < TEST_START], s[s.index >= TEST_START]
        sr = lambda x: x.mean() / x.std() * np.sqrt(12)
        rows.append((short(name), sr(pre), sr(post)))
    d = pd.DataFrame(rows, columns=["s", "pre", "test"]).sort_values("test")
    fig, ax = plt.subplots(figsize=(8.6, 0.42 * len(d) + 1.2))
    y = np.arange(len(d))
    ax.hlines(y, d[["pre", "test"]].min(axis=1), d[["pre", "test"]].max(axis=1), color=GRID, lw=2)
    ax.plot(d["pre"], y, "o", color=C[0], ms=8, label="2000-2014 (validation)")
    ax.plot(d["test"], y, "o", color=C[1], ms=8, label="2015+ (test)")
    ax.set_yticks(y, d["s"])
    ax.axvline(0, color=INK2, lw=0.8)
    ax.set_xlabel("Annualised Sharpe ratio, net of 2 bp")
    ax.set_title("Out-of-sample Sharpe ratios: validation vs test period")
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.12), ncol=2, frameon=False, fontsize=9)
    ax.grid(axis="y", visible=False)
    fig.tight_layout()
    fig.savefig(OUT / "fig2_sharpe_validation_vs_test.png", dpi=200)
    plt.close(fig)


def fig_complexity():
    p = RESULTS / "ext_complexity.csv"
    if not p.exists():
        return
    d = pd.read_csv(p)
    fig, axes = plt.subplots(1, 2, figsize=(9.6, 3.8))
    for ax, col, ttl in [(axes[0], "R2_oos_test_%", "Out-of-sample R², test 2015+ (%, symlog scale)"),
                         (axes[1], "sharpe_test", "Net Sharpe, test 2015+")]:
        for i, est in enumerate(["ridgeless", "ridge"]):
            g = d[d["estimator"] == est].sort_values("c=P/N")
            ax.plot(g["c=P/N"], g[col], "-o", color=C[i], ms=5, label=est)
        ax.axvline(1, color=INK2, lw=0.8, ls="--")
        ax.text(1.05, 0.02, "interpolation\nthreshold P = N", transform=ax.get_xaxis_transform(),
                fontsize=8, color=INK2)
        ax.set_xscale("log")
        if col.startswith("R2"):
            ax.set_yscale("symlog", linthresh=1)
        ax.set_xlabel("Model complexity c = features / observations")
        ax.set_title(ttl, fontsize=10.5)
        ax.axhline(0, color=INK2, lw=0.6)
    axes[0].legend(frameon=False, fontsize=9)
    fig.suptitle("Complexity sweep (random ReLU features): lower error does not mean higher Sharpe",
                 x=0.01, ha="left", fontsize=12, fontweight="bold", color=INK)
    fig.tight_layout()
    fig.savefig(OUT / "fig3_complexity_sweep.png", dpi=200)
    plt.close(fig)


def fig_rl_positions(f, book):
    pos_file = pd.read_csv(RESULTS / "layer3_positions.csv", parse_dates=["date"])
    fig, ax = plt.subplots(figsize=(8.6, 3.8))
    _shade_test(ax)
    series = [("Tabular Q-learning v1 (drift-biased)", "Q v1: 18 states"),
              ("Tabular Q-learning + mirror augmentation", "Q: 18 states + mirror")]
    for i, (lab, col) in enumerate(series):
        s = pos_file.groupby("date")[col].mean().dropna().rolling(12).mean()
        ax.plot(s.index, s.values, color=C[i], label=lab)
    s = f.assign(p=book["Macro+carry+trend"]).groupby("date")["p"].mean().dropna().rolling(12).mean()
    ax.plot(s.index, s.values, color=C[2], label="Macro+carry+trend signal")
    ax.axhline(0, color=INK2, lw=0.8)
    ax.set_ylabel("Average position, 12-month mean")
    ax.set_title("Mirror augmentation removes the RL agent's long-bond bias")
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.1), ncol=3, frameon=False, fontsize=8.5)
    fig.tight_layout()
    fig.savefig(OUT / "fig4_rl_positions.png", dpi=200)
    plt.close(fig)


def fig_regimes():
    p = RESULTS / "ext_regimes.csv"
    if not p.exists():
        return
    d = pd.read_csv(p)
    d = d[d["regime_type"] == "infl_regime"]
    keep = ["Always long", "Carry", "Trend", "Macro momentum", "Macro+carry+trend", "Ridge + macro", "MLP"]
    keep += ["RL (validation-selected)"]
    d = d[d["strategy"].isin(keep)]
    piv = d.pivot(index="strategy", columns="regime", values="sharpe").reindex(keep).dropna(how="all")
    fig, ax = plt.subplots(figsize=(8.6, 4.2))
    x = np.arange(len(piv))
    w = 0.38
    for i, reg in enumerate(["inflation <= 3%", "inflation > 3%"]):
        ax.bar(x + (i - 0.5) * w, piv[reg], width=w - 0.03, color=C[i], label=f"real-time {reg}")
    ax.set_xticks(x, [short(s) for s in piv.index], rotation=25, ha="right", fontsize=8.5)
    ax.axhline(0, color=INK2, lw=0.8)
    ax.set_ylabel("Annualised Sharpe (per country-month)")
    ax.set_title("Trend and the signal average earn their returns when inflation is above 3%")
    ax.legend(frameon=False, fontsize=9)
    ax.grid(axis="x", visible=False)
    fig.tight_layout()
    fig.savefig(OUT / "fig5_inflation_regimes.png", dpi=200)
    plt.close(fig)


def fig_realtime(f):
    us = f[f["country"] == "US"].set_index("date")
    fig, ax = plt.subplots(figsize=(8.6, 3.6))
    ax.plot(us.index, us["g_mom12"], color=C[0], lw=1.6, label="Real-time (ALFRED vintage at each month-end)")
    ax.plot(us.index, us["g_mom12_final"], color=C[1], lw=1.2, label="Revised (today's data, lagged)")
    ax.axhline(0, color=INK2, lw=0.8)
    ax.set_ylabel("12m change in YoY IP growth, pp")
    ax.set_title("US growth momentum: what investors saw vs what the revised data say")
    ax.legend(frameon=False, fontsize=9, loc="lower left")
    fig.tight_layout()
    fig.savefig(OUT / "fig6_us_realtime_vs_revised.png", dpi=200)
    plt.close(fig)


def fig_lab():
    p = RESULTS / "lab_learnability.csv"
    if not p.exists():
        return
    d = pd.read_csv(p)
    sr_list = sorted(d["true Sharpe"].unique())
    fig, axes = plt.subplots(1, len(sr_list), figsize=(10.2, 3.7), sharey=False)
    order = ["Linear forecast rule (OLS)", "Planner (value iteration)", "Tabular Q-learning", "Deep Q-network"]
    for ax, sr in zip(axes, sr_list):
        g = d[d["true Sharpe"] == sr]
        orc = g["oracle Sharpe"].iloc[0]
        ax.axhline(orc, color=INK2, lw=1, ls="--")
        ax.text(26, orc, " ideal", va="bottom", fontsize=8.5, color=INK2)
        # real training windows grow from about 12 asset-years (2000 refit) to about 90 (2026)
        ax.axvspan(20, 90, color=GRID, alpha=0.55, zorder=0, lw=0)
        ax.text(42, 0.1, "our data (12–90)", transform=ax.get_xaxis_transform(), ha="center", fontsize=8, color=INK2)
        for i, a in enumerate(order):
            m = g[g["agent"] == a].groupby("training asset-years")["test Sharpe"].mean()
            if len(m):
                ax.plot(m.index, m.values, "-o", ms=4, color=C[i], label=a)
        ax.set_xscale("log")
        ax.set_xticks([25, 75, 250, 750])
        ax.set_xticklabels(["25", "75", "250", "750"])
        ax.set_xlim(20, 900)
        ax.minorticks_off()
        ax.set_title(f"True Sharpe {sr:g}", fontsize=10.5)
        ax.set_xlabel("Training data, asset-years")
        ax.axhline(0, color=INK2, lw=0.6)
    axes[0].set_ylabel("Out-of-sample net Sharpe")
    axes[0].legend(loc="upper center", bbox_to_anchor=(1.7, -0.22), ncol=4, frameon=False, fontsize=8.5)
    fig.suptitle("Simulation lab: a stable signal can be learned; the deep Q-network needs the least data of the RL agents",
                 x=0.01, y=1.03, ha="left", fontsize=11, fontweight="bold", color=INK)
    fig.tight_layout()
    fig.savefig(OUT / "fig7_rl_lab.png", dpi=200, bbox_inches="tight")
    plt.close(fig)


def main():
    fig_lab()
    f = load_features()
    book = strategy_book(f)
    fig_cumulative(f, book)
    fig_sharpe_dots(f, book)
    fig_complexity()
    fig_rl_positions(f, book)
    fig_regimes()
    fig_realtime(f)
    print("figures in", OUT)


if __name__ == "__main__":
    main()
