"""Charts for the Beamer deck (vector PDF).   python presentation/make_figs.py
Reads report/deck_data.json and results/*.csv; writes presentation/figs/*.pdf."""
import json
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "presentation" / "figs"
OUT.mkdir(exist_ok=True)
D = json.loads((ROOT / "report" / "deck_data.json").read_text())
R = ROOT / "results"

# Same chart style as the FNCE 2250 deck (fipm/reporting/style.py): Latin Modern Sans (the Beamer font),
# light y-grid, no tick marks, thin axis, navy / grey / Wharton blue, red only for something bad.
from matplotlib import font_manager
for _f in (Path(__file__).resolve().parent / "fonts").glob("lmsans10-*.otf"):
    font_manager.fontManager.addfont(str(_f))
NAVY, GREY, TBLUE, LBLUE, RED = "#011F5B", "#A3AAB7", "#005EAA", "#00A1E0", "#B03A2E"
INK, INK2, GRID, AXIS, NEUTRAL = "#1A1A1A", "#5F6672", "#ECEEF2", "#B8BEC8", "#A3AAB7"
plt.rcParams.update({
    "font.family": ["Latin Modern Sans", "DejaVu Sans"],
    "font.size": 11, "axes.titlesize": 11, "axes.titleweight": "normal", "axes.titlelocation": "left",
    "axes.edgecolor": AXIS, "axes.labelcolor": INK2, "axes.titlecolor": INK, "axes.linewidth": 0.8,
    "xtick.color": INK2, "ytick.color": INK2, "xtick.major.size": 0, "ytick.major.size": 0, "text.color": INK,
    "axes.grid": True, "axes.grid.axis": "y", "grid.color": GRID, "grid.linewidth": 0.8, "axes.axisbelow": True,
    "axes.spines.top": False, "axes.spines.right": False, "axes.spines.left": False,
    "lines.linewidth": 1.8, "legend.frameon": False, "legend.fontsize": 10,
    "figure.facecolor": "white", "axes.facecolor": "white", "savefig.facecolor": "white",
    "axes.unicode_minus": False, "pdf.fonttype": 42,
})


# one name per strategy across all slides
NAMES = {"Macro+carry+trend": "Signal average", "Neural network": "Feedforward network"}


def save(fig, name):
    fig.savefig(OUT / name, bbox_inches="tight", pad_inches=0.04)
    plt.close(fig)


def lab(ax, x, y, s, ha):
    ax.annotate(s, (x, y), xytext=(4 if ha == "left" else -4, 0), textcoords="offset points",
                ha=ha, va="center", fontsize=10, color=INK)


def cumulative():
    c = D["cum"]
    series = c["series"]
    series = [(s["name"], s["values"]) for s in series] if isinstance(series, list) else list(series.items())
    series = [(NAMES.get(n, n), v) for n, v in series]
    x = range(len(c["labels"]))
    fig, ax = plt.subplots(figsize=(9, 4.2))
    cols = {0: RED, 1: TBLUE, 2: LBLUE, 3: NAVY}
    for i, (name, vals) in enumerate(series):
        col = cols.get(i, NEUTRAL)
        ax.plot(x, vals, color=col, lw=2.4 if "+" in name or "average" in name.lower() else 1.6)
        ax.annotate(name, (len(vals) - 1, vals[-1]), xytext=(6, 0), textcoords="offset points",
                    va="center", fontsize=10, color=INK)
    t0 = c["labels"].index("2015")
    ax.axvspan(t0, len(c["labels"]) - 1, color="#F3F5F8", zorder=0)
    ax.text(t0 + 1, ax.get_ylim()[1], "test period", va="top", fontsize=9.5, color=INK2)
    ticks = [i for i, l in enumerate(c["labels"]) if i % 20 == 0]
    ax.set_xticks(ticks, [c["labels"][i] for i in ticks])
    ax.set_ylabel("Cumulative net return, %")
    ax.grid(axis="x", visible=False)
    ax.margins(x=0.01)
    fig.subplots_adjust(right=0.8)
    save(fig, "cumulative.pdf")


def timing():
    t = pd.read_csv(R / "layer1_realtime_vs_final.csv").set_index("label")["sharpe"]
    kinds = [("real-time vintages", "(a) Real time\n(OECD edition)"),
             ("revised data, same delay", "(b) Corrected data,\nsame months"),
             ("first release, one month earlier", "(c) First release,\none month newer"),
             ("revised data", "(d) Usual backtest:\ncorrected, one month newer")]
    fig, ax = plt.subplots(figsize=(9, 3.6))
    w = 0.36
    for j, (per, col, name) in enumerate([("test 2015+", GREY, "Test 2015+"), ("2021-24", NAVY, "2021–24")]):
        vals = [t[f"all: {k} | {per}"] for k, _ in kinds]
        xs = [i + (j - 0.5) * (w + 0.03) for i in range(len(kinds))]
        ax.bar(xs, vals, w, color=col, label=name)
        for xx, v in zip(xs, vals):
            ax.text(xx, v + 0.015, f"{v:.2f}", ha="center", va="bottom", fontsize=10.5, color=INK)
    ax.set_xticks(range(len(kinds)), [l for _, l in kinds])
    ax.set_ylabel("Sharpe ratio")
    ax.set_ylim(0, 0.86)
    ax.grid(axis="x", visible=False)
    ax.legend(loc="upper left", ncols=2)
    ax.axvline(1.5, color=GRID, lw=1.2, ls=(0, (4, 3)))
    save(fig, "timing.pdf")


def regimes():
    r = D["regime"]
    fig, ax = plt.subplots(figsize=(6.2, 4.4))
    w = 0.36
    n = len(r["labels"])
    for j, (key, col, name) in enumerate([("low", GREY, "Inflation ≤ 3%"), ("high", NAVY, "Inflation > 3%")]):
        xs = [i + (j - 0.5) * (w + 0.03) for i in range(n)]
        ax.bar(xs, r[key], w, color=col, label=name)
        for xx, v in zip(xs, r[key]):
            ax.text(xx, v + (0.02 if v >= 0 else -0.02), f"{v:.2f}", ha="center",
                    va="bottom" if v >= 0 else "top", fontsize=9.5, color=INK)
    ax.axhline(0, color=INK2, lw=0.8)
    ax.set_xticks(range(n), [NAMES.get(l, l).replace(" ", "\n", 1) for l in r["labels"]], fontsize=10)
    ax.set_ylabel("Sharpe ratio")
    ax.set_ylim(-0.35, 1.0)
    ax.grid(axis="x", visible=False)
    ax.legend(loc="upper left", ncols=2)
    save(fig, "regimes.pdf")


def rl():
    r = D["rl"]
    n = len(r["labels"])
    fig, ax = plt.subplots(figsize=(9, 4.0))
    h = 0.36
    for j, (key, col, name) in enumerate([("test", NAVY, "Test 2015+"), ("r2124", GREY, "2021–24")]):
        ys = [n - 1 - i - (j - 0.5) * (h + 0.03) for i in range(n)]
        ax.barh(ys, r[key], h, color=col, label=name)
        for yy, v in zip(ys, r[key]):
            lab(ax, v, yy, f"{v:.2f}", "left" if v >= 0 else "right")
    ax.axvline(0, color=INK2, lw=0.8)
    ax.axhline(0.5, color=GRID, lw=1.2, ls=(0, (4, 3)))
    ax.set_yticks(range(n), r["labels"][::-1])
    ax.set_xlabel("Net Sharpe ratio")
    ax.set_xlim(-0.65, 0.9)
    ax.grid(axis="y", visible=False)
    ax.grid(axis="x", visible=True)
    ax.legend(loc="upper right")
    save(fig, "rl.pdf")


def loadings():
    l = D["loadings"]
    n = len(l["labels"])
    fig, ax = plt.subplots(figsize=(5.4, 4.6))
    cols = [TBLUE if v > 0 else RED for v in l["macro"]]
    ys = [n - 1 - i for i in range(n)]
    ax.barh(ys, l["macro"], 0.6, color=cols)
    for yy, v in zip(ys, l["macro"]):
        lab(ax, v, yy, f"{v:.2f}", "left" if v >= 0 else "right")
    ax.axvline(0, color=INK2, lw=0.8)
    ax.set_yticks(ys, l["labels"])
    ax.set_xlabel("Weight of positions on macro momentum")
    ax.set_xlim(-0.85, 0.6)
    ax.grid(axis="y", visible=False)
    ax.grid(axis="x", visible=True)
    save(fig, "loadings.pdf")


def lab_chart():
    d = pd.read_csv(R / "lab_learnability.csv")
    srs = sorted(d["true Sharpe"].unique())
    fig, axes = plt.subplots(1, len(srs), figsize=(10, 3.4))
    order = [("Linear forecast rule (OLS)", "Linear regression", GREY), ("Planner (value iteration)", "Planner", LBLUE),
             ("Tabular Q-learning", "Tabular Q-learning", TBLUE), ("Deep Q-network", "Deep Q-network", NAVY)]
    for ax, sr in zip(axes, srs):
        g = d[d["true Sharpe"] == sr]
        orc = g["oracle Sharpe"].iloc[0]
        ax.axhline(orc, color=INK2, lw=1, ls="--")
        ax.annotate("ideal", (880, orc), xytext=(0, -4), textcoords="offset points", va="top", ha="right", fontsize=9, color=INK2)
        ax.axvspan(12, 90, color=GRID, alpha=0.55, zorder=0, lw=0)
        ax.text(33, 0.11, "our data", transform=ax.get_xaxis_transform(), ha="center", fontsize=9, color=INK2)
        for key, name, col in order:
            m = g[g["agent"] == key].groupby("training asset-years")["test Sharpe"].mean()
            if len(m):
                ax.plot(m.index, m.values, "-o", ms=4.5, color=col, label=name,
                        lw=2.6 if key == "Deep Q-network" else 1.6)
        ax.set_xscale("log")
        ax.set_xlim(10, 900)
        ax.set_xticks([25, 75, 250, 750], ["25", "75", "250", "750"])
        ax.minorticks_off()
        ax.set_title(f"True Sharpe {sr:g}", fontsize=11, color=INK, loc="left")
        ax.set_xlabel("Training data, asset-years")
        ax.axhline(0, color=INK2, lw=0.6)
        ax.grid(axis="x", visible=False)
    axes[0].set_ylabel("Out-of-sample net Sharpe")
    fig.legend(*axes[0].get_legend_handles_labels(), loc="lower center", ncols=4, bbox_to_anchor=(0.5, -0.06))
    fig.tight_layout()
    save(fig, "lab.pdf")


def complexity():
    """Backup: random-feature regressions of growing size (deck version of report Figure 4 data)."""
    c = pd.read_csv(R / "ext_complexity.csv")
    fig, axes = plt.subplots(1, 2, figsize=(10, 3.4))
    for est, col, name in [("ridgeless", RED, "No penalty (ridgeless)"), ("ridge", NAVY, "Ridge penalty")]:
        g = c[c["estimator"] == est].sort_values("c=P/N")
        axes[0].plot(g["c=P/N"], g["R2_oos_test_%"], "-o", ms=4.5, color=col, label=name)
        axes[1].plot(g["c=P/N"], g["sharpe_test"], "-o", ms=4.5, color=col, label=name)
    axes[0].set_yscale("symlog", linthresh=1)
    axes[0].set_ylabel("Out-of-sample R², test 2015+, %")
    axes[1].set_ylabel("Net Sharpe ratio, test 2015+")
    for ax in axes:
        ax.set_xscale("log")
        ax.axvline(1.0, color=INK2, lw=1, ls="--")
        ax.axhline(0, color=INK2, lw=0.6)
        ax.set_xlabel("Model size: features ÷ observations")
        ax.grid(axis="x", visible=False)
        ax.minorticks_off()
        ax.set_xticks([0.1, 0.25, 0.5, 1, 2, 5, 10], ["0.1", "0.25", "0.5", "1", "2", "5", "10"])
    axes[1].annotate("features =\nobservations", (1.0, 0.03), xycoords=("data", "axes fraction"),
                     xytext=(4, 0), textcoords="offset points", va="bottom", fontsize=9.5, color=INK2)
    fig.legend(*axes[0].get_legend_handles_labels(), loc="lower center", ncols=2, bbox_to_anchor=(0.5, -0.06))
    fig.tight_layout()
    save(fig, "complexity.pdf")


if __name__ == "__main__":
    for f in (cumulative, timing, regimes, rl, loadings, lab_chart, complexity):
        f()
    print("wrote", sorted(p.name for p in OUT.glob("*.pdf")))
