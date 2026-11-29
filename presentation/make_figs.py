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

# same categorical palette and ink tokens as the report figures (fixed order)
BLUE, ORANGE, GREEN, AMBER = "#2a78d6", "#eb6834", "#1baf7a", "#eda100"
INK, INK2, GRID, NEUTRAL = "#14213d", "#52514e", "#e4e3df", "#9aa5b4"
plt.rcParams.update({
    "font.family": ["Helvetica Neue", "Helvetica", "Arial", "DejaVu Sans"], "font.size": 11,
    "axes.edgecolor": GRID, "axes.labelcolor": INK2, "xtick.color": INK2, "ytick.color": INK2,
    "axes.grid": True, "grid.color": GRID, "grid.linewidth": 0.8, "axes.axisbelow": True,
    "axes.spines.top": False, "axes.spines.right": False, "axes.spines.left": False,
    "figure.facecolor": "white", "axes.facecolor": "white", "savefig.facecolor": "white",
    "lines.linewidth": 2, "pdf.fonttype": 42, "legend.frameon": False,
})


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
    x = range(len(c["labels"]))
    fig, ax = plt.subplots(figsize=(9.2, 3.9))
    cols = {0: BLUE, 1: ORANGE, 2: GREEN, 3: AMBER}
    for i, (name, vals) in enumerate(series):
        col = cols.get(i, NEUTRAL)
        ax.plot(x, vals, color=col, lw=2.6 if "+" in name or "average" in name.lower() else 1.8)
        ax.annotate(name, (len(vals) - 1, vals[-1]), xytext=(6, 0), textcoords="offset points",
                    va="center", fontsize=10, color=INK)
    t0 = c["labels"].index("2015")
    ax.axvspan(t0, len(c["labels"]) - 1, color="#f3efe6", zorder=0)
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
    kinds = [("real-time vintages", "Real-time\n(OECD editions)"),
             ("revised data, same delay", "Revised,\nsame delay"),
             ("first release, one month earlier", "First release,\none month earlier"),
             ("revised data", "Revised,\none month earlier")]
    fig, ax = plt.subplots(figsize=(7.4, 3.9))
    w = 0.36
    for j, (per, col, name) in enumerate([("test 2015+", BLUE, "Test 2015+"), ("2021-24", ORANGE, "2021–24")]):
        vals = [t[f"all: {k} | {per}"] for k, _ in kinds]
        xs = [i + (j - 0.5) * (w + 0.03) for i in range(len(kinds))]
        ax.bar(xs, vals, w, color=col, label=name)
        for xx, v in zip(xs, vals):
            ax.text(xx, v + 0.015, f"{v:.2f}", ha="center", va="bottom", fontsize=10.5, color=INK)
    ax.set_xticks(range(len(kinds)), [l for _, l in kinds])
    ax.set_ylabel("Sharpe ratio, 12-month macro momentum")
    ax.set_ylim(0, 0.86)
    ax.grid(axis="x", visible=False)
    ax.legend(loc="upper left", ncols=2)
    ax.axvline(1.5, color=GRID, lw=1.2, ls=(0, (4, 3)))
    save(fig, "timing.pdf")


def regimes():
    r = D["regime"]
    fig, ax = plt.subplots(figsize=(6.2, 3.9))
    w = 0.36
    n = len(r["labels"])
    for j, (key, col, name) in enumerate([("low", BLUE, "Inflation ≤ 3%"), ("high", ORANGE, "Inflation > 3%")]):
        xs = [i + (j - 0.5) * (w + 0.03) for i in range(n)]
        ax.bar(xs, r[key], w, color=col, label=name)
        for xx, v in zip(xs, r[key]):
            ax.text(xx, v + (0.02 if v >= 0 else -0.02), f"{v:.2f}", ha="center",
                    va="bottom" if v >= 0 else "top", fontsize=9.5, color=INK)
    ax.axhline(0, color=INK2, lw=0.8)
    ax.set_xticks(range(n), [l.replace(" ", "\n", 1) for l in r["labels"]], fontsize=10)
    ax.set_ylabel("Sharpe ratio")
    ax.set_ylim(-0.35, 0.85)
    ax.grid(axis="x", visible=False)
    ax.legend(loc="upper left", ncols=2)
    save(fig, "regimes.pdf")


def rl():
    r = D["rl"]
    n = len(r["labels"])
    fig, ax = plt.subplots(figsize=(8.6, 3.9))
    h = 0.36
    for j, (key, col, name) in enumerate([("test", BLUE, "Test 2015+"), ("r2124", ORANGE, "2021–24")]):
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
    ax.legend(loc="upper right")
    save(fig, "rl.pdf")


def loadings():
    l = D["loadings"]
    n = len(l["labels"])
    fig, ax = plt.subplots(figsize=(5.6, 3.9))
    cols = [GREEN if v > 0 else BLUE for v in l["macro"]]
    ys = [n - 1 - i for i in range(n)]
    ax.barh(ys, l["macro"], 0.6, color=cols)
    for yy, v in zip(ys, l["macro"]):
        lab(ax, v, yy, f"{v:.2f}", "left" if v >= 0 else "right")
    ax.axvline(0, color=INK2, lw=0.8)
    ax.set_yticks(ys, l["labels"])
    ax.set_xlabel("Weight of positions on macro momentum")
    ax.set_xlim(-0.85, 0.6)
    ax.grid(axis="y", visible=False)
    save(fig, "loadings.pdf")


def lab_chart():
    d = pd.read_csv(R / "lab_learnability.csv")
    srs = sorted(d["true Sharpe"].unique())
    fig, axes = plt.subplots(1, len(srs), figsize=(9.6, 3.5))
    order = [("Linear forecast rule (OLS)", "Linear regression", BLUE), ("Planner (value iteration)", "Planner", ORANGE),
             ("Tabular Q-learning", "Tabular Q-learning", GREEN), ("Deep Q-network", "Deep Q-network", AMBER)]
    for ax, sr in zip(axes, srs):
        g = d[d["true Sharpe"] == sr]
        orc = g["oracle Sharpe"].iloc[0]
        ax.axhline(orc, color=INK2, lw=1, ls="--")
        ax.annotate("ideal", (880, orc), xytext=(0, -4), textcoords="offset points", va="top", ha="right", fontsize=9, color=INK2)
        ax.axvspan(20, 90, color=GRID, alpha=0.55, zorder=0, lw=0)
        ax.text(42, 0.11, "our data", transform=ax.get_xaxis_transform(), ha="center", fontsize=9, color=INK2)
        for key, name, col in order:
            m = g[g["agent"] == key].groupby("training asset-years")["test Sharpe"].mean()
            if len(m):
                ax.plot(m.index, m.values, "-o", ms=4.5, color=col, label=name,
                        lw=2.6 if key == "Deep Q-network" else 1.6)
        ax.set_xscale("log")
        ax.set_xlim(20, 900)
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


if __name__ == "__main__":
    for f in (cumulative, timing, regimes, rl, loadings, lab_chart):
        f()
    print("wrote", sorted(p.name for p in OUT.glob("*.pdf")))
