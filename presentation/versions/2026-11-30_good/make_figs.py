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
    """Finding 1, first slide: FIPM-like line chart, drawn 9 in wide and shown at the slide text width."""
    c = D["cum"]
    series = c["series"]
    series = [(s["name"], s["values"]) for s in series] if isinstance(series, list) else list(series.items())
    series = [(NAMES.get(n, n), v) for n, v in series]
    x = list(range(len(c["labels"])))
    fig, ax = plt.subplots(figsize=(9, 3.7))
    style = {"Macro momentum": (RED, 1.6), "Carry": (NAVY, 1.4), "Trend": (LBLUE, 1.3), "Signal average": (TBLUE, 2.6)}
    t0 = c["labels"].index("2015")
    ax.axvspan(t0, len(x) - 1, color="#F3F5F8", zorder=0, lw=0)
    ax.text(t0 + 2, 90, "test period (2015 on)", va="top", fontsize=10, color=INK2)
    ax.axhline(0, color=INK2, lw=0.8, zorder=1)
    for name, vals in series:
        col, lw = style.get(name, (NEUTRAL, 1.2))
        ax.plot(x, vals, color=col, lw=lw, zorder=3 if name == "Signal average" else 2)
        v = vals[-1]
        ax.annotate(f"{name} {v:+.0f}".replace("-", "\u2013"), (len(vals) - 1, v), xytext=(5, 0),
                    textcoords="offset points", va="center", fontsize=10.5, color=col)
    ticks = [i for i, l in enumerate(c["labels"]) if i % 20 == 0]
    ax.set_xticks(ticks, [c["labels"][i] for i in ticks])
    ax.set_ylim(-35, 92)
    ax.set_yticks([-20, 0, 20, 40, 60, 80])
    ax.set_ylabel("Return since 2000, %")
    ax.grid(axis="x", visible=False)
    ax.margins(x=0.01)
    save(fig, "cumulative.pdf")


def timing():
    t = pd.read_csv(R / "layer1_realtime_vs_final.csv").set_index("label")["sharpe"]
    kinds = [("real-time vintages", "(a) Honest version"),
             ("revised data, same delay", "(b) Test of corrections"),
             ("first release, one month earlier", "(c) Test of timing"),
             ("revised data", "(d) Quick version")]
    fig, ax = plt.subplots(figsize=(10, 3.1))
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
    """Finding 1, inflation slide: FIPM-like grouped bars. Signals only (the network is in the backup table)."""
    r = D["regime"]
    keep = [i for i, l in enumerate(r["labels"]) if l != "Neural network"]
    labels = [NAMES.get(r["labels"][i], r["labels"][i]) for i in keep]
    low = [r["low"][i] for i in keep]; high = [r["high"][i] for i in keep]
    n = len(keep)
    fig, ax = plt.subplots(figsize=(9, 2.45))
    w = 0.36
    for j, (vals, col, name) in enumerate([(low, GREY, "Inflation 3% or less"), (high, NAVY, "Inflation above 3%")]):
        xs = [i + (j - 0.5) * (w + 0.03) for i in range(n)]
        ax.bar(xs, vals, w, color=col, label=name, zorder=2)
        for xx, v in zip(xs, vals):
            ax.text(xx, v + (0.02 if v >= 0 else -0.02), f"{v:.2f}".replace("-", "\u2013"), ha="center",
                    va="bottom" if v >= 0 else "top", fontsize=10.5, color=INK)
    ax.axhline(0, color=INK2, lw=0.8)
    ax.set_xticks(range(n), labels)
    ax.set_ylabel("Sharpe ratio")
    ax.set_ylim(-0.32, 0.8)
    ax.set_yticks([-0.25, 0, 0.25, 0.5, 0.75])
    ax.set_xlim(-0.6, n - 0.4)
    ax.grid(axis="x", visible=False)
    ax.legend(loc="upper left", ncols=2, handlelength=1.2)
    save(fig, "regimes.pdf")


def rl():
    """Slide 13: grey = test 2015+, navy = 2021-24 (deck standard); signal-average row highlighted."""
    r = D["rl"]
    plain = {"Tabular Q-learning": "Q-learning", "Tabular Q-learning + mirror": "Q-learning, mirrored",
             "Planner (selected)": "Planner (our pick)", "Planner + mirror": "Planner, mirrored",
             "Deep Q-network": "Deep Q-network", "Deep Q-network + mirror": "Deep Q-network, mirrored",
             "Signal average": "Signal average"}
    n = len(r["labels"])
    fig, ax = plt.subplots(figsize=(4.6, 2.3))
    h = 0.38
    ia = r["labels"].index("Signal average")
    ya = n - 1 - ia
    ax.axhspan(ya - 0.48, ya + 0.48, color=TBLUE, alpha=0.08, lw=0, zorder=0)
    for j, (key, col, name) in enumerate([("test", GREY, "Test 2015+"), ("r2124", NAVY, "2021–24")]):
        ys = [n - 1 - i + (0.5 - j) * (h + 0.02) for i in range(n)]
        ax.barh(ys, r[key], h, color=col, label=name)
        for yy, v in zip(ys, r[key]):
            ax.annotate(f"{v:.2f}".replace("-", "−"), (v, yy), xytext=(3 if v >= 0 else -3, 0),
                        textcoords="offset points", ha="left" if v >= 0 else "right", va="center",
                        fontsize=9, color=INK)
    avg = r["test"][ia]
    ax.axvline(0, color=INK2, lw=0.8)
    ax.plot([avg, avg], [ya + 0.5, n - 0.5], color=TBLUE, lw=1.0, ls=(0, (3, 2)))
    ax.annotate("signal average,\ntest 2015+", (avg, n - 0.55), xytext=(4, 0), textcoords="offset points",
                ha="left", va="top", fontsize=9, color=TBLUE)
    ax.set_yticks(range(n), [plain.get(l, l) for l in r["labels"]][::-1], fontsize=9.5)
    ax.get_yticklabels()[ya].set_color(TBLUE)
    ax.get_yticklabels()[ya].set_fontweight("bold")
    ax.set_xlabel("Sharpe ratio after costs", fontsize=9)
    ax.tick_params(axis="x", labelsize=9)
    ax.set_xlim(-0.68, 0.92)
    ax.set_ylim(-0.55, n - 0.45)
    ax.grid(axis="y", visible=False)
    ax.grid(axis="x", visible=True)
    ax.legend(loc="lower left", fontsize=9, handlelength=1.2, ncols=2, bbox_to_anchor=(-0.02, 0.99),
              borderaxespad=0, columnspacing=1.2)
    save(fig, "rl.pdf")


def loadings():
    """Slide 14 (FIPM style): each model's weight on macro momentum, from a regression of its monthly
    positions on the three signals. Drawn 9 in wide and included at \\linewidth, like the FNCE 2250 charts."""
    l = D["loadings"]
    plain = {"Signal average": "Signal average (fixed rule)", "Tabular Q-learning": "Q-learning",
             "Tabular Q-learning + mirror": "Q-learning, mirrored", "Planner": "Planner",
             "Planner + mirror": "Planner, mirrored", "Deep Q-network": "Deep Q-network",
             "Deep Q-network + mirror": "Deep Q-network, mirrored", "Forecasting network": "Feedforward network",
             "Sharpe net (mirror, no curve)": "Sharpe-ratio network, mirrored"}
    n = len(l["labels"])
    fig, ax = plt.subplots(figsize=(9, 2.75))
    cols = [TBLUE if v > 0 else GREY for v in l["macro"]]
    ys = [n - 1 - i for i in range(n)]
    ax.barh(ys, l["macro"], 0.6, color=cols)
    for yy, v in zip(ys, l["macro"]):
        ax.annotate(f"{v:.2f}".replace("-", "\u2212"), (v, yy), xytext=(4 if v >= 0 else -4, 0),
                    textcoords="offset points", ha="left" if v >= 0 else "right", va="center", fontsize=10, color=INK2)
    ax.axvline(0, color=INK2, lw=0.8)
    ax.set_yticks(ys, [plain.get(x, x) for x in l["labels"]], fontsize=10.5)
    ax.set_xlim(-0.85, 0.6)
    ax.set_xticks([-0.6, -0.3, 0, 0.3, 0.6], ["\u22120.6", "\u22120.3", "0", "0.3", "0.6"])
    ax.tick_params(axis="x", labelsize=10)
    ax.set_xlabel("Coefficient on macro momentum   (negative = sells when macro momentum says buy)", fontsize=10.5)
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
    """Backup: random-feature regressions of growing size, test-period Sharpe ratio after costs,
    with and without a ridge penalty, against the signal average. FIPM-style: one panel, few labels."""
    c = pd.read_csv(R / "ext_complexity.csv")
    avg = pd.read_csv(R / "ext_costs.csv").query("strategy == 'Macro+carry+trend' and cost_bp == 2")["sharpe_test"].iloc[0]
    rg = c[c["estimator"] == "ridge"].sort_values("c=P/N")
    rl = c[c["estimator"] == "ridgeless"].sort_values("c=P/N")
    fig, ax = plt.subplots(figsize=(9, 2.5))
    ax.plot(rl["c=P/N"], rl["sharpe_test"], "-o", ms=4, lw=1.4, color=GREY, label="Regression, no penalty")
    ax.plot(rg["c=P/N"], rg["sharpe_test"], "-o", ms=4, lw=1.8, color=NAVY, label="Regression with ridge penalty")
    ax.axhline(avg, color=TBLUE, lw=1.6, ls=(0, (4, 2)), label=f"Signal average ({avg:.2f})")
    ax.axhline(0, color=INK2, lw=0.8)
    ax.set_xscale("log")
    ax.minorticks_off()
    ax.set_xticks([0.1, 0.25, 0.5, 1, 2, 5, 10], ["0.1", "0.25", "0.5", "1", "2", "5", "10"])
    ax.set_xlabel("Model size: number of features divided by number of observations")
    ax.set_ylabel("Sharpe ratio, test period")
    ax.set_ylim(-0.5, 0.45)
    ax.set_yticks([-0.4, -0.2, 0, 0.2, 0.4])
    ax.grid(axis="x", visible=False)
    ax.legend(loc="lower left", ncol=3, bbox_to_anchor=(0, 0.98), handlelength=1.8, borderaxespad=0)
    save(fig, "complexity.pdf")


def yields():
    """Slide 3: average 10-year yield (US, Germany, UK) from the project panel: 30 years down, then the 2021-24 jump.
    FIPM style: drawn at 9 in wide and included at slide width, so text ends up small and light."""
    p = pd.read_csv(ROOT / "data" / "processed" / "panel.csv", parse_dates=["date"])
    y = p.pivot(index="date", columns="country", values="y10").mean(axis=1) * 100
    s = pd.read_csv(R / "layer3_rl_performance.csv").set_index("label")["sharpe"]
    sr_val, sr_2124 = s["Always long | pre-test"], s["Always long | 2021-24"]   # pre-test = 2000-14
    T = pd.Timestamp
    fig, ax = plt.subplots(figsize=(9, 2.4))
    ax.axvspan(T("2021-01-01"), T("2024-12-31"), color=GREY, alpha=0.25, lw=0, zorder=0)
    ax.plot(y.index, y.values, color=NAVY, lw=1.2)
    ax.set_xlim(T("1990-01-01"), T("2026-12-31"))
    ax.set_ylim(-1, 11)
    ax.set_yticks([0, 2, 4, 6, 8, 10], ["0%", "2%", "4%", "6%", "8%", "10%"], fontsize=10)
    ax.set_xticks([T(f"{t}-01-01") for t in range(1990, 2030, 5)], [str(t) for t in range(1990, 2030, 5)], fontsize=10)
    ax.grid(axis="x", visible=False)
    ax.text(T("1998-06-01"), 9.6, f"Yields fall, bond prices rise.\nHolding bonds 2000\u201314: Sharpe {sr_val:.2f}",
            fontsize=10, color=INK2, va="center", ha="left", linespacing=1.3)
    ax.text(T("2020-08-01"), 6.6, f"2021\u201324: inflation, yields jump.\nHolding bonds: Sharpe {sr_2124:.2f}".replace("-0", "\u22120"),
            fontsize=10, color=INK2, va="center", ha="right", linespacing=1.3)
    save(fig, "yields.pdf")


def dl():
    """Slide 11: test-period Sharpe of the networks vs the signal average; accuracy and long share as labels.
    Drawn at its final size on the slide (full text width), so 9-10 pt here is 9-10 pt on the slide."""
    st = pd.read_csv(R / "layer2_strategies.csv").set_index("label")["sharpe"]
    r2 = pd.read_csv(R / "layer2_r2_oos.csv").set_index(["model", "period"])["R2_oos_%"]
    lg = pd.read_csv(R / "layer2_sharpe_net_positions.csv").set_index(["model", "period"])["share_long"]
    avg = D["rl"]["test"][D["rl"]["labels"].index("Signal average")]
    rows = [("Feedforward network", st["MLP signals | test 2015+"],
             f"best forecast, R² only {r2[('MLP signals', 'test 2015+')]:+.2f}%", GREY),
            ("LSTM on raw data", st["LSTM raw sequences L=12 | test 2015+"],
             f"no better than history, R² {r2[('LSTM raw sequences L=12', 'test 2015+')]:+.2f}%".replace("-", "−"), GREY),
            ("Sharpe-trained network", st["MLP trained on Sharpe ratio | test 2015+"],
             f"long in {100 * lg[('MLP trained on Sharpe ratio', 'test 2015+')]:.0f}% of months", GREY),
            ("Signal average", avg, "fixed rule, nothing fitted", TBLUE)]
    n = len(rows)
    fig, ax = plt.subplots(figsize=(4.6, 1.75))
    ys = [n - 1 - i for i in range(n)]
    for y, (name, v, note, col) in zip(ys, rows):
        ax.barh(y, v, 0.58, color=col)
        ax.annotate(f"{v:.2f}".replace("-", "−"), (v, y), xytext=(3 if v >= 0 else -3, 0), textcoords="offset points",
                    ha="left" if v >= 0 else "right", va="center", fontsize=9.5,
                    color=TBLUE if col == TBLUE else INK, fontweight="bold" if col == TBLUE else "normal")
        ax.annotate(note, (0.54, y), ha="left", va="center", fontsize=9, color=INK2, style="italic")
    ax.axvline(0, color=INK2, lw=0.8)
    ax.set_yticks(ys, [r[0] for r in rows], fontsize=9.5)
    ax.get_yticklabels()[-1].set_color(TBLUE)
    ax.set_xlim(-0.3, 1.0)
    ax.set_xticks([-0.2, 0, 0.2, 0.4])
    ax.tick_params(axis="x", labelsize=9)
    ax.set_xlabel("Sharpe ratio, test period 2015+", fontsize=9)
    ax.grid(axis="y", visible=False)
    ax.grid(axis="x", visible=True)
    save(fig, "dl.pdf")


def states():
    """Slide 12: average next-month return in each of the 18 market states, RL training data (Nov 1995-2014)."""
    d = pd.read_csv(R / "layer3_diagnosis.csv")
    m, c = d["train Nov 1995-2014 mean"], d["train Nov 1995-2014 count"]
    overall = (m * c).sum() / c.sum()
    v = sorted(m, reverse=True)
    fig, ax = plt.subplots(figsize=(2.75, 2.25))
    ax.bar(range(len(v)), v, 0.72, color=[INK2 if x > 0 else RED for x in v])
    ax.axhline(0, color=INK2, lw=0.8)
    ax.axhline(overall, color=TBLUE, lw=1.1, ls=(0, (4, 2)))
    ax.annotate(f"average {overall:+.2f}", (17.4, overall), xytext=(0, 3), textcoords="offset points",
                ha="right", va="bottom", fontsize=9, color=TBLUE)
    npos = int((m > 0).sum())
    ax.annotate(f"{npos} states paid", (0, max(v)), xytext=(0, 4), textcoords="offset points",
                ha="left", va="bottom", fontsize=9, color=INK2)
    ax.annotate(f"{len(v) - npos} lost", (17.4, min(v)), xytext=(0, -3), textcoords="offset points",
                ha="right", va="top", fontsize=9, color=RED)
    ax.set_xticks([])
    ax.set_xlim(-0.7, 17.7)
    ax.set_ylim(-0.55, 0.62)
    ax.tick_params(axis="y", labelsize=9)
    ax.set_xlabel("18 market states, sorted", fontsize=9)
    ax.set_ylabel("Avg. monthly return, risk-scaled", fontsize=9)
    save(fig, "states.pdf")


def _share_range(df, agent, years, max_sr=None):
    """Lowest and highest share of the ideal Sharpe across true signal strengths (each averaged over seeds),
    as in report/notes_numbers.py (lab_dqn75, lab_dqn25, lab_ex_q75, lab_ex_q25weak)."""
    m = df[(df["agent"] == agent) & (df["training asset-years"] == years)]
    if max_sr is not None:
        m = m[m["true Sharpe"] < max_sr]
    means = m.groupby("true Sharpe")["share of oracle"].mean() * 100
    return means.min(), means.max()


def lab_share():
    """Slide 15: share of the ideal Sharpe the agents capture, by amount of training data."""
    learn = pd.read_csv(R / "lab_learnability.csv")
    ex = pd.read_csv(R / "lab_exact_agents.csv")
    qx = "Tabular Q-learning, epsilon-greedy (as in Table 5)"
    rows = [  # (y, label, (lo, hi), colour)
        (4.0, "Deep Q-network", _share_range(learn, "Deep Q-network", 75), NAVY),
        (3.1, "Q-learning, run as on real data", _share_range(ex, qx, 75), NAVY),
        (1.4, "Deep Q-network", _share_range(learn, "Deep Q-network", 25), NAVY),
        (0.5, "Q-learning, run as on real data,\nweak signal", _share_range(ex, qx, 25, max_sr=0.8), RED),
    ]
    fig, ax = plt.subplots(figsize=(3.62, 1.42))
    h = 0.62
    for y, _, (lo, hi), col in rows:
        ax.barh(y, lo, h, color=col)
        ax.barh(y, hi - lo, h, left=lo, color=col, alpha=0.35, lw=0)
        ax.text(103, y, f"{lo:.0f}–{hi:.0f}%", va="center", ha="left", fontsize=10,
                color=RED if col == RED else INK, fontweight="bold")
    ax.axvline(100, color=INK2, lw=1, ls="--", ymax=0.88)
    ax.text(100, 5.0, "ideal", ha="center", va="center", fontsize=9, color=INK2)
    ax.text(0.5, 4.7, "75 asset-years (our upper end)", ha="left", va="center", fontsize=9.5, color=INK, fontweight="bold")
    ax.text(0.5, 2.1, "25 asset-years (near our early refits)", ha="left", va="center", fontsize=9.5, color=INK, fontweight="bold")
    ax.set_yticks([r[0] for r in rows], [r[1] for r in rows], fontsize=9)
    ax.set_ylim(0.0, 5.3)
    ax.set_xlim(0, 124)
    ax.set_xticks([0, 25, 50, 75, 100], ["0", "25", "50", "75", "100%"], fontsize=9)
    ax.set_xlabel("Share of the ideal Sharpe ratio captured", fontsize=9)
    ax.grid(axis="y", visible=False)
    ax.grid(axis="x", visible=True)
    save(fig, "lab_share.pdf")


def _mirror_data():
    dr = pd.read_csv(R / "lab_drift.csv")
    q = dr[dr["agent"] == "Tabular Q-learning"]
    lab = {"no": q[~q["mirror augmentation"]]["test Sharpe"].mean(), "mir": q[q["mirror augmentation"]]["test Sharpe"].mean(),
           "ideal": dr["oracle Sharpe"].iloc[0]}
    lk = pd.read_csv(R / "lab_leak.csv")
    d = lk[lk["agent"] == "Deep Q-network"]
    lab["long_no"], lab["long_yes"] = 100 * d[d["inputs"] == "z"]["share long"].mean(), 100 * d[d["inputs"] == "z + w"]["share long"].mean()
    pos = pd.read_csv(R / "layer2_sharpe_net_positions.csv")
    pos = pos[pos["period"] == "test 2015+"].set_index("model")["share_long"] * 100
    st = pd.read_csv(R / "layer2_strategies.csv").set_index("label")["sharpe"]
    real = {"long_no": pos["MLP trained on Sharpe ratio + mirror, no curve inputs"], "long_yes": pos["MLP trained on Sharpe ratio + mirror"],
            "sr_plain": st["MLP trained on Sharpe ratio | test 2015+"], "sr_mir": st["MLP trained on Sharpe ratio + mirror | test 2015+"],
            "sr_nocurve": st["MLP trained on Sharpe ratio + mirror, no curve inputs | test 2015+"]}
    return lab, real


def mirror_long():
    """Mirroring slide 2: months long for mirrored models, without / with the input that reveals the copy."""
    lab, real = _mirror_data()
    fig, ax = plt.subplots(figsize=(7.6, 1.3))
    xs = [0, 0.8, 2.3, 3.1]
    vs = [lab["long_no"], lab["long_yes"], real["long_no"], real["long_yes"]]
    cols = [NAVY, RED, NAVY, RED]
    ax.bar(xs, vs, 0.62, color=cols)
    for x, v, c in zip(xs, vs, cols):
        ax.text(x, max(v, 52) + 2, f"{v:.0f}%", ha="center", va="bottom", fontsize=10, fontweight="bold", color=RED if c == RED else INK)
    ax.axhline(50, color=INK2, lw=1, ls="--")
    ax.text(3.55, 50, "no\nbias", ha="left", va="center", fontsize=9, color=INK2)
    ax.set_xticks(xs, ["without", "with"] * 2, fontsize=9)
    for x, g in [(0.4, "Lab: deep Q-network"), (2.7, "Real data: Sharpe-ratio network, 2015 onward")]:
        ax.text(x, 128, g, ha="center", va="center", fontsize=9.5, fontweight="bold", color=INK)
    ax.set_xlabel("the input that reveals the copy", fontsize=9, labelpad=2)
    ax.set_xlim(-0.45, 4.1)
    ax.set_ylim(0, 136)
    ax.set_yticks([0, 50, 100], ["0", "50", "100%"], fontsize=9)
    ax.grid(axis="x", visible=False)
    save(fig, "mirror_long.pdf")


def mirror_sharpe():
    """Mirroring slide 3: Sharpe ratios, lab and real data (test 2015 onward)."""
    lab, real = _mirror_data()
    fig, ax = plt.subplots(figsize=(6.4, 2.0))
    xs = [0, 0.85, 2.35, 3.2, 4.05]
    vs = [lab["no"], lab["mir"], real["sr_plain"], real["sr_mir"], real["sr_nocurve"]]
    labels = ["no\nmirroring", "with\nmirroring", "no\nmirroring", "mirrored,\nwith yield-curve\ninputs", "mirrored,\nwithout them"]
    cols = [RED if v < 0 else NAVY for v in vs]
    ax.bar(xs, vs, 0.62, color=cols)
    for x, v, c in zip(xs, vs, cols):
        ax.text(x, v + (0.02 if v >= 0 else -0.02), f"{v:.2f}".replace("-", "\u2212"), ha="center",
                va="bottom" if v >= 0 else "top", fontsize=10, fontweight="bold", color=RED if v < 0 else INK)
    ax.plot([-0.4, 1.25], [lab["ideal"]] * 2, color=INK2, lw=1, ls="--")
    ax.text(-0.38, lab["ideal"] + 0.015, f"ideal {lab['ideal']:.2f}", ha="left", va="bottom", fontsize=9, color=INK2)
    ax.axhline(0, color=INK2, lw=0.8)
    ax.axvline(1.6, color=AXIS, lw=0.8)
    ax.set_xticks(xs, labels, fontsize=9)
    for x, g in [(0.425, "Lab: Q-learning"), (3.2, "Real data: Sharpe-ratio network, 2015 onward")]:
        ax.text(x, 0.47, g, ha="center", va="center", fontsize=9.5, fontweight="bold", color=INK)
    ax.set_xlim(-0.5, 4.5)
    ax.set_ylim(-0.48, 0.52)
    ax.set_yticks([-0.4, -0.2, 0, 0.2, 0.4], ["\u22120.4", "\u22120.2", "0", "0.2", "0.4"], fontsize=9)
    ax.set_ylabel("Sharpe ratio", fontsize=9)
    ax.grid(axis="x", visible=False)
    save(fig, "mirror_sharpe.pdf")


def mirror_lab():
    """Mirroring, lab slide: Q-learning's Sharpe ratio (left) and the deep Q-network's months long (right)."""
    lab, _ = _mirror_data()
    fig, (a1, a2) = plt.subplots(1, 2, figsize=(8.6, 2.3), gridspec_kw={"wspace": 0.3})
    vals = [lab["no"], lab["mir"]]
    a1.bar([0, 1], vals, 0.5, color=[RED, NAVY])
    for x, v in zip([0, 1], vals):
        a1.text(x, v + (0.02 if v >= 0 else -0.02), f"{v:.2f}".replace("-", "\u2212"), ha="center",
                va="bottom" if v >= 0 else "top", fontsize=10, fontweight="bold", color=RED if v < 0 else INK)
    a1.axhline(lab["ideal"], color=INK2, lw=1, ls="--")
    a1.text(-0.45, lab["ideal"] + 0.015, f"ideal {lab['ideal']:.2f}", ha="left", va="bottom", fontsize=10, color=INK2)
    a1.axhline(0, color=INK2, lw=0.8)
    a1.set_xticks([0, 1], ["no\nmirroring", "with\nmirroring"], fontsize=10)
    a1.set_xlim(-0.55, 1.55)
    a1.set_ylim(-0.3, 0.45)
    a1.set_yticks([-0.2, 0, 0.2, 0.4], ["\u22120.2", "0", "0.2", "0.4"], fontsize=10)
    a1.set_title("Q-learning: Sharpe ratio", fontsize=10.5, loc="left")
    a1.grid(axis="x", visible=False)
    vs = [lab["long_no"], lab["long_yes"]]
    a2.bar([0, 1], vs, 0.5, color=[NAVY, RED])
    for x, v, c in zip([0, 1], vs, [INK, RED]):
        a2.text(x, max(v, 52) + 2, f"{v:.0f}%", ha="center", va="bottom", fontsize=10, fontweight="bold", color=c)
    a2.axhline(50, color=INK2, lw=1, ls="--")
    a2.text(1.42, 50, "no\nbias", ha="left", va="center", fontsize=10, color=INK2)
    a2.set_xticks([0, 1], ["without\nfake input", "with\nfake input"], fontsize=10)
    a2.set_xlim(-0.55, 1.75)
    a2.set_ylim(0, 112)
    a2.set_yticks([0, 50, 100], ["0", "50", "100%"], fontsize=10)
    a2.set_title("Deep Q-network, mirrored: months long", fontsize=10.5, loc="left")
    a2.grid(axis="x", visible=False)
    save(fig, "mirror_lab.pdf")


def mirror_chart():
    """Slide 16: mirroring works in the lab (left), but an input that reveals the period brings the long bias back (right)."""
    dr = pd.read_csv(R / "lab_drift.csv")
    q = dr[dr["agent"] == "Tabular Q-learning"]
    no_mir, mir = q[~q["mirror augmentation"]]["test Sharpe"].mean(), q[q["mirror augmentation"]]["test Sharpe"].mean()
    ideal = dr["oracle Sharpe"].iloc[0]
    lk = pd.read_csv(R / "lab_leak.csv")
    d = lk[lk["agent"] == "Deep Q-network"]
    lab_no, lab_yes = 100 * d[d["inputs"] == "z"]["share long"].mean(), 100 * d[d["inputs"] == "z + w"]["share long"].mean()
    pos = pd.read_csv(R / "layer2_sharpe_net_positions.csv")
    pos = pos[pos["period"] == "test 2015+"].set_index("model")["share_long"] * 100
    real_no = pos["MLP trained on Sharpe ratio + mirror, no curve inputs"]
    real_yes = pos["MLP trained on Sharpe ratio + mirror"]
    fig, (a1, a2) = plt.subplots(1, 2, figsize=(5.35, 1.25), gridspec_kw={"width_ratios": [1, 1.7], "wspace": 0.3})
    # left: Sharpe in the lab
    vals = [no_mir, mir]
    a1.bar([0, 1], vals, 0.6, color=[RED, NAVY])
    for x, v in zip([0, 1], vals):
        a1.text(x, v + (0.02 if v >= 0 else -0.02), f"{v:.2f}".replace("-", "−"), ha="center",
                va="bottom" if v >= 0 else "top", fontsize=10, fontweight="bold", color=RED if v < 0 else INK)
    a1.axhline(ideal, color=INK2, lw=1, ls="--")
    a1.text(-0.42, ideal + 0.015, f"ideal {ideal:.2f}", ha="left", va="bottom", fontsize=9, color=INK2)
    a1.axhline(0, color=INK2, lw=0.8)
    a1.set_xticks([0, 1], ["no\nmirroring", "with\nmirroring"], fontsize=9)
    a1.set_xlim(-0.5, 1.5)
    a1.set_ylim(-0.3, 0.45)
    a1.set_yticks([-0.2, 0, 0.2, 0.4], ["−0.2", "0", "0.2", "0.4"], fontsize=9)
    a1.set_title("A. Sharpe ratio (lab)", fontsize=9.5, loc="left")
    a1.grid(axis="x", visible=False)
    # right: months long, mirrored models, without / with the period-revealing input
    xs = [0, 0.8, 2.0, 2.8]
    vs = [lab_no, lab_yes, real_no, real_yes]
    cols = [NAVY, RED, NAVY, RED]
    a2.bar(xs, vs, 0.62, color=cols)
    for x, v, c in zip(xs, vs, cols):
        a2.text(x, max(v, 52) + 2, f"{v:.0f}%", ha="center", va="bottom", fontsize=10, fontweight="bold",
                color=RED if c == RED else INK)
    a2.axhline(50, color=INK2, lw=1, ls="--")
    a2.text(3.25, 50, "no\nbias", ha="left", va="center", fontsize=9, color=INK2)
    a2.set_xticks(xs, ["without", "with"] * 2, fontsize=9)
    for x, g in [(0.4, "Lab"), (2.4, "Real data")]:
        a2.text(x, 116, g, ha="center", va="center", fontsize=9.5, fontweight="bold", color=INK)
    a2.set_xlabel("the revealing input", fontsize=9, labelpad=2)
    a2.set_xlim(-0.45, 3.75)
    a2.set_ylim(0, 122)
    a2.set_yticks([0, 50, 100], ["0", "50", "100%"], fontsize=9)
    a2.set_title("B. Months long, mirrored models", fontsize=9.5, loc="left")
    a2.grid(axis="x", visible=False)
    save(fig, "mirror.pdf")


def sign_chart():
    """Remedy slide: test Sharpe of the free regression, the sign-fixed regression and the signal average."""
    ss = pd.read_csv(R / "ext_sign_restriction_strategies.csv").set_index("label")["sharpe"]
    free = ss["OLS three signals | test 2015+"]
    signed = ss["OLS three signals, sign-restricted | test 2015+"]
    sig = pd.read_csv(R / "layer1_signal_strategies.csv").set_index("label")["sharpe"]
    avg = sig["all3 | test 2015+"]  # signal average (equal thirds), notes key sr_avg_test
    rows = [(2, "1. All weights estimated", free, GREY),
            (1, "2. Signs fixed (\u2265 0), sizes estimated", signed, NAVY),
            (0, "3. All weights fixed at 1/3 (signal average)", avg, TBLUE)]
    fig, ax = plt.subplots(figsize=(6.6, 1.65))
    for y, _, v, col in rows:
        ax.barh(y, v, 0.55, color=col)
        ax.text(max(v, 0) + 0.006, y, f"{v:.2f}".replace("-", "\u2212"), va="center", ha="left", color=INK)
    ax.axvline(0, color=INK2, lw=0.8)
    ax.set_yticks([r[0] for r in rows], [r[1] for r in rows])
    ax.set_xlim(-0.12, 0.45)
    ax.set_xticks([-0.1, 0, 0.1, 0.2, 0.3, 0.4], ["\u22120.1", "0", "0.1", "0.2", "0.3", "0.4"])
    ax.set_xlabel("Sharpe ratio, test period 2015 onward")
    ax.grid(axis="y", visible=False)
    ax.grid(axis="x", visible=True)
    save(fig, "sign.pdf")


def power():
    """Slide 18: chance that a test detects a true Sharpe of 0.4, by length of the test period.
    Same formula as src/power.py (power = Phi(SR * sqrt(years) - bar)); endpoints read from results/ext_power.csv."""
    import numpy as np
    from scipy.stats import norm
    p = pd.read_csv(R / "ext_power.csv")
    p = p[p["true annual Sharpe"] == 0.4]
    bars = {"5% one-sided": norm.ppf(0.95)}
    mt = pd.read_csv(R / "ext_multiple_testing.csv")
    nvar, bon = int(mt["variants_tested"].iloc[0]), mt["bonferroni_t_bar_5pct"].iloc[0]
    yrs = np.linspace(0.5, 120, 400)
    with plt.rc_context({"font.size": 9, "legend.fontsize": 9}):
        fig, ax = plt.subplots(figsize=(4.7, 1.5))
        ax.axvspan(0, 11.8, color="#F3F5F8", zorder=0, lw=0)
        ax.text(6, 62, "our\n12 years", ha="center", va="center", fontsize=8.5, color=INK2, linespacing=1.0)
        ax.axhline(80, color=INK2, lw=0.8, ls=(0, (4, 3)))
        ax.text(14, 82, "80% target", ha="left", va="bottom", fontsize=8.5, color=INK2)
        for key, crit, col, name in [("5% one-sided", norm.ppf(0.95), NAVY, "one test"),
                                     ("Bonferroni", bon, LBLUE, f"best of {nvar} tries")]:
            row = p[p["test"].str.startswith(key)].iloc[0]
            pw = 100 * norm.cdf(0.4 * np.sqrt(yrs) - crit)
            ax.plot(yrs, pw, color=col, lw=2.0, label=name)
            now, need = 100 * row["power with 11.8 test years"], row["years needed for 80% power"]
            ax.plot([11.8], [now], "o", ms=5, color=col)
            ax.annotate(f"{now:.0f}%", (11.8, now), xytext=(6, 10) if key == "Bonferroni" else (-5, 0),
                        textcoords="offset points", ha="left" if key == "Bonferroni" else "right", va="center", fontsize=10, color=col, fontweight="bold")
            ax.plot([need], [80], "o", ms=4.5, color=col)
            lab_need = f"{need:.0f} years" if key != "Bonferroni" else f"about {round(need, -1):.0f} years"
            ax.annotate(lab_need, (need, 80), xytext=(4, -4) if key != "Bonferroni" else (-4, 4),
                        textcoords="offset points", ha="left" if key != "Bonferroni" else "right",
                        va="top" if key != "Bonferroni" else "bottom",
                        fontsize=9, color=col)
        ax.legend(loc="lower right", handlelength=1.4)
        ax.set_xlim(0, 120)
        ax.set_ylim(0, 100)
        ax.set_yticks([0, 25, 50, 75, 100], ["0%", "25%", "50%", "75%", "100%"])
        ax.set_xlabel("Years of test data")
        ax.set_ylabel("Power")
        ax.grid(axis="x", visible=False)
        save(fig, "power.pdf")


if __name__ == "__main__":
    for f in (cumulative, yields, timing, regimes, dl, states, rl, loadings, lab_chart, lab_share, mirror_chart, mirror_long, mirror_sharpe, mirror_lab, sign_chart, power, complexity):
        f()
    print("wrote", sorted(p.name for p in OUT.glob("*.pdf")))
