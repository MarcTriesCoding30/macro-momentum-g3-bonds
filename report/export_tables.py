"""Export report tables from results/*.csv to report/tables.json (run from Project/)."""
import json
import sys
from pathlib import Path

import numpy as np
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
R = ROOT / "results"


def f2(x, d=2):
    return "" if pd.isna(x) else f"{x:.{d}f}"


def piv(fn, val="sharpe"):
    t = pd.read_csv(R / fn)
    t["name"] = t["label"].str.split(" \\| ").str[:-1].str.join(" | ")
    t["per"] = t["label"].str.split(" \\| ").str[-1]
    return t.pivot_table(index="name", columns="per", values=val, sort=False)


tables = {}

# T1 data summary
p = pd.read_csv(ROOT / "data" / "processed" / "panel.csv", parse_dates=["date"])
rows = []
for c, g in p.groupby("country", sort=False):
    rows.append([c, f"{g['date'].min():%b %Y} – {g['date'].max():%b %Y}", str(len(g)),
                 f2(1200 * g["rx"].mean(), 1), f2(100 * np.sqrt(12) * g["rx"].std(), 1),
                 f2(1200 * g["carry"].mean(), 1),
                 "ALFRED vintages" if c == "US" else "OECD editions (1999+)",
                 f2(100 * g["realtime"].mean(), 0) + "%"])
tables["data"] = {"header": ["Country", "Sample", "Months", "Excess return, % p.a.", "Volatility, % p.a.",
                             "Carry, % p.a.", "Macro inputs", "Share real-time"], "rows": rows}

# T2 signal strategies
names = {"macro": "Macro momentum (12m)", "macro3": "Macro momentum (3m)", "z_carry": "Carry",
         "z_trend": "Trend", "carry_trend": "Carry + trend", "all3": "Macro + carry + trend"}
s, t = piv("layer1_signal_strategies.csv"), piv("layer1_signal_strategies.csv", "t_HAC")
rows = []
for k, lab in names.items():
    rows.append([lab] + [f"{f2(s.loc[k, per])} ({f2(t.loc[k, per])})" for per in
                         ["pre-test", "test 2015+", "2021-24", "full"]])
tables["signals"] = {"header": ["Strategy", "1993–2014", "2015–2026 (test)", "2021–2024", "Full sample"],
                     "rows": rows}

# T3 spanning
sp = pd.read_csv(R / "layer1_spanning.csv")
tables["spanning"] = {"header": ["Sample", "Alpha, % p.a.", "t(alpha), HAC", "Beta carry", "Beta trend", "R²", "Months"],
                      "rows": [[r["sample"], f2(r["alpha_ann_%"]), f2(r["t_alpha_HAC"]), f2(r["beta_carry"]),
                                f2(r["beta_trend"]), f2(r["R2"]), str(int(r["n"]))] for _, r in sp.iterrows()]}

# T4 real-time vs revised (all countries)
rt = piv("layer1_realtime_vs_final.csv")
rows = []
for scope, lab in [("all", "All three countries"), ("US", "US"), ("DE+UK", "Germany + UK")]:
    kinds = [("real-time vintages", "real-time"), ("revised data, same delay", "revised, same delay"),
             ("first release, one month earlier", "first release, one month earlier"),
             ("revised data", "revised, one month earlier")]
    if scope == "US":
        kinds = [("real-time vintages", "real-time"), ("revised data", "revised")]
    for kind, klab in kinds:
        k = f"{scope}: {kind}"
        rows.append([f"{lab}: {klab}", f2(rt.loc[k, "pre-test"]), f2(rt.loc[k, "test 2015+"]),
                     f2(rt.loc[k, "2021-24"]), f2(rt.loc[k, "full"])])
tables["realtime"] = {"header": ["Macro-momentum (12m) signal built from", "1993\u20132014", "Test 2015+",
                                 "2021\u20132024", "Full sample"], "rows": rows}

# T4b independent return checks (yields and, if provided, futures)
fc = pd.read_csv(R / "ext_futures_check.csv")
rows = []
for _, r in fc.iterrows():
    rows.append([r["country"], r["comparison"], r["period"], str(int(r["months"])), f2(r["correlation"]),
                 f2(r["beta_ours_on_other"]), f2(r["tracking_error_ann_%"])])
tables["futures"] = {"header": ["Country", "Comparison series", "Period", "Months", "Correlation", "Beta", "Tracking error, % p.a."],
                     "rows": rows}

# T5 forecast R2 and Sharpe
r2 = pd.concat([pd.read_csv(R / "layer1_r2_oos.csv"), pd.read_csv(R / "layer2_r2_oos.csv"),
                pd.read_csv(R / "ext_pca_r2.csv")]).drop_duplicates(["model", "period"])
r2p = r2.pivot(index="model", columns="period", values="R2_oos_%")
perf = pd.concat([pd.read_csv(R / "layer1_forecast_strategies.csv"), pd.read_csv(R / "layer2_strategies.csv"),
                  pd.read_csv(R / "ext_pca_strategies.csv")])
perf["name"] = perf["label"].str.split(" \\| ").str[0]
perf["per"] = perf["label"].str.split(" \\| ").str[-1]
pp = perf.drop_duplicates(["name", "per"]).pivot(index="name", columns="per", values="sharpe")
order = [("OLS + macro", "OLS: carry, trend, curve, macro"),
         ("Ridge carry+trend+curve", "Ridge: carry, trend, curve"), ("Ridge + macro", "Ridge: + macro"),
         ("MLP signals", "Feedforward network (MLP)"), ("LSTM raw sequences L=12", "LSTM on raw real-time sequences"),
         ("MLP trained on Sharpe ratio", "Network trained on Sharpe ratio"),
         ("MLP trained on Sharpe ratio + mirror", "Network trained on Sharpe ratio + mirror"),
         ("MLP trained on Sharpe ratio + mirror, no curve inputs", "Same, without yield-curve inputs")]
rows = []
for k, lab in order:
    if "Sharpe ratio" in k:   # outputs positions, not return forecasts: R^2 is not meaningful
        rows.append([lab, "\u2013", "\u2013", "\u2013",
                     f2(pp.loc[k, "pre-test"]), f2(pp.loc[k, "test 2015+"]), f2(pp.loc[k, "2021-24"])])
        continue
    rows.append([lab, f2(r2p.loc[k, "2000-2014"]), f2(r2p.loc[k, "test 2015+"]), f2(r2p.loc[k, "2021-24"]),
                 f2(pp.loc[k, "pre-test"]), f2(pp.loc[k, "test 2015+"]), f2(pp.loc[k, "2021-24"])])
tables["forecast"] = {"header": ["Model", "R² to 2014", "R² test", "R² 2021–24",
                                 "Sharpe to 2014", "Sharpe test", "Sharpe 2021–24"], "rows": rows}

# T6 complexity
cx = pd.read_csv(R / "ext_complexity.csv")
def r2fmt(x):
    return "< −100" if x < -100 else f2(x)
rows = []
for c in sorted(cx["c=P/N"].unique()):
    a = cx[(cx["c=P/N"] == c) & (cx["estimator"] == "ridgeless")].iloc[0]
    b = cx[(cx["c=P/N"] == c) & (cx["estimator"] == "ridge")].iloc[0]
    rows.append([f"{c:g}", r2fmt(a["R2_oos_test_%"]), f2(a["sharpe_test"]), r2fmt(b["R2_oos_test_%"]), f2(b["sharpe_test"])])
tables["complexity"] = {"header": ["c = P/N", "Ridgeless R² test, %", "Ridgeless Sharpe test",
                                   "Ridge R² test, %", "Ridge Sharpe test"], "rows": rows}

# T7 RL variants
sm = pd.read_csv(R / "layer3_rl_summary.csv")
rl = piv("layer3_rl_performance.csv")
rows = []
for _, r in sm.iterrows():
    if "|" in r["label"]:
        continue
    tag = " ★" if r.get("overall_rl_choice", False) else (" •" if r["selected_on_validation"] else "")
    rows.append([r["label"] + tag, f2(r["val_sharpe_2000_14"]), f2(rl.loc[r["label"], "test 2015+"]),
                 f2(rl.loc[r["label"], "2021-24"]), f2(r["avg_pos"]), f2(r["turnover"])])
hdr = ["Agent / variant", "Sharpe 2000–14 (validation)", "Sharpe test", "Sharpe 2021–24",
       "Average position", "Turnover / month"]
tables["rl_all"] = {"header": hdr, "rows": rows}
# main-text table: benchmarks plus, for each agent family, the first version and its mirrored counterpart
CORE = {"Signal combo (macro+carry+trend)": "Benchmark: signal average", "Always long": "Benchmark: always long",
        "Q v1: 18 states": "Tabular Q-learning", "Q: 18 states + mirror": "Tabular Q-learning + mirror",
        "Plan v1: 18 states": "Planner", "Plan: 18 states + mirror": "Planner + mirror",
        "DQN: no mirror": "Deep Q-network", "DQN: continuous signals + mirror": "Deep Q-network + mirror"}
core = []
for r in rows:
    base = r[0].replace(" ★", "").replace(" •", "")
    if base in CORE:
        core.append([CORE[base] + (" ★" if "★" in r[0] else "")] + r[1:])
core.sort(key=lambda r: list(CORE.values()).index(r[0].replace(" ★", "")))
tables["rl"] = {"header": hdr, "rows": core}
allrl = sm[sm["label"].str.match(r"^(Q|Plan|DQN)") & ~sm["label"].str.contains(r"\|")]
tables["rl_range"] = {"n": str(len(allrl)),
                      "test_min": f2(min(rl.loc[l, "test 2015+"] for l in allrl["label"])),
                      "test_max": f2(max(rl.loc[l, "test 2015+"] for l in allrl["label"])),
                      "reg_min": f2(min(rl.loc[l, "2021-24"] for l in allrl["label"])),
                      "reg_max": f2(max(rl.loc[l, "2021-24"] for l in allrl["label"]))}
rows = []
for k in ["Q: 18 states + mirror | exploration decay x0.2", "Q: 18 states + mirror", "Q: 18 states + mirror | exploration decay x50"]:
    m = sm[sm["label"] == k].iloc[0]
    rows.append([k.replace("Q: 18 states + mirror", "ε-greedy Q, 18 states + mirror").replace(" | ", ", ") if "|" in k else "ε-greedy Q, 18 states + mirror (base decay)",
                 f2(m["val_sharpe_2000_14"]), f2(m["share_long"]), f2(m["turnover"])])
tables["decay"] = {"header": ["Exploration decay", "Validation Sharpe", "Share of months long", "Turnover"], "rows": rows}

# T8 regimes
rg = pd.read_csv(R / "ext_regimes.csv")
strat = ["Always long", "Carry", "Trend", "Macro momentum", "Macro+carry+trend", "Ridge + macro", "MLP", "LSTM",
         "RL (validation-selected)", "RL: tabular Q + mirror"]
cols = [("infl_regime", "inflation <= 3%"), ("infl_regime", "inflation > 3%"), ("policy_regime", "cutting"),
        ("policy_regime", "on hold"), ("policy_regime", "hiking"), ("kmeans_regime", "high inflation")]
rows = []
for s_ in strat:
    row = [s_]
    for typ, lev in cols:
        v = rg[(rg["strategy"] == s_) & (rg["regime_type"] == typ) & (rg["regime"] == lev)]
        row.append(f2(v["sharpe"].iloc[0]) if len(v) else "")
    rows.append(row)
tables["regimes"] = {"header": ["Strategy", "Inflation ≤ 3%", "Inflation > 3%", "Cutting", "On hold", "Hiking",
                                "k-means: high inflation"], "rows": rows}

# T9 costs
ct = pd.read_csv(R / "ext_costs.csv")
rows = []
for s_ in strat:
    g = ct[ct["strategy"] == s_].set_index("cost_bp")
    if len(g):
        rows.append([s_] +
                    [f2(g.loc[c, "sharpe_test"]) for c in [0, 2, 5, 10]] + [f2(g.loc[2, "turnover"])])
tables["costs"] = {"header": ["Strategy", "0 bp", "2 bp", "5 bp", "10 bp", "Turnover / month"], "rows": rows}

# T10 vintage check
vc = pd.read_csv(R / "ext_vintage_check.csv")
tables["vintage"] = {"header": ["Country", "Signal", "Months", "Corr.: our real-time signal", "Corr.: lagged revised data", "Sign agreement (ours)"],
                     "rows": [[r["country"], r["signal"], str(r["months"]), f2(r["corr(vintage, our signal)"]),
                               f2(r["corr(vintage, revised lagged data)"]), f2(r["sign agreement (vintage vs ours)"])] for _, r in vc.iterrows()]}

# power (Lecture 2) and the look-ahead test
pw = pd.read_csv(R / "ext_power.csv")
rows = []
for sr in [0.2, 0.4, 0.6, 0.8]:
    a = pw[(pw["true annual Sharpe"] == sr) & (pw["test"] == "5% one-sided")].iloc[0]
    b = pw[(pw["true annual Sharpe"] == sr) & (pw["test"] != "5% one-sided")].iloc[0]
    rows.append([f"{sr:g}", f"{100 * a['power with 11.8 test years']:.0f}%", f"{100 * b['power with 11.8 test years']:.0f}%",
                 f"{a['years needed for 80% power']:.0f}", f"{b['years needed for 80% power']:.0f}"])
tables["power"] = {"header": ["True annual Sharpe", "Power, test period (5%)", "Power, test period (Bonferroni)",
                              "Years for 80% power (5%)", "Years for 80% power (Bonferroni)"], "rows": rows}
lt = pd.read_csv(R / "ext_lookahead_test.csv")
tables["lookahead"] = {"header": ["Comparison", "Period", "Months", "Difference, % p.a.", "t (HAC)"],
                       "rows": [[r["comparison"], r["period"], str(int(r["months"])), f2(r["difference, % p.a."]), f2(r["t (HAC)"])]
                                for _, r in lt.iterrows()]}
# synthetic-data lab: drift shift
dl = R / "lab_drift.csv"
if dl.exists():
    d = pd.read_csv(dl).groupby(["agent", "mirror augmentation"])[["average position", "test Sharpe"]].mean().reset_index()
    orc = pd.read_csv(dl)["oracle Sharpe"].iloc[0]
    rows = []
    for a in ["Tabular Q-learning", "Planner (value iteration)", "Deep Q-network", "Linear forecast rule (OLS)"]:
        x = d[d["agent"] == a].set_index("mirror augmentation")
        if len(x) == 2:
            rows.append([a, f2(x.loc[False, "average position"]), f2(x.loc[False, "test Sharpe"]),
                         f2(x.loc[True, "average position"]), f2(x.loc[True, "test Sharpe"])])
    tables["labdrift"] = {"header": ["Agent", "Avg. position, no mirror", "Sharpe, no mirror", "Avg. position, mirror",
                                     "Sharpe, mirror"], "rows": rows, "oracle": f2(orc)}

lk = R / "lab_leak.csv"
if lk.exists():
    d = pd.read_csv(lk).groupby(["agent", "inputs"])[["share long", "test Sharpe"]].mean()
    orc = pd.read_csv(lk)["oracle Sharpe"].iloc[0]
    rows = []
    for a in ["Deep Q-network", "Network trained on Sharpe ratio"]:
        rows.append([a, f"{100 * d.loc[(a, 'z'), 'share long']:.0f}%", f2(d.loc[(a, "z"), "test Sharpe"]),
                     f"{100 * d.loc[(a, 'z + w'), 'share long']:.0f}%", f2(d.loc[(a, "z + w"), "test Sharpe"])])
    tables["lableak"] = {"header": ["Agent (mirrored training)", "Months long, signal only", "Sharpe, signal only",
                                    "Months long, + regime input", "Sharpe, + regime input"], "rows": rows, "oracle": f2(orc)}
sp_ = R / "layer2_sharpe_net_positions.csv"
if sp_.exists():
    d = pd.read_csv(sp_)
    tables["sharpe_net_long"] = {f"{r['model']} | {r['period']}": f"{100 * r['share_long']:.0f}%" for _, r in d.iterrows()}
lv = R / "layer2_level_diagnostic.csv"
if lv.exists():
    d = pd.read_csv(lv)
    tables["mlp_level"] = {r["label"].split(" | ")[-1]: f2(r["sharpe"]) for _, r in d.iterrows()}

st = pd.read_csv(R / "ext_stability.csv")
tables["stability"] = {"header": ["Period", "Average return (intercept)", "Macro momentum", "Carry", "Trend"],
                       "rows": [[r["period"].replace("-", "–")] + [f"{f2(r[k])} ({f2(r['t_' + k], 1)})" for k in ["intercept", "macro", "z_carry", "z_trend"]]
                                for _, r in st.iterrows() if r["period"] != "2021-24"]}
pl = pd.read_csv(R / "ext_position_loadings.csv")
NM = {"Q v1: 18 states": "Tabular Q-learning", "Q: 18 states + mirror": "Tabular Q-learning + mirror",
      "Plan v1: 18 states": "Planner", "Plan: 18 states + mirror": "Planner + mirror",
      "DQN: no mirror": "Deep Q-network", "DQN: continuous signals + mirror": "Deep Q-network + mirror",
      "DQN ensemble x3 + mirror": "Three deep Q-networks averaged + mirror",
      "MLP signals": "Feedforward network (forecast)",
      "MLP trained on Sharpe ratio + mirror, no curve inputs": "Network trained on Sharpe ratio + mirror, no curve inputs"}
sa = pl[pl["model"] == "Signal average"].iloc[0]
rows = [["Signal average (fixed weights)", f2(sa["macro"]), f2(sa["macro_test_2015+"]), f2(sa["carry"]), f2(sa["trend"])]]
rows += [[NM[r["model"]], f2(r["macro"]), f2(r["macro_test_2015+"]), f2(r["carry"]), f2(r["trend"])] for _, r in pl.iterrows() if r["model"] in NM]
tables["loadings"] = {"header": ["Model", "Macro momentum", "Macro momentum, test period only", "Carry", "Trend"], "rows": rows}

mt = pd.read_csv(R / "ext_multiple_testing.csv").iloc[0]
tables["mt"] = {k: (str(v) if not isinstance(v, float) else f2(v)) for k, v in mt.items()}

(Path(__file__).parent / "tables.json").write_text(json.dumps(tables, indent=1, ensure_ascii=False))
print("wrote tables.json with", list(tables))
