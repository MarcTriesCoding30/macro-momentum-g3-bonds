"""Every number quoted in the presentation notes, read from results/*.csv (and two from the panel).

Used by report/build_notes.py: the notes text refers to these keys as [[key]], so rerunning
run_all.py and then build_notes.py updates the notes. Run this file on its own to print all values:
    python report/notes_numbers.py
Design constants (2 bp costs, 10% volatility target, the 3% inflation threshold, sample dates) are in
src/config.py and the deck; they are written into the text, not read here.
"""
import sys
from pathlib import Path

import numpy as np
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
RES = ROOT / "results"
MINUS = "−"


def r(name):
    return pd.read_csv(RES / f"{name}.csv")


def f2(x, d=2, plus=False):
    """Format with a typographic minus; plus=True adds '+' to positive numbers."""
    s = f"{x:.{d}f}"
    if s.startswith("-"):
        s = s[1:]
        if float(s) == 0:
            return s
        return MINUS + s
    return ("+" + s) if plus and float(s) != 0 else s


def pct(x, d=0):
    return f2(100 * x, d)


def rng(lo, hi, d=2):
    return f"{f2(lo, d)} to {f2(hi, d)}"


def perf(df, label, col="sharpe"):
    row = df[df["label"] == label]
    if row.empty:
        raise KeyError(f"no row {label!r}")
    return float(row[col].iloc[0])


def build():
    N = {}

    # ------------------------------------------------ signal strategies (layer 1)
    sig = r("layer1_signal_strategies")
    for key, lab in [("macro", "macro"), ("macro3", "macro3"), ("carry", "z_carry"), ("trend", "z_trend"),
                     ("avg", "all3")]:
        for per, suf in [("test 2015+", "test"), ("2021-24", "2124"), ("pre-test", "pre"), ("full", "full")]:
            N[f"sr_{key}_{suf}"] = f2(perf(sig, f"{lab} | {per}"))
            N[f"t_{key}_{suf}"] = f2(perf(sig, f"{lab} | {per}", "t_HAC"))

    rl = r("layer3_rl_performance")
    N["sr_avg_val"] = f2(perf(rl, "Signal combo (macro+carry+trend) | pre-test"))
    for per, suf in [("pre-test", "val"), ("test 2015+", "test"), ("2021-24", "2124")]:
        N[f"sr_long_{suf}"] = f2(perf(rl, f"Always long | {per}"))

    # ------------------------------------------------ timing decomposition
    tv = r("layer1_realtime_vs_final")
    versions = {"rt": "all: real-time vintages", "rev": "all: revised data, same delay",
                "first": "all: first release, one month earlier", "revfresh": "all: revised data"}
    for k, lab in versions.items():
        for per, suf in [("test 2015+", "test"), ("2021-24", "2124")]:
            N[f"tm_{k}_{suf}"] = f2(perf(tv, f"{lab} | {per}"))
    us_same = all(
        abs(perf(tv, f"US: {v} | {p}") - perf(tv, f"US: real-time vintages | {p}")) < 1e-12
        for v in ["revised data, same delay", "first release, one month earlier"]
        for p in ["full", "test 2015+", "2021-24"])
    N["us_identical"] = "identical" if us_same else "NOT identical (check)"
    la = r("ext_lookahead_test")
    col = next(c for c in la.columns if "% p.a." in c)
    yrs = next(c for c in la.columns if c.startswith("years needed"))

    def la_row(comp, per):
        return la[(la["comparison"].str.startswith(comp)) & (la["period"] == per)].iloc[0]
    tim = la_row("timing only", "2021-24")
    rev = la_row("revisions only", "2021-24")
    tot = la_row("revised minus real-time", "2021-24")
    N["timing_gap"] = f2(tim[col], 1)
    N["timing_t"] = f2(tim["t (HAC)"])
    N["timing_t1"] = f2(tim["t (HAC)"], 1)
    N["rev_gap"] = f2(rev[col], 1)
    N["rev_t"] = f2(rev["t (HAC)"], 1)
    N["tot_gap"] = f2(tot[col], 1)
    N["tot_t"] = f2(tot["t (HAC)"])
    N["tot_years"] = f2(tot[yrs], 0)
    N["timing_years"] = f2(tim[yrs], 0)
    to = r("ext_timing_other_signals")

    def ts(lab):
        return float(to.loc[to["label"] == lab, "sharpe"].iloc[0])
    N["macro3_fresh_test"] = f2(ts("macro3: first release, one month earlier | test 2015+"))
    N["avg_fresh_test"] = f2(ts("all3: first release, one month earlier | test 2015+"))

    # ------------------------------------------------ costs
    c = r("ext_costs")

    def cost(strat, bp, colname="sharpe_test"):
        return float(c[(c["strategy"] == strat) & (c["cost_bp"] == bp)][colname].iloc[0])
    for k, s in [("macro", "Macro momentum"), ("avg", "Macro+carry+trend"), ("rl", "RL (validation-selected)")]:
        for bp in (0, 2, 10):
            N[f"cost_{k}_{bp}"] = f2(cost(s, bp))
    N["sr_carry_full2000"] = f2(cost("Carry", 2, "sharpe_full"))
    N["turn_avg"] = f2(cost("Macro+carry+trend", 2, "turnover"))
    N["turn_rl"] = f2(cost("RL (validation-selected)", 2, "turnover"))

    # ------------------------------------------------ regimes
    g = r("ext_regimes")

    def reg(strat, rtype, regime, colname="sharpe"):
        return float(g[(g["strategy"] == strat) & (g["regime_type"] == rtype) & (g["regime"] == regime)][colname].iloc[0])
    names = {"long": "Always long", "carry": "Carry", "trend": "Trend", "macro": "Macro momentum",
             "avg": "Macro+carry+trend", "mlp": "MLP", "lstm": "LSTM", "rl": "RL (validation-selected)"}
    present = set(g["strategy"])
    for k, s in names.items():
        if s not in present:   # tolerate small naming differences
            cand = [p for p in present if p.lower().startswith(s.lower().split()[0])]
            s = cand[0] if cand else s
        N[f"rg_{k}_lo"] = f2(reg(s, "infl_regime", "inflation <= 3%"))
        N[f"rg_{k}_hi"] = f2(reg(s, "infl_regime", "inflation > 3%"))
        N[f"rg_{k}_cut"] = f2(reg(s, "policy_regime", "cutting"))
        N[f"rg_{k}_hike"] = f2(reg(s, "policy_regime", "hiking"))
        N[f"rg_{k}_km"] = f2(reg(s, "kmeans_regime", "high inflation"))
    N["n_lo"] = str(int(reg("Macro momentum", "infl_regime", "inflation <= 3%", "obs")))
    N["n_hi"] = str(int(reg("Macro momentum", "infl_regime", "inflation > 3%", "obs")))
    sp = r("layer1_spanning")
    spt = sp[sp["sample"] == "test 2015+"].iloc[0]
    N["span_alpha"] = f2(spt["alpha_ann_%"], 1)
    N["span_t"] = f2(spt["t_alpha_HAC"], 1)

    # ------------------------------------------------ deep learning
    r2 = pd.concat([r("layer2_r2_oos"), r("layer1_r2_oos"), r("ext_sign_restriction_r2")])

    def r2v(model, per="test 2015+"):
        return float(r2[(r2["model"] == model) & (r2["period"] == per)]["R2_oos_%"].iloc[0])
    N["r2_mlp"] = f2(r2v("MLP signals"))
    N["r2_lstm"] = f2(r2v("LSTM raw sequences L=12"))
    N["r2_sign"] = f2(r2v("OLS three signals, sign-restricted"))
    l2 = r("layer2_strategies")
    dl = {"mlp": "MLP signals", "lstm": "LSTM raw sequences L=12", "snet": "MLP trained on Sharpe ratio",
          "smir": "MLP trained on Sharpe ratio + mirror", "snoc": "MLP trained on Sharpe ratio + mirror, no curve inputs"}
    for k, lab in dl.items():
        N[f"sr_{k}_pre"] = f2(perf(l2, f"{lab} | pre-test"))
        N[f"sr_{k}_test"] = f2(perf(l2, f"{lab} | test 2015+"))
        N[f"sr_{k}_2124"] = f2(perf(l2, f"{lab} | 2021-24"))
    pos = r("layer2_sharpe_net_positions")
    for k, lab in [("snet", "MLP trained on Sharpe ratio"), ("smir", "MLP trained on Sharpe ratio + mirror"),
                   ("snoc", "MLP trained on Sharpe ratio + mirror, no curve inputs")]:
        N[f"long_{k}"] = pct(float(pos[(pos["model"] == lab) & (pos["period"] == "test 2015+")]["share_long"].iloc[0]))
    lvl = r("layer2_level_diagnostic")
    N["lvl_pre"] = f2(perf(lvl, "MLP forecast level (not de-meaned) | pre-test"))
    N["lvl_test"] = f2(perf(lvl, "MLP forecast level (not de-meaned) | test 2015+"))
    dm = r("ext_dm_test")

    def dmt(model, against="historical mean"):
        return float(dm[(dm["model"] == model) & (dm["against"] == against) & (dm["period"] == "test 2015+")]["DM t (HAC)"].iloc[0])
    N["dm_mlp"] = f2(dmt("MLP signals"), 1)
    N["dm_olsmacro"] = f2(dmt("OLS + macro"), 1)
    N["dm_sign"] = f2(dmt("OLS three signals, sign-restricted"), 1)
    zero_worse = all(dm[(dm["against"] == "zero forecast") & (dm["period"] == "test 2015+")]["mean loss differential"] < 0)
    N["dm_zero_all_worse"] = "every model is less accurate" if zero_worse else "NOT every model is less accurate (check)"

    # ------------------------------------------------ RL
    summ = r("layer3_rl_summary")
    s = summ.set_index("label")
    N["rl_avgpos_q"] = f2(s.loc["Q v1: 18 states", "avg_pos"])
    N["rl_avgpos_plan"] = f2(s.loc["Plan v1: 18 states", "avg_pos"])
    N["rl_avgpos_dqn"] = f2(s.loc["DQN: no mirror", "avg_pos"])
    N["rl_sel_val"] = f2(s.loc["Plan v1: 18 states", "val_sharpe_2000_14"])
    N["expl_lo"] = f2(s.loc["Q: 18 states + mirror | exploration decay x0.2", "val_sharpe_2000_14"])
    N["expl_hi"] = f2(s.loc["Q: 18 states + mirror | exploration decay x50", "val_sharpe_2000_14"])
    variants = [l for l in summ["label"] if l not in ("Signal combo (macro+carry+trend)", "Always long")
                and "exploration decay" not in l]
    N["n_rl"] = str(len(variants))

    def rlp(lab, per):
        return perf(rl, f"{lab} | {per}")
    tests = [rlp(v, "test 2015+") for v in variants]
    regs = [rlp(v, "2021-24") for v in variants]
    vals = {v: rlp(v, "pre-test") for v in variants}
    N["rl_test_rng"] = rng(min(tests), max(tests))
    N["rl_2124_rng"] = rng(min(regs), max(regs))
    N["rl_best_test"] = f2(max(tests))
    best_reg = variants[int(np.argmax(regs))]
    N["rl_best_2124"] = f2(max(regs))
    N["rl_best_2124_val"] = f2(vals[best_reg])
    pairs = {"q": ("Q v1: 18 states", "Q: 18 states + mirror"), "plan": ("Plan v1: 18 states", "Plan: 18 states + mirror"),
             "dqn": ("DQN: no mirror", "DQN: continuous signals + mirror")}
    for k, (a, b) in pairs.items():
        for per, suf in [("test 2015+", "test"), ("2021-24", "2124")]:
            N[f"rl_{k}_{suf}"] = f2(rlp(a, per))
            N[f"rl_{k}m_{suf}"] = f2(rlp(b, per))
    lo = r("ext_position_loadings").set_index("model")
    N["beta_q"] = f2(lo.loc["Q v1: 18 states", "beta_to_long_only_2000_14"])
    N["beta_plan"] = f2(lo.loc["Plan v1: 18 states", "beta_to_long_only_2000_14"])
    # the eight models shown in the deck chart (same list as report/export_deck_data.py)
    chart = ["Q v1: 18 states", "Q: 18 states + mirror", "Plan v1: 18 states", "Plan: 18 states + mirror",
             "DQN: no mirror", "DQN: continuous signals + mirror", "MLP signals",
             "MLP trained on Sharpe ratio + mirror, no curve inputs"]
    trained = lo.loc[chart]
    others = lo.drop(index=["Signal average"] + chart)
    N["n_other_models"] = str(len(others))
    N["n_other_neg"] = str(int((others["macro"] < 0).sum()))
    N["n_models"] = str(len(trained))
    N["n_neg"] = str(int((trained["macro"] < 0).sum()))
    allt = lo.drop(index=["Signal average"])   # every trained model in the results file
    N["n_trained"] = str(len(allt))
    N["n_trained_neg"] = str(int((allt["macro"] < 0).sum()))
    N["load_rng"] = rng(trained["macro"].max(), trained["macro"].min())
    N["load_avg"] = f2(lo.loc["Signal average", "macro"])
    N["load_mlp"] = f2(lo.loc["MLP signals", "macro"])
    N["load_min"] = f2(trained["macro"].min())
    N["load_qm"] = f2(lo.loc["Q: 18 states + mirror", "macro"])
    N["load_pm"] = f2(lo.loc["Plan: 18 states + mirror", "macro"])
    N["load_dm"] = f2(lo.loc["DQN: continuous signals + mirror", "macro"])
    # all nine trained models, per signal (table on the learned-positions slide)
    def wr(col):
        return f"{f2(allt[col].min(), plus=True)} to {f2(allt[col].max(), plus=True)}"
    N["w_mac_rng"], N["w_car_rng"], N["w_tre_rng"] = wr("macro"), wr("z_carry" if "z_carry" in allt else "carry"), wr("trend")
    N["n_car_pos"] = str(int((allt["carry"] > 0).sum()))
    N["load_avg_car"], N["load_avg_tre"] = f2(lo.loc["Signal average", "carry"]), f2(lo.loc["Signal average", "trend"])
    diag = r("layer3_diagnosis")
    tm, tc = diag["train Nov 1995-2014 mean"], diag["train Nov 1995-2014 count"]
    N["train_drift"] = f2((tm * tc).sum() / tc.sum(), 2, plus=True)
    N["n_states_pos"] = str(int((tm > 0).sum()))
    N["n_states"] = str(len(diag))
    N["state_corr"] = f2(np.corrcoef(tm, diag["test 2015+ mean"])[0, 1])

    # ------------------------------------------------ stability regression
    st = r("ext_stability").set_index("period")
    for k, per in [("tr", "Training 1993-2014"), ("te", "Test 2015+")]:
        for v, colname in [("int", "intercept"), ("mac", "macro"), ("car", "z_carry"), ("tre", "z_trend")]:
            tcol = "t_" + colname
            N[f"st_{k}_{v}"] = f"{f2(st.loc[per, colname])} ({f2(st.loc[per, tcol], 1)})"
    N["st_tr_int_t"] = f2(st.loc["Training 1993-2014", "t_intercept"], 1)

    # ------------------------------------------------ sign restriction
    sr = r("ext_sign_restriction")
    res = sr[sr["model"] == "OLS three signals, sign-restricted"]
    ols = sr[sr["model"] == "OLS three signals"]
    N["n_refits"] = str(len(res))
    N["n_macro_zero"] = str(int((res["macro"] == 0).sum()))
    N["n_ols_neg"] = str(int((ols["macro"] < 0).sum()))
    ss = r("ext_sign_restriction_strategies")
    N["sr_sign_test"] = f2(perf(ss, "OLS three signals, sign-restricted | test 2015+"))
    N["t_sign_test"] = f2(perf(ss, "OLS three signals, sign-restricted | test 2015+", "t_HAC"))
    N["sr_ols3_test"] = f2(perf(ss, "OLS three signals | test 2015+"))

    # ------------------------------------------------ power and multiple testing
    pw = r("ext_power")
    p4 = pw[pw["true annual Sharpe"] == 0.4]
    one = p4[p4["test"] == "5% one-sided"].iloc[0]
    bon = p4[p4["test"].str.startswith("Bonferroni")].iloc[0]
    N["pow04"] = pct(one["power with 11.8 test years"])
    N["pow04_bon"] = pct(bon["power with 11.8 test years"])
    N["yrs04"] = f2(one["years needed for 80% power"], 0)
    N["yrs04_bon"] = f2(round(bon["years needed for 80% power"], -1), 0)
    mt = r("ext_multiple_testing").iloc[0]
    N["n_var"] = str(int(mt["variants_tested"]))
    N["bon_bar"] = f2(mt["bonferroni_t_bar_5pct"])
    N["best_t"] = f2(mt["best_t_HAC"])
    N["n_above_165"] = str(int(mt["n_above_1.65"]))

    # ------------------------------------------------ lab
    learn = r("lab_learnability")

    def share_range(df, agent, years):
        m = df[(df["agent"] == agent) & (df["training asset-years"] == years)]
        means = m.groupby("true Sharpe")["share of oracle"].mean()
        return f"{pct(means.min())}–{pct(means.max())}%"
    N["lab_dqn75"] = share_range(learn, "Deep Q-network", 75)
    N["lab_dqn25"] = share_range(learn, "Deep Q-network", 25)
    ex = r("lab_exact_agents")
    qx = "Tabular Q-learning, epsilon-greedy (as in Table 5)"
    N["lab_ex_q75"] = share_range(ex, qx, 75)
    m25 = ex[(ex["agent"] == qx) & (ex["training asset-years"] == 25) & (ex["true Sharpe"] < 0.8)]
    means25 = m25.groupby("true Sharpe")["share of oracle"].mean()
    N["lab_ex_q25weak"] = f"{pct(means25.min())}–{pct(means25.max())}%"
    N["lab_ex_q25"] = share_range(ex, qx, 25)   # all three signal strengths
    sn = r("lab_sharpe_net")
    for tsr, key in [(0.4, "sn04"), (0.2, "sn02")]:
        m = sn[(sn["true Sharpe"] == tsr) & (sn["training asset-years"] == 75)]
        N[key] = f"{int((m['share of oracle'] >= 0.8).sum())} of {len(m)}"
    dr = r("lab_drift")
    q = dr[dr["agent"] == "Tabular Q-learning"]
    N["drift_q_mir"] = f2(q[q["mirror augmentation"]]["test Sharpe"].mean())
    N["drift_q_nomir"] = f2(q[~q["mirror augmentation"]]["test Sharpe"].mean())
    N["drift_oracle"] = f2(dr["oracle Sharpe"].iloc[0])
    lk = r("lab_leak")
    d = lk[lk["agent"] == "Deep Q-network"]
    N["leak_long"] = pct(d[d["inputs"] == "z + w"]["share long"].mean())
    N["leak_long_no"] = pct(d[d["inputs"] == "z"]["share long"].mean())
    N["leak_sr"] = f2(d[d["inputs"] == "z + w"]["test Sharpe"].mean())

    # ------------------------------------------------ data validation
    vc = r("ext_vintage_check")
    corr = vc["corr(vintage, our signal)"]
    N["vint_rng"] = f"{f2(corr.min())}–{f2(corr.max())}"
    for _, row in vc.iterrows():
        N[f"vint_{row['country'].lower()}_{row['signal']}"] = f2(row["corr(vintage, our signal)"])
    sa = vc["sign agreement (vintage vs ours)"]
    N["vint_sign_rng"] = f"{pct(sa.min())}–{pct(sa.max())}%"
    N["vint_months"] = str(int(vc["months"].iloc[0]))
    fc = r("ext_futures_check")

    def fcorr(country, src_):
        m = fc[(fc["country"] == country) & (fc["comparison"].str.contains(src_)) & (fc["period"] == "full")]
        return float(m["correlation"].iloc[0])
    N["fc_us"] = f2(fcorr("US", "DGS10"))
    N["fc_uk"] = f2(fcorr("UK", "BoE"))
    N["fc_de"] = f2(fcorr("DE", "monthly average"))
    N["fc_uk_avg"] = f2(fcorr("UK", "monthly average"))
    N["fc_rng"] = f"{f2(min(fcorr('US', 'DGS10'), fcorr('UK', 'BoE')))}–{f2(max(fcorr('US', 'DGS10'), fcorr('UK', 'BoE')))}"

    # ------------------------------------------------ from the panel (needs src/)
    sys.path.insert(0, str(ROOT))
    from src.evaluation import load_features, hist_mean_benchmark, r2_oos  # noqa: E402
    feat = load_features()
    N["n_months"] = str(int(feat.groupby("country").size().max()))
    m = (feat["date"] >= "1993-01-01") & (feat["date"] <= "2014-12-31")
    N["level_z"] = f2(-feat.loc[m, "z_level"].mean(), 1)
    pr = pd.read_csv(RES / "layer1_predictions.csv", parse_dates=["date"])
    pr["bench"] = hist_mean_benchmark(pr)
    t = pr["date"] >= "2015-01-01"
    N["r2_zero"] = f2(100 * r2_oos(pr["y"][t], pd.Series(0.0, index=pr.index)[t], pr["bench"][t]), 1)
    N["n_test_months"] = str(int(perf(sig, "macro | test 2015+", "months")))

    # ------------------------------------------------ signal positions, joint losses, countries (returns slide, backup)
    from src.config import TEST_START  # noqa: E402
    from src.evaluation import strategy_returns, portfolio  # noqa: E402
    from src.extensions import strategy_book  # noqa: E402
    book = strategy_book(feat)
    pre = (feat["date"] >= "2000-01-31") & (feat["date"] < TEST_START)
    for key, name in [("mm", "Macro momentum"), ("carry", "Carry")]:
        p_ = book[name][pre].dropna()
        N[f"{key}_short"], N[f"{key}_long"] = pct((p_ < 0).mean()), pct((p_ > 0).mean())
    P = pd.DataFrame({n: portfolio(strategy_returns(feat, book[n]))["net"] for n in ["Macro momentum", "Carry", "Trend"]})
    yr = P[P.index >= "2000-01-31"].dropna().resample("YE").sum()
    mm = P["Macro momentum"].dropna()
    mm_pre, mm_test = mm["2000-01-31":"2014-12-31"], mm[mm.index >= TEST_START]
    N["sr_macro_0014"] = f2(mm_pre.mean() / mm_pre.std() * np.sqrt(12))
    N["mm_pts_pre"], N["mm_pts_test"] = f2(100 * mm_pre.sum(), 0), f2(100 * mm_test.sum(), 0, plus=True)
    N["n_all3_lose"], N["n_years_since2000"] = str(int(((yr < 0).sum(axis=1) == 3).sum())), str(len(yr))
    # linear regressions with the 8 inputs (results table), sign-restricted zero weights, yield-level sign, lab strengths
    fs = r("layer1_forecast_strategies")
    N["sr_ridge_test"] = f2(perf(fs, "Ridge + macro | test 2015+"))
    N["sr_ols_test"] = f2(perf(fs, "OLS + macro | test 2015+"))
    sg = r("ext_sign_restriction")
    sg = sg[sg["model"] == "OLS three signals, sign-restricted"]
    rp, rs = r("layer3_rl_performance"), r("layer3_rl_summary")
    mt = rp[rp["label"].str.contains("mirror") & rp["label"].str.endswith("| test 2015+") & ~rp["label"].str.contains("simulator")]
    N["rl_mir_rng"] = f"{f2(mt['sharpe'].min())} to {f2(mt['sharpe'].max(), plus=True)}"
    ml = rs[rs["label"].str.contains("mirror") & ~rs["label"].str.contains("simulator|exploration")]["share_long"]
    N["rl_mir_long"] = f"{pct(ml.min())}–{pct(ml.max())}%"
    rpos = pd.read_csv(RES / "layer3_positions.csv", parse_dates=["date"])
    rpos = rpos[rpos["date"] >= "2015-01-01"]
    for key, lab in [("q", "Q v1: 18 states"), ("qm", "Q: 18 states + mirror"), ("p", "Plan v1: 18 states"),
                     ("pm", "Plan: 18 states + mirror"), ("d", "DQN: no mirror"), ("dm", "DQN: continuous signals + mirror")]:
        N[f"rlt_long_{key}"] = pct(rpos[lab].dropna().gt(0).mean())
        N[f"rlt_sr_{key}"] = f2(float(rp.loc[rp["label"] == f"{lab} | test 2015+", "sharpe"].iloc[0]))
    # RL long shares from 2000 (summary file) and why mirrored Q-learning tilts short after 2015
    for key, lab in [("q", "Q v1: 18 states"), ("p", "Plan v1: 18 states"), ("d", "DQN: no mirror")]:
        N[f"rl00_long_{key}"] = pct(float(rs.loc[rs["label"] == lab, "share_long"].iloc[0]))
    tf = feat[feat["date"] >= "2015-01-01"].dropna(subset=["macro"])
    N["test_carry_buy"], N["test_trend_buy"] = pct((tf["z_carry"] > 0).mean()), pct((tf["z_trend"] > 0).mean())
    qm = rpos[["date", "country", "Q: 18 states + mirror"]].dropna().merge(tf[["date", "country", "macro"]], on=["date", "country"])
    N["qm_long_macbuy"] = pct((qm.loc[qm["macro"] > 0, "Q: 18 states + mirror"] > 0).mean())
    N["qm_long_macsell"] = pct((qm.loc[qm["macro"] < 0, "Q: 18 states + mirror"] > 0).mean())
    ssr = r("ext_sign_restriction_strategies").set_index("label")["t_HAC"]
    N["t_ols3_test"] = f2(ssr["OLS three signals | test 2015+"])
    from src.evaluation import turnover_rule, expanding_z  # noqa: E402
    sp = pd.read_csv(RES / "ext_sign_restriction_predictions.csv", parse_dates=["date"])
    gg = feat.merge(sp, on=["date", "country"], how="left")
    gg["mu"] = gg.groupby("country")["OLS three signals, sign-restricted"].transform(lambda x: expanding_z(x, 24))
    ww = turnover_rule(gg, "mu", gamma=1.0, kappa=0.25)
    N["sign_long_test"] = pct(ww[gg["date"] >= "2015-01-01"].dropna().gt(0).mean())
    N["n_sign_trend0"] = str(int((sg["z_trend"].abs() < 1e-12).sum()))
    N["n_sign_carry0"] = str(int((sg["z_carry"].abs() < 1e-12).sum()))
    def negshare(a, b):
        g = feat[(feat["date"] >= a) & (feat["date"] <= b)].dropna(subset=["z_level"])
        return g.groupby("country")["z_level"].apply(lambda x: (x < 0).mean())
    ns = negshare("1993-01-01", "2014-12-31")
    N["lvl_neg_pre"] = f"{pct(ns.min())}–{pct(ns.max())}%"
    nt = negshare("2015-01-01", "2026-12-31")
    N["lvl_neg_de"], N["lvl_neg_us"], N["lvl_neg_uk"] = pct(nt["DE"]), pct(nt["US"]), pct(nt["UK"])
    from src.rl_lab import calibrate_b  # noqa: E402
    N["lab_b"] = ", ".join(f2(calibrate_b(x)) for x in (0.2, 0.4, 0.8))
    for key, name in [("avg", "Macro+carry+trend"), ("carry", "Carry"), ("trend", "Trend"), ("mm", "Macro momentum"), ("long", "Always long")]:
        d = strategy_returns(feat, book[name]).dropna(subset=["net"])
        d = d[d["date"] >= "2000-01-31"]
        for c, g in d.groupby("country"):
            s_ = g.set_index("date")["net"]
            t_ = s_[s_.index >= TEST_START]
            N[f"cty_{key}_{c}"] = f2(100 * s_.sum(), 0, plus=True)
            N[f"ctysr_{key}_{c}"] = f2(t_.mean() / t_.std() * np.sqrt(12))

    # ------------------------------------------------ how old the newest OECD numbers are (raw editions)
    od = pd.read_csv(ROOT / "data" / "raw" / "oecd_revisions_DEU_GBR.csv").dropna(subset=["OBS_VALUE"])

    def newest(iso, meas):
        x = od[(od["REF_AREA"] == iso) & (od["MEASURE"] == meas)]
        if meas == "PRVM":
            x = x[x["ACTIVITY"] == "BTE"]
        return {pd.Period(str(e), "M"): pd.Period(v, "M") for e, v in x.groupby("EDITION")["TIME_PERIOD"].max().items()}
    L = {(i, m): newest(i, m) for i in ("DEU", "GBR") for m in ("PRVM", "CP")}
    n_all = n_a = n_c = 0
    for t in sorted(L[("DEU", "PRVM")]):
        if not all(t in v and t + 1 in v for v in L.values()):
            continue
        for i in ("DEU", "GBR"):
            n_all += 1
            a = ((t - L[(i, "PRVM")][t]).n, (t - L[(i, "CP")][t]).n)
            c = ((t - L[(i, "PRVM")][t + 1]).n, (t - L[(i, "CP")][t + 1]).n)
            n_a += a == (3, 2)                       # real time: production 3 months old, inflation 2
            n_c += c == (a[0] - 1, a[1] - 1)          # next edition exactly one month newer in both
    N["oecd_n"] = str(n_all)
    N["oecd_a"], N["oecd_a_pct"] = str(n_a), pct(n_a / n_all)
    N["oecd_c"], N["oecd_c_pct"] = str(n_c), pct(n_c / n_all)
    ex = pd.Period("2022-09", "M")
    fmt = lambda p: p.strftime("%B %Y")
    N["ex_a_ip"], N["ex_a_cpi"] = fmt(L[("DEU", "PRVM")][ex]), fmt(L[("DEU", "CP")][ex])
    N["ex_c_ip"], N["ex_c_cpi"] = fmt(L[("DEU", "PRVM")][ex + 1]), fmt(L[("DEU", "CP")][ex + 1])
    return N


if __name__ == "__main__":
    for k, v in build().items():
        print(f"{k:22s} {v}")
