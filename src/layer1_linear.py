"""Layer 1: baseline signals, linear prediction, spanning tests.

Run:  python -m src.layer1_linear      ->  results/layer1_*.csv

Questions answered
  (a) Do macro-momentum, carry and trend signals earn returns net of costs?
  (b) Does macro add value beyond carry and trend (spanning regression)?
  (c) How much does using revised instead of real-time US data flatter the backtest?
  (d) Do pooled OLS / Ridge forecasts beat the historical mean out of sample (R^2_OOS)?
"""
import warnings

import numpy as np
import pandas as pd
from sklearn.linear_model import LinearRegression, Ridge

from .config import RESULTS

warnings.filterwarnings("ignore", message=".*encountered in matmul")  # spurious on numpy 2 + Apple Accelerate
from .evaluation import (load_features, positions_from_signal, strategy_returns, portfolio,
                         period_table, spanning, walk_forward, hist_mean_benchmark, r2_oos,
                         turnover_rule, expanding_z)


def signal_strategies(f):
    rows, ports = [], {}
    f = f.copy()
    f["carry_trend"] = (f["z_carry"] + f["z_trend"]) / 2
    f["all3"] = (f["z_carry"] + f["z_trend"] + f["macro"]) / 3
    for name in ["macro", "macro3", "z_carry", "z_trend", "carry_trend", "all3"]:
        d = strategy_returns(f, positions_from_signal(f, name))
        ports[name] = portfolio(d)
        rows += period_table(ports[name], name)
    return pd.DataFrame(rows), ports


def spanning_tests(ports):
    out = []
    X = pd.concat({"carry": ports["z_carry"]["net"], "trend": ports["z_trend"]["net"]}, axis=1)
    y = ports["macro"]["net"]
    for label, mask in [("full", slice(None)), ("test 2015+", slice("2015-01-31", None))]:
        res = spanning(y.loc[mask], X.loc[mask])
        out.append({"sample": label, "alpha_ann_%": 1200 * res.params["const"],
                    "t_alpha_HAC": res.tvalues["const"], "beta_carry": res.params["carry"],
                    "beta_trend": res.params["trend"], "R2": res.rsquared, "n": int(res.nobs)})
    return pd.DataFrame(out)


def timing_variant_features(kind):
    """German/UK macro momentum rebuilt from the OECD revisions database to separate the two
    differences between the real-time signal and the 'revised data' counterfactual:
      'same_delay'  latest edition (today's revised numbers) for exactly the reference months
                    each real-time edition contained: differs from real time by revisions only
      'first_fresh' first-release numbers one month earlier (edition t+1 used at month-end t):
                    differs from real time by timing only. OECD editions lag national releases
                    by about a month (industrial production 3 months old, CPI 2), so this
                    approximates what investors following national releases had.
    Months before the first edition (Feb 1999) keep the baseline values. US unchanged."""
    import os
    import tempfile
    from .build_dataset import yoy
    from .config import RAW, PROCESSED
    d = pd.read_csv(RAW / "oecd_revisions_DEU_GBR.csv").dropna(subset=["OBS_VALUE"])
    raw = pd.read_csv(PROCESSED / "panel.csv", parse_dates=["date"])
    for c, iso in [("DE", "DEU"), ("UK", "GBR")]:
        for stem, meas in [("g_mom", "PRVM"), ("pi_mom", "CP")]:
            x = d[(d["REF_AREA"] == iso) & (d["MEASURE"] == meas)]
            if meas == "PRVM":
                x = x[x["ACTIVITY"] == "BTE"]
            ed = {}
            for e, g in x.groupby("EDITION"):
                s = g.set_index(pd.PeriodIndex(g["TIME_PERIOD"], freq="M").to_timestamp("M"))["OBS_VALUE"].sort_index()
                ed[e] = yoy(s[~s.index.duplicated()].asfreq("ME")).dropna()
            eds = sorted(ed)
            latest = ed[eds[-1]]
            for h in (12, 3):                      # 12-month and 3-month momentum
                out = {}
                for i, e in enumerate(eds):
                    v, y = pd.Period(str(e), "M").to_timestamp("M"), ed[e]
                    if len(y) <= h:
                        continue
                    if kind == "same_delay":
                        a, b = y.index[-1], y.index[-1 - h]
                        if a in latest.index and b in latest.index:
                            out[v] = latest[a] - latest[b]
                    elif i + 1 < len(eds) and len(ed[eds[i + 1]]) > h:
                        out[v] = ed[eds[i + 1]].iloc[-1] - ed[eds[i + 1]].iloc[-1 - h]
                m = raw["country"] == c
                mapped = raw.loc[m, "date"].map(pd.Series(out))
                raw.loc[m, f"{stem}{h}"] = mapped.where(mapped.notna(), raw.loc[m, f"{stem}{h}"])
    with tempfile.TemporaryDirectory() as t:
        p = os.path.join(t, "panel.csv")
        raw.to_csv(p, index=False)
        return load_features(path=p)


def realtime_variants():
    """Feature sets for the real-time comparison (label -> features)."""
    return [("real-time vintages", load_features()),
            ("revised data, same delay", timing_variant_features("same_delay")),
            ("first release, one month earlier", timing_variant_features("first_fresh")),
            ("revised data", load_features(use_final_macro=True))]


def realtime_vs_final():
    """Macro-momentum signal built from real-time vintages (baseline) vs today's revised data,
    with two intermediate versions that separate revisions from publication timing."""
    rows = []
    for label, f in realtime_variants():
        for scope, mask in [("all", f["country"].notna()), ("US", f["country"] == "US"),
                            ("DE+UK", f["country"] != "US")]:
            g = f[mask]
            d = strategy_returns(g, positions_from_signal(g, "macro"))
            rows += period_table(portfolio(d), f"{scope}: {label}")
    return pd.DataFrame(rows)


# ---------------------------------------------------------------- forecasting models
def ols_fp(Xtr, ytr, Xte):
    return LinearRegression().fit(Xtr, ytr).predict(Xte)


def ridge_fp(Xtr, ytr, Xte, alphas=(1, 10, 100, 1000, 10000)):
    """Ridge with the penalty chosen on the last 20% of the training window
    (a time-ordered validation split, never shuffled; Lecture 10)."""
    k = int(len(Xtr) * 0.8)
    best = min(alphas, key=lambda a: np.mean((Ridge(alpha=a).fit(Xtr[:k], ytr[:k]).predict(Xtr[k:])
                                              - ytr[k:]) ** 2))
    return Ridge(alpha=best).fit(Xtr, ytr).predict(Xte)


BASE = ["z_carry", "z_trend", "z_slope", "z_level"]
WITH_MACRO = BASE + ["macro", "macro3", "z_g12", "z_pi12"]


def forecasting(f):
    f = f.copy()
    f["bench"] = hist_mean_benchmark(f)
    r2_rows, perf_rows, preds = [], [], {}
    for mname, fp in [("OLS", ols_fp), ("Ridge", ridge_fp)]:
        for fname, feats in [("carry+trend+curve", BASE), ("+ macro", WITH_MACRO)]:
            key = f"{mname} {fname}"
            p = walk_forward(f, fp, feats)
            preds[key] = p
            for per, m in [("2000-2014", (f["date"] < "2015-01-31")),
                           ("test 2015+", (f["date"] >= "2015-01-31")),
                           ("2021-24", (f["date"] >= "2021-01-31") & (f["date"] <= "2024-12-31"))]:
                r2_rows.append({"model": key, "period": per,
                                "R2_oos_%": 100 * r2_oos(f.loc[m, "y"], p[m], f.loc[m, "bench"])})
            # forecasts -> positions with the Lecture 5 turnover rule
            g = f.assign(pred=p)
            g["mu"] = g.groupby("country")["pred"].transform(lambda s: expanding_z(s, 24))
            w = turnover_rule(g, "mu", gamma=1.0, kappa=0.25)
            perf_rows += period_table(portfolio(strategy_returns(g, w)), key)
    return pd.DataFrame(r2_rows), pd.DataFrame(perf_rows), preds


def main():
    pd.set_option("display.width", 160, "display.max_columns", 20)
    f = load_features()
    sig_tab, ports = signal_strategies(f)
    span = spanning_tests(ports)
    rt = realtime_vs_final()
    r2, fc_perf, preds = forecasting(f)

    sig_tab.to_csv(RESULTS / "layer1_signal_strategies.csv", index=False)
    span.to_csv(RESULTS / "layer1_spanning.csv", index=False)
    rt.to_csv(RESULTS / "layer1_realtime_vs_final.csv", index=False)
    r2.to_csv(RESULTS / "layer1_r2_oos.csv", index=False)
    fc_perf.to_csv(RESULTS / "layer1_forecast_strategies.csv", index=False)
    pd.DataFrame(preds).reindex(f.index).assign(date=f["date"], country=f["country"], y=f["y"]).to_csv(
        RESULTS / "layer1_predictions.csv", index=False)

    cols = ["label", "months", "ann_ret_%", "ann_vol_%", "sharpe", "t_HAC", "max_dd_%"]
    print("\n=== Signal strategies (net of 2bp costs, equal-weight US/DE/UK) ===")
    print(sig_tab[cols].round(2).to_string(index=False))
    print("\n=== Spanning: macro net returns on carry and trend ===")
    print(span.round(3).to_string(index=False))
    print("\n=== US macro signal: real-time vintages vs revised data ===")
    print(rt[cols].round(2).to_string(index=False))
    print("\n=== Out-of-sample R^2 vs historical mean (%) ===")
    print(r2.pivot(index="model", columns="period", values="R2_oos_%").round(2))
    print("\n=== Forecast-based strategies (Lecture 5 turnover rule) ===")
    print(fc_perf[cols].round(2).to_string(index=False))


if __name__ == "__main__":
    main()
