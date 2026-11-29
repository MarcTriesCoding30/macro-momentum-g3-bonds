"""Statistical power (Lecture 2): how large would a Sharpe ratio have to be for us to detect it?

Run:  python -m src.power     ->  results/ext_power.csv, ext_lookahead_test.csv, ext_timing_other_signals.csv, ext_dm_test.csv

For an annual Sharpe ratio SR observed over Y years, t ~ SR * sqrt(Y). A one-sided 5% test
has power  Phi(SR * sqrt(Y) - 1.645)  and needs  Y = ((1.645 + 0.842) / SR)^2  years for 80% power.
With Bonferroni over the number of variants tested (ext_multiple_testing.csv) the critical value is about 3.16 instead of 1.645.
"""
import numpy as np
import pandas as pd
from scipy.stats import norm

from .config import RESULTS, TEST_START, REGIME_START, REGIME_END
from .evaluation import (load_features, strategy_returns, portfolio, positions_from_signal, hac_tstat,
                         hist_mean_benchmark, period_table)

Z80 = norm.ppf(0.8)


def power_table():
    rows = []
    try:
        n_var = int(pd.read_csv(RESULTS / "ext_multiple_testing.csv")["variants_tested"].iloc[0])
    except FileNotFoundError:
        n_var = 56
    bonf = norm.ppf(1 - 0.05 / n_var)
    for sr in [0.2, 0.3, 0.4, 0.6, 0.8]:
        for crit, lab in [(norm.ppf(0.95), "5% one-sided"), (bonf, f"Bonferroni, {n_var} variants")]:
            rows.append({"true annual Sharpe": sr, "test": lab,
                         "power with 11.8 test years": norm.cdf(sr * np.sqrt(11.8) - crit),
                         "power with 34 years (1993-2026)": norm.cdf(sr * np.sqrt(34) - crit),
                         "years needed for 80% power": ((crit + Z80) / sr) ** 2})
    return pd.DataFrame(rows)


def lookahead_test():
    """Is the gap between revised-data and real-time macro momentum statistically significant,
    and how much of it is revisions (same delay) rather than timing (one month earlier)?"""
    from .layer1_linear import realtime_variants
    net = {lab: portfolio(strategy_returns(f, positions_from_signal(f, "macro")))["net"] for lab, f in realtime_variants()}
    rows = []
    for comp, a in [("revised minus real-time", "revised data"),
                    ("revisions only (same delay) minus real-time", "revised data, same delay"),
                    ("timing only (first release, one month earlier) minus real-time", "first release, one month earlier")]:
        d = (net[a] - net["real-time vintages"]).dropna()
        for lab, m in [("full 1993-2026", d.index >= "1900-01-01"), ("test 2015+", d.index >= TEST_START),
                       ("2021-24", (d.index >= REGIME_START) & (d.index <= REGIME_END))]:
            x = d[m]
            rows.append({"comparison": comp, "period": lab, "months": len(x),
                         "revised minus real-time, % p.a.": 1200 * x.mean(), "t (HAC)": hac_tstat(x),
                         "years needed for t = 1.96 at this effect": (1.96 * x.std() * np.sqrt(12) / (12 * x.mean())) ** 2
                         if x.mean() > 0 else np.nan})
    return pd.DataFrame(rows)


def timing_other_signals():
    """How sensitive are the other macro-based strategies to one month of data timing?
    Real-time baseline vs first-release data used one month earlier (Germany and the UK)."""
    from .layer1_linear import timing_variant_features
    rows = []
    for lab, f in [("real-time vintages", load_features()),
                   ("first release, one month earlier", timing_variant_features("first_fresh"))]:
        f = f.copy()
        f["all3"] = (f["z_carry"] + f["z_trend"] + f["macro"]) / 3
        for sig in ["macro", "macro3", "all3"]:
            for r in period_table(portfolio(strategy_returns(f, positions_from_signal(f, sig))), f"{sig}: {lab}"):
                rows.append({"label": r["label"], "sharpe": r["sharpe"], "t_HAC": r["t_HAC"]})
    return pd.DataFrame(rows)


def dm_test():
    """Diebold-Mariano tests of forecast accuracy (Lecture 2): is a model's squared forecast error
    different from the benchmark's? Loss differential d(t) = sum over countries of
    (benchmark error^2 - model error^2) per month; t = HAC t-statistic of its mean (6 lags).
    Positive = the model is more accurate. Benchmarks: the expanding historical mean, and zero."""
    f = load_features()
    files = [("layer1_predictions.csv", ["OLS + macro", "Ridge + macro"]),
             ("layer2_predictions.csv", ["MLP signals", "LSTM raw sequences L=12"]),
             ("ext_sign_restriction_predictions.csv", ["OLS three signals", "OLS three signals, sign-restricted"])]
    d = f[["date", "country", "y"]].copy()
    d["bench"] = hist_mean_benchmark(f).values
    for fn, cols in files:
        p = pd.read_csv(RESULTS / fn, parse_dates=["date"])
        d = d.merge(p[["date", "country"] + cols], on=["date", "country"], how="left")
    models = [c for _, cols in files for c in cols]
    rows = []
    def add(name, a, b, against):
        for lab, m in [("test 2015+", d["date"] >= TEST_START),
                       ("2021-24", (d["date"] >= REGIME_START) & (d["date"] <= REGIME_END))]:
            g = d[m & d["y"].notna() & a.notna() & b.notna()]
            x = ((g["y"] - b[g.index]) ** 2 - (g["y"] - a[g.index]) ** 2).groupby(g["date"]).sum()
            rows.append({"model": name, "against": against, "period": lab, "months": len(x),
                         "mean loss differential": x.mean(), "DM t (HAC)": hac_tstat(x)})
    zero = pd.Series(0.0, index=d.index)
    for mname in models:
        add(mname, d[mname], d["bench"], "historical mean")
        add(mname, d[mname], zero, "zero forecast")
    add("MLP signals", d["MLP signals"], d["OLS three signals, sign-restricted"], "sign-restricted OLS")
    return pd.DataFrame(rows)


def main():
    timing_other_signals().to_csv(RESULTS / "ext_timing_other_signals.csv", index=False)
    dm = dm_test()
    dm.to_csv(RESULTS / "ext_dm_test.csv", index=False)
    print(dm.round(3).to_string(index=False))
    p, l = power_table(), lookahead_test()
    p.to_csv(RESULTS / "ext_power.csv", index=False)
    l.to_csv(RESULTS / "ext_lookahead_test.csv", index=False)
    pd.set_option("display.width", 200)
    print(p.round(2).to_string(index=False))
    print(l.round(2).to_string(index=False))


if __name__ == "__main__":
    main()
