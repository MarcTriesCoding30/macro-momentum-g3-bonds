"""Why do learned models fail where a fixed average works? Stability of the signal-return relationship.

Run:  python -m src.stability   ->  results/ext_stability.csv, results/ext_position_loadings.csv

(1) Pooled regression of next-month vol-scaled returns on the three signals, by period
    (standard errors clustered by month). A learner trained on 1993-2014 fits those coefficients.
(2) What the trained models actually do: regression of each model's out-of-sample position on the
    three signals (all out-of-sample months, and the test period alone), plus each model's beta
    to an always-long portfolio in 2000-2014. The signal average is passed through the same
    regression so that its row is in the same units (per standard deviation of position).
"""
import numpy as np
import pandas as pd
import statsmodels.api as sm

from .config import RESULTS, TEST_START, REGIME_START, REGIME_END
from .evaluation import load_features, strategy_returns, portfolio
from .extensions import forecast_positions

X = ["macro", "z_carry", "z_trend"]


def by_period(f):
    d = f.dropna(subset=X + ["y"])
    per = [("Training 1993-2014", d["date"] < TEST_START), ("Test 2015+", d["date"] >= TEST_START),
           ("2021-24", (d["date"] >= REGIME_START) & (d["date"] <= REGIME_END)), ("Full sample", d["date"] > "1900")]
    rows = []
    for lab, m in per:
        g = d[m]
        r = sm.OLS(g["y"], sm.add_constant(g[X])).fit(cov_type="cluster", cov_kwds={"groups": g["date"].factorize()[0]})
        row = {"period": lab, "n": len(g)}
        for k, name in [("const", "intercept")] + [(x, x) for x in X]:
            row[name], row["t_" + name] = r.params[k], r.tvalues[k]
        rows.append(row)
    return pd.DataFrame(rows)


def position_loadings(f):
    pos = {}
    # benchmark: the fixed equal-weight average of the three signals, traded as clip(., -1, 1)
    pos["Signal average"] = ((f["macro"] + f["z_carry"] + f["z_trend"]) / 3).clip(-1, 1).values
    l3 = pd.read_csv(RESULTS / "layer3_positions.csv", parse_dates=["date"])
    m3 = f[["date", "country"]].merge(l3, on=["date", "country"], how="left")
    for k in ["Q v1: 18 states", "Q: 18 states + mirror", "Plan v1: 18 states", "Plan: 18 states + mirror",
              "DQN: no mirror", "DQN: continuous signals + mirror", "DQN ensemble x3 + mirror"]:
        pos[k] = m3[k].values
    l2 = pd.read_csv(RESULTS / "layer2_predictions.csv", parse_dates=["date"])
    m2 = f[["date", "country"]].merge(l2, on=["date", "country"], how="left")
    # the forecasting network outputs a return forecast: use the positions actually traded
    # (Lecture 5 rule on the standardised forecast), as in every other table
    pos["MLP signals"] = forecast_positions(f, pd.Series(m2["MLP signals"].values, index=f.index)).values
    # the Sharpe-trained network outputs positions directly
    k = "MLP trained on Sharpe ratio + mirror, no curve inputs"
    pos[k] = m2[k].values
    def fit(g):
        z = (g["p"] - g["p"].mean()) / g["p"].std()
        return sm.OLS(z, sm.add_constant(g[X])).fit()

    long_only = portfolio(strategy_returns(f, pd.Series(1.0, index=f.index)))["net"]
    rows = []
    for k, p in pos.items():
        g = f.assign(p=p).dropna(subset=X + ["p"])
        g = g[g["date"] >= "2000-01-31"]
        r, rt = fit(g), fit(g[g["date"] >= TEST_START])
        # beta of the model's portfolio return to an always-long portfolio in 2000-2014
        d = pd.concat([portfolio(strategy_returns(f, pd.Series(p, index=f.index)))["net"], long_only], axis=1).dropna()
        d = d[(d.index >= "2000-01-31") & (d.index < TEST_START)]
        rows.append({"model": k, "macro": r.params["macro"], "macro_test_2015+": rt.params["macro"],
                     "carry": r.params["z_carry"], "trend": r.params["z_trend"], "R2": r.rsquared,
                     "beta_to_long_only_2000_14": np.polyfit(d.iloc[:, 1], d.iloc[:, 0], 1)[0]})
    return pd.DataFrame(rows)


def main():
    pd.set_option("display.width", 200)
    f = load_features()
    a, b = by_period(f), position_loadings(f)
    a.to_csv(RESULTS / "ext_stability.csv", index=False)
    b.to_csv(RESULTS / "ext_position_loadings.csv", index=False)
    print(a.round(3).to_string(index=False))
    print(b.round(2).to_string(index=False))


if __name__ == "__main__":
    main()
