"""Shared feature engineering, walk-forward fitting and evaluation metrics.

Course grounding
  - Lecture 2: look-ahead rule, out-of-sample R^2 vs historical mean, HAC t-stats
  - Lecture 5: forecast-to-weights rule with a turnover penalty
  - Lecture 10: expanding-window walk-forward CV with a gap before each test block
"""
import numpy as np
import pandas as pd
import statsmodels.api as sm

from .config import PROCESSED, COST_BP, TEST_START, REGIME_START, REGIME_END

TARGET_VOL = 0.10 / np.sqrt(12)   # 10% annualised risk per country at full position


# ======================================================================
# features (everything uses information up to t only)
# ======================================================================
def expanding_z(s, min_periods=36):
    """z-score using only past and current observations (no full-sample means; Lecture 2)."""
    mu = s.expanding(min_periods).mean()
    sd = s.expanding(min_periods).std()
    return (s - mu) / sd


def load_features(path=None, use_final_macro=False):
    p = pd.read_csv(path or PROCESSED / "panel.csv", parse_dates=["date"])
    if use_final_macro:  # revised-data counterfactual for all countries (cost of ignoring vintages)
        p["g_mom12"] = p["g_mom12_final"].fillna(p["g_mom12"])
        p["pi_mom12"] = p["pi_mom12_final"].fillna(p["pi_mom12"])
    pcs_path = PROCESSED / "curve_pcs.csv"
    if pcs_path.exists():   # expanding-window yield-curve PCA scores (Lecture 14)
        pcs = pd.read_csv(pcs_path, parse_dates=["date"])[["date", "country", "pc1", "pc2", "pc3"]]
        p = p.merge(pcs, on=["date", "country"], how="left")
    out = []
    for c, g in p.groupby("country"):
        g = g.sort_values("date").copy()
        for k in ["pc1", "pc2", "pc3"]:
            if k in g:
                g[f"z_{k}"] = expanding_z(g[k])
        g["z_g12"] = expanding_z(g["g_mom12"])
        g["z_pi12"] = expanding_z(g["pi_mom12"])
        g["z_g3"] = expanding_z(g["g_mom3"])
        g["z_pi3"] = expanding_z(g["pi_mom3"])
        g["macro"] = -(g["z_g12"] + g["z_pi12"]) / 2          # rising growth/inflation -> short
        g["macro3"] = -(g["z_g3"] + g["z_pi3"]) / 2
        g["z_carry"] = expanding_z(g["carry"] / g["vol"])
        g["z_trend"] = expanding_z(g["trend"] / g["vol"])
        g["z_slope"] = expanding_z(g["slope"])
        g["z_level"] = expanding_z(g["y10"])
        g["z_gyoy"] = expanding_z(g["g_yoy"])
        g["z_piyoy"] = expanding_z(g["pi_yoy"])
        g["z_rx"] = g["rx"] / g["vol"]
        g["y"] = g["rx_next"] / g["vol"]                       # vol-scaled target
        out.append(g)
    f = pd.concat(out).sort_values(["date", "country"]).reset_index(drop=True)
    for c in ["US", "DE", "UK"]:
        f[f"is_{c}"] = (f["country"] == c).astype(float)
    return f


FEATURES = ["macro", "macro3", "z_g12", "z_pi12", "z_carry", "z_trend", "z_slope", "z_level"]


# ======================================================================
# walk-forward prediction (Lecture 10)
# ======================================================================
def walk_forward(df, fit_predict, features, first_test="2000-01-31", refit_months=12,
                 min_train=120):
    """Expanding-window walk-forward. At each refit date T the model is trained on
    rows dated <= T - 1 month (their targets are realised by T: the 'gap' of Lecture 10)
    and predicts rows dated T .. T + refit_months - 1."""
    d = df.dropna(subset=features + ["y"]).copy()
    d_all = df.dropna(subset=features).copy()
    preds = pd.Series(np.nan, index=d_all.index)
    dates = sorted(d_all["date"].unique())
    refit_dates = [t for t in dates if t >= pd.Timestamp(first_test)][::refit_months]
    for T in refit_dates:
        cutoff = T - pd.offsets.MonthEnd(1)
        train = d[d["date"] <= cutoff]
        if train["date"].nunique() < min_train:
            continue
        end = T + pd.offsets.MonthEnd(refit_months - 1)
        test = d_all[(d_all["date"] >= T) & (d_all["date"] <= end)]
        if len(test):
            preds.loc[test.index] = fit_predict(train[features].values, train["y"].values,
                                                test[features].values)
    return preds


def hist_mean_benchmark(df, first_test="2000-01-31"):
    """Expanding historical-mean forecast of y (pooled), the Lecture 2 benchmark."""
    d = df.sort_values("date")
    by_date = d.groupby("date")["y"].mean()
    # mean of targets realised by t, i.e. targets of rows dated <= t-1
    hm = by_date.shift(1).expanding(60).mean()
    return d["date"].map(hm)


def r2_oos(y, pred, bench):
    m = y.notna() & pred.notna() & bench.notna()
    return 1 - ((y[m] - pred[m]) ** 2).sum() / ((y[m] - bench[m]) ** 2).sum()


# ======================================================================
# from signals to positions and returns
# ======================================================================
def positions_from_signal(df, signal_col, scale=1.0):
    """Position in [-1, 1] units of TARGET_VOL risk: clip(signal / scale)."""
    return (df[signal_col] / scale).clip(-1, 1)


def turnover_rule(df, mu_col, gamma=1.0, kappa=0.05, cap=1.0):
    """Lecture 5 rule per country with diagonal risk (vol-scaled units, sigma = 1):
        w_t = argmax  w*mu - gamma/2 * w^2 - kappa*|w - w_{t-1}|
    Closed form: stay at w_{t-1} unless the marginal gain exceeds kappa (soft threshold)."""
    w = pd.Series(np.nan, index=df.index)
    for c, g in df.groupby("country"):
        prev = 0.0
        for i, mu in zip(g.index, g[mu_col]):
            if np.isnan(mu):
                w[i] = np.nan
                continue
            grad = mu - gamma * prev
            if grad > kappa:
                new = (mu - kappa) / gamma
            elif grad < -kappa:
                new = (mu + kappa) / gamma
            else:
                new = prev
            prev = float(np.clip(new, -cap, cap))
            w[i] = prev
    return w


def strategy_returns(df, pos, cost_bp=COST_BP):
    """Net monthly return per row: notional = pos * TARGET_VOL / vol;
    gross = notional * rx_next; cost = cost_bp/1e4 * |change in notional|."""
    d = df.assign(pos=pos)
    d["notional"] = d["pos"] * TARGET_VOL / d["vol"]
    d["gross"] = d["notional"] * d["rx_next"]
    d["dnot"] = d.groupby("country")["notional"].diff().abs().fillna(d["notional"].abs())
    d["cost"] = cost_bp / 1e4 * d["dnot"]
    d["net"] = d["gross"] - d["cost"]
    return d


def portfolio(d):
    """Equal-weight average across available countries, by date."""
    return d.groupby("date")[["gross", "net", "dnot"]].mean()


def hac_tstat(x, lags=6):
    x = pd.Series(x).dropna()
    if len(x) < 24:
        return np.nan
    res = sm.OLS(x.values, np.ones(len(x))).fit(cov_type="HAC", cov_kwds={"maxlags": lags})
    return float(res.tvalues[0])


def perf(series, label=""):
    s = series.dropna()
    if len(s) < 12:
        return {}
    ann = s.mean() * 12
    vol = s.std() * np.sqrt(12)
    cum = s.cumsum()
    return {"label": label, "start": s.index.min().date(), "end": s.index.max().date(),
            "months": len(s), "ann_ret_%": 100 * ann, "ann_vol_%": 100 * vol,
            "sharpe": ann / vol if vol > 0 else np.nan, "t_HAC": hac_tstat(s),
            "max_dd_%": 100 * (cum - cum.cummax()).min()}


def period_table(port_returns, label, col="net"):
    s = port_returns[col]
    rows = [perf(s, f"{label} | full"),
            perf(s[s.index < TEST_START], f"{label} | pre-test"),
            perf(s[s.index >= TEST_START], f"{label} | test 2015+"),
            perf(s[(s.index >= REGIME_START) & (s.index <= REGIME_END)], f"{label} | 2021-24")]
    return [r for r in rows if r]


def spanning(y, X, lags=6):
    """Regress strategy returns y on other strategy returns X; HAC alpha t-stat."""
    d = pd.concat([y.rename("y"), X], axis=1).dropna()
    res = sm.OLS(d["y"], sm.add_constant(d.drop(columns="y"))).fit(
        cov_type="HAC", cov_kwds={"maxlags": lags})
    return res


def evaluate_predictions(f, preds, first_test="2000-01-31", direct=()):
    """Out-of-sample R^2 vs the historical mean and net performance of the
    Lecture 5 turnover rule applied to each model's forecasts.

    Forecasts are standardised by their own expanding mean and volatility before the rule is
    applied, so a model trades the DEVIATION of its forecast from its own past average, not the
    level (the level is mostly the sample drift; see layer2_level_diagnostic.csv).
    Keys listed in `direct` are models that output positions, not forecasts: they are traded as
    they are, only rescaled by their own expanding root-mean-square (no de-meaning, no rule)."""
    f = f.copy()
    f["bench"] = hist_mean_benchmark(f)
    r2_rows, perf_rows = [], []
    periods = [("2000-2014", (f["date"] < TEST_START)),
               ("test 2015+", (f["date"] >= TEST_START)),
               ("2021-24", (f["date"] >= REGIME_START) & (f["date"] <= REGIME_END))]
    for key, p in preds.items():
        for per, m in periods:
            r2_rows.append({"model": key, "period": per,
                            "R2_oos_%": 100 * r2_oos(f.loc[m, "y"], p[m], f.loc[m, "bench"])})
        g = f.assign(pred=p)
        if key in direct:
            rms = g.groupby("country")["pred"].transform(lambda s: np.sqrt((s ** 2).expanding(24).mean()))
            w = (g["pred"] / rms).clip(-1, 1)
        else:
            g["mu"] = g.groupby("country")["pred"].transform(lambda s: expanding_z(s, 24))
            w = turnover_rule(g, "mu", gamma=1.0, kappa=0.25)
        perf_rows += period_table(portfolio(strategy_returns(g, w)), key)
    return pd.DataFrame(r2_rows), pd.DataFrame(perf_rows)
