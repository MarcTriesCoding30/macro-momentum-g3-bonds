"""Extensions and robustness, run after Layers 1-3.

Run:  python -m src.extensions      ->  results/ext_*.csv

  1. Yield-curve PCA factors (Lecture 14) in the Ridge forecast
  2. Complexity sweep with random features, ridge and ridgeless (Lecture 13)
  3. Regime analysis: real-time inflation > 3%, hiking vs cutting, k-means regimes (Lecture 15)
  4. Cost sensitivity (0, 2, 5, 10 bp)
  5. Multiple-testing check (Lecture 2): every variant tried, Bonferroni bar
  6. Real-time check for Germany/UK: pseudo-real-time vs ALFRED vintages, 2013-2024
"""
import warnings

import numpy as np
import pandas as pd
from sklearn.cluster import KMeans

from .config import RESULTS, RAW, TEST_START, REGIME_START, REGIME_END
from .evaluation import (load_features, walk_forward, evaluate_predictions, expanding_z,
                         turnover_rule, strategy_returns, portfolio, perf, positions_from_signal,
                         hac_tstat)
from .layer1_linear import ridge_fp, WITH_MACRO
from .build_dataset import momentum_from_vintages, read_fred, momentum_from_series
from .config import PUB_LAG

warnings.filterwarnings("ignore", message=".*encountered in matmul")


# ======================================================================
# strategy book: positions of the main strategies, per row
# ======================================================================
def forecast_positions(f, pred):
    g = f.assign(pred=pred)
    g["mu"] = g.groupby("country")["pred"].transform(lambda s: expanding_z(s, 24))
    return turnover_rule(g, "mu", gamma=1.0, kappa=0.25)


def merge_preds(f, path, col):
    d = pd.read_csv(path, parse_dates=["date"])
    return pd.Series(f[["date", "country"]].merge(d[["date", "country", col]], how="left",
                                                  on=["date", "country"])[col].values, index=f.index)


def strategy_book(f):
    oos = f["date"] >= "2000-01-31"
    g = f.copy()
    g["combo"] = (g["macro"] + g["z_carry"] + g["z_trend"]) / 3
    g["one"] = 1.0
    book = {
        "Macro momentum": positions_from_signal(g, "macro").where(oos),
        "Carry": positions_from_signal(g, "z_carry").where(oos),
        "Trend": positions_from_signal(g, "z_trend").where(oos),
        "Macro+carry+trend": positions_from_signal(g, "combo").where(oos),
        "Always long": g["one"].where(oos),
    }
    try:
        book["Ridge + macro"] = forecast_positions(f, merge_preds(f, RESULTS / "layer1_predictions.csv", "Ridge + macro"))
        book["MLP"] = forecast_positions(f, merge_preds(f, RESULTS / "layer2_predictions.csv", "MLP signals"))
        book["LSTM"] = forecast_positions(f, merge_preds(f, RESULTS / "layer2_predictions.csv", "LSTM raw sequences L=12"))
    except (FileNotFoundError, KeyError):
        pass
    try:
        sm = pd.read_csv(RESULTS / "layer3_rl_summary.csv")
        pos = pd.read_csv(RESULTS / "layer3_positions.csv", parse_dates=["date"])
        lab = sm.loc[sm["overall_rl_choice"], "label"].iloc[0]
        book["RL (validation-selected)"] = merge_preds(f, RESULTS / "layer3_positions.csv", lab)
        book["RL: tabular Q + mirror"] = merge_preds(f, RESULTS / "layer3_positions.csv", "Q: 18 states + mirror")
    except (FileNotFoundError, KeyError):
        pass
    return book


# ======================================================================
# 1. PCA curve factors in the Ridge forecast
# ======================================================================
def pca_ridge(f):
    pca_feats = ["z_carry", "z_trend", "z_pc1", "z_pc2", "z_pc3", "macro", "macro3", "z_g12", "z_pi12"]
    preds = {"Ridge + macro (level/slope proxies)": walk_forward(f, ridge_fp, WITH_MACRO),
             "Ridge + macro (PCA level/slope/curvature)": walk_forward(f, ridge_fp, pca_feats),
             "Ridge PCA curve only (no macro)": walk_forward(f, ridge_fp, ["z_carry", "z_trend", "z_pc1", "z_pc2", "z_pc3"])}
    return evaluate_predictions(f, preds)


# ======================================================================
# 2. complexity sweep (Lecture 13): random ReLU features, ridgeless vs ridge
# ======================================================================
def _ridge_solve(Z, y, lam):
    n, P = Z.shape
    if P <= n:
        return np.linalg.solve(Z.T @ Z + lam * np.eye(P), Z.T @ y)
    return Z.T @ np.linalg.solve(Z @ Z.T + lam * np.eye(n), y)


def random_feature_fp(c, ridge=False, seeds=2, lam_grid=(0.1, 1, 10, 100, 1000)):
    """Random ReLU features (Lecture 13 style). Inputs are winsorised at +-3 (z-scores reach 9
    in 2020). ridge=False: minimum-norm least squares (ridgeless). ridge=True: penalty
    lam * n chosen on the last 20% of the training window (time-ordered)."""
    def fp(Xtr, ytr, Xte):
        Xtr, Xte = np.clip(Xtr, -3, 3), np.clip(Xte, -3, 3)
        out = []
        n, p = Xtr.shape
        P = max(2, int(round(c * n)))
        yc = ytr - ytr.mean()
        for s in range(seeds):
            rng = np.random.default_rng(s)
            W = rng.normal(size=(p, P)) / np.sqrt(p)
            b = rng.uniform(-1, 1, size=P)
            Ztr, Zte = np.maximum(Xtr @ W + b, 0), np.maximum(Xte @ W + b, 0)
            sc = Ztr.std(axis=0) + 1e-8
            Ztr, Zte = Ztr / sc, Zte / sc
            if not ridge:
                beta = np.linalg.lstsq(Ztr, yc, rcond=None)[0]
            else:
                k = int(0.8 * n)
                best = min(lam_grid, key=lambda L: np.mean(
                    (Ztr[k:] @ _ridge_solve(Ztr[:k], yc[:k], L * k) - yc[k:]) ** 2))
                beta = _ridge_solve(Ztr, yc, best * n)
            out.append(ytr.mean() + Zte @ beta)
        return np.mean(out, axis=0)
    return fp


def complexity_sweep(f, grid=(0.1, 0.25, 0.5, 0.9, 1.0, 1.1, 2, 5, 10)):
    feats = ["z_carry", "z_trend", "z_slope", "z_level", "macro", "macro3", "z_g12", "z_pi12"]
    preds = {}
    for c in grid:
        for name, ridge in [("ridgeless", False), ("ridge", True)]:
            key = f"{name} c={c}"
            print("  complexity", key)
            preds[key] = walk_forward(f, random_feature_fp(c, ridge), feats, refit_months=24)
    r2, perf_tab = evaluate_predictions(f, preds)
    perf_tab.to_csv(RESULTS / "ext_complexity_strategies.csv", index=False)
    rows = []
    for key in preds:
        name, c = key.split(" c=")
        r = r2[(r2["model"] == key)].set_index("period")["R2_oos_%"]
        pt = perf_tab[perf_tab["label"].str.startswith(key + " |")].set_index("label")["sharpe"]
        rows.append({"estimator": name, "c=P/N": float(c),
                     "R2_oos_2000_14_%": r.get("2000-2014"), "R2_oos_test_%": r.get("test 2015+"),
                     "sharpe_full": pt.get(f"{key} | full"), "sharpe_test": pt.get(f"{key} | test 2015+")})
    return pd.DataFrame(rows)


# ======================================================================
# 3. regimes, 4. costs
# ======================================================================
def regime_table(f, book):
    g = f.copy()
    g["infl_regime"] = np.where(g["pi_yoy"] > 3, "inflation > 3%", "inflation <= 3%")
    drf = g.groupby("country")["rf"].diff(12)
    g["policy_regime"] = np.where(drf > 0.0025, "hiking", np.where(drf < -0.0025, "cutting", "on hold"))
    # k-means on the (ex-post, full-sample standardised) macro state: descriptive only
    X = g[["g_yoy", "pi_yoy"]].copy()
    ok = X.notna().all(axis=1)
    Xs = (X[ok] - X[ok].mean()) / X[ok].std()
    km = KMeans(n_clusters=3, n_init=20, random_state=0).fit(Xs)
    centers = pd.DataFrame(km.cluster_centers_ * X[ok].std().values + X[ok].mean().values,
                           columns=["g_yoy", "pi_yoy"])
    names = {}
    for k, r in centers.iterrows():
        names[k] = ("high inflation" if r["pi_yoy"] == centers["pi_yoy"].max()
                    else "recession/low growth" if r["g_yoy"] == centers["g_yoy"].min() else "normal")
    g.loc[ok, "kmeans_regime"] = [names[k] for k in km.labels_]
    rows = []
    for name, pos in book.items():
        d = strategy_returns(g, pos)
        d = d[d["pos"].notna() & d["rx_next"].notna()]
        for reg in ["infl_regime", "policy_regime", "kmeans_regime"]:
            for lev, h in d.groupby(reg):
                s = h["net"]
                rows.append({"strategy": name, "regime_type": reg, "regime": lev, "obs": len(s),
                             "ann_ret_%": 1200 * s.mean(),
                             "sharpe": s.mean() / s.std() * np.sqrt(12) if s.std() > 0 else np.nan,
                             "t_HAC": hac_tstat(s.reset_index(drop=True))})
    return pd.DataFrame(rows), centers.assign(label=[names[k] for k in centers.index])


def cost_table(f, book):
    rows = []
    for name, pos in book.items():
        for c in [0, 2, 5, 10]:
            port = portfolio(strategy_returns(f, pos, cost_bp=c))
            s = port["net"]
            rows.append({"strategy": name, "cost_bp": c,
                         "sharpe_full": perf(s).get("sharpe"),
                         "sharpe_test": perf(s[s.index >= TEST_START]).get("sharpe"),
                         "turnover": port["dnot"].mean()})
    return pd.DataFrame(rows)


# ======================================================================
# 5. multiple testing (Lecture 2)
# ======================================================================
def multiple_testing():
    files = ["layer1_signal_strategies.csv", "layer1_forecast_strategies.csv",
             "layer2_strategies.csv", "layer3_rl_performance.csv", "ext_pca_strategies.csv",
             "ext_complexity_strategies.csv", "ext_sign_restriction_strategies.csv"]
    tabs = []
    for fn in files:
        p = RESULTS / fn
        if p.exists():
            t = pd.read_csv(p)
            tabs.append(t[t["label"].str.contains(r"\| test 2015\+")].assign(source=fn))
    t = pd.concat(tabs)
    n = t["label"].str.replace(r" \| test 2015\+", "", regex=True).nunique()
    from scipy.stats import norm
    bar = norm.ppf(1 - 0.05 / n)   # one-sided Bonferroni at 5%
    t = t.sort_values("t_HAC", ascending=False)
    return pd.DataFrame([{"variants_tested": n, "bonferroni_t_bar_5pct": bar,
                          "best_variant": t["label"].iloc[0], "best_t_HAC": t["t_HAC"].iloc[0],
                          "n_above_bar": int((t["t_HAC"] > bar).sum()),
                          "n_above_1.65": int((t["t_HAC"] > 1.65).sum())}]), t


# ======================================================================
# 6. Germany/UK: pseudo-real-time vs ALFRED vintages (2013-2024 overlap)
# ======================================================================
def vintage_check(f):
    rows = []
    pairs = {("DE", "g"): "DEUPROINDMISMEI", ("UK", "g"): "GBRPROINDMISMEI",
             ("DE", "pi"): "DEUCPIALLMINMEI", ("UK", "pi"): "GBRCPIALLMINMEI"}
    for (c, var), s in pairs.items():
        if not (RAW / f"alfred_{s}.csv").exists():
            continue
        vint = momentum_from_vintages(s)[12]
        lag = PUB_LAG["IP"] if var == "g" else PUB_LAG["CPI"]
        pseudo_same_source = momentum_from_series(read_fred(s), lag)[12]
        ours = f.loc[f["country"] == c].set_index("date")[f"{var}_mom12"]
        revised = f.loc[f["country"] == c].set_index("date")[f"{var}_mom12_final"]
        d = pd.concat({"vintage": vint, "pseudo_same_source": pseudo_same_source, "ours": ours,
                       "revised": revised}, axis=1).dropna()
        d = d[(d.index >= "2013-06-30") & (d.index <= "2024-03-31")]
        rows.append({"country": c, "signal": "growth" if var == "g" else "inflation",
                     "months": len(d),
                     "corr(vintage, pseudo same source)": d["vintage"].corr(d["pseudo_same_source"]),
                     "corr(vintage, our signal)": d["vintage"].corr(d["ours"]),
                     "corr(vintage, revised lagged data)": d["vintage"].corr(d["revised"]),
                     "sign agreement (vintage vs ours)": (np.sign(d["vintage"]) == np.sign(d["ours"])).mean(),
                     "mean abs diff (pp)": (d["vintage"] - d["ours"]).abs().mean()})
    return pd.DataFrame(rows)


def hybrid_realtime_check():
    """Re-score the macro signal with true ALFRED vintages for DE/UK wherever they exist
    (mid-2013 to early 2024/25) instead of lagged revised data."""
    from .evaluation import load_features as lf
    base = lf()
    hyb = base.copy()
    pairs = {("DE", "g_mom12"): "DEUPROINDMISMEI", ("UK", "g_mom12"): "GBRPROINDMISMEI",
             ("DE", "pi_mom12"): "DEUCPIALLMINMEI", ("UK", "pi_mom12"): "GBRCPIALLMINMEI"}
    def variant(kind):
        raw = pd.read_csv(RESULTS.parent / "data" / "processed" / "panel.csv", parse_dates=["date"])
        for (c, col), s in pairs.items():
            vint = momentum_from_vintages(s)[12]
            if kind == "same_source_revised":
                # same OECD series, today's revised values, at the vintages' own 3-month lag,
                # only in the months where a vintage exists: isolates pure revision effects
                rev = momentum_from_series(read_fred(s), 3)[12]
                vals = rev.reindex(vint.index)
            else:
                vals = vint
            m = raw["country"] == c
            mapped = raw.loc[m, "date"].map(vals)
            raw.loc[m, col] = mapped.where(mapped.notna(), raw.loc[m, col])
        tmp = RESULTS / f"_panel_{kind}.csv"
        raw.to_csv(tmp, index=False)
        out = lf(path=tmp)
        tmp.unlink()
        return out

    hyb, same = variant("vintage"), variant("same_source_revised")
    rows = []
    for label, f in [("baseline (lagged revised DE/UK, Eurostat/ONS)", base),
                     ("same OECD source, revised, 3m lag", same),
                     ("same OECD source, real-time vintages", hyb)]:
        for scope, ff in [("all countries", f), ("DE+UK only", f[f["country"] != "US"])]:
            port = portfolio(strategy_returns(ff, positions_from_signal(ff, "macro").where(ff["date"] >= "2000-01-31")))
            s_ = port["net"]
            for per, msk in [("2013-07..2024-03", (s_.index >= "2013-07-31") & (s_.index <= "2024-03-31")),
                             ("test 2015+", s_.index >= TEST_START),
                             ("2021-24", (s_.index >= REGIME_START) & (s_.index <= REGIME_END))]:
                pf = perf(s_[msk])
                rows.append({"signal": label, "scope": scope, "period": per,
                             "sharpe": pf.get("sharpe"), "ann_ret_%": pf.get("ann_ret_%")})
    return pd.DataFrame(rows)


def main():
    pd.set_option("display.width", 170, "display.max_columns", 20)
    import sys
    f = load_features()
    if "--only-complexity" not in sys.argv:
        print("1. PCA curve factors")
        r2, pt = pca_ridge(f)
        r2.to_csv(RESULTS / "ext_pca_r2.csv", index=False)
        pt.to_csv(RESULTS / "ext_pca_strategies.csv", index=False)
        print(r2.pivot(index="model", columns="period", values="R2_oos_%").round(2))

    import sys
    if "--skip-complexity" not in sys.argv:
        print("2. complexity sweep")
        cx = complexity_sweep(f)
        cx.to_csv(RESULTS / "ext_complexity.csv", index=False)
        print(cx.round(3).to_string(index=False))
        if "--only-complexity" in sys.argv:
            return

    book = strategy_book(f)
    print("3. regimes")
    reg, centers = regime_table(f, book)
    reg.to_csv(RESULTS / "ext_regimes.csv", index=False)
    centers.to_csv(RESULTS / "ext_kmeans_centers.csv", index=False)
    print(reg.pivot_table(index="strategy", columns="regime", values="sharpe").round(2))

    print("4. costs")
    ct = cost_table(f, book)
    ct.to_csv(RESULTS / "ext_costs.csv", index=False)
    print(ct.pivot(index="strategy", columns="cost_bp", values="sharpe_test").round(2))

    print("6. DE/UK vintage check")
    vc = vintage_check(f)
    vc.to_csv(RESULTS / "ext_vintage_check.csv", index=False)
    print(vc.round(3).to_string(index=False))


    print("5. multiple testing")
    mt, ranked = multiple_testing()
    mt.to_csv(RESULTS / "ext_multiple_testing.csv", index=False)
    ranked.to_csv(RESULTS / "ext_all_variants_test_ranked.csv", index=False)
    print(mt.round(3).to_string(index=False))


if __name__ == "__main__":
    main()
