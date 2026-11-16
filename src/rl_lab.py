"""Synthetic-data laboratory for the RL agents (in the spirit of Dou, Goldstein and Ji's simulation
experiments, Lectures 17-18, and the synthetic-data discussion of Lectures 14 and 16).

Run:  python -m src.rl_lab      ->  results/lab_learnability.csv, results/lab_drift.csv

Question: if a bond market had a genuine, known signal, could our agents learn to trade it from
30 years of monthly data? We simulate markets that look like ours and vary two things:
  - the true strength of the signal (annual Sharpe of the ideal position: 0.2, 0.4, 0.8)
  - the amount of training data (25 to 750 asset-years; our real data are about 75 asset-years
    of training per refit on average: 3 countries x ~25 years)

Data-generating process (calibrated to our panel)
  z(t)   = 0.95 z(t-1) + sqrt(1 - 0.95^2) e(t)        signal persistence matches the combined
                                                      macro+carry+trend score (AR(1) ~ 0.95)
  y(t+1) = mu + b z(t) + u(t+1),  u ~ N(0,1)          volatility-scaled bond return
  b is set so that the ideal position clip(z, -1, 1) has the target annual Sharpe ratio.
Agents are trained on the training sample and evaluated on a separate 300-year test sample from
the same DGP, so evaluation noise is negligible and differences reflect what was learned.

Second experiment (drift shift): training data contain the 1990-2014 bond drift (mu = +0.18),
the test data do not (mu = -0.10). Does mirror augmentation protect the agent?
"""
import warnings

import numpy as np
import pandas as pd

from .config import RESULTS, COST_BP
from .evaluation import TARGET_VOL
from .layer3_rl import (q_learning_full_info, plan, dqn_single, ACTIONS, NA, Q20)

warnings.filterwarnings("ignore")
VOL = 0.025          # monthly return volatility (vol-scaled units are multiplied by this)
PHI = 0.95
TEST_YEARS = 300


def simulate(years, b, mu, seed):
    rng = np.random.default_rng(seed)
    n = 12 * years + 1
    z = np.empty(n)
    z[0] = rng.normal()
    e = rng.normal(size=n)
    for t in range(1, n):
        z[t] = PHI * z[t - 1] + np.sqrt(1 - PHI ** 2) * e[t]
    y = mu + b * z[:-1] + rng.normal(size=n - 1)      # y[t] is the return from t to t+1
    return z[:-1], y


def to_frame(z, y, n_paths=1):
    """Shape a simulated history like the real panel so the Layer 3 agents run unchanged."""
    L = len(z) // n_paths
    rows = []
    for k in range(n_paths):
        sl = slice(k * L, (k + 1) * L)
        rows.append(pd.DataFrame({"country": f"p{k}", "date": pd.date_range("1900-01-31", periods=L, freq="ME"),
                                  "z": z[sl], "rx_next": VOL * y[sl], "vol": VOL}))
    df = pd.concat(rows, ignore_index=True)
    df["m5"] = np.digitize(df["z"], Q20)
    df["ok"] = True
    return df


def net_sharpe(positions, y):
    n = positions * TARGET_VOL / VOL
    ret = n * VOL * y - COST_BP / 1e4 * np.abs(np.diff(np.r_[0.0, n]))
    return ret.mean() / ret.std() * np.sqrt(12)


def run_policy(policy, z):
    p, out = 2, np.empty(len(z))
    for t, zt in enumerate(z):
        p = policy(zt, p)
        out[t] = ACTIONS[p]
    return out


def calibrate_b(target_sr):
    z, _ = simulate(2000, 0.0, 0.0, seed=12345)
    p = np.clip(z, -1, 1)
    # monthly SR of the ideal position ~ b * E[p z] / sqrt(E[p^2]) (noise-dominated returns)
    return target_sr / np.sqrt(12) * np.sqrt(np.mean(p ** 2)) / np.mean(p * z)


def agents(train, mirror=True, with_dqn=True, seed=0):
    out = {}
    Q = q_learning_full_info(train, design="m5", mirror=mirror, epochs=60)
    out["Tabular Q-learning"] = lambda z, p: int(np.argmax(Q[int(np.digitize(z, Q20)), p]))
    Qp = plan(train, design="m5", mirror=mirror)
    out["Planner (value iteration)"] = lambda z, p: int(np.argmax(Qp[int(np.digitize(z, Q20)), p]))
    # 'econometrician' benchmark: OLS of y on z, position proportional to the forecast
    zz, yy = train["z"].values, train["rx_next"].values / VOL
    if mirror:
        zz, yy = np.r_[zz, -zz], np.r_[yy, -yy]
    X = np.c_[np.ones_like(zz), zz]
    a, bhat = np.linalg.lstsq(X, yy, rcond=None)[0]
    sd = np.std(a + bhat * zz) or 1.0
    out["Linear forecast rule (OLS)"] = lambda z, p: int(np.argmin(np.abs(ACTIONS - np.clip((a + bhat * z) / sd, -1, 1))))
    if with_dqn:
        q = dqn_single(train, mirror=mirror, feats=["z"], iters=20, epochs=10, seed=seed)
        out["Deep Q-network"] = lambda z, p: int(np.argmax(q(np.array([z]), p)))
    return out


def learnability(grid_sr=(0.2, 0.4, 0.8), grid_years=(25, 75, 250, 750), seeds=4, dqn_years=(25, 75, 250)):
    rows = []
    zt, _ = simulate(TEST_YEARS, 0.0, 0.0, seed=999)
    for sr in grid_sr:
        b = calibrate_b(sr)
        _, ut = simulate(TEST_YEARS, 0.0, 0.0, seed=999)
        y_test = b * zt + (ut - 0.0)      # same z path, independent noise
        oracle = net_sharpe(np.clip(zt, -1, 1), y_test)
        for years in grid_years:
            for s in range(seeds):
                z, y = simulate(years, b, 0.0, seed=1000 * s + years)
                train = to_frame(z, y, n_paths=max(1, years // 25))
                use_dqn = years in dqn_years and s < 2
                for name, pol in agents(train, mirror=True, with_dqn=use_dqn, seed=s).items():
                    rows.append({"true Sharpe": sr, "training asset-years": years, "seed": s, "agent": name,
                                 "test Sharpe": net_sharpe(run_policy(pol, zt), y_test), "oracle Sharpe": oracle})
                print(f"  SR {sr} years {years} seed {s} done")
    df = pd.DataFrame(rows)
    df["share of oracle"] = df["test Sharpe"] / df["oracle Sharpe"]
    return df


def drift_shift(seeds=4, years=75):
    b = calibrate_b(0.4)
    zt, ut = simulate(TEST_YEARS, 0.0, 0.0, seed=777)
    y_test = -0.10 + b * zt + ut
    oracle = net_sharpe(np.clip(zt, -1, 1), y_test)
    rows = []
    for s in range(seeds):
        z, y = simulate(years, b, 0.18, seed=50 + s)
        train = to_frame(z, y, n_paths=3)
        for mirror in [False, True]:
            for name, pol in agents(train, mirror=mirror, with_dqn=(s < 2), seed=s).items():
                pos = run_policy(pol, zt)
                rows.append({"agent": name, "mirror augmentation": mirror, "seed": s,
                             "average position": pos.mean(), "test Sharpe": net_sharpe(pos, y_test),
                             "oracle Sharpe": oracle})
    return pd.DataFrame(rows)


def main():
    pd.set_option("display.width", 200)
    print("learnability grid")
    lab = learnability()
    lab.to_csv(RESULTS / "lab_learnability.csv", index=False)
    print(lab.groupby(["true Sharpe", "training asset-years", "agent"])["test Sharpe"].mean().unstack().round(2))
    print("drift shift")
    dr = drift_shift()
    dr.to_csv(RESULTS / "lab_drift.csv", index=False)
    print(dr.groupby(["agent", "mirror augmentation"])[["average position", "test Sharpe"]].mean().round(2))


if __name__ == "__main__":
    main()
