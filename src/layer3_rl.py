"""Layer 3: cost-aware reinforcement learning for G3 bond positions.

Run:  python -m src.layer3_rl          ->  results/layer3_*.csv

MDP (proposal Section 6, Lecture 16)
  market state  m   discretised signals (two designs, below)
  full state    s = (m, current position)
  action        a = target position in {-1, -0.5, 0, 0.5, 1}
  reward        r = notional * rx_next - cost * |d notional| - lam * (a * TARGET_VOL)^2
The current position is part of the state and trading is costly, so actions change future
states: a sequential problem, not a bandit (Lecture 16, slide 36).

Diagnosis of the first version (see results/layer3_diagnosis.csv)
  In the training data (Nov 1995-2014) the average vol-scaled bond return was +0.18 per
  month. The tabular agent learned that almost every state is 'long' (a property of the
  sample: the planner, which never explores, is the most long) and failed when the drift
  reversed after 2021.
  State-level mean returns in training were uncorrelated with the test period (18 states,
  7-114 observations each).

Fixes tested (each a switch; the configuration is chosen on 2000-2014 only)
  mirror   add a sign-flipped copy of history (signals and returns negated): the agent
           must learn from the signals, not from the 30-year drift
  combo5   compact market state: quintile of the combined macro+carry+trend score
           (5 states instead of 18, so far more data per state)
  lam      risk penalty
  window   rolling 10-year training window instead of an expanding one
  alpha    visit-count learning rate alpha = 1/(1+n(s,a))^0.6 (always on in v2)

Agents
  Q-learning     model-free, tabular (Lecture 16)
  Planning       model-based: estimated transition matrix + expected returns, value iteration
                 (Lectures 16 and 18)
  DQN            neural Q-function on continuous signals with replay, target network and
                 fitted-Q iterations (syllabus; Mnih et al. 2015); each iteration is stopped
                 early on the most recent 20% of the training window
All are refitted every January on data dated <= previous month and trade greedily.
"""
import warnings

import numpy as np
import pandas as pd

from .config import RESULTS, COST_BP, TEST_START
from .evaluation import (load_features, strategy_returns, portfolio, period_table,
                         positions_from_signal, TARGET_VOL, expanding_z, perf)

warnings.filterwarnings("ignore", message=".*encountered in matmul")

ACTIONS = np.array([-1.0, -0.5, 0.0, 0.5, 1.0])
NA = len(ACTIONS)
T33 = 0.4307                       # N(0,1) terciles
Q20 = [-0.8416, -0.2533, 0.2533, 0.8416]   # N(0,1) quintiles


# ======================================================================
# states
# ======================================================================
def add_states(f):
    f = f.copy()
    tern = lambda z: np.where(z < -T33, 0, np.where(z > T33, 2, 1))
    f["s_macro"] = tern(f["macro"].fillna(0))
    f["s_trend"] = (f["z_trend"].fillna(0) > 0).astype(int)
    f["s_carry"] = tern(f["z_carry"].fillna(0))
    f["m18"] = f["s_macro"] * 6 + f["s_trend"] * 3 + f["s_carry"]
    f["combo"] = (f["macro"] + f["z_carry"] + f["z_trend"]) / 3
    f["z_combo"] = f.groupby("country")["combo"].transform(lambda s: expanding_z(s, 36))
    f["m5"] = np.digitize(f["z_combo"].fillna(0), Q20)
    f["ok"] = f[["macro", "z_trend", "z_carry", "vol", "z_combo"]].notna().all(axis=1)
    return f


def mirror_state(m, design):
    if design == "m5":
        return 4 - m
    macro, rest = m // 6, m % 6
    trend, carry = rest // 3, rest % 3
    return (2 - macro) * 6 + (1 - trend) * 3 + (2 - carry)


N_STATES = {"m18": 18, "m5": 5}


def episodes(train, design, mirror=False):
    """One episode per country (time order): arrays (m, rx_next, vol). With mirror=True a
    sign-flipped copy of every episode is added."""
    out = []
    for _, g in train.groupby("country"):
        g = g[g["ok"] & g["rx_next"].notna()].sort_values("date")
        if len(g) > 24:
            m, rx, vol = g[design].values.astype(int), g["rx_next"].values, g["vol"].values
            out.append((m, rx, vol))
            if mirror:
                out.append((mirror_state(m, design), -rx, vol))
    return out


def reward(a_prev, a, rx_next, vol, cost_bp=COST_BP, lam=0.0):
    """Reward in % per month, consistent with evaluation.strategy_returns."""
    n_prev, n = ACTIONS[a_prev] * TARGET_VOL / vol, ACTIONS[a] * TARGET_VOL / vol
    r = n * rx_next - cost_bp / 1e4 * abs(n - n_prev) - lam * (ACTIONS[a] * TARGET_VOL) ** 2
    return 100 * r


# ======================================================================
# agent 1: model-free tabular Q-learning (Lecture 16, slide 36)
# ======================================================================
def q_learning_full_info(train, design="m18", mirror=True, lam=0.0, epochs=100, gamma=0.95,
                         cost_bp=COST_BP, **_):
    """Full-information Q-learning: the reward of EVERY action from EVERY current position is
    computable from the data (positions do not move prices), so each historical step updates
    all 5 x 5 (position, action) pairs at once. No exploration noise is needed; the learning
    rate decays with visit counts."""
    eps_data = episodes(train, design, mirror)
    NM = N_STATES[design]
    Q, N = np.zeros((NM, NA, NA)), np.zeros(NM)
    A = ACTIONS[None, :]
    Pm = ACTIONS[:, None]
    for _ in range(epochs):
        for m, rx, vol in eps_data:
            for i in range(len(m) - 1):
                n_a, n_p = A * TARGET_VOL / vol[i], Pm * TARGET_VOL / vol[i]
                R = 100 * (n_a * rx[i] - cost_bp / 1e4 * np.abs(n_a - n_p) - lam * (A * TARGET_VOL) ** 2)
                target = R + gamma * Q[m[i + 1]].max(axis=1)[None, :]   # next position = action
                N[m[i]] += 1
                lr = max(0.005, (1 + N[m[i]]) ** -0.6)
                Q[m[i]] = lr * target + (1 - lr) * Q[m[i]]
    return Q


def q_learning(train, design="m18", mirror=False, lam=0.0, epochs=300, gamma=0.95,
               beta=None, decay_mult=1.0, cost_bp=COST_BP, alpha=None, seed=0, **_):
    rng = np.random.default_rng(seed)
    eps_data = episodes(train, design, mirror)
    NM = N_STATES[design]
    n_steps = epochs * sum(len(e[0]) for e in eps_data)
    # base decay: exploration ends near exp(-5) whatever the size of the training window;
    # decay_mult scales that rate (x0.2 = explore 5 times longer), so the multiplier is exact in every refit
    beta = beta if beta is not None else decay_mult * 5.0 / n_steps
    Q = np.zeros((NM, NA, NA))          # Q[m, position_index, action]
    N = np.zeros((NM, NA, NA))
    t = 0
    for _ in range(epochs):
        for k in rng.permutation(len(eps_data)):
            m, rx, vol = eps_data[k]
            p = 2
            for i in range(len(m) - 1):
                eps = np.exp(-beta * t)
                a = rng.integers(NA) if rng.random() < eps else int(np.argmax(Q[m[i], p]))
                r = reward(p, a, rx[i], vol[i], cost_bp, lam)
                N[m[i], p, a] += 1
                lr = alpha if alpha is not None else max(0.01, (1 + N[m[i], p, a]) ** -0.6)
                target = r + gamma * Q[m[i + 1], a].max()
                Q[m[i], p, a] = lr * target + (1 - lr) * Q[m[i], p, a]
                p, t = a, t + 1
    return Q


# ======================================================================
# agent 2: model-based planning by value iteration (Lecture 16, model-based RL)
# ======================================================================
def plan(train, design="m18", mirror=False, lam=0.0, gamma=0.95, cost_bp=COST_BP,
         shrink=24, tol=1e-8, **_):
    NM = N_STATES[design]
    eps_data = episodes(train, design, mirror)
    P = np.full((NM, NM), 0.1)
    s_sum, s_n, vols = np.zeros(NM), np.zeros(NM), []
    for m, rx, vol in eps_data:
        for i in range(len(m) - 1):
            P[m[i], m[i + 1]] += 1
        s_sum += np.bincount(m, weights=rx / vol, minlength=NM)
        s_n += np.bincount(m, minlength=NM)
        vols.append(vol)
    P /= P.sum(axis=1, keepdims=True)
    mu = s_sum / (s_n + shrink)
    v_typ = float(np.median(np.concatenate(vols)))
    R = np.zeros((NM, NA, NA))
    for p in range(NA):
        for a in range(NA):
            R[:, p, a] = 100 * (ACTIONS[a] * TARGET_VOL * mu
                                - cost_bp / 1e4 * abs(ACTIONS[a] - ACTIONS[p]) * TARGET_VOL / v_typ
                                - lam * (ACTIONS[a] * TARGET_VOL) ** 2)
    V = np.zeros((NM, NA))
    for _ in range(10000):
        Q = R + gamma * np.einsum("mn,na->ma", P, V)[:, None, :]
        V_new = Q.max(axis=2)
        if np.abs(V_new - V).max() < tol:
            break
        V = V_new
    return Q


# ======================================================================
# agent 3: DQN-style neural Q-function (fitted Q-iteration with a target network)
# ======================================================================
DQN_FEATS = ["macro", "z_carry", "z_trend", "z_g12", "z_pi12"]


def dqn(train, seeds=1, **kw):
    """Ensemble of `seeds` DQNs; the policy uses the average Q-value (less noise, less churn)."""
    nets = [dqn_single(train, seed=s, **kw) for s in range(seeds)]

    def act(x, p):
        return int(np.argmax(np.mean([q(x, p) for q in nets], axis=0)))
    return act


def dqn_single(train, mirror=True, lam=0.0, gamma=0.95, cost_bp=COST_BP, iters=30, epochs=15,
               seed=0, feats=None, **_):
    feats = feats or DQN_FEATS
    import torch
    from torch import nn
    torch.manual_seed(seed)
    rows = []
    for _, g in train.groupby("country"):
        g = g[g["ok"] & g["rx_next"].notna() & g[feats].notna().all(axis=1)].sort_values("date")
        X = g[feats].values
        held = np.arange(len(X) - 1) >= int(0.8 * (len(X) - 1))    # last 20% of each history
        rows.append((X[:-1], X[1:], g["rx_next"].values[:-1], g["vol"].values[:-1], held))
        if mirror:
            rows.append((-X[:-1], -X[1:], -g["rx_next"].values[:-1], g["vol"].values[:-1], held))
    X0 = np.concatenate([r[0] for r in rows]); X1 = np.concatenate([r[1] for r in rows])
    rx = np.concatenate([r[2] for r in rows]); vol = np.concatenate([r[3] for r in rows])
    held = np.tile(np.concatenate([r[4] for r in rows]), NA)       # validation rows (all positions)
    n = len(X0)
    # replay buffer: every row paired with every possible current position p
    P = np.repeat(np.arange(NA), n)
    S0 = np.hstack([np.tile(X0, (NA, 1)), np.eye(NA)[P]])
    RX, VOL = np.tile(rx, NA), np.tile(vol, NA)
    Xn = np.tile(X1, (NA, 1))
    R = np.stack([100 * (ACTIONS[a] * TARGET_VOL / VOL * RX
                         - cost_bp / 1e4 * np.abs(ACTIONS[a] - ACTIONS[P]) * TARGET_VOL / VOL
                         - lam * (ACTIONS[a] * TARGET_VOL) ** 2) for a in range(NA)], axis=1)
    net = nn.Sequential(nn.Linear(len(feats) + NA, 32), nn.ReLU(),
                        nn.Linear(32, 32), nn.ReLU(), nn.Linear(32, NA))
    opt = torch.optim.Adam(net.parameters(), lr=1e-3, weight_decay=1e-4)
    S0_t, R_t = torch.tensor(S0, dtype=torch.float32), torch.tensor(R, dtype=torch.float32)
    # next state for action a: (signals at t+1, position a)
    Sn_t = [torch.tensor(np.hstack([Xn, np.tile(np.eye(NA)[a], (len(Xn), 1))]), dtype=torch.float32)
            for a in range(NA)]
    tr_idx, va_idx = torch.tensor(np.where(~held)[0]), torch.tensor(np.where(held)[0])
    for _ in range(iters):
        with torch.no_grad():                      # frozen target network
            nxt = torch.stack([net(Sn_t[a]).max(dim=1).values for a in range(NA)], dim=1)
            Y = R_t + gamma * nxt
        # early stopping on the held-out, most recent 20% (as for the Layer 2 networks)
        best, best_state, wait = np.inf, None, 0
        for _ in range(epochs):
            perm = tr_idx[torch.randperm(len(tr_idx))]
            for i in range(0, len(perm), 256):
                idx = perm[i:i + 256]
                opt.zero_grad()
                ((net(S0_t[idx]) - Y[idx]) ** 2).mean().backward()
                opt.step()
            with torch.no_grad():
                v = ((net(S0_t[va_idx]) - Y[va_idx]) ** 2).mean().item()
            if v < best - 1e-6:
                best, best_state, wait = v, {k: t.clone() for k, t in net.state_dict().items()}, 0
            else:
                wait += 1
                if wait >= 3:
                    break
        net.load_state_dict(best_state)
    net.eval()

    def qvals(x, p):
        with torch.no_grad():
            s = torch.tensor(np.hstack([x, np.eye(NA)[p]])[None], dtype=torch.float32)
            return net(s).numpy()[0]
    return qvals


# ======================================================================
# model-based training on synthetic data (Lectures 14 and 16): fit a simple linear-Gaussian
# simulator on the training window and train the agent on many simulated histories
# ======================================================================
def simulate_training_data(train, feats, n_paths=20, months=300, seed=0):
    """Pooled VAR(1) for the signals and a linear return model WITHOUT intercept (the drift is
    not learnable, as with mirror augmentation): y(t+1) = B'x(t) + u, u ~ N(0, s^2).
    Returns a synthetic panel shaped like the real one (one 'country' per path)."""
    rng = np.random.default_rng(seed)
    d = train[train["ok"] & train["rx_next"].notna()].dropna(subset=feats).sort_values(["country", "date"])
    X0, X1, Y = [], [], []
    for _, g in d.groupby("country"):
        x = g[feats].values
        X0.append(x[:-1]); X1.append(x[1:]); Y.append((g["rx_next"] / g["vol"]).values[:-1])
    X0, X1, Y = np.vstack(X0), np.vstack(X1), np.concatenate(Y)
    A0 = np.c_[np.ones(len(X0)), X0]
    Phi = np.linalg.lstsq(A0, X1, rcond=None)[0]                 # VAR(1) with constant
    E = X1 - A0 @ Phi
    L = np.linalg.cholesky(np.cov(E.T) + 1e-9 * np.eye(len(feats)))
    B = np.linalg.lstsq(X0, Y, rcond=None)[0]                     # return model, no intercept
    s_u = np.std(Y - X0 @ B)
    vol = float(d["vol"].median())
    rows = []
    for k in range(n_paths):
        x = X0[rng.integers(len(X0))].copy()
        xs, ys = [], []
        for t in range(months):
            xs.append(x.copy())
            ys.append(x @ B + s_u * rng.normal())
            x = np.r_[1.0, x] @ Phi + L @ rng.normal(size=len(feats))
        df = pd.DataFrame(np.array(xs), columns=feats)
        df["rx_next"] = vol * np.array(ys)
        df["vol"] = vol
        df["country"] = f"sim{k}"
        df["date"] = pd.date_range("1900-01-31", periods=months, freq="ME")
        rows.append(df)
    out = pd.concat(rows, ignore_index=True)
    out["ok"] = True
    return out


# ======================================================================
# walk-forward deployment
# ======================================================================
def deploy(f, agent, design="m18", window=None, first_test="2000-01-31", **kw):
    pos = pd.Series(np.nan, index=f.index)
    for y in sorted({d.year for d in f["date"] if d >= pd.Timestamp(first_test)}):
        start = pd.Timestamp(f"{y}-01-31")
        cutoff = start - pd.offsets.MonthEnd(1)
        train = f[f["date"] <= cutoff]
        if window:
            train = train[train["date"] > cutoff - pd.offsets.MonthEnd(window)]
        if agent in ("q", "qfull"):
            Q = (q_learning if agent == "q" else q_learning_full_info)(train, design=design, **kw)
            policy = lambda row, p: int(np.argmax(Q[int(row[design]), p]))
        elif agent == "qsim":
            sim = simulate_training_data(train, ["z_combo"], n_paths=30, seed=y)
            sim["m5"] = np.digitize(sim["z_combo"], Q20)
            Q = q_learning_full_info(sim, design="m5", mirror=True, epochs=40)
            policy = lambda row, p: int(np.argmax(Q[int(row["m5"]), p]))
        elif agent == "dqnsim":
            sim = simulate_training_data(train, DQN_FEATS, n_paths=20, seed=y)
            act = dqn(sim, mirror=True, iters=20, epochs=10)
            policy = lambda row, p: act(row[DQN_FEATS].values.astype(float), p)
        elif agent == "plan":
            Q = plan(train, design=design, **kw)
            policy = lambda row, p: int(np.argmax(Q[int(row[design]), p]))
        else:
            act = dqn(train, **kw)
            policy = lambda row, p: act(row[DQN_FEATS].values.astype(float), p)
        test = f[(f["date"] >= start) & (f["date"] <= pd.Timestamp(f"{y}-12-31"))]
        for c, g in test.groupby("country"):
            prev = pos[(f["country"] == c) & (f["date"] < start)].dropna()
            p = int(np.argmin(abs(ACTIONS - prev.iloc[-1]))) if len(prev) else 2
            for i, row in g.sort_values("date").iterrows():
                if not row["ok"] or (agent in ("dqn", "dqnsim") and row[DQN_FEATS].isna().any()):
                    continue
                p = policy(row, p)
                pos[i] = ACTIONS[p]
    return pos


def evaluate(f, pos, label):
    port = portfolio(strategy_returns(f, pos))
    s = port["net"]
    val = perf(s[s.index < TEST_START])
    return {"label": label, "val_sharpe_2000_14": val.get("sharpe", np.nan),
            "avg_pos": pos.mean(), "share_long": pos.dropna().gt(0).mean(),   # traded months only
            "turnover": port["dnot"].mean()}, period_table(port, label)


def main():
    pd.set_option("display.width", 170, "display.max_columns", 20)
    f = add_states(load_features())
    oos = f["date"] >= "2000-01-31"

    # --- diagnosis of v1: state means in training vs test
    diag = []
    for per, m in [("train Nov 1995-2014", f["date"] < TEST_START), ("test 2015+", f["date"] >= TEST_START)]:
        g = f[m & f["ok"] & f["rx_next"].notna()]
        diag.append(g.assign(yv=g["rx_next"] / g["vol"]).groupby("m18")["yv"].agg(["mean", "count"])
                    .add_prefix(per + " "))
    pd.concat(diag, axis=1).to_csv(RESULTS / "layer3_diagnosis.csv")

    # --- benchmarks
    rows, summary, positions = [], [], {}
    g = f.copy()
    g["one"] = 1.0
    for name, col in [("Signal combo (macro+carry+trend)", "combo"), ("Always long", "one")]:
        pos = positions_from_signal(g, col).where(oos)
        s, t = evaluate(f, pos, name)
        summary.append(s); rows += t

    # --- variants (selection on 2000-2014 validation Sharpe only)
    variants = [
        ("Q v1: 18 states", "q", dict(design="m18")),
        ("Q: 18 states + mirror", "q", dict(design="m18", mirror=True)),
        ("Q: combo5 + mirror", "q", dict(design="m5", mirror=True)),
        ("Q: combo5 + mirror + risk penalty", "q", dict(design="m5", mirror=True, lam=2.0)),
        ("Q: combo5 + mirror + 10y window", "q", dict(design="m5", mirror=True, window=120)),
        ("Plan v1: 18 states", "plan", dict(design="m18")),
        ("Plan: 18 states + mirror", "plan", dict(design="m18", mirror=True)),
        ("Plan: combo5 + mirror", "plan", dict(design="m5", mirror=True)),
        ("Plan: combo5 + mirror + 10y window", "plan", dict(design="m5", mirror=True, window=120)),
        ("Q full-info: 18 states + mirror", "qfull", dict(design="m18", mirror=True)),
        ("Q full-info: 18 states + mirror, trained at 10bp", "qfull", dict(design="m18", mirror=True, cost_bp=10.0)),
        ("Q full-info: combo5 + mirror", "qfull", dict(design="m5", mirror=True)),
        ("DQN: continuous signals + mirror", "dqn", dict(mirror=True)),
        ("DQN: no mirror", "dqn", dict(mirror=False)),
        ("DQN ensemble x3 + mirror", "dqn", dict(mirror=True, seeds=3)),
        ("DQN ensemble x3 + mirror, trained at 10bp", "dqn", dict(mirror=True, seeds=3, cost_bp=10.0)),
        ("Q full-info trained on simulator (synthetic data)", "qsim", {}),
        ("DQN trained on simulator (synthetic data)", "dqnsim", {}),
    ]
    for label, agent, kw in variants:
        print("running", label)
        pos = deploy(f, agent, **kw)
        positions[label] = pos
        s, t = evaluate(f, pos, label)
        summary.append(s); rows += t

    # --- over-pruning diagnostic (epsilon-greedy agent) and cost sensitivity (chosen agent)
    sm = pd.DataFrame(summary)
    for mult in [0.2, 50]:
        lab = f"Q: 18 states + mirror | exploration decay x{mult}"
        pos = deploy(f, "q", decay_mult=mult, design="m18", mirror=True)
        s, t = evaluate(f, pos, lab)
        summary.append(s); rows += t
    rl = sm[sm["label"].str.match(r"^(Q|Plan|DQN)")]
    best = rl.sort_values("val_sharpe_2000_14", ascending=False)["label"].iloc[0]
    agent, best_kw = next((a, dict(kw)) for l, a, kw in variants if l == best)
    best_kw.pop("cost_bp", None)
    for c in [0.0, 5.0, 10.0]:
        lab = f"{best} | cost {c:g}bp"
        pos = deploy(f, agent, cost_bp=c if "10bp" not in best else max(c, 10.0), **best_kw)
        port = portfolio(strategy_returns(f, pos, cost_bp=c))
        rows += period_table(port, lab)

    tab = pd.DataFrame(rows)
    sm = pd.DataFrame(summary)
    sm["selected_on_validation"] = False
    for prefix in ["Q", "Plan", "DQN"]:
        cand = sm[sm["label"].str.startswith(prefix) & ~sm["label"].str.contains(r"\|")]
        if len(cand):
            sm.loc[cand["val_sharpe_2000_14"].idxmax(), "selected_on_validation"] = True
    rl = sm[sm["label"].str.match(r"^(Q|Plan|DQN)") & ~sm["label"].str.contains(r"\|")]
    sm["overall_rl_choice"] = False
    sm.loc[rl["val_sharpe_2000_14"].idxmax(), "overall_rl_choice"] = True
    tab.to_csv(RESULTS / "layer3_rl_performance.csv", index=False)
    sm.to_csv(RESULTS / "layer3_rl_summary.csv", index=False)
    pd.DataFrame(positions).assign(date=f["date"], country=f["country"]).to_csv(
        RESULTS / "layer3_positions.csv", index=False)

    cols = ["label", "months", "ann_ret_%", "ann_vol_%", "sharpe", "t_HAC", "max_dd_%"]
    print("\n=== Variant summary (selection uses 2000-2014 only) ===")
    print(sm.round(3).to_string(index=False))
    print("\n=== Performance by period (net) ===")
    print(tab[cols].round(2).to_string(index=False))


if __name__ == "__main__":
    main()
