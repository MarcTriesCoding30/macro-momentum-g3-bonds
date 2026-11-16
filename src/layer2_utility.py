"""Layer 2 extension: a network trained on portfolio performance instead of forecast error.

Run:  python -m src.layer2_utility    (after layer2_deep)  ->  updates results/layer2_*.csv

Lecture 13 warns that lower prediction MSE need not mean a higher Sharpe ratio, and our MLP
confirms it (best R^2, test Sharpe ~0). 'Decision-focused' learning trains the network to output
a position directly and maximises the in-sample Sharpe ratio of the resulting returns:
    position_i = tanh(f_theta(x_i)),   loss = - mean(position * y) / std(position * y)
Same inputs, architecture, walk-forward refits, early stopping and 5-seed ensemble as the MLP;
early stopping uses the Sharpe ratio on the last 20% of the training window.
The output is a position, so it is traded as it is (rescaled only), not passed through the
forecast-to-position rule. Three versions: plain; with mirrored training data; and mirrored
without the two yield-curve inputs (level, slope), because a persistent input that sat far
from zero for the whole training period lets the network recognise the regime and defeats
the mirroring.
"""
import numpy as np
import pandas as pd
import torch
from torch import nn

from .config import RESULTS, TEST_START, REGIME_START, REGIME_END
from .evaluation import (load_features, evaluate_predictions, strategy_returns, portfolio, period_table)
from .layer2_deep import MLP_FEATURES, walk_forward_arrays

torch.set_num_threads(4)


def train_utility_net(Xtr, ytr, seed, epochs=400, lr=1e-3, wd=1e-3, patience=40):
    torch.manual_seed(seed)
    k = int(len(Xtr) * 0.8)
    Xt, yt = torch.tensor(Xtr[:k], dtype=torch.float32), torch.tensor(ytr[:k], dtype=torch.float32)
    Xv, yv = torch.tensor(Xtr[k:], dtype=torch.float32), torch.tensor(ytr[k:], dtype=torch.float32)
    net = nn.Sequential(nn.Linear(Xtr.shape[1], 16), nn.ReLU(), nn.Dropout(0.1), nn.Linear(16, 8), nn.ReLU(),
                        nn.Linear(8, 1))
    opt = torch.optim.Adam(net.parameters(), lr=lr, weight_decay=wd)

    def sharpe(model, X, y):
        r = torch.tanh(model(X).squeeze(-1)) * y
        return r.mean() / (r.std() + 1e-6)

    best, state, wait = -np.inf, None, 0
    for _ in range(epochs):
        net.train()
        opt.zero_grad()
        (-sharpe(net, Xt, yt)).backward()        # full-batch Sharpe ratio loss
        opt.step()
        net.eval()
        with torch.no_grad():
            v = sharpe(net, Xv, yv).item()
        if v > best + 1e-5:
            best, state, wait = v, {a: b.clone() for a, b in net.state_dict().items()}, 0
        else:
            wait += 1
            if wait >= patience:
                break
    net.load_state_dict(state)
    return net


N_SIGNALS = 8   # first 8 MLP inputs are signals; the last 3 are country indicators (not flipped)
CURVE_INPUTS = ["z_slope", "z_level"]   # persistent yield-curve state: reveals the regime
SHARPE_NETS = ["MLP trained on Sharpe ratio", "MLP trained on Sharpe ratio + mirror",
               "MLP trained on Sharpe ratio + mirror, no curve inputs"]


def fit_predict(Xtr, ytr, Xte, seeds=5, mirror=False, cols=None):
    """cols: indices of the inputs to use (default all). Signals are the indices below N_SIGNALS."""
    out = []
    cols = list(range(Xtr.shape[2])) if cols is None else cols
    sig = [j for j, c in enumerate(cols) if c < N_SIGNALS]
    X2, y2, Xt = Xtr[:, 0][:, cols], ytr, Xte[:, 0][:, cols]
    if mirror:   # same economic prior as the RL fix: the drift itself must not be learnable
        Xm = X2.copy()
        Xm[:, sig] *= -1
        # interleave original and mirrored rows so the time-ordered validation split sees both
        X2 = np.stack([X2, Xm], axis=1).reshape(-1, X2.shape[1])
        y2 = np.stack([ytr, -ytr], axis=1).reshape(-1)
    for s in range(seeds):
        net = train_utility_net(X2, y2, seed=s)
        net.eval()
        with torch.no_grad():
            out.append(torch.tanh(net(torch.tensor(Xt, dtype=torch.float32)).squeeze(-1)).numpy())
    return np.mean(out, axis=0)


def main():
    pd.set_option("display.width", 160)
    f = load_features()
    Xm = f[MLP_FEATURES].values.astype(np.float32)[:, None, :]
    no_curve = [j for j, c in enumerate(MLP_FEATURES) if c not in CURVE_INPUTS]
    path = RESULTS / "layer2_predictions.csv"
    l2 = pd.read_csv(path, parse_dates=["date"])
    l2 = l2.drop(columns=[c for c in l2.columns if c.startswith("MLP trained on Sharpe")])
    for key, kw in zip(SHARPE_NETS, [dict(), dict(mirror=True), dict(mirror=True, cols=no_curve)]):
        print(key)
        l2[key] = walk_forward_arrays(f, Xm, lambda a, b, c: fit_predict(a, b, c, **kw)).values
    l2.to_csv(path, index=False)
    l1 = pd.read_csv(RESULTS / "layer1_predictions.csv", parse_dates=["date"])
    preds = {k: pd.Series(l2[k].values, index=f.index) for k in
             ["MLP signals", "LSTM raw sequences L=12"] + SHARPE_NETS}
    for k in ["Ridge + macro", "Ridge carry+trend+curve"]:
        preds[k] = pd.Series(f[["date", "country"]].merge(l1, on=["date", "country"], how="left")[k].values, index=f.index)
    r2, perf = evaluate_predictions(f, preds, direct=SHARPE_NETS)
    r2.to_csv(RESULTS / "layer2_r2_oos.csv", index=False)
    perf.to_csv(RESULTS / "layer2_strategies.csv", index=False)

    # diagnostics: (1) what the networks actually do: share of months long, by period;
    # (2) the forecasting MLP traded on the LEVEL of its forecast instead of the deviation
    rows = []
    per = {"2000-2014": f["date"] < TEST_START, "test 2015+": f["date"] >= TEST_START,
           "2021-24": (f["date"] >= REGIME_START) & (f["date"] <= REGIME_END)}
    for k in SHARPE_NETS:
        for lab, m in per.items():
            p = preds[k][m].dropna()
            rows.append({"model": k, "period": lab, "share_long": (p > 0).mean(),
                         "net_long_bias": p.mean() / p.abs().mean()})
    pd.DataFrame(rows).to_csv(RESULTS / "layer2_sharpe_net_positions.csv", index=False)
    g = f.assign(pred=preds["MLP signals"])
    sd = g.groupby("country")["pred"].transform(lambda s: s.expanding(24).std())
    lvl = period_table(portfolio(strategy_returns(f, (g["pred"] / sd).clip(-1, 1))), "MLP forecast level (not de-meaned)")
    pd.DataFrame(lvl).to_csv(RESULTS / "layer2_level_diagnostic.csv", index=False)

    cols = ["label", "months", "ann_ret_%", "ann_vol_%", "sharpe", "t_HAC", "max_dd_%"]
    print(perf[perf["label"].str.startswith("MLP")][cols].round(2).to_string(index=False))
    print(pd.DataFrame(rows).round(2).to_string(index=False))
    print(pd.DataFrame(lvl)[cols].round(2).to_string(index=False))


if __name__ == "__main__":
    main()
