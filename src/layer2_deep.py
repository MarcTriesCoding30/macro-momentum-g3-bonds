"""Layer 2: deep learning forecasts (feedforward network and LSTM).

Run:  python -m src.layer2_deep        ->  results/layer2_*.csv

Models (proposal Section 5)
  MLP   (Lecture 11): hand-built signals + country dummies -> next-month vol-scaled return.
        Two ReLU hidden layers, weight decay, Adam, early stopping on a time-ordered
        validation split, ensemble over random seeds.
  LSTM  (Lecture 12): the raw sequence of the last L months of real-time YoY growth,
        YoY inflation, carry, trend and past returns, with NO hand-built momentum
        changes. Question: does memory recover (or beat) the hand-built signal?
        Lecture 12, slide 9: inflation accelerating 1->2->3% vs declining 5->4->3%.
Both are refitted every January on an expanding window (rows dated <= previous month),
exactly like Layer 1, and compared with the same benchmarks.
"""
import warnings

import numpy as np
import pandas as pd
import torch
from torch import nn

from .config import RESULTS
from .evaluation import load_features, evaluate_predictions

warnings.filterwarnings("ignore", message=".*encountered in matmul")
torch.set_num_threads(4)

MLP_FEATURES = ["z_carry", "z_trend", "z_slope", "z_level", "macro", "macro3", "z_g12", "z_pi12",
                "is_US", "is_DE", "is_UK"]
SEQ_FEATURES = ["z_gyoy", "z_piyoy", "z_carry", "z_trend", "z_rx"]


# ======================================================================
# training utilities
# ======================================================================
def train_net(make_model, Xtr, ytr, seed, epochs=300, lr=1e-3, wd=1e-3, batch=64, patience=25):
    """Mini-batch Adam with early stopping on the last 20% of the training window
    (time-ordered; Lecture 11 slide 39: 'use validation loss to guide stopping')."""
    torch.manual_seed(seed)
    np.random.seed(seed)
    k = int(len(Xtr) * 0.8)
    Xt, yt = torch.tensor(Xtr[:k], dtype=torch.float32), torch.tensor(ytr[:k], dtype=torch.float32)
    Xv, yv = torch.tensor(Xtr[k:], dtype=torch.float32), torch.tensor(ytr[k:], dtype=torch.float32)
    model = make_model()
    opt = torch.optim.Adam(model.parameters(), lr=lr, weight_decay=wd)
    loss_fn = nn.MSELoss()
    best, best_state, wait = np.inf, None, 0
    for _ in range(epochs):
        model.train()
        perm = torch.randperm(len(Xt))
        for i in range(0, len(Xt), batch):
            idx = perm[i:i + batch]
            opt.zero_grad()
            loss_fn(model(Xt[idx]).squeeze(-1), yt[idx]).backward()
            opt.step()
        model.eval()
        with torch.no_grad():
            v = loss_fn(model(Xv).squeeze(-1), yv).item()
        if v < best - 1e-6:
            best, best_state, wait = v, {k_: t.clone() for k_, t in model.state_dict().items()}, 0
        else:
            wait += 1
            if wait >= patience:
                break
    model.load_state_dict(best_state)
    return model


def ensemble_predict(make_model, Xtr, ytr, Xte, seeds=5, **kw):
    preds = []
    for s in range(seeds):
        m = train_net(make_model, Xtr, ytr, seed=s, **kw)
        with torch.no_grad():
            preds.append(m(torch.tensor(Xte, dtype=torch.float32)).squeeze(-1).numpy())
    return np.mean(preds, axis=0)


# ======================================================================
# models
# ======================================================================
def mlp(n_in, h1=16, h2=8, dropout=0.1):
    return lambda: nn.Sequential(nn.Linear(n_in, h1), nn.ReLU(), nn.Dropout(dropout),
                                 nn.Linear(h1, h2), nn.ReLU(), nn.Linear(h2, 1))


class LSTMNet(nn.Module):
    def __init__(self, n_in, hidden=8):
        super().__init__()
        self.lstm = nn.LSTM(n_in, hidden, batch_first=True)
        self.head = nn.Linear(hidden + 3, 1)   # last hidden state + country dummies

    def forward(self, x):
        seq, dummies = x[:, :, :-3], x[:, -1, -3:]
        _, (h, _) = self.lstm(seq)
        return self.head(torch.cat([h[-1], dummies], dim=1))


# ======================================================================
# sequences (rolling windows cut from each country's series; Lecture 12 slides 34-36)
# ======================================================================
def build_sequences(f, L=12):
    """For each row (t, country): array of shape (L, n_feat+3) with features t-L+1..t."""
    X = np.full((len(f), L, len(SEQ_FEATURES) + 3), np.nan, dtype=np.float32)
    for c, g in f.groupby("country"):
        g = g.sort_values("date")
        vals = g[SEQ_FEATURES].values
        dummies = g[["is_US", "is_DE", "is_UK"]].values
        for j, idx in enumerate(g.index):
            if j >= L - 1:
                X[idx, :, :-3] = vals[j - L + 1:j + 1]
                X[idx, :, -3:] = dummies[j - L + 1:j + 1]
    return X


def walk_forward_arrays(f, X, fit_predict, first_test="2000-01-31", min_train=120):
    ok = ~np.isnan(X.reshape(len(X), -1)).any(axis=1)
    has_y = f["y"].notna().values
    preds = pd.Series(np.nan, index=f.index)
    for year in sorted({d.year for d in f["date"] if d >= pd.Timestamp(first_test)}):
        T = pd.Timestamp(f"{year}-01-31")
        cutoff = T - pd.offsets.MonthEnd(1)
        tr = ok & has_y & (f["date"] <= cutoff).values
        te = ok & (f["date"] >= T).values & (f["date"] <= pd.Timestamp(f"{year}-12-31")).values
        if f.loc[tr, "date"].nunique() < min_train or te.sum() == 0:
            continue
        order = np.argsort(f.loc[tr, "date"].values, kind="stable")   # time order for the split
        Xtr, ytr = X[tr][order], f.loc[tr, "y"].values[order]
        preds[f.index[te]] = fit_predict(Xtr, ytr, X[te])
        print(f"  {year}: trained on {tr.sum()} rows")
    return preds


def main():
    pd.set_option("display.width", 160, "display.max_columns", 20)
    f = load_features()
    preds = {}

    print("MLP (feedforward)")
    Xm = f[MLP_FEATURES].values.astype(np.float32)[:, None, :]           # (n, 1, p)
    preds["MLP signals"] = walk_forward_arrays(
        f, Xm, lambda a, b, c: ensemble_predict(mlp(len(MLP_FEATURES)), a[:, 0], b, c[:, 0]))

    print("LSTM (raw real-time sequences, no hand-built momentum)")
    Xs = build_sequences(f, L=12)
    preds["LSTM raw sequences L=12"] = walk_forward_arrays(
        f, Xs, lambda a, b, c: ensemble_predict(lambda: LSTMNet(len(SEQ_FEATURES)), a, b, c))

    # save the (slow) deep-learning forecasts before anything else can fail
    pd.DataFrame(preds).assign(date=f["date"], country=f["country"], y=f["y"]).to_csv(
        RESULTS / "layer2_predictions.csv", index=False)

    # add the Layer 1 linear forecasts for a like-for-like comparison (merge on date, country)
    try:
        l1 = pd.read_csv(RESULTS / "layer1_predictions.csv", parse_dates=["date"])
        merged = f[["date", "country"]].merge(l1, on=["date", "country"], how="left")
        for k in ["Ridge + macro", "Ridge carry+trend+curve"]:
            preds[k] = pd.Series(merged[k].values, index=f.index)
    except FileNotFoundError:
        pass

    r2, perf = evaluate_predictions(f, preds)
    r2.to_csv(RESULTS / "layer2_r2_oos.csv", index=False)
    perf.to_csv(RESULTS / "layer2_strategies.csv", index=False)
    cols = ["label", "months", "ann_ret_%", "ann_vol_%", "sharpe", "t_HAC", "max_dd_%"]
    print("\n=== Out-of-sample R^2 vs historical mean (%) ===")
    print(r2.pivot(index="model", columns="period", values="R2_oos_%").round(2))
    print("\n=== Forecast-based strategies (Lecture 5 turnover rule, net of 2bp) ===")
    print(perf[cols].round(2).to_string(index=False))


if __name__ == "__main__":
    main()
