"""A constructive ending: economic sign restrictions (Campbell and Thompson, 2008).

Run:  python -m src.sign_restriction   ->  results/ext_sign_restriction.csv,
                                           results/ext_sign_restriction_strategies.csv

Section 5.8 shows that the trained models bet AGAINST macro momentum because the signal had
the wrong sign in the training data. Campbell and Thompson's remedy for exactly this problem is
to let the data choose the size of each coefficient but not its sign: a coefficient whose
estimated sign contradicts theory is set to zero.

Specification (fixed before looking at any result, run once, nothing tuned):
  - pooled regression of next-month vol-scaled return on the three signals
    (macro momentum, carry, trend), each oriented so that theory predicts a positive coefficient
  - restricted version: coefficients >= 0 (non-negative least squares, free intercept)
  - unrestricted version on the same three inputs, as the like-for-like comparison
  - same walk-forward refits, same forecast-to-position rule and same costs as every other
    forecasting model (evaluation.evaluate_predictions)
"""
import warnings

import pandas as pd
from sklearn.linear_model import LinearRegression

from .config import RESULTS
from .evaluation import load_features, walk_forward, evaluate_predictions

warnings.filterwarnings("ignore", message=".*encountered in matmul")  # spurious on numpy 2 + Apple Accelerate

SIGNALS = ["macro", "z_carry", "z_trend"]
NAMES = {"free": "OLS three signals", "restricted": "OLS three signals, sign-restricted"}


def main():
    pd.set_option("display.width", 200)
    f = load_features()
    coefs = []

    def make(positive, tag):
        def fp(Xtr, ytr, Xte):
            m = LinearRegression(positive=positive).fit(Xtr, ytr)
            coefs.append({"model": NAMES[tag], "n_train": len(ytr), "intercept": m.intercept_,
                          **dict(zip(SIGNALS, m.coef_))})
            return m.predict(Xte)
        return fp

    preds = {NAMES["free"]: walk_forward(f, make(False, "free"), SIGNALS),
             NAMES["restricted"]: walk_forward(f, make(True, "restricted"), SIGNALS)}
    r2, perf = evaluate_predictions(f, preds)
    c = pd.DataFrame(coefs)
    c["refit"] = c.groupby("model").cumcount()
    c.to_csv(RESULTS / "ext_sign_restriction.csv", index=False)
    perf.to_csv(RESULTS / "ext_sign_restriction_strategies.csv", index=False)
    r2.to_csv(RESULTS / "ext_sign_restriction_r2.csv", index=False)
    pd.DataFrame(preds).assign(date=f["date"], country=f["country"]).to_csv(
        RESULTS / "ext_sign_restriction_predictions.csv", index=False)

    print(c.round(3).to_string(index=False))
    print(r2.pivot(index="model", columns="period", values="R2_oos_%").round(2))
    print(perf[["label", "months", "sharpe", "t_HAC", "max_dd_%"]].round(2).to_string(index=False))


if __name__ == "__main__":
    main()
