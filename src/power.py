"""Statistical power (Lecture 2): how large would a Sharpe ratio have to be for us to detect it?

Run:  python -m src.power     ->  results/ext_power.csv, results/ext_lookahead_test.csv

For an annual Sharpe ratio SR observed over Y years, t ~ SR * sqrt(Y). A one-sided 5% test
has power  Phi(SR * sqrt(Y) - 1.645)  and needs  Y = ((1.645 + 0.842) / SR)^2  years for 80% power.
With Bonferroni over the number of variants tested (ext_multiple_testing.csv) the critical value is about 3.16 instead of 1.645.
"""
import numpy as np
import pandas as pd
from scipy.stats import norm

from .config import RESULTS, TEST_START, REGIME_START, REGIME_END
from .evaluation import (load_features, strategy_returns, portfolio, positions_from_signal, hac_tstat)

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
    """Is the gap between revised-data and real-time macro momentum statistically significant?"""
    f, fr = load_features(), load_features(use_final_macro=True)
    rt = portfolio(strategy_returns(f, positions_from_signal(f, "macro")))["net"]
    rv = portfolio(strategy_returns(fr, positions_from_signal(fr, "macro")))["net"]
    d = (rv - rt).dropna()
    rows = []
    for lab, m in [("full 1993-2026", d.index >= "1900-01-01"), ("test 2015+", d.index >= TEST_START),
                   ("2021-24", (d.index >= REGIME_START) & (d.index <= REGIME_END))]:
        x = d[m]
        rows.append({"period": lab, "months": len(x), "revised minus real-time, % p.a.": 1200 * x.mean(),
                     "t (HAC)": hac_tstat(x),
                     "years needed for t = 1.96 at this effect": (1.96 * x.std() * np.sqrt(12) / (12 * x.mean())) ** 2
                     if x.mean() > 0 else np.nan})
    return pd.DataFrame(rows)


def main():
    p, l = power_table(), lookahead_test()
    p.to_csv(RESULTS / "ext_power.csv", index=False)
    l.to_csv(RESULTS / "ext_lookahead_test.csv", index=False)
    pd.set_option("display.width", 200)
    print(p.round(2).to_string(index=False))
    print(l.round(2).to_string(index=False))


if __name__ == "__main__":
    main()
