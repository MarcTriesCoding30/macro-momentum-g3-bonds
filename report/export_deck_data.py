"""Export chart data for the presentation deck -> report/deck_data.json (run from Project/)."""
import json
import sys
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from src.config import TEST_START                       # noqa: E402
from src.evaluation import load_features, strategy_returns, portfolio  # noqa: E402
from src.extensions import strategy_book              # noqa: E402

f = load_features()
book = strategy_book(f)
out = {}

# cumulative net returns, quarterly points to keep the chart light
cum = {}
for name in ["Macro momentum", "Carry", "Trend", "Macro+carry+trend"]:
    s = portfolio(strategy_returns(f, book[name]))["net"].dropna()
    c = (100 * s.cumsum()).resample("QE").last()
    cum[name] = c
cdf = pd.DataFrame(cum).dropna()
out["cum"] = {"labels": [d.strftime("%Y") for d in cdf.index],
              "series": {k: [round(v, 1) for v in cdf[k]] for k in cdf}}

# Sharpe validation vs test for main strategies
SHORT = {"RL: DQN: continuous signals + mirror": "RL: DQN (selected)", "RL: Plan v1: 18 states": "RL: tabular planner",
         "RL: Q full-info: 18 states + mirror, trained at 10bp": "RL: tabular Q"}
rows = []
for name, pos in book.items():
    s = portfolio(strategy_returns(f, pos))["net"].dropna()
    pre = s[(s.index >= "2000-01-31") & (s.index < TEST_START)]
    post = s[s.index >= TEST_START]
    reg = s[(s.index >= "2021-01-31") & (s.index <= "2024-12-31")]
    sr = lambda x: round(float(x.mean() / x.std() * (12 ** 0.5)), 2)
    rows.append({"name": SHORT.get(name, name), "val": sr(pre), "test": sr(post), "r2124": sr(reg)})
out["sharpe"] = rows

# inflation regimes
rg = pd.read_csv(ROOT / "results" / "ext_regimes.csv")
keep = ["Always long", "Carry", "Trend", "Macro momentum", "Macro+carry+trend", "MLP"]
r = rg[(rg["regime_type"] == "infl_regime") & rg["strategy"].isin(keep)]
piv = r.pivot(index="strategy", columns="regime", values="sharpe").reindex(keep)
out["regime"] = {"labels": [SHORT.get(k, k) for k in keep],
                 "low": [round(v, 2) for v in piv["inflation <= 3%"]],
                 "high": [round(v, 2) for v in piv["inflation > 3%"]]}

# RL variants (validation vs test) for a compact chart
sm = pd.read_csv(ROOT / "results" / "layer3_rl_summary.csv")
perf = pd.read_csv(ROOT / "results" / "layer3_rl_performance.csv")
perf["name"] = perf["label"].str.split(" \\| ").str[:-1].str.join(" | ")
perf["per"] = perf["label"].str.split(" \\| ").str[-1]
pp = perf.pivot_table(index="name", columns="per", values="sharpe", sort=False)
pick = [("Q v1: 18 states", "Tabular Q v1"), ("Q: 18 states + mirror", "Tabular Q + mirror"),
        ("Plan v1: 18 states", "Planner v1 (selected)"), ("Plan: 18 states + mirror", "Planner + mirror"),
        ("DQN: no mirror", "DQN"), ("DQN: continuous signals + mirror", "DQN + mirror"),
        ("DQN ensemble x3 + mirror, trained at 10bp", "DQN ensemble, 10bp"),
        ("Q full-info trained on simulator (synthetic data)", "Q on simulator data"),
        ("DQN trained on simulator (synthetic data)", "DQN on simulator data"), ("Signal combo (macro+carry+trend)", "Signal average")]
out["rl"] = {"labels": [b for _, b in pick],
             "test": [round(float(pp.loc[a, "test 2015+"]), 2) for a, _ in pick],
             "r2124": [round(float(pp.loc[a, "2021-24"]), 2) for a, _ in pick]}

(Path(__file__).parent / "deck_data.json").write_text(json.dumps(out, indent=1))
print("wrote deck_data.json")
print(json.dumps(out["sharpe"], indent=0)[:800])
