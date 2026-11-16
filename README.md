# Macro Momentum in G3 Bond Futures

FNCE 237/537 research project. Does real-time growth and inflation momentum predict next-month
10-year government bond excess returns in the US, Germany and the UK? Does it add value to carry
and trend? And do deep learning and reinforcement learning turn it into more value after costs?

| Deliverable | File |
| --- | --- |
| Proposal | `Proposal_Macro_Momentum_G3_Bonds.docx` |
| Written report (draft, ~16 pages) | `Report_Macro_Momentum_G3_Bonds.docx` |
| Presentation (13 slides, speaker notes) | `Presentation_Macro_Momentum_G3_Bonds.pptx` |
| Results tables | `results/*.csv` |
| Figures | `results/figures/*.png` |

## Quick start

```bash
pip install -r requirements.txt
python run_all.py                     # data -> panel -> all layers -> extensions -> figures (~45 min)
python3 report/export_tables.py       # tables for the report
cd report && npm install && cd ..     # once: installs the docx package
node report/build_report.js           # rebuilds Report_Macro_Momentum_G3_Bonds.docx
python3 report/export_deck_data.py
NODE_PATH=report/node_modules node report/build_deck.js   # rebuilds the presentation
```

## Layout

| File | What it does |
| --- | --- |
| `src/config.py` | Paths, sample dates, test split, publication lags, cost assumption |
| `src/data_download.py` | Downloads all raw data from free sources (cached in `data/raw/`) |
| `src/build_dataset.py` | Synthetic 10y excess returns, carry, trend, real-time macro signals -> `data/processed/panel.csv` |
| `src/curves_pca.py` | Expanding-window yield-curve PCA (level, slope, curvature; Lecture 14) |
| `src/evaluation.py` | Expanding z-scores, walk-forward fitting, R²(OOS), turnover rule, costs, Sharpe, HAC |
| `src/layer1_linear.py` | Signal strategies, spanning test, vintage vs revised, OLS/Ridge |
| `src/layer2_deep.py` | Feedforward network and LSTM on raw real-time sequences (PyTorch) |
| `src/layer3_rl.py` | Tabular Q-learning, value-iteration planner, DQN; diagnosis and fixes |
| `src/extensions.py` | PCA in Ridge, complexity sweep, regimes, costs, multiple testing, DE/UK vintage checks |
| `src/futures_check.py` | Synthetic returns vs independent yields (and futures, if exported) |
| `src/layer2_utility.py` | Network trained directly on the Sharpe ratio (decision-focused), with/without mirror |
| `src/power.py` | Statistical power (Lecture 2) and the significance of the look-ahead effect |
| `src/rl_lab.py` | Synthetic-data laboratory: can the RL agents learn a known signal? Drift-shift test |
| `src/figures.py` | Report figures |
| `report/` | Table/chart export, Word report builder, PowerPoint deck builder |

## Data

| Input | Source |
| --- | --- |
| US industrial production, payrolls, CPI | ALFRED vintages (one per month-end since 1988), FRED final data |
| German industrial production | Eurostat `sts_inpr_m`, spliced back with OECD MEI (FRED) |
| German CPI | Bundesbank `BBDP1` national CPI, not seasonally adjusted |
| UK industrial production and CPI | ONS series K222 and D7BT |
| German/UK real-time data | OECD short-term statistics revisions database, every edition since Feb 1999 |
| German/UK vintages (cross-check) | ALFRED copies of OECD MEI series, 2013–2025 |
| Zero curves | Fed GSW (Svensson parameters), Bundesbank Svensson 1–10y, BoE month-end spot curve |
| 3-month funding rates | FRED: TB3MS, IR3TIB01DEM156N, IR3TIB01GBM156N |

**Returns.** The log excess return of a 10-year zero held for one month:
`rx(t+1) = 10·y10(t) − (10 − 1/12)·y(10 − 1/12, t+1) − rf(t)/12`.
Carry is the same with an unchanged curve. Trend is the sum of the past 12 monthly returns.

**Real-time macro.** For the US, each month-end uses the ALFRED vintage available on that date.
Germany and the UK use the latest data lagged by the publication delay (industrial production
2 months, CPI 1 month). `extensions.py` checks this against true OECD vintages for 2013–2024.

## Evaluation rules (course grounding)

- Every z-score uses an expanding window (no full-sample means; Lecture 2).
- Models are refitted every January on rows dated up to the previous month, so all training targets
  are realised before the test year (Lecture 10). There is no shuffled CV; tuning uses the last 20%
  of each training window.
- Validation period 2000–2014, used for every model choice. Test period 2015–2026, reported
  separately, with 2021–24 as the regime of interest.
- Benchmark forecast: the expanding historical mean. Metric: out-of-sample R² (Lecture 2).
- Positions target 10% annual risk per country. Forecasts go through the Lecture 5
  turnover-penalised rule. Costs are 2 bp per unit of notional traded.

## Main results (real-time data, Sharpe ratios net of 2 bp)

| Strategy | Validation 2000–14 | Test 2015+ | 2021–24 |
| --- | --- | --- | --- |
| Macro momentum (12m), real-time | −0.33 | 0.26 | 0.17 |
| Macro momentum (12m), revised data (counterfactual) | – | 0.46 | 0.74 |
| Macro momentum (3m), real-time | – | 0.61 | 0.83 |
| Macro + carry + trend | 0.17 | 0.38 | 0.76 |
| Feedforward network (best R², 0.39%) | 0.18 | 0.05 | 0.55 |
| LSTM (raw sequences) | −0.16 | −0.08 | −0.35 |
| RL, validation-selected (tabular planner v1) | 0.61 | 0.17 | −0.21 |
| Always long | 0.71 | −0.20 | −0.96 |

- **Real-time data are the first-order issue.** Revised data would have quadrupled the 2021–24
  macro result (0.74 vs 0.17; Germany + UK 0.90 vs 0.15).
- **Validation of the real-time construction.** Our OECD-edition signals match the ALFRED copies of
  the OECD vintages with correlations of 0.99–1.00.
- **Validation of the returns.** Synthetic returns match returns from independent US/UK month-end
  yields at 0.98–0.99 (`results/ext_futures_check.csv`). Germany has only monthly-average yields.
  Futures comparison: drop a Bloomberg export at `data/external/futures_monthly.csv`
  (see `src/futures_check.py`).
- **RL.** Tabular agents learn the bond drift (beta 0.44–0.64 to long-only). Mirror augmentation
  removes it, but across 16 variants no agent reliably beats the signal average.
  `results/layer3_selection_diagnostic.csv` shows that bull-market validation favours drift riders.
- **Multiple testing and power.** 60 variants; Bonferroni bar t = 3.14; best test t = 1.91 (3-month
  macro). A true Sharpe of 0.4 is detected in the 12-year test period only 39% of the time; 80% power
  needs 39 years (`results/ext_power.csv`). The look-ahead effect (+5.4% a year in 2021–24) has t = 1.34.
- **Synthetic-data lab.** On simulated markets with a known signal, the RL agents capture 80–85% of
  the ideal Sharpe when the signal is strong but learn little from a signal as weak as ours (ideal
  about 0.2); OLS finds it at once. With a training-period drift, every agent without mirroring goes
  long and loses; with mirroring every agent earns near the ideal (`results/lab_*.csv`).
- **Sharpe-trained network.** 0.72 in validation, −0.06 after 2015 (it learns the drift); with
  mirroring, 0.11 after 2015 and 0.62 in 2021–24. RL agents trained on a fitted simulator: no better.

## Known caveats

- UK 3-month interbank rate on FRED ends January 2026; later months are forward-filled.
- Compounding conventions differ slightly across the three curve sources.
- Futures comparison needs a Bloomberg/Datastream export; the yield-based check runs without it.
- German/UK macro is real-time from 1999 (OECD revisions database); 1990–98 uses lagged revised data.
- RL results are sensitive to hyperparameters (`results/layer3_rl_summary.csv`).
