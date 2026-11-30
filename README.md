# Data Before Models: real-time macro momentum in G3 government bonds

FNCE 237/537 research project. Two questions. Does growth and inflation momentum predict 10-year
government bond returns in the US, Germany and the UK when it is built only from the data investors
actually saw? And when deep learning and reinforcement learning are asked to trade it together with
carry and trend, what do they actually learn?

| Deliverable | File |
| --- | --- |
| Proposal | `Proposal_Macro_Momentum_G3_Bonds.docx` |
| Written report (draft, 15 pages) | `Report_Macro_Momentum_G3_Bonds.docx` |
| Presentation (Beamer 4:3, same theme as the FNCE 2250 deck; 19 slides + 4 backup, speaker notes in the source) | `presentation/Presentation_Macro_Momentum_G3_Bonds.pdf` (source: `presentation/deck.tex`) |
| Results tables | `results/*.csv` |
| Figures | `results/figures/*.png` |

## Quick start

Run from the repository root, i.e. the `Project/` folder (works the same in bash, zsh and Windows PowerShell):

```bash
pip install -r requirements.txt
python run_all.py                     # data -> panel -> all layers -> extensions -> figures (~45 min)
python report/export_tables.py        # tables for the report
npm install --prefix report           # once: installs the docx package
node report/build_report.js           # rebuilds Report_Macro_Momentum_G3_Bonds.docx
python report/export_deck_data.py     # chart data for the deck
python presentation/make_figs.py      # charts for the Beamer deck (presentation/figs/*.pdf)
python report/build_notes.py          # presentation notes (Presentation_Notes_Macro_Momentum_G3_Bonds.docx; macOS, needs swift)
# then compile presentation/deck.tex (pdflatex three times, tectonic, or Overleaf); the compiled deck is
# presentation/Presentation_Macro_Momentum_G3_Bonds.pdf
```

The panel ends at `END_DATE` in `src/config.py` (October 2026), so a re-run reproduces the numbers
below. Raw downloads are cached in `data/raw/`; deleting them re-downloads today's data, and revised
history can then differ slightly. `python run_all.py --skip-dl` skips the deep-learning layer and
reuses the existing `results/layer2_*.csv`.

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
| `src/layer2_utility.py` | Network trained directly on the Sharpe ratio: plain, mirrored, mirrored without yield-curve inputs |
| `src/power.py` | Statistical power (Lecture 2) and the significance of the look-ahead effect |
| `src/rl_lab.py` | Simulation laboratory: learnability, drift shift, the regime-leak test, and how much data the Sharpe-trained network needs |
| `src/stability.py` | Signal-return regression by period; what each trained model's positions load on |
| `src/sign_restriction.py` | Economic sign restrictions (Campbell-Thompson): regression on the three signals with non-negative weights |
| `src/figures.py` | Report figures |
| `report/` | Table/chart export, Word report builder, presentation-notes builder (`build_notes.py`; every number comes from `notes_numbers.py`, which reads `results/`) |
| `presentation/` | Beamer deck (`deck.tex`), chart script (`make_figs.py`), compiled PDF |

## Data

| Input | Source |
| --- | --- |
| US industrial production, CPI | ALFRED vintages (one per month-end since 1988), FRED final data |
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
Germany and the UK use the OECD revisions-database edition available at each month-end from
Feb 1999 (before that, the latest data lagged by the publication delay: industrial production
2 months, CPI 1 month). `extensions.py` cross-checks these against ALFRED copies of the OECD
vintages for June 2013 – March 2024.

## Evaluation rules (course grounding)

- Every z-score uses an expanding window (no full-sample means; Lecture 2).
- Models are refitted every January on rows dated up to the previous month, so all training targets
  are realised before the test year (Lecture 10). There is no shuffled CV; tuning uses the last 20%
  of each training window.
- Validation period 2000–2014, used for every model choice. Test period 2015–2026, reported
  separately, with 2021–24 as the regime of interest. The forecasting models need 10 years of
  training data, so their validation window is shorter (see the note under the results table).
- Benchmark forecast: the expanding historical mean. Metric: out-of-sample R² (Lecture 2).
- Positions target 10% annual risk per country. Forecasts go through the Lecture 5
  turnover-penalised rule. Costs are 2 bp per unit of notional traded.

## Main results (real-time data, Sharpe ratios net of 2 bp)

| Strategy | Validation 2000–14 ¹ | Common window 2006–14 ² | Test 2015+ | 2021–24 |
| --- | --- | --- | --- | --- |
| Macro momentum (12m), real-time | −0.32 | −0.23 | 0.26 | 0.17 |
| Macro momentum (12m), revised data, one month fresher (counterfactual) | −0.27 | −0.13 | 0.46 | 0.74 |
| Macro momentum (3m), real-time | −0.40 | −0.14 | 0.61 | 0.83 |
| Macro + carry + trend | 0.17 | 0.32 | 0.38 | 0.76 |
| Feedforward network (test R² 0.39%, best of the forecasting networks; sign-restricted regression: 0.86%) | 0.18 (Dec 2004–14) | 0.17 | 0.05 | 0.55 |
| LSTM (raw sequences) | −0.16 (Dec 2005–14) | −0.15 | −0.08 | −0.35 |
| RL, validation-selected (tabular planner v1) | 0.61 | 0.80 | 0.17 | −0.21 |
| Always long | 0.71 | 0.67 | −0.20 | −0.96 |

¹ The window each row was validated on. Signal strategies and RL agents trade from January 2000
(180 months). The forecasting models first need 10 years of training data (forecasts from 2003; the
LSTM from 2004) and then 24 months of their own forecasts to standardise them, so they trade only from
December 2004 (121 months; LSTM December 2005, 109 months).
² The same 108 months (January 2006 to December 2014) for every row, so the rows are comparable. Not
used for any model choice.

- **Data timing is the first-order issue.** The usual revised-data backtest quadruples the 2021–24
  macro result (0.74 vs 0.17; Germany + UK 0.90 vs 0.15), but not because of revisions: today's
  numbers for the same reference months earn 0.09. The OECD editions are about one month staler
  than national releases; first-release numbers used one month earlier earn 0.57
  (`results/layer1_realtime_vs_final.csv`, `results/ext_lookahead_test.csv`).
- **Validation of the real-time construction.** Our OECD-edition signals match the ALFRED copies of
  the OECD vintages with correlations of 0.99–1.00.
- **Validation of the returns.** Synthetic returns match returns from independent US/UK month-end
  yields at 0.98–0.99 (`results/ext_futures_check.csv`). Germany has only monthly-average yields.
  Futures comparison: drop a Bloomberg export at `data/external/futures_monthly.csv`
  (see `src/futures_check.py`).
- **RL.** The first versions of all three agents learn the bond drift (average position +0.29 to
  +0.45). Mirror augmentation brings it to about zero and improves all three in 2021–24, but across
  18 variants no agent reliably beats the signal average (`results/layer3_rl_summary.csv`).
- **What the models learned.** In 1993–2014 the only reliable pattern is the drift (intercept t = 2.8);
  macro momentum has a negative coefficient in training and a positive one after 2015
  (`results/ext_stability.csv`). All eight trained models load negatively on macro momentum
  (−0.21 to −0.68; `results/ext_position_loadings.csv`). The signal average estimates nothing.
- **Sharpe-trained network.** Outputs positions and is traded as such. Long 98% of months: 0.75 in
  Dec 2004–2014, −0.12 after 2015. Mirroring barely helps (still about 90% long) because the yield-level
  input reveals the regime; without the yield-curve inputs the bias disappears (51% long) and so
  does the performance (−0.35).
- **Simulation lab** (`results/lab_*.csv`). With a stable known signal the deep Q-network captures
  77–86% of the ideal Sharpe with 75 asset-years even for a weak signal; tabular agents need more data. With a
  training-period drift every agent goes long and loses; mirroring fixes it. Adding an uninformative
  input that sits far from zero defeats mirroring (about 90% long, Sharpe −0.23).
- **Sign restriction** (`results/ext_sign_restriction*.csv`). A regression on the three signals that may
  choose the size of each weight but not its sign goes from a test Sharpe of −0.09 to 0.27 (t = 0.97).
  It does so by setting the weight on macro momentum to zero in all 24 yearly refits, and stays below
  the signal average (0.38). Specified once, not tuned.
- **Sharpe-trained network in the lab** (`results/lab_sharpe_net.csv`). With a stable signal and 75
  asset-years it reaches at least 80% of the ideal in 14 of 16 simulated samples (true Sharpe 0.4) and
  10 of 16 (0.2); failures occur when the signal did not work in the early-stopping slice.
- **Multiple testing and power.** 63 variants; Bonferroni bar t = 3.16; best test t = 1.91 (3-month
  macro). A true Sharpe of 0.4 is detected in the 12-year test period only 39% of the time; 80% power
  needs 39 years (`results/ext_power.csv`). The timing effect (data one month earlier: +3.9% a year in 2021–24) has t = 1.22; revisions alone: −0.7%, t = −0.6.
  Timing cuts both ways: with the fresher data 3-month macro momentum falls from 0.61 to 0.27 in the
  test period while the signal average barely moves (0.38 to 0.40) (`results/ext_timing_other_signals.csv`).
- **Lab with the real-data agents.** `python -m src.rl_lab --only-exact` reruns the learnability grid
  with the ε-greedy Q-learning of Table 5 and full-length DQN training (`results/lab_exact_agents.csv`):
  71–87% and 61–85% of the ideal Sharpe with 75 asset-years, but only 27–41% for Q-learning with 25
  asset-years when the signal is weak.
- **Forecast accuracy tests.** Diebold–Mariano tests (`results/ext_dm_test.csv`): no model is
  significantly more accurate than the historical mean in the test period (network t = 0.5,
  sign-restricted regression t = 1.6); OLS with macro signals is significantly worse (t = −3.2);
  against a forecast of zero every model is less accurate.

## Known caveats

- UK 3-month interbank rate on FRED ends January 2026; later months are forward-filled.
- Compounding: the Fed and Bank of England curves are continuously compounded; the Bundesbank
  zero rates are annually compounded (Schich 1997, Bundesbank discussion paper 4/97) and are used
  without conversion. Converting them lowers the German mean excess return from 2.75% to 2.58% a
  year and volatility from 7.2% to 7.0%, and changes no signal Sharpe ratio by more than 0.03.
- Futures comparison needs a Bloomberg/Datastream export; the yield-based check runs without it.
- German/UK macro is real-time from 1999 (OECD revisions database); 1990–98 uses lagged revised data.
- RL results are sensitive to hyperparameters (`results/layer3_rl_summary.csv`).
