// Build the written report (Word) from report/tables.json and results/figures/*.png
// Run from Project/:  python3 report/export_tables.py && node report/build_report.js
const fs = require('fs');
const path = require('path');
const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType, Table, TableRow, TableCell,
  WidthType, ShadingType, LevelFormat, BorderStyle, Footer, PageNumber, ImageRun, PageBreak,
  TableOfContents,
} = require('docx');

const ROOT = path.resolve(__dirname, '..');
const T = JSON.parse(fs.readFileSync(path.join(__dirname, 'tables.json'), 'utf8'));
const FIG = n => path.join(ROOT, 'results', 'figures', n);
const FONT = 'Calibri';

function runs(text) {
  const out = []; const re = /(\*\*[^*]+\*\*)/g; let last = 0, m;
  while ((m = re.exec(text))) {
    if (m.index > last) out.push(new TextRun({ text: text.slice(last, m.index) }));
    const t = m[0];
    out.push(t.startsWith('**') ? new TextRun({ text: t.slice(2, -2), bold: true }) : new TextRun({ text: t.slice(1, -1), italics: true }));
    last = m.index + t.length;
  }
  if (last < text.length) out.push(new TextRun({ text: text.slice(last) }));
  return out;
}
const P = (t, o = {}) => new Paragraph({ children: runs(t), spacing: { after: 120, line: 276 }, alignment: AlignmentType.JUSTIFIED, ...o });
const H1 = t => new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(t)] });
const H2 = t => new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(t)] });
const B = t => new Paragraph({ numbering: { reference: 'bullets', level: 0 }, children: runs(t), spacing: { after: 60, line: 276 } });
const numRefs = []; let nI = 0;
const N = items => { const ref = `n${nI++}`; numRefs.push(ref); return items.map(t => new Paragraph({ numbering: { reference: ref, level: 0 }, children: runs(t), spacing: { after: 60, line: 276 } })); };
const EQ = t => new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 60, after: 120 }, children: [new TextRun({ text: t, italics: true, font: 'Cambria Math' })] });
const CAP = t => new Paragraph({ children: runs(t), spacing: { before: 60, after: 200 }, alignment: AlignmentType.LEFT,
  run: {}, style: 'Caption' });
let tabNo = 0, figNo = 0;
const TW = 9360;
function TABLE(key, title, note, widths, fontSize = 18) {
  const tb = T[key]; tabNo++;
  const n = tb.header.length;
  widths = widths || Array(n).fill(1);
  const tot = widths.reduce((a, b) => a + b, 0);
  const w = widths.map(x => Math.round(x / tot * TW)); w[n - 1] += TW - w.reduce((a, b) => a + b, 0);
  const bd = { style: BorderStyle.SINGLE, size: 4, color: 'BFBFBF' };
  const borders = { top: bd, bottom: bd, left: bd, right: bd };
  const cell = (t, i, head, keep = true) => new TableCell({
    width: { size: w[i], type: WidthType.DXA }, borders,
    shading: head ? { type: ShadingType.CLEAR, color: 'auto', fill: 'DCE6F1' } : undefined,
    margins: { top: 40, bottom: 40, left: 80, right: 80 },
    children: [new Paragraph({ keepNext: keep, alignment: i === 0 ? AlignmentType.LEFT : AlignmentType.CENTER,
      children: [new TextRun({ text: String(t), bold: head, size: fontSize })] })],
  });
  return [
    new Paragraph({ keepNext: true, spacing: { before: 160, after: 80 }, children: [new TextRun({ text: `Table ${tabNo}. `, bold: true }), new TextRun({ text: title, bold: true })] }),
    new Table({ width: { size: TW, type: WidthType.DXA }, columnWidths: w,
      rows: [new TableRow({ tableHeader: true, children: tb.header.map((h, i) => cell(h, i, true)) }),
        ...tb.rows.map((r, k) => new TableRow({ cantSplit: true, children: r.map((c, i) => cell(c, i, false, k < tb.rows.length - 1)) }))] }),
    new Paragraph({ spacing: { before: 60, after: 200 }, children: [new TextRun({ text: note, size: 17, color: '505050', italics: true })] }),
  ];
}
function pngSize(file) { const b = fs.readFileSync(file); return [b.readUInt32BE(16), b.readUInt32BE(20)]; }
function FIGURE(file, caption) {
  figNo++;
  const [w, h] = pngSize(FIG(file)); const W = 480; const H = Math.round(W * h / w);
  return [
    new Paragraph({ alignment: AlignmentType.CENTER, keepNext: true, spacing: { before: 120 },
      children: [new ImageRun({ type: 'png', data: fs.readFileSync(FIG(file)), transformation: { width: W, height: H },
        altText: { title: `Figure ${figNo}`, description: caption, name: file } })] }),
    new Paragraph({ spacing: { before: 60, after: 200 }, children: [new TextRun({ text: `Figure ${figNo}. `, bold: true, size: 18 }), ...runs(caption).map(r => r)] }),
  ];
}

const body = [];
const add = (...xs) => xs.flat().forEach(x => body.push(x));

// ------------------------------------------------------------------ title page
add(new Paragraph({ spacing: { before: 1200 }, children: [] }));
add(new Paragraph({ heading: HeadingLevel.TITLE, alignment: AlignmentType.CENTER, children: [new TextRun('Macro Momentum in G3 Bond Futures')] }));
add(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 400 }, children: [new TextRun({ text: 'Real-time signals, deep learning and cost-aware reinforcement learning', size: 30, color: '404040' })] }));
add(new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: 'FNCE 237/537 AI and Data Science in Finance – Research Project', size: 24 })] }));
add(new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: 'Prof. Winston Dou · Fall 2026', size: 24 })] }));
add(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 400 }, children: [new TextRun({ text: 'Team: [names]', size: 24 })] }));
add(new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: 'Draft – November 2026', size: 22, color: '606060' })] }));

add(new Paragraph({ spacing: { before: 500 }, children: [new TextRun({ text: 'Abstract', bold: true, size: 24 })] }));
add(P('We ask whether a growth and inflation momentum signal, measured exactly as investors saw it, predicts next-month 10-year government bond excess returns in the US, Germany and the UK, whether it adds value to carry and trend, and whether deep learning and reinforcement learning (RL) turn it into more value after costs. Macro inputs come from ALFRED vintages for the US and from every monthly edition of the OECD revisions database since 1999 for Germany and the UK; returns are synthetic 10-year zero-coupon returns that track returns implied by independently published US and UK month-end yields with correlations of 0.98–0.99. Real-time 12-month macro momentum earned a Sharpe ratio of 0.26 in the 2015–2026 test period and 0.17 in 2021–24; built from revised data, the same signal would have shown 0.46 and 0.74. No strategy is statistically significant, and a power analysis shows why: a true Sharpe ratio of 0.4 would be detected in our test period only 39% of the time, and needs 39 years of data for 80% power. A feedforward network attains the best out-of-sample R² (0.39%) but no Sharpe gain, and a network trained directly on the Sharpe ratio learns the bond drift unless its training data are sign-mirrored. RL agents fail in the same way; a synthetic-data laboratory with known signals shows that our agents can learn strong signals but not one as weak as the real one with thirty years of data, and agents trained on a fitted market simulator do no better. A simple average of macro, carry and trend remains the best strategy after costs.'));
// ------------------------------------------------------------------ 1 Introduction
add(H1('1. Introduction'));
add(P('After 2021, macroeconomic data moved government bond markets in a way they had not for a decade. Inflation surprises drove the largest bond drawdown in modern history, and trend-following strategies whipsawed in 2023–2024. This raises a practical question for systematic investors: does a signal built from the direction of growth and inflation news, measured as investors actually saw it, predict bond returns, and does it add anything to the two workhorse bond signals, carry and trend?'));
add(P('The signal family is known. Brooks (AQR) documents positive returns to macro momentum across asset classes; Koijen, Moskowitz, Pedersen and Vrugt (2018) and Moskowitz, Ooi and Pedersen (2012) establish carry and trend in government bonds. Our contribution is a fully real-time, cost-aware and regime-specific test, combined with a disciplined comparison of increasingly complex models. Two principles from the course guide the design: a backtest becomes fiction when a model uses information unavailable at decision time (Lecture 2), and lower prediction error need not imply a higher out-of-sample Sharpe ratio (Lecture 13).'));
add(P('We organise the study in three layers, each answering one question:'));
add(N([
  '**Prediction (linear).** Does real-time macro momentum predict next-month bond excess returns, and does it add value to carry and trend?',
  '**Deep learning.** Do a feedforward network or an LSTM fed raw sequences of real-time releases find more than hand-built momentum changes?',
  '**Reinforcement learning.** Can a cost-aware agent that sizes positions sequentially beat a forecast-then-optimise rule after costs?',
]));
add(P('**Main findings.**'));
add(B('Real-time measurement is the first-order issue. Built from revised data, 12-month macro momentum earns a Sharpe ratio of 0.74 in 2021–24; built from the vintages investors actually had, it earns 0.17. For Germany and the UK the gap is 0.90 versus 0.15. UK industrial production is revised so heavily that the revised growth signal correlates only 0.38 with what was published.'));
add(B('Measured correctly, macro momentum is weak. The 12-month signal has a Sharpe ratio of −0.28 in 1993–2014 and 0.26 in the test period. The 3-month version is stronger in real time (0.61 in the test period, 0.83 in 2021–24, t = 1.91), and the macro signal adds 1.4% a year to carry and trend in the test period (t = 1.0).'));
add(B('Simple combinations are hard to beat. The equal-weight average of macro, carry and trend earns 0.38 in the test period and 0.76 in 2021–24 with the lowest turnover, and is robust to costs.'));
add(B('Deep learning improves accuracy, not portfolios. The feedforward network has the best out-of-sample R² (0.39% in the test period) but a test Sharpe of 0.05; the LSTM is no better than the historical mean. A network trained directly on the Sharpe ratio looks excellent in validation (0.72) but has learned the bond drift and fails after 2015 (−0.06); with sign-mirrored training it generalises better (0.11 in the test period, 0.62 in 2021–24). A random-feature complexity sweep shows the ridgeless variance explosion at P = N but no benign over-parameterised regime.'));
add(B('RL fails in an instructive way. Tabular agents learn the 1990–2014 bond drift (betas to a long-only position of 0.44–0.64). Mirror augmentation removes the bias, but across 18 agent variants, including two trained on synthetic data from a fitted market simulator, no variant reliably beats the signal average. A synthetic-data laboratory explains why: given a known signal, our agents capture 80–85% of the ideal Sharpe ratio when the signal is strong, but learn little from a signal as weak as the real one, which a simple forecast rule extracts at once.'));
add(B('Nothing is statistically significant, and the study is under-powered by construction: a true Sharpe ratio of 0.4 would be detected in the 12-year test period only 39% of the time (4% after correcting for the 60 variants tested), and 80% power needs 39 years of data. The best test-period t-statistic is 1.91, for 3-month macro momentum, against a Bonferroni bar of 3.14.'));

// ------------------------------------------------------------------ 2 Literature
add(H1('2. Related literature and course grounding'));
add(P('Macro momentum. Brooks (AQR, “A Half Century of Macro Momentum”) builds signals from one-year changes in growth and inflation measures and finds positive risk-adjusted returns in bonds, currencies, equities and commodities. Rising growth and inflation are bad news for bonds, so the bond signal is the negative of macro momentum. Carry and trend. Koijen, Moskowitz, Pedersen and Vrugt (2018) show that carry predicts government bond returns; Asness, Moskowitz and Pedersen (2013) and Moskowitz, Ooi and Pedersen (2012) document momentum in bond futures. Machine learning. Gu, Kelly and Xiu (2020) show that neural networks improve return prediction but that monthly out-of-sample R² is typically below 1%. Mnih et al. (2015) introduce the deep Q-network. Real-time data. The OECD revisions database (successor of the Main Economic Indicators original-release database) and ALFRED preserve each published vintage of macro series.'));
add(P('From the course we use: the look-ahead rule, out-of-sample R² against the historical mean, HAC t-statistics and multiple-testing control (Lecture 2); the growth–inflation VAR, regularised forecasting and the turnover-penalised forecast-to-weights rule (Lecture 5); expanding walk-forward cross-validation with a gap before each test block (Lecture 10); feedforward networks trained by mini-batch gradient descent with early stopping (Lecture 11); recurrent networks and LSTMs on rolling sequences, whose motivating example is inflation accelerating versus declining (Lecture 12, slide 9); double descent and ridgeless regression (Lecture 13); yield-curve PCA (Lecture 14); k-means clustering (Lecture 15); the Bellman equation, Q-learning, exploration decay and the model-based versus model-free distinction (Lecture 16); and the over-pruning bias, “artificial stupidity” and AI planning in Dou, Goldstein and Ji (Lectures 17–18). The RL layer is an application of suggested course project 3, “Model-Free Q-Learning and Optimal Portfolio Choice”.'));

// ------------------------------------------------------------------ 3 Data
add(H1('3. Data'));
add(H2('3.1 Sources'));
add(P('All inputs are free. Zero-coupon curves come from the Federal Reserve (Gürkaynak–Sack–Wright Svensson parameters), the Bundesbank (Svensson zero yields, 1–10 years) and the Bank of England (month-end nominal spot curve); 3-month funding rates come from FRED. US industrial production, payrolls and CPI come from ALFRED, with one vintage taken at every month-end since 1988. For Germany and the UK we use every monthly edition of the OECD short-term statistics revisions database since February 1999 (334 editions, industrial production and consumer prices). Before 1999, and as a counterfactual throughout, we also build the signals from today’s revised data (Eurostat, Bundesbank and ONS) lagged by their publication delay.'));
add(H2('3.2 Returns, carry and trend'));
add(P('For each country we compute the one-month log excess return of a 10-year zero-coupon bond, bought at month-end t and sold a month later as a 9 11/12-year bond:'));
add(EQ('rx(t+1) = 10 · y(10, t) − (10 − 1/12) · y(10 − 1/12, t+1) − rf(t) / 12'));
add(P('Carry is the same expression evaluated with an unchanged curve, i.e. term spread plus roll-down. Trend is the sum of the past twelve monthly excess returns. Ex-ante volatility is the 36-month rolling standard deviation of rx, used to scale positions to 10% annual risk. Table 1 summarises the panel. Section 5.4 validates the synthetic returns against independently published yields.'));
add(TABLE('data', 'The monthly panel', 'Excess returns are synthetic 10-year zero-coupon returns in excess of the 3-month rate. Share real-time: months in which every macro input comes from a vintage available at the time (US CPI vintages lack enough history before 1994; German and UK editions start in 1999).', [10, 22, 9, 13, 13, 10, 16, 11]));
add(H2('3.3 Real-time macro signals'));
add(P('Growth momentum is the 12-month change in year-over-year industrial-production growth; inflation momentum is the 12-month change in year-over-year CPI inflation; 3-month changes are a pre-specified variant. At every month-end we take the latest vintage or OECD edition published by that date and compute the signal from that vintage’s own history, so both the latest value and its comparison point are as investors saw them. All signals are standardised with expanding-window means and volatilities, never full-sample moments, and the macro score is the negative of the average of the two standardised signals. Figure 1 shows how far real-time and revised US growth momentum can diverge, most visibly in 2004 and 2008.'));
add(FIGURE('fig6_us_realtime_vs_revised.png', 'US growth momentum as published at each month-end (ALFRED vintages) versus today’s revised data with a publication lag.'));
add(P('As a consistency check, we compare our OECD-edition signals for 2013–2024 with the independent ALFRED copies of the same OECD vintages: correlations are 0.99–1.00 for growth and inflation in both countries. The revised data are much further away, especially for UK growth (correlation 0.38): in the March 2015 vintage UK industrial production growth was +0.6% year-on-year, while today’s data put the same month at +3.9%.'));
add(H2('3.4 Yield-curve factors'));
add(P('Following Lecture 14, we run a principal component analysis of each country’s 1–10 year zero curve, with dates as observations and maturities as variables. To avoid look-ahead, the PCA is refitted every month on all curves up to that month, and signs are normalised so that the first three components are level, slope and curvature. Level explains about 99% of the variance in every country.'));

// ------------------------------------------------------------------ 4 Methodology
add(H1('4. Methodology'));
add(H2('4.1 Evaluation protocol'));
add(B('**Walk-forward.** Every model is refitted each January on rows dated up to the previous month. Because a row’s target is realised one month later, this gap guarantees that all training targets are known when the test year starts (Lecture 10). Shuffled cross-validation is never used; hyperparameters are tuned on the last 20% of each training window.'));
add(B('**Splits.** Out-of-sample predictions start in 2000 (signals from 1993). We treat 2000–2014 as the validation period for model choices and 2015–2026 as the test period, reported separately, with 2021–2024 as the regime of interest.'));
add(B('**Metrics.** Out-of-sample R² against the expanding historical mean (Lecture 2); annualised Sharpe ratio net of 2 bp per unit of notional traded; HAC t-statistics; turnover; drawdown.'));
add(B('**Portfolio construction.** Signals map to positions clip(z, −1, 1) in units of 10% annual risk per country, equally weighted across countries. Model forecasts use the Lecture 5 rule w(t) = argmax{w·μ − (γ/2)w² − κ|w − w(t−1)|}, which only trades when the expected gain exceeds the cost penalty.'));
add(H2('4.2 Layer 1: linear models'));
add(P('We evaluate the signals directly; run a spanning regression of macro-momentum returns on carry and trend returns; compare real-time and revised macro data; and fit pooled OLS and Ridge regressions of next-month volatility-scaled excess returns on carry, trend, curve level and slope (or the PCA factors), with and without the macro signals.'));
add(H2('4.3 Layer 2: deep learning'));
add(P('The feedforward network (Lecture 11) has two ReLU hidden layers of 16 and 8 units with dropout, weight decay and early stopping on validation loss, and averages five random seeds. Its inputs are the Layer 1 signals plus country indicators. The LSTM (Lecture 12) has 8 hidden units and reads the last 12 months of real-time year-over-year growth, year-over-year inflation, carry, trend and past returns, but no hand-built momentum changes. The question is whether memory recovers the information the hand-built signal encodes. Because Lecture 13 warns that lower forecast error need not mean a higher Sharpe ratio, we also train the same network to output a position directly and maximise the Sharpe ratio of its returns (“decision-focused” learning), with and without sign-mirrored training data. A complexity sweep (Lecture 13) fits random ReLU features of the eight signals with ridgeless (minimum-norm) and cross-validated ridge regression, varying the ratio of features to observations c = P/N from 0.1 to 10.'));
add(H2('4.4 Layer 3: reinforcement learning'));
add(P('The Markov decision process has a market state built from the signals and the current position; the action is a target position in {−1, −½, 0, ½, 1}; and the reward is the position’s net return:'));
add(EQ('r(t+1) = n(t) · rx(t+1) − c · |n(t) − n(t−1)| − λ · (a(t) · 0.1/√12)²,   n(t) = a(t) · (0.1/√12) / vol(t)'));
add(P('Because the current position is part of the state and trading is costly, actions change future states; the problem is sequential rather than a bandit (Lecture 16, slide 36). We compare three agents, all refitted every January and deployed greedily: tabular Q-learning with ε-greedy exploration ε(t) = exp(−βt) as taught; a model-based planner that estimates the market-state transition matrix and shrunk expected returns and solves the Bellman equation by value iteration (Lectures 16 and 18); and a deep Q-network that maps continuous signals and the current position to the five action values, trained by fitted Q-iteration with a replay buffer and a frozen target network.'));
add(P('The first version (“v1”) uses 18 market states (macro tercile × trend sign × carry tercile). Diagnosing its behaviour (Section 5.7) led to four modifications, each tested as a switch: **mirror augmentation**, which adds a sign-flipped copy of history so that the agent must learn from the signals rather than from the 30-year drift; a **compact state** (quintile of the combined signal score); **full-information updates**, which exploit the fact that the reward of every action is computable from the data; and **cost-regularised training** at 10 bp. We also train two agents on synthetic data: each January we fit a linear-Gaussian simulator of the market (a VAR(1) for the signals and a linear return equation without intercept) on the training window and train tabular Q-learning and the DQN on 20–30 simulated 25-year histories, the model-based and synthetic-data ideas of Lectures 14 and 16. In total we compare 18 agent variants. The pre-specified rule selects the variant with the highest 2000–2014 validation Sharpe ratio. Finally, a synthetic-data laboratory (Section 5.8) tests the agents on simulated markets with a known signal.'));

// ------------------------------------------------------------------ 5 Results
add(H1('5. Results'));
add(H2('5.1 Signals'));
add(P('Table 2 and Figure 2 show the signal strategies built from real-time data. Carry is the most reliable signal over the full sample (Sharpe 0.40, t = 2.30). Twelve-month macro momentum lost money for two decades, with a 43% drawdown in the bull market, and earned only 0.26 in the test period and 0.17 in 2021–2024. The 3-month variant, which reacts faster to turning points, earned 0.61 and 0.83, the best test-period t-statistic in the study (1.91). The three-signal average has a 2021–24 Sharpe ratio of 0.76 and the smallest test-period drawdown.'));
add(TABLE('signals', 'Signal strategies on real-time data: Sharpe ratio (HAC t-statistic), net of 2 bp', 'Equal-weight US, Germany and UK; positions scaled to 10% annual risk per country. The first window starts in December 1992 after a 36-month standardisation burn-in.', [28, 18, 18, 18, 18]));
add(FIGURE('fig1_cumulative_signals.png', 'Cumulative net returns of the signal strategies from 2000. Shaded: test period.'));
add(H2('5.2 Does macro add value to carry and trend?'));
add(P('Macro momentum loads negatively on carry and positively on trend (Table 3). Its alpha is −0.35% a year over the full sample and 1.4% a year in the test period, with a t-statistic of 1.0. On real-time data, the evidence that macro momentum adds an independent source of return is weak.'));
add(TABLE('spanning', 'Spanning regression of macro-momentum returns on carry and trend returns', 'Monthly net returns, HAC standard errors with 6 lags.', [16, 14, 14, 14, 14, 10, 10]));
add(H2('5.3 Real-time versus revised data'));
add(P('Table 4 is the most important result of the study. Replacing the real-time inputs by today’s revised data, lagged by the usual publication delays, raises the all-country Sharpe ratio of 12-month macro momentum from 0.26 to 0.46 in the test period and from 0.17 to 0.74 in 2021–2024. The effect is concentrated in Germany and the UK (0.15 versus 0.90 in 2021–24); for the US, revisions matter mainly before 2015. A researcher using revised data would conclude that macro momentum was an excellent inflation-regime signal; an investor trading it in real time would have earned little. This is the look-ahead bias of Lecture 2 in its purest form: not a coding error but a data error.'));
add(TABLE('realtime', 'Macro-momentum Sharpe ratio: real-time vintages versus revised data', 'Revised data: today’s series lagged by the publication delay (industrial production 2 months, CPI 1 month). Real-time: ALFRED vintages (US) and OECD revisions-database editions (Germany and UK, from 1999).', [44, 14, 14, 14, 14]));
add(H2('5.4 Are the synthetic returns realistic?'));
add(P('We did not have Bloomberg access to compare with TY, Bund and Gilt futures directly. As an independent check, we compare our synthetic returns with returns approximated from separately published 10-year par yields, using modified duration and convexity. With month-end yields the agreement is very close: correlation 0.98 for the US (Treasury constant-maturity yield) and 0.99 for the UK (Bank of England par yield), with betas of about 1.2 because a 10-year zero has longer duration than a 10-year par bond. With monthly-average yields the correlation falls to 0.68 for both the UK and Germany, so the lower German figure reflects the averaging, not the synthetic returns. The code includes a ready module that runs the same comparison on roll-adjusted front-month futures (TY1, RX1, G 1) as soon as a Bloomberg or Datastream export is added.'));
add(H2('5.5 Forecasting models'));
add(P('Table 5 compares the forecasting models on real-time data. Plain OLS with the macro signals overfits (test R² −6.1%), and Ridge with the macro signals is also below the historical mean in every period. The feedforward network has the highest out-of-sample R² of all models (0.12% in 2000–14, 0.39% in the test period, 0.76% in 2021–24) and a 2021–24 Sharpe ratio of 0.55, but its test-period Sharpe ratio is 0.05, well below carry (0.30) or the signal average (0.38). The LSTM, which must infer momentum from raw sequences, is no better than the historical mean in the test period (R² −0.01%) and negative in Sharpe terms. Adding the PCA curve factors does not help. The network trained on the Sharpe ratio illustrates the drift problem: it earns 0.72 in 2000–14 (t = 2.10) because maximising in-sample Sharpe in a bull market rewards being long, and then loses after 2015 (−0.06). Trained on sign-mirrored data it gives up the inflated validation score (0.38) and generalises better (0.11 in the test period, 0.62 in 2021–24), but still trails the signal average.'));
add(TABLE('forecast', 'Out-of-sample R² (%) and net Sharpe ratio of forecast-based strategies', 'R² against the expanding historical-mean forecast of volatility-scaled returns (not defined for the networks that output positions directly). Positions from the Lecture 5 turnover-penalised rule.', [34, 11, 11, 11, 11, 11, 11]));
add(H2('5.6 Model complexity'));
add(P('Figure 3 repeats the Lecture 13 experiment on our data. Ridgeless regression behaves as the theory predicts near the interpolation threshold: the out-of-sample error explodes as c = P/N approaches 1, driven by small singular values. Unlike the isotropic case in Hastie et al. (2022), we see no benign second descent, because random features built from only eight correlated inputs have low effective rank. Cross-validated ridge stays close to the historical mean but deteriorates slowly as c grows. Sharpe ratios move between −0.45 and 0.16 with no relation to R²: positions depend on the sign and rank of forecasts, not on their scale.'));
add(FIGURE('fig3_complexity_sweep.png', 'Random-feature complexity sweep, test period. Left: out-of-sample R² on a symmetric-log scale. Right: net Sharpe ratio.'));
add(H2('5.7 Reinforcement learning'));
add(P('**Diagnosis.** In 1990–2014 the average volatility-scaled bond return was +0.18 a month, so 14 of 18 market states had positive mean returns in training, and the state means were essentially uncorrelated with those in the test period (correlation 0.06). The v1 agents learned “be long” rather than “follow the signals”: tabular Q-learning v1 has an average position of +0.37 and a beta of 0.44 to a long-only position in 2000–2014, the planner v1 a beta of 0.64. Both lose in 2021–2024 (Sharpe −0.51 and −0.21). This is the over-pruning bias of Lecture 16, a real-data analogue of the “artificial stupidity” in Lecture 17.'));
add(P('**Mirror augmentation removes the bias**: the average position of tabular Q-learning falls from +0.37 to −0.07, and the 2021–24 Sharpe ratio rises from −0.51 to −0.09 for Q-learning and from −0.21 to 0.16 for the planner. But once the drift is removed, little remains. Table 6 reports all 18 variants: test-period Sharpe ratios range from −0.38 to 0.30 and 2021–24 Sharpe ratios from −0.84 to 0.85, and small design changes flip signs (the DQN with mirror augmentation earns −0.49 in 2021–24, the same network ensembled and trained at 10 bp earns 0.20).'));
add(P('**Selection.** The pre-specified rule picks the planner v1, the agent with the highest 2000–2014 Sharpe ratio (0.61). It earns 0.17 in the test period and −0.21 in 2021–2024. Validation in a bull market rewards agents that ride the drift. Selecting instead on validation alpha relative to a long-only position would have picked a DQN that lost in the test period (−0.22). The best ex-post variant (a planner with a 10-year rolling window, 0.85 in 2021–24) had a validation Sharpe of only 0.05 and could not have been chosen in advance. Training on synthetic data from the fitted simulator does not help either (test-period Sharpe −0.06 for tabular Q-learning and −0.08 for the DQN): a simulator fitted to a weak and unstable relationship cannot create information the data do not contain.'));
add(TABLE('rl', 'Reinforcement-learning agents and benchmarks (out-of-sample from 2000, net of 2 bp)', '★ overall choice and • best within each agent family, selected on 2000–2014 Sharpe only. Turnover is average notional traded per country-month.', [40, 13, 12, 12, 11, 12], 16));
add(P('Hyperparameters matter as much as design: changing the exploration decay by a factor of 0.2 or 50 moves the validation Sharpe ratio of ε-greedy Q-learning between −0.01 and 0.40.'));
add(H2('5.8 A synthetic-data laboratory: can these agents learn at all?'));
add(P('Following the simulation approach of Dou, Goldstein and Ji (Lectures 17–18), we generate synthetic bond markets with a known signal: z(t) = 0.95 z(t−1) + e(t), matching the persistence of our combined signal, and y(t+1) = μ + b z(t) + u(t+1), with b set so that the ideal position clip(z, −1, 1) has an annual Sharpe ratio of 0.2, 0.4 or 0.8. Each agent is trained on 25 to 750 asset-years of simulated data (our real training windows average about 75 asset-years) and evaluated on a separate 300-year sample. Figure 4 shows the result. A linear forecast rule estimated by OLS reaches the ideal Sharpe ratio with any sample size. The RL agents learn strong signals (about 0.64 of an ideal 0.77, and 0.31–0.33 of 0.39) but plateau below the ideal, because they must learn a whole value function rather than one slope. For a weak signal (ideal 0.19) they learn little and erratically with 75 asset-years. Our real combined signal implies an ideal Sharpe ratio of roughly 0.2, exactly the region where RL cannot learn reliably.'));
add(FIGURE('fig7_rl_lab.png', 'Synthetic-data laboratory: out-of-sample net Sharpe ratio of each agent trained on simulated markets with a known signal, against the ideal position. Shaded: the amount of training data in our real study.'));
add(P('A second experiment reproduces our real-data diagnosis under controlled conditions (Table 7): the training data contain a bull-market drift (μ = +0.18 per month in volatility units) that is absent in the test data (μ = −0.10). Without mirror augmentation every agent learns to be long (average position 0.8–0.9) and loses; with it, every agent earns close to the ideal.'));
add(TABLE('labdrift', 'Synthetic-data laboratory: drift in training, no drift in testing (true Sharpe 0.4, 75 asset-years)', 'Averages over four simulated training samples (two for the DQN); ideal Sharpe ratio in the test sample ' + T.labdrift.oracle + '.', [34, 16, 16, 18, 16]));
add(H2('5.9 Regimes'));
add(P('Table 8 splits returns by real-time inflation and by the policy cycle (12-month change in the 3-month rate). Trend, the signal average and, to a lesser extent, macro momentum earn their returns when inflation is above 3%, while always-long bonds lose (Figure 5). The k-means regimes of Lecture 15, estimated descriptively on growth and inflation, confirm the pattern: in the high-inflation cluster (centre: growth −0.2%, inflation 6.3%) the signal average has a Sharpe ratio of 1.07, trend 0.84 and macro momentum 0.55. Linear and recurrent forecasting models do worst in high inflation (Ridge −0.62, LSTM −0.96).'));
add(FIGURE('fig5_inflation_regimes.png', 'Sharpe ratio by real-time inflation regime (country-months, out-of-sample from 2000).'));
add(TABLE('regimes', 'Sharpe ratio by regime (country-month returns, out-of-sample from 2000)', 'Inflation regime uses each country’s real-time year-over-year CPI. Policy regime: 12-month change in the 3-month rate above +25 bp (hiking), below −25 bp (cutting), otherwise on hold. k-means regimes are ex post and descriptive.', [28, 12, 12, 12, 12, 12, 12]));
add(H2('5.10 Costs, multiple testing and statistical power'));
add(P('Simple signals are robust to costs: the signal average keeps a test Sharpe ratio of 0.35 at 10 bp and macro momentum 0.22 (Table 11). The RL agents are the most cost-sensitive because they trade two to five times as much.  Across all layers we evaluated 60 distinct variants in the test period. A one-sided Bonferroni test at 5% requires t = 3.14; the best test-period t-statistic is 1.91 (3-month macro momentum).'));
add(P('Why is nothing significant? Table 9 applies the power calculation of Lecture 2. With t ≈ SR · √years, a strategy with a true annual Sharpe ratio of 0.4 would be detected in our 12-year test period only 39% of the time at the 5% level and 4% of the time after the multiple-testing correction; 80% power needs 39 years, or 99 years after correction. Even the large look-ahead effect (Table 10) is not significant: revised data add 5.4% a year to macro momentum in 2021–24, with t = 1.34. Lack of significance here means the sample is too short to tell, not that the signals are worthless; the economic magnitudes and the consistency of the mechanisms across layers carry the argument.'));
add(TABLE('power', 'Statistical power: probability of detecting a true Sharpe ratio, and years of data needed', 'One-sided tests; t ≈ SR · √years. Bonferroni correction for the 60 variants tested (critical t = 3.14).', [16, 20, 22, 20, 22]));
add(TABLE('lookahead', 'Is the look-ahead effect significant? Revised-data minus real-time macro momentum', 'Monthly difference in net returns of the two versions of the 12-month macro-momentum strategy; HAC standard errors.', [34, 14, 30, 22]));
add(TABLE('costs', 'Test-period Sharpe ratio by trading cost (bp per unit of notional)', 'Positions held fixed; only the cost charged changes.', [32, 12, 12, 12, 12, 20]));

// ------------------------------------------------------------------ 6 Discussion
add(H1('6. Discussion'));
add(P('**Data before models.** The largest single effect in this study is not a model choice but a data choice. Moving from revised to real-time macro inputs cut the 2021–24 Sharpe ratio of macro momentum by more than three quarters, far more than any difference between linear models, neural networks and RL agents. The revised series embed information that arrived months or years later, and the 2021–24 episode, with large and fast-moving revisions, is exactly when this matters most.'));
add(P('**What complexity buys.** Each step up in complexity improved one metric and failed another. The feedforward network improved R² but not the test-period Sharpe ratio; the ridgeless sweep had disastrous R² and erratic Sharpe ratios; RL agents fitted the validation period and failed in the test period, and their results were fragile to small design and hyperparameter changes. The common thread is the low signal-to-noise ratio of monthly bond returns: with about 1,200 pooled observations, a model that can represent more patterns mostly represents more noise. The modification that worked consistently, mirror augmentation, encoded an economic prior (do not bet on the drift) rather than adding capacity, and it helped the RL agents, the Sharpe-trained network and every agent in the synthetic laboratory alike. Synthetic data helped only where they carried real structure: in the laboratory, where the simulator was the true model, but not when the simulator was fitted to a weak and unstable relationship.'));
add(P('**Why macro momentum is weak in real time.** First releases of industrial production are noisy and later revised, so a 12-month change in a noisy first release is partly noise. The 3-month version reacts faster to turning points, which may explain why it holds up better, but it was one of several variants and does not clear the multiple-testing bar.'));
add(P('**Limitations.** Synthetic zero-coupon returns approximate but are not futures returns; our yield-based check is strong for the US and UK, and the futures module awaits a Bloomberg export. German and UK signals before 1999 use lagged revised data. The UK 3-month rate on FRED ends in January 2026 and is carried forward. The test period contains one dominant episode (2021–2024), so regime results rest on few independent events. With roughly twelve test years, the study cannot detect Sharpe ratios below about 0.6 with conventional power, so we emphasise economic magnitudes and mechanisms over p-values. Model choices were made on 2000–2014, but the set of variants we explored was influenced by the course material and by what failed, which the multiple-testing count only partly captures.'));
add(P('**Next steps.** Run the futures comparison on a Bloomberg export; replace momentum with consensus surprises around release dates; train the RL agent on an event-level episode structure around CPI and payroll releases, as in Lecture 18; and select RL agents on a validation period that contains both rising and falling yields.'));

// ------------------------------------------------------------------ 7 Conclusion
add(H1('7. Conclusion'));
add(P('Measured as investors actually saw it, macro momentum in G3 government bonds is a weak signal: it lost money for two decades and recovered only partly in the 2021–2024 inflation regime. Built from revised data, the same signal looks excellent, which makes real-time measurement the first-order issue for this question. A simple average of macro, carry and trend remained the best risk-adjusted strategy after costs. Deep learning improved forecast accuracy without improving portfolios, and reinforcement learning taught the most instructive lesson: a naive agent learns the bull-market drift, removing that bias is possible, but what remains is too weak and too fragile for an agent to exploit reliably with thirty years of monthly data.'));

// ------------------------------------------------------------------ References
add(H1('References'));
[
  'Asness, C., T. Moskowitz and L. Pedersen (2013). Value and Momentum Everywhere. Journal of Finance 68(3).',
  'Belkin, M., D. Hsu, S. Ma and S. Mandal (2019). Reconciling modern machine-learning practice and the classical bias–variance trade-off. PNAS 116(32).',
  'Brooks, J. A Half Century of Macro Momentum. AQR Capital Management white paper.',
  'Dou, W., I. Goldstein and Y. Ji. AI-Powered Trading, Algorithmic Collusion, and Price Efficiency; Financial Market Fragility in the Era of AI Planning. Working papers (course Lectures 17–18).',
  'Gu, S., B. Kelly and D. Xiu (2020). Empirical Asset Pricing via Machine Learning. Review of Financial Studies 33(5).',
  'Gürkaynak, R., B. Sack and J. Wright (2007). The U.S. Treasury Yield Curve: 1961 to the Present. Journal of Monetary Economics 54(8).',
  'Hastie, T., A. Montanari, S. Rosset and R. Tibshirani (2022). Surprises in High-Dimensional Ridgeless Least Squares Interpolation. Annals of Statistics 50(2).',
  'James, G., D. Witten, T. Hastie, R. Tibshirani and J. Taylor (2023). An Introduction to Statistical Learning. Springer.',
  'Koijen, R., T. Moskowitz, L. Pedersen and E. Vrugt (2018). Carry. Journal of Financial Economics 127(2).',
  'Mnih, V. et al. (2015). Human-level control through deep reinforcement learning. Nature 518.',
  'Moskowitz, T., Y. Ooi and L. Pedersen (2012). Time Series Momentum. Journal of Financial Economics 104(2).',
  'OECD. Short-term economic statistics revisions database (MEI original release data and revisions), sdmx.oecd.org.',
  'Sutton, R. and A. Barto (2018). Reinforcement Learning: An Introduction, 2nd ed. MIT Press.',
].forEach(r => add(new Paragraph({ children: [new TextRun({ text: r, size: 18 })], spacing: { after: 40 }, indent: { left: 360, hanging: 360 } })));

// ------------------------------------------------------------------ Appendix
add(H1('Appendix: use of generative AI'));
add(P('[Team to complete before submission.] The course policy requires that material produced with generative AI be cited. State here which parts of this project (code, analysis, text, figures, slides) were produced or drafted with AI assistance, which tools were used, and how the team reviewed, verified and revised that material.'));
add(H1('Appendix: reproducibility'));
add(P('All code is in the Project folder; README.md lists the modules. python run_all.py downloads the data, builds the panel and runs every layer, the extensions, the return checks and the figures; this report is rebuilt with python3 report/export_tables.py followed by node report/build_report.js. Every table is generated from the CSV files in results/, so the numbers in the text and the tables come from the same run. To add the futures comparison, place a CSV with columns date, US, DE, UK (roll-adjusted month-end prices of TY1, RX1 and G 1) at data/external/futures_monthly.csv and run python -m src.futures_check.'));

const doc = new Document({
  creator: 'FNCE 237 team', title: 'Macro Momentum in G3 Bond Futures – Final Report',
  styles: {
    default: { document: { run: { font: FONT, size: 22 } } },
    paragraphStyles: [
      { id: 'Title', name: 'Title', basedOn: 'Normal', run: { font: FONT, size: 48, bold: true, color: '1F3864' }, paragraph: { spacing: { before: 0, after: 120 }, keepNext: true } },
      { id: 'Heading1', name: 'Heading 1', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { font: FONT, size: 30, bold: true, color: '1F3864' }, paragraph: { spacing: { before: 320, after: 120 }, keepNext: true, outlineLevel: 0 } },
      { id: 'Heading2', name: 'Heading 2', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { font: FONT, size: 24, bold: true, color: '2E5597' }, paragraph: { spacing: { before: 220, after: 80 }, keepNext: true, outlineLevel: 1 } },
    ],
  },
  numbering: { config: [
    { reference: 'bullets', levels: [{ level: 0, format: LevelFormat.BULLET, text: '•', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] },
    ...numRefs.map(ref => ({ reference: ref, levels: [{ level: 0, format: LevelFormat.DECIMAL, text: '%1.', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] })),
  ] },
  sections: [{
    properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 1440, bottom: 1440, left: 1440, right: 1440 } } },
    footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ children: [PageNumber.CURRENT], size: 18, color: '808080' })] })] }) },
    children: body,
  }],
});
const out = path.join(ROOT, 'Report_Macro_Momentum_G3_Bonds.docx');
Packer.toBuffer(doc).then(buf => { fs.writeFileSync(out, buf); console.log('wrote', out); });
