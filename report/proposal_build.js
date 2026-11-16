const fs = require('fs');
const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType, Table, TableRow, TableCell,
  WidthType, ShadingType, LevelFormat, BorderStyle, Footer, PageNumber,
} = require('docx');

const FONT = 'Calibri';
// inline **bold** and _italic_ markup -> runs
function runs(text) {
  const out = [];
  const re = /(\*\*[^*]+\*\*|_[^_]+_)/g;
  let last = 0, m;
  while ((m = re.exec(text))) {
    if (m.index > last) out.push(new TextRun({ text: text.slice(last, m.index) }));
    const t = m[0];
    if (t.startsWith('**')) out.push(new TextRun({ text: t.slice(2, -2), bold: true }));
    else out.push(new TextRun({ text: t.slice(1, -1), italics: true }));
    last = m.index + t.length;
  }
  if (last < text.length) out.push(new TextRun({ text: text.slice(last) }));
  return out;
}
const P = (t, opts = {}) => new Paragraph({ children: runs(t), spacing: { after: 120 }, ...opts });
const H1 = t => new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(t)] });
const H2 = t => new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(t)] });
const B = (t, level = 0) => new Paragraph({ numbering: { reference: 'bullets', level }, children: runs(t), spacing: { after: 60 } });
let numInst = 0;
const N = items => { const ref = `num${numInst++}`; numRefs.push(ref); return items.map(t => new Paragraph({ numbering: { reference: ref, level: 0 }, children: runs(t), spacing: { after: 60 } })); };
const numRefs = [];
const EQ = t => new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 60, after: 120 }, children: [new TextRun({ text: t, italics: true, font: 'Cambria Math' })] });

const TW = 9360; // 6.5in content width
function T(header, rows, widths) {
  const total = widths.reduce((a, b) => a + b, 0);
  const w = widths.map(x => Math.round(x / total * TW));
  w[w.length - 1] += TW - w.reduce((a, b) => a + b, 0);
  const border = { style: BorderStyle.SINGLE, size: 4, color: 'BFBFBF' };
  const borders = { top: border, bottom: border, left: border, right: border };
  const cell = (t, i, head) => new TableCell({
    width: { size: w[i], type: WidthType.DXA }, borders,
    shading: head ? { type: ShadingType.CLEAR, color: 'auto', fill: 'DCE6F1' } : undefined,
    margins: { top: 60, bottom: 60, left: 100, right: 100 },
    children: [new Paragraph({ children: head ? [new TextRun({ text: t, bold: true })] : runs(t) })],
  });
  return new Table({
    width: { size: TW, type: WidthType.DXA }, columnWidths: w,
    rows: [new TableRow({ tableHeader: true, children: header.map((h, i) => cell(h, i, true)) }),
      ...rows.map(r => new TableRow({ children: r.map((c, i) => cell(c, i, false)) }))],
  });
}
const SP = () => new Paragraph({ children: [], spacing: { after: 60 } });

const body = [];
const add = (...xs) => xs.flat().forEach(x => body.push(x));

// ---------- Title ----------
add(new Paragraph({ heading: HeadingLevel.TITLE, children: [new TextRun('Macro Momentum in G3 Bond Futures')] }));
add(new Paragraph({ alignment: AlignmentType.LEFT, spacing: { after: 60 }, children: [new TextRun({ text: 'From Linear Signals to Sequence Models and Cost-Aware Reinforcement Learning', size: 28, color: '404040' })] }));
add(P('Research project proposal · FNCE 237/537 AI and Data Science in Finance · Fall 2026 · Prof. Winston Dou', { spacing: { after: 60 } }));
add(P('Team: [names] · Draft of 15 November 2026', { spacing: { after: 240 } }));

// ---------- 1 Summary ----------
add(H1('1. Summary'));
add(P('We test whether a real-time growth and inflation momentum signal predicts next-month 10-year government bond excess returns in the US, Germany and the UK, whether it adds value to carry and trend, and whether deep learning and reinforcement learning (RL) turn this weak signal into more value after transaction costs than a linear benchmark.'));
add(P('The project is built in three layers, each answering one question:'));
add(N([
  '**Prediction (linear).** Does a real-time macro-momentum signal predict next-month bond excess returns, and does it add value to carry and trend?',
  '**Deep learning.** Does a feedforward network or an LSTM, fed the raw sequence of real-time macro releases, extract more than hand-built 3- and 12-month changes?',
  '**Reinforcement learning.** Does a cost-aware Q-learning agent that sizes positions sequentially beat a one-step forecast-then-optimise rule on net Sharpe ratio, especially in the 2021–2024 inflation regime?',
]));
add(P('**Contribution.** The signal family is known. Our contribution is real-time (vintage) data, cost-aware evaluation, regime-specific evidence, and a disciplined test of whether model complexity adds economic value. As Lecture 13 puts it, lower prediction MSE need not imply a higher out-of-sample Sharpe ratio. The RL layer is a G3-bond application of suggested course project 3, “Model-Free Q-Learning and Optimal Portfolio Choice (Many Assets)”.'));

// ---------- 2 Motivation ----------
add(H1('2. Motivation and related literature'));
add(P('After 2021, macro data drove bond markets in a way they had not for a decade, and trend strategies whipsawed in 2023–2024. Funds want macro signals that held up in that regime, and they want to know whether machine learning helps or simply overfits.'));
add(H2('2.1 What is known'));
add(B('Brooks, “A Half Century of Macro Momentum” (AQR): growth and inflation trend signals earn positive risk-adjusted returns across asset classes, including government bonds.'));
add(B('Koijen, Moskowitz, Pedersen and Vrugt, “Carry” (Journal of Financial Economics, 2018): carry predicts returns in government bonds and other asset classes.'));
add(B('Asness, Moskowitz and Pedersen, “Value and Momentum Everywhere” (Journal of Finance, 2013) and Moskowitz, Ooi and Pedersen, “Time Series Momentum” (Journal of Financial Economics, 2012): momentum and trend in bond futures.'));
add(B('Gu, Kelly and Xiu, “Empirical Asset Pricing via Machine Learning” (Review of Financial Studies, 2020): neural networks for return prediction; realistic monthly out-of-sample R² is below 1%.'));
add(B('Mnih et al., “Human-level control through deep reinforcement learning” (Nature, 2015): deep Q-networks (DQN), listed in the syllabus but not covered in the slides.'));
add(H2('2.2 Grounding in the course'));
add(T(['Lecture', 'What the project uses'], [
  ['2 – Data, testing, prediction', 'Look-ahead rule (a forecast at t may use only information available at t); the “revised earnings” example, which is our macro-revision problem; out-of-sample R² against the historical mean; HAC t-statistics; multiple testing; power'],
  ['5 – Time series', 'Growth–inflation VAR(1); regularised forecasting; factor timing; forecast-to-weights rule with a turnover penalty'],
  ['10 – Cross-validation', 'Expanding-window walk-forward CV; purging and embargo; untouched final test set'],
  ['11 – Deep learning', 'Feedforward networks, ReLU, mini-batch SGD, backpropagation, early stopping on validation loss'],
  ['12 – RNN and LSTM', 'Sequence models; slide 9 (“inflation accelerating 1→2→3% vs declining 5→4→3%”); rolling input sequences and a naive benchmark'],
  ['13 – Model complexity', 'Double descent, ridgeless regression; MSE vs Sharpe caveat'],
  ['14 – PCA', 'Yield-curve level and slope factors; PCA features feeding a supervised model'],
  ['15 – Clustering', 'k-means macro regimes (optional)'],
  ['16 – Reinforcement learning', 'MDP, Bellman equation, Q-learning, exploration decay, over-pruning bias, model-based vs model-free'],
  ['17–18 – AI trading', '“Artificial stupidity” via over-pruning; AI planning (coupled Q-learning) vs reactive learning; episodes around macro announcements'],
], [28, 72]));
add(P('Not in the slides and therefore cited from the literature above: carry and trend in bond futures, real-time data vintages, DQN and policy gradients, and the “virtue of complexity” argument.', { spacing: { before: 120, after: 120 } }));

// ---------- 3 Data ----------
add(H1('3. Data'));
add(P('All core inputs are free, so data access cannot block the project. Frequency is monthly, decisions are taken at each month-end, and the sample runs from about 1990 to 2025 (shorter where vintages are unavailable).'));
add(T(['Input', 'Source', 'Notes'], [
  ['US growth and inflation releases', 'ALFRED (St. Louis Fed) vintages: industrial production (INDPRO), nonfarm payrolls (PAYEMS), CPI (CPIAUCSL), core CPI (CPILFESL)', 'Use the value as known at each month-end, not the revised series'],
  ['German and UK releases', 'OECD Main Economic Indicators – Original Release Data and Revisions Database (industrial production, CPI); Bundesbank real-time database as a cross-check', 'Check vintage coverage; where it starts late, use first releases with a fixed publication lag as a labelled robustness case'],
  ['Zero-coupon yield curves', 'US: Federal Reserve Gürkaynak–Sack–Wright curves; Germany: Bundesbank Svensson curves; UK: Bank of England nominal curves', 'Used to build synthetic constant-maturity 10-year excess returns and carry'],
  ['Short rates', 'Short end of the same curves (1-month)', 'Funding rate for excess returns'],
  ['Futures (robustness)', 'Bloomberg generic contracts TY1 (US 10y), RX1 (Bund), G 1 (Gilt), if terminal access is available', 'Checks that synthetic returns track tradable returns'],
], [22, 48, 30]));
add(H2('3.1 Synthetic excess returns and carry'));
add(P('For a zero-coupon bond with maturity n years and yield y(n), the one-month excess return of buying a 10-year zero and selling it a month later as a 9 11/12-year bond is:'));
add(EQ('rx(t+1) = 10 · y(10, t) − (10 − 1/12) · y(10 − 1/12, t+1) − y(1/12, t) / 12'));
add(P('Carry is the same expression evaluated with an unchanged curve (all yields at t), i.e. the return earned if yields do not move: yield spread plus roll-down, as in Koijen et al. (2018).'));
add(P('**Real-time alignment.** For every month-end t we keep only the latest vintage published on or before t. Lecture 2 is explicit that a backtest becomes fiction when the model uses information unavailable at decision time; revised macro data is the textbook case.'));

// ---------- 4 Layer 1 ----------
add(H1('4. Layer 1 – Baseline signals and linear prediction'));
add(H2('4.1 Signals (all known at month-end t)'));
add(T(['Signal', 'Definition', 'Expected sign for bonds'], [
  ['Growth momentum', '12-month change in the real-time year-over-year growth of industrial production (and payrolls for the US); 3-month variant as robustness', 'Negative: rising growth → short bonds'],
  ['Inflation momentum', '12-month change in real-time year-over-year CPI inflation; core CPI as robustness', 'Negative: rising inflation → short bonds'],
  ['Macro momentum score', 'Negative of the average of the two standardised signals; z-scores use expanding-window means and volatilities only', 'Positive by construction'],
  ['Carry', 'Synthetic carry from Section 3.1, scaled by bond volatility', 'Positive'],
  ['Trend', 'Sum of the past 12 monthly excess returns (Moskowitz–Ooi–Pedersen)', 'Positive'],
  ['Curve factors', 'Level and slope from a PCA of each country’s curve, fitted inside each training window (Lecture 14)', 'Controls'],
], [20, 55, 25]));
add(H2('4.2 Estimation'));
add(B('Pooled panel predictive regression of rx(i, t+1) on the signals, with country fixed effects, plus a Ridge version with the penalty chosen by walk-forward CV (Lecture 5).'));
add(B('HAC (Newey–West) standard errors, because overlapping signal windows create autocorrelation (Lecture 2).'));
add(B('Spanning test: regress the macro-momentum strategy return on the carry and trend strategy returns; a positive, significant alpha means macro adds value.'));
add(H2('4.3 Benchmark portfolio rule'));
add(P('Forecasts are turned into positions with the Lecture 5 rule, which penalises turnover. This is the benchmark every later layer must beat after costs:'));
add(EQ('w(t) = argmax { w′μ(t) − (γ/2) w′Σ(t) w − κ ‖w − w(t−1)‖₁ }'));
add(P('Positions are capped at ±1 unit of volatility-targeted exposure per country; Σ(t) is a shrunk covariance estimated on past data only.'));

// ---------- 5 Layer 2 ----------
add(H1('5. Layer 2 – Deep learning'));
add(H2('5.1 Feedforward network (Lecture 11)'));
add(B('Inputs: all Layer 1 signals plus country indicators; target: next-month excess return (pooled across the three countries, about 1,200 observations).'));
add(B('Architecture grid: 1–3 hidden layers, 8–32 ReLU units, L2 weight decay, dropout; trained with mini-batch SGD/Adam.'));
add(B('Early stopping on walk-forward validation loss; final prediction is an average across 10 random seeds to reduce variance.'));
add(H2('5.2 LSTM on raw release sequences (Lecture 12)'));
add(P('This is the project’s strongest link to the course. Lecture 12 (slide 9) uses inflation accelerating (1→2→3%) versus declining (5→4→3%) to show why a model needs memory: a static model sees the same 3% and gives the same forecast. That is macro momentum.'));
add(B('Input: the last L = 12 or 24 months of real-time releases (growth, inflation, yields), as rolling sequences in the style of the trading-volume application.'));
add(B('Key test: does the LSTM beat the hand-built 3- and 12-month changes? If not, the hand-built signal already captures what memory adds.'));
add(B('Small LSTM (4–16 hidden units) to respect the sample size; benchmark is the naive “straw man” of a zero or historical-mean forecast.'));
add(H2('5.3 Complexity sweep (Lecture 13, optional)'));
add(P('Random-feature ridge and ridgeless regressions on the signals, varying the ratio of features to observations from 0.1 to 10. We plot both out-of-sample R² and net Sharpe against complexity, and avoid the interpolation threshold where variance explodes.'));
add(P('**Expectation.** With roughly 1,200 pooled monthly observations and a low signal-to-noise ratio, deep models matching the linear model is a legitimate result. Lecture 2 warns that a large out-of-sample R² on monthly returns usually signals contamination.'));

// ---------- 6 Layer 3 ----------
add(H1('6. Layer 3 – Reinforcement learning'));
add(H2('6.1 Why this is a genuine RL problem'));
add(P('Transaction costs make today’s position part of tomorrow’s state, so actions change future states. Lecture 16 (slide 36) makes exactly this distinction: Q-learning traces endogenous state transitions, unlike bandit algorithms. A one-step forecaster ignores this link; the RL agent does not.'));
add(H2('6.2 Environment (Markov decision process)'));
add(T(['Element', 'Specification'], [
  ['State s(t)', 'Macro-momentum score tercile (3) × trend sign (2) × carry tercile (3) × current position (5) = 90 states per country'],
  ['Action a(t)', 'Target position in {−1, −½, 0, +½, +1} units of volatility-targeted exposure'],
  ['Reward r(t+1)', 'a(t) · rx(t+1) − c · |a(t) − a(t−1)| − λ · a(t)² · σ²(t); base cost c = 2 bp per unit turnover, sensitivity 0–10 bp'],
  ['Discount factor', 'γ = 0.95 (monthly), sensitivity 0.9–0.99'],
  ['Experience', 'One Q-table shared across the three countries to triple the data'],
], [22, 78]));
add(H2('6.3 Agents'));
add(N([
  '**Model-free tabular Q-learning (core).** Exactly the update taught in Lecture 16: Q(s,a) ← α[r + γ max Q(s′,a′)] + (1−α)Q(s,a), with ε-greedy exploration ε(t) = exp(−βt). Trained by replaying the training history for many epochs.',
  '**Model-based “planning” agent (extension).** Fit a simple environment model on training data (a growth–inflation–return VAR as in Lecture 5, or a 12-month block bootstrap) and train the agent on thousands of simulated paths. This is the model-based vs model-free contrast of Lecture 16 and the planning vs reactive contrast of Lecture 18.',
  '**Deep Q-network (stretch).** Replace the Q-table with the Section 5.1 network so the state can be continuous; cited from Mnih et al. (2015).',
]));
add(H2('6.4 Benchmarks and diagnostics'));
add(B('Benchmarks: the Lecture 5 forecast-to-weights rule, always-long bonds, and an equal-weight combination of macro, carry and trend.'));
add(B('Over-pruning diagnostic: vary the exploration decay β and check whether the agent locks into “always long bonds”, learned in the 1990–2020 bull market, and fails in 2022. This is the over-pruning bias of Lecture 16 (slide 37) and the “artificial stupidity” result of Lecture 17.'));
add(B('Stretch: an event-level version around CPI and payroll release days using Lecture 18’s episode structure, which lists macro announcements as information events. Requires daily data.'));

// ---------- 7 Evaluation ----------
add(H1('7. Evaluation protocol and regime analysis'));
add(H2('7.1 Sample splits'));
add(T(['Period', 'Use'], [
  ['Start – 2014', 'Training and validation: expanding-window walk-forward CV, refit once a year; all scaling and PCA fitted on training data only'],
  ['2015 – 2025', 'Untouched test set, evaluated once after all choices are frozen'],
  ['2021 – 2024', 'Regime of interest inside the test set: inflation shock and trend whipsaws'],
], [25, 75]));
add(P('A one-month gap (embargo) separates each training block from its validation block, covering macro publication lags. Lecture 10: the embargo length must reflect the features and the prediction horizon. Shuffled K-fold is never used.', { spacing: { before: 120, after: 120 } }));
add(H2('7.2 Metrics'));
add(B('Statistical: out-of-sample R² against the historical mean, R²(OOS) = 1 − Σ(y − ŷ)² / Σ(y − ȳ)² (Lecture 2).'));
add(B('Economic: Sharpe ratio gross and net of costs, turnover, maximum drawdown, correlation with carry and trend, spanning alpha with HAC t-statistic.'));
add(B('Multiple testing: report every model variant tried; judge the best one against a Bonferroni-adjusted bar (Lecture 2).'));
add(H2('7.3 Regimes'));
add(B('High vs low inflation, defined with real-time inflation above or below 3%.'));
add(B('Central-bank hiking vs cutting cycles; pre- vs post-2021.'));
add(B('Optional: k-means clusters of the macro state (Lecture 15) as data-driven regimes.'));

// ---------- 8 Risks, timeline, team ----------
add(H1('8. Risks, timeline and team'));
add(H2('8.1 Risks and mitigations'));
add(T(['Risk', 'Mitigation'], [
  ['The signal is weak', 'Acceptable if documented honestly; the regime analysis carries the story, and power calculations show what effect size the sample can detect'],
  ['Deep models overfit the small sample', 'Small networks, weight decay, early stopping, seed ensembles; a linear model winning is reported as a result'],
  ['RL has too few real transitions (about 400 per country)', 'Pooled Q-table, coarse state grid, model-based training on simulated paths'],
  ['Vintage coverage for Germany and the UK starts late', 'Shorter real-time sample for those countries; first releases with fixed lags as a labelled robustness check'],
  ['Synthetic returns differ from futures', 'Compare with Bloomberg generic futures where available'],
], [35, 65]));
add(H2('8.2 Timeline (presentations 30 November – 7 December)'));
add(T(['Date', 'Milestone'], [
  ['18 Nov', 'Data pipeline: vintages aligned, synthetic returns, carry and trend built'],
  ['21 Nov', 'Layer 1 results: regressions, spanning test, benchmark portfolio'],
  ['24 Nov', 'Layer 2 results: feedforward network and LSTM'],
  ['26 Nov', 'Layer 3 results: tabular Q-learning; model-based agent if time allows'],
  ['28 Nov', 'Slides finished; regime analysis and robustness'],
  ['30 Nov – 7 Dec', 'Presentation; 15-page written report'],
], [22, 78]));
add(H2('8.3 Team split (teams of three to four)'));
add(T(['Member', 'Responsibility'], [
  ['A', 'Data pipeline: vintages, curves, synthetic returns, real-time alignment'],
  ['B', 'Layer 1 and the shared evaluation framework (walk-forward, metrics, regimes)'],
  ['C', 'Layer 2: feedforward network, LSTM, complexity sweep'],
  ['D', 'Layer 3: RL environment, Q-learning and model-based agents'],
], [15, 85]));
add(P('Order of work if time runs short: Layer 1 baseline, then the LSTM, then tabular Q-learning. The complexity sweep, model-based agent, DQN and event-level version are extensions.', { spacing: { before: 120 } }));

const doc = new Document({
  creator: 'FNCE 237 team',
  title: 'Macro Momentum in G3 Bond Futures – Project Proposal',
  styles: {
    default: { document: { run: { font: FONT, size: 22 } } },
    paragraphStyles: [
      { id: 'Title', name: 'Title', basedOn: 'Normal', run: { font: FONT, size: 44, bold: true, color: '1F3864' }, paragraph: { spacing: { before: 0, after: 80 }, keepNext: true } },
      { id: 'Heading1', name: 'Heading 1', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { font: FONT, size: 30, bold: true, color: '1F3864' }, paragraph: { spacing: { before: 300, after: 120 }, keepNext: true, outlineLevel: 0 } },
      { id: 'Heading2', name: 'Heading 2', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { font: FONT, size: 24, bold: true, color: '2E5597' }, paragraph: { spacing: { before: 200, after: 80 }, keepNext: true, outlineLevel: 1 } },
    ],
  },
  numbering: {
    config: [
      { reference: 'bullets', levels: [0, 1].map(l => ({ level: l, format: LevelFormat.BULLET, text: l ? '–' : '•', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720 + 360 * l, hanging: 360 } } } })) },
      ...numRefs.map(ref => ({ reference: ref, levels: [{ level: 0, format: LevelFormat.DECIMAL, text: '%1.', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] })),
    ],
  },
  sections: [{
    properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 1440, bottom: 1440, left: 1440, right: 1440 } } },
    footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ children: [PageNumber.CURRENT], size: 18, color: '808080' })] })] }) },
    children: body,
  }],
});

Packer.toBuffer(doc).then(buf => { fs.writeFileSync(process.argv[2], buf); console.log('wrote', process.argv[2]); });
