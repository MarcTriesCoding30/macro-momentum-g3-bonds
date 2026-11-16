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
add(P("We ask whether rising growth and inflation predict falling government bond prices (“macro momentum”), using only the economic data investors actually saw at each date (real-time data) rather than today’s revised numbers, for 10-year government bonds in the US, Germany and the UK. We compare the signal with the two standard bond signals, carry and trend, and test whether deep learning and reinforcement learning (RL) trade it better after costs. In real time, 12-month macro momentum earned a Sharpe ratio (return per unit of risk) of 0.26 in the 2015–2026 test period and 0.17 in 2021–24; built from revised data, the same signal would have shown 0.46 and 0.74. Nothing is statistically significant, and a power analysis shows why: even a genuinely good strategy (true Sharpe ratio 0.4) would be detected in our test period only 39% of the time. A neural network forecasts slightly better (out-of-sample R² of 0.39%) but does not make more money, and both networks and RL agents trained to maximise returns simply learn that bonds rose for 30 years, unless they are also trained on a sign-flipped (“mirrored”) copy of history. Simulated markets with a known signal show that our RL agents can learn strong signals, but not one as weak as the real one. A simple average of macro, carry and trend remains the best strategy after costs."));
// ------------------------------------------------------------------ 1 Introduction
add(H1('1. Introduction'));
add(P("After 2021, economic news moved government bond markets in a way it had not for a decade. Surprisingly high inflation caused the largest fall in bond prices in modern history, and trend-following strategies (which buy what has been rising) whipsawed in 2023–2024. This raises a practical question for investors who trade by rules: if growth and inflation have been rising, should you bet against bonds? And does that signal add anything to the two standard bond signals, carry (what a bond earns if interest rates do not change) and trend (buying bonds whose prices have risen over the past year)?"));
add(P("The idea is not new. Brooks (AQR) finds that such macro momentum signals have paid off across asset classes, and Koijen, Moskowitz, Pedersen and Vrugt (2018) and Moskowitz, Ooi and Pedersen (2012) establish carry and trend in government bonds. What is new here is that we test the signal using only information investors actually had at each date, after trading costs and separately for the 2021–24 inflation period, and that we compare it with increasingly complex models. Two principles from the course guide the design: a backtest is fiction if it uses information that was not available at the time (look-ahead bias, Lecture 2), and a model that forecasts more accurately does not necessarily make more money (Lecture 13)."));
add(P("**Key terms.** The **Sharpe ratio** is the average annual return divided by its annual volatility, i.e. return per unit of risk; for a single bond signal 0.3–0.5 is respectable and 1.0 is excellent. An **excess return** is a bond’s return minus the return on a 3-month deposit. A **vintage** is the version of an economic statistic as published on a given date: **real-time** data use the vintage available at each date, **revised** data use today’s corrected numbers. **Out-of-sample** means a model is judged on data it was not trained on. A **t-statistic** says how many standard errors an estimate is away from zero; above about 2 is conventionally called significant. One **basis point** (bp) is 0.01%."));
add(P("We organise the study in three layers of increasing complexity, each answering one question:"));
add(N([
  "**Simple signals and linear models.** Does real-time macro momentum predict next month’s bond return, and does it add anything to carry and trend?",
  "**Deep learning.** Can a neural network, or an LSTM (a network with memory that reads the raw monthly data in order), find more in the data than our hand-built signals?",
  "**Reinforcement learning.** Can an agent that learns by trial and error when to buy, sell or hold, taking trading costs into account, beat a simple “forecast, then trade” rule?",
]));
add(P('**Main findings.**'));
add(B("**Data quality matters more than the model.** Built from revised data, 12-month macro momentum earns a Sharpe ratio of 0.74 in 2021–24; built from the numbers investors actually had, it earns 0.17. For Germany and the UK the gap is 0.90 versus 0.15. UK industrial production is revised so heavily that today’s version of the growth signal has a correlation of only 0.38 with what was originally published."));
add(B("**Measured correctly, macro momentum is weak.** The 12-month signal lost money in 1993–2014 (Sharpe ratio −0.28) and earned 0.26 in the test period. A faster version based on 3-month changes does better (0.61 in the test period, 0.83 in 2021–24, t = 1.91), and macro momentum adds 1.4% a year beyond what carry and trend already earn in the test period, but with a t-statistic of only 1.0."));
add(B("**Simple combinations are hard to beat.** An equal-weight average of macro, carry and trend earns 0.38 in the test period and 0.76 in 2021–24, trades least and holds up under higher trading costs."));
add(B("**Deep learning improves forecasts, not profits.** The neural network has the best out-of-sample R² (the share of return variation it predicts on new data: 0.39% in the test period, normal for monthly returns) but a test Sharpe ratio of only 0.05; the LSTM is no better than predicting the historical average. A network trained to maximise the Sharpe ratio directly looks excellent in 2000–14 (0.72) but has only learned that bonds kept rising, and fails after 2015 (−0.06); trained also on a sign-flipped copy of history, it does better (0.11 in the test period, 0.62 in 2021–24). Making the models much larger (a complexity sweep) does not help either."));
add(B("**RL fails in an instructive way.** The simplest agents learn that bonds rose from 1990 to 2014 and stay long, instead of following the signals. Adding a sign-flipped (“mirrored”) copy of history removes this bias, but none of 18 agent variants, including two trained on simulated data, reliably beats the signal average. Experiments in simulated markets explain why: when the signal is strong, our agents capture 80–85% of the best achievable Sharpe ratio, but a signal as weak as the real one is too faint for them to learn from 30 years of data, even though a simple regression finds it immediately."));
add(B("**Nothing is statistically significant, because twelve years of data are too few.** Even a genuinely good strategy with a true Sharpe ratio of 0.4 would show up as significant in our 12-year test period only 39% of the time (4% after correcting for the fact that we tested 60 variants); about 39 years of data would be needed to detect it with 80% probability. Our best t-statistic is 1.91, below the corrected threshold of 3.14."));

// ------------------------------------------------------------------ 2 Literature
add(H1('2. Related literature and course grounding'));
add(P("**Macro momentum.** Brooks (AQR, “A Half Century of Macro Momentum”) builds signals from one-year changes in growth and inflation and finds positive risk-adjusted returns in bonds, currencies, equities and commodities. Because rising growth and inflation are bad news for bonds (they push interest rates up and bond prices down), the bond signal is the negative of macro momentum. **Carry and trend.** Koijen, Moskowitz, Pedersen and Vrugt (2018) show that carry predicts government bond returns; Asness, Moskowitz and Pedersen (2013) and Moskowitz, Ooi and Pedersen (2012) show that bonds that have risen tend to keep rising (momentum, or trend). **Machine learning.** Gu, Kelly and Xiu (2020) show that neural networks improve return prediction, but that even good models explain less than 1% of monthly returns out-of-sample. Mnih et al. (2015) introduce the deep Q-network used in our RL layer. **Real-time data.** The OECD revisions database and ALFRED (the St. Louis Fed’s archive) keep every published version of key economic statistics, so one can reconstruct what was known on each date."));
add(P("From the course we use the rule against look-ahead bias, out-of-sample R², HAC t-statistics and multiple-testing corrections (Lecture 2); the cost-aware trading rule (Lecture 5); walk-forward validation (Lecture 10); feedforward networks and LSTMs (Lectures 11–12); double descent (Lecture 13); yield-curve PCA (Lecture 14); k-means clustering (Lecture 15); Q-learning and model-based planning (Lecture 16); and Dou, Goldstein and Ji’s work on how RL agents can learn the wrong lessons (Lectures 17–18). The RL layer builds on suggested course project 3, “Model-Free Q-Learning and Optimal Portfolio Choice”."));

// ------------------------------------------------------------------ 3 Data
add(H1('3. Data'));
add(H2('3.1 Sources'));
add(P("All data are free. To compute bond returns we use zero-coupon yield curves (the interest rate for each maturity) from the Federal Reserve (Gürkaynak–Sack–Wright), the Bundesbank and the Bank of England, and 3-month interest rates from FRED. For the US, industrial production, payrolls and CPI come from ALFRED, taking the version available at every month-end since 1988. For Germany and the UK we use every monthly edition of the OECD revisions database since February 1999 (334 editions of industrial production and consumer prices). Before 1999, and as a comparison throughout, we also build the signals from today’s revised data (Eurostat, Bundesbank and ONS), delayed by the usual publication lag (two months for industrial production, one month for CPI)."));
add(H2('3.2 Returns, carry and trend'));
add(P("Without futures prices (we had no Bloomberg access), we compute the return of a 10-year zero-coupon bond (a bond that makes a single payment at maturity) directly from the yield curves. The bond is bought at the end of month t and sold a month later, when it has 9 11/12 years left; subtracting the 3-month interest rate gives the excess return:"));
add(EQ('rx(t+1) = 10 · y(10, t) − (10 − 1/12) · y(10 − 1/12, t+1) − rf(t) / 12'));
add(P("Carry is the return the same bond would earn if the yield curve did not move: the extra yield of a 10-year bond over cash plus the gain from “rolling down” the curve as the bond ages. Trend is the sum of the past twelve monthly excess returns. To compare countries fairly, every position is scaled to 10% annual risk, using the volatility of the past 36 months. Table 1 summarises the data. Section 5.4 checks that these computed returns match returns from independently published yields."));
add(TABLE('data', 'The monthly panel', 'Excess returns are synthetic 10-year zero-coupon returns in excess of the 3-month rate. Share real-time: months in which every macro input comes from a vintage available at the time (US CPI vintages lack enough history before 1994; German and UK editions start in 1999).', [10, 22, 9, 13, 13, 10, 16, 11]));
add(H2('3.3 Real-time macro signals'));
add(P("Growth momentum is how much year-over-year industrial-production growth has changed over the past 12 months (is the economy accelerating or slowing?); inflation momentum is the same for CPI inflation. A version using 3-month changes was specified in advance as a variant. At every month-end we take the latest data edition published by that date and compute the signal entirely from that edition, so that both the latest value and the value it is compared with are what investors saw at the time. Each signal is standardised (expressed in standard deviations from its average) using only past data, and the macro score is minus the average of the growth and inflation signals, so a positive score means buy bonds. Figure 1 shows how far real-time and revised US growth momentum can diverge, most visibly in 2004 and 2008."));
add(FIGURE('fig6_us_realtime_vs_revised.png', 'US growth momentum as published at each month-end (ALFRED vintages) versus today’s revised data with a publication lag.'));
add(P("As a check, we compare our German and UK signals for 2013–2024 with an independent copy of the same historical editions held in ALFRED: correlations are 0.99–1.00. Revised data are much further away, especially for UK growth (correlation 0.38): in March 2015, UK industrial production was reported to be growing at +0.6% a year, while today’s data put the same month at +3.9%."));
add(H2('3.4 Yield-curve factors'));
add(P("Following Lecture 14, we summarise each country’s yield curve (yields from 1 to 10 years) with principal component analysis (PCA), which reduces it to three numbers: the overall level of rates, the slope (long minus short rates) and the curvature. To avoid look-ahead, the PCA is redone every month using only past curves. The level alone explains about 99% of the movements in every country."));

// ------------------------------------------------------------------ 4 Methodology
add(H1('4. Methodology'));
add(H2('4.1 Evaluation protocol'));
add(B("**Walk-forward testing.** Every model is re-estimated each January using only data up to the previous month, then used for the following year. Because each row’s target is next month’s return, this one-month gap ensures the model never sees a return that was not yet known (Lecture 10). Data are never shuffled, and settings such as network size are tuned on the last 20% of each training window."));
add(B("**Time periods.** Signals start in 1993 and model forecasts in 2000. We use 2000–2014 to make all modelling choices (the validation period) and keep 2015–2026 as an untouched test period, with 2021–2024, the inflation shock, reported separately."));
add(B("**How we measure success.** Out-of-sample R² compares each model’s forecasts with simply predicting the historical average return (Lecture 2): positive means the model forecasts better. The main measure is the annual Sharpe ratio after trading costs of 2 bp of the amount traded. We also report HAC t-statistics (which allow for returns being correlated over time), turnover (how much is traded) and drawdown (the largest loss from a previous peak)."));
add(B("**From signals to positions.** A signal z, measured in standard deviations, becomes the position clip(z, −1, 1): fully long at +1 or above, fully short at −1 or below, in units of 10% annual risk per country, with the three countries equally weighted. Model forecasts are turned into positions with the Lecture 5 rule w(t) = argmax{w·μ − (γ/2)w² − κ|w − w(t−1)|}, which weighs expected return μ against risk (γ) and trading costs (κ), so the model only trades when the expected gain exceeds the cost."));
add(H2('4.2 Layer 1: linear models'));
add(P("We first trade the signals directly. A spanning regression then asks whether macro momentum earns anything beyond what carry and trend already explain (its alpha). We compare real-time with revised macro data, and fit pooled linear regressions (OLS, and Ridge, which shrinks coefficients to reduce overfitting) of next month’s return on carry, trend and the yield-curve factors, with and without the macro signals."));
add(H2('4.3 Layer 2: deep learning'));
add(P("The feedforward neural network (Lecture 11) has two hidden layers of 16 and 8 units and the usual safeguards against overfitting (dropout, weight decay and early stopping, i.e. stopping training when performance on held-out data stops improving); we average five copies trained from different random starting points. Its inputs are the Layer 1 signals plus an indicator for each country. The LSTM (Lecture 12), a network with memory, reads the last 12 months of raw real-time growth, inflation, carry, trend and returns, but not the hand-built momentum signals: the question is whether it can work out momentum by itself. Because a better forecast need not make more money (Lecture 13), we also train the same network to output a position directly and to maximise the Sharpe ratio of the resulting returns, with and without mirrored training data (a sign-flipped copy of history in which every signal and return is multiplied by −1, so that a market that simply rose cannot be learned as a free lunch). Finally, a complexity sweep (Lecture 13) builds random nonlinear transformations of the eight signals and varies their number from 0.1 to 10 times the number of observations, to see whether much larger models help."));
add(H2('4.4 Layer 3: reinforcement learning'));
add(P("Reinforcement learning treats trading as a sequence of decisions. Each month the agent observes the market state (built from the signals) and its current position, chooses a target position from {−1, −½, 0, ½, 1}, and receives as reward the position’s return minus trading costs (and, optionally, a risk penalty):"));
add(EQ('r(t+1) = n(t) · rx(t+1) − c · |n(t) − n(t−1)| − λ · (a(t) · 0.1/√12)²,   n(t) = a(t) · (0.1/√12) / vol(t)'));
add(P("Because today’s position determines tomorrow’s trading costs, each decision affects the next one; this is what makes it an RL problem rather than a series of independent bets (Lecture 16). We compare three agents, all re-trained every January. **Tabular Q-learning** learns from experience the value of each action in each state, exploring at random early on, as taught in the course. The **planner** first estimates how the market moves between states and what each state returns, then computes the best policy (value iteration, Lectures 16 and 18). The **deep Q-network** (DQN) replaces the table with a neural network, so it can use the signals as continuous numbers rather than buckets."));
add(P("The first version (“v1”) uses 18 market states, formed by bucketing the macro, trend and carry signals. Its behaviour (Section 5.7) led us to test four modifications: **mirror augmentation**, the sign-flipped copy of history described above, which forces the agent to learn from the signals rather than from the 30-year rise in bond prices; a **compact state** with five buckets of the combined signal; **full-information updates**, which use the fact that the reward of every possible action, not just the one taken, can be computed from the data; and training with higher costs (10 bp). We also train two agents on simulated data: each January we fit a simple statistical model of the market to the training data and let the agents learn on 20–30 simulated 25-year histories (Lectures 14 and 16). In total we compare 18 agent variants; the one with the best 2000–2014 Sharpe ratio is fixed in advance as our RL choice. Finally, a synthetic-data laboratory (Section 5.8) tests the agents in simulated markets where the true signal is known."));

// ------------------------------------------------------------------ 5 Results
add(H1('5. Results'));
add(H2('5.1 Signals'));
add(P("Table 2 and Figure 2 show the signals traded on real-time data. Carry is the most reliable over the full sample (Sharpe ratio 0.40, t = 2.30). Twelve-month macro momentum lost money for two decades, with a 43% drawdown during the long rise in bond prices, and earned only 0.26 in the test period and 0.17 in 2021–2024. The 3-month version, which reacts faster when the economy turns, earned 0.61 and 0.83, the highest test-period t-statistic in the study (1.91). The average of the three signals has a 2021–24 Sharpe ratio of 0.76 and the smallest test-period drawdown."));
add(TABLE('signals', 'Signal strategies on real-time data: Sharpe ratio (HAC t-statistic), net of 2 bp', 'Equal-weight US, Germany and UK; positions scaled to 10% annual risk per country. The first window starts in December 1992 after a 36-month standardisation burn-in.', [28, 18, 18, 18, 18]));
add(FIGURE('fig1_cumulative_signals.png', 'Cumulative net returns of the signal strategies from 2000. Shaded: test period.'));
add(H2('5.2 Does macro add value to carry and trend?'));
add(P("Does macro momentum earn anything that carry and trend do not already capture? We regress its returns on theirs (Table 3). Macro momentum tends to move against carry and with trend. What is left over, its alpha, is −0.35% a year over the full sample and +1.4% a year in the test period, with a t-statistic of 1.0. On real-time data, the evidence that macro momentum is a separate source of return is weak."));
add(TABLE('spanning', 'Spanning regression of macro-momentum returns on carry and trend returns', 'Monthly net returns, HAC standard errors with 6 lags.', [16, 14, 14, 14, 14, 10, 10]));
add(H2('5.3 Real-time versus revised data'));
add(P("Table 4 is the most important result of the study. Replacing the real-time inputs with today’s revised data (delayed by the usual publication lag) raises the Sharpe ratio of 12-month macro momentum from 0.26 to 0.46 in the test period and from 0.17 to 0.74 in 2021–2024. The effect comes mainly from Germany and the UK (0.15 versus 0.90 in 2021–24); for the US, revisions matter mainly before 2015. A researcher using revised data would conclude that macro momentum was an excellent signal for inflationary periods; an investor trading it at the time would have earned little. This is look-ahead bias (Lecture 2) in its purest form: not a coding mistake, but data that contain information nobody had at the time."));
add(TABLE('realtime', 'Macro-momentum Sharpe ratio: real-time vintages versus revised data', 'Revised data: today’s series lagged by the publication delay (industrial production 2 months, CPI 1 month). Real-time: ALFRED vintages (US) and OECD revisions-database editions (Germany and UK, from 1999).', [44, 14, 14, 14, 14]));
add(H2('5.4 Are the synthetic returns realistic?'));
add(P("We did not have Bloomberg access to compare with actual Treasury, Bund and Gilt futures. Instead, we compare our computed returns with returns approximated from separately published 10-year yields. With end-of-month yields the match is very close: correlation 0.98 for the US and 0.99 for the UK (our returns move about 1.2 times as much, because a zero-coupon bond is more sensitive to interest rates than a coupon-paying bond). For Germany only monthly-average yields are available, and averaging blurs monthly returns: the correlation is 0.68, but the UK also gives 0.68 when we use its averages, so the lower German figure reflects the averaging, not our returns. The code includes a ready module that runs the same comparison on futures prices once a Bloomberg export is added."));
add(H2('5.5 Forecasting models'));
add(P("Table 5 compares the forecasting models. Plain linear regression with the macro signals overfits badly (test R² −6.1%, i.e. far worse than predicting the average), and Ridge is also below the historical average in every period. The neural network has the highest out-of-sample R² of all models (0.12% in 2000–14, 0.39% in the test period, 0.76% in 2021–24) and a 2021–24 Sharpe ratio of 0.55, but its test-period Sharpe ratio is 0.05, well below carry (0.30) or the signal average (0.38). The LSTM, which must work out momentum from the raw data, is no better than the historical average (R² −0.01%) and loses money. Adding the yield-curve factors does not help. The network trained to maximise the Sharpe ratio shows the drift problem clearly: it earns 0.72 in 2000–14 (t = 2.10) because, while bonds kept rising, the easiest way to a high Sharpe ratio was to stay long; it then loses after 2015 (−0.06). Trained also on mirrored data, it gives up the inflated 2000–14 score (0.38) and does better afterwards (0.11 in the test period, 0.62 in 2021–24), but still trails the signal average."));
add(TABLE('forecast', 'Out-of-sample R² (%) and net Sharpe ratio of forecast-based strategies', 'R² against the expanding historical-mean forecast of volatility-scaled returns (not defined for the networks that output positions directly). Positions from the Lecture 5 turnover-penalised rule.', [34, 11, 11, 11, 11, 11, 11]));
add(H2('5.6 Model complexity'));
add(P("Figure 3 repeats the “double descent” experiment of Lecture 13 on our data: we make the model larger and larger relative to the data, measured by c = P/N (parameters per observation). Without any penalty on large coefficients (“ridgeless” regression), the forecast error explodes as the number of parameters approaches the number of observations (c = 1), as the theory predicts. Unlike in the textbook case (Hastie et al., 2022), the error does not come back down for even larger models, because our eight inputs are highly correlated and contain too little independent information to spread across many features. With a ridge penalty the model stays close to the historical average but slowly gets worse. Sharpe ratios jump between −0.45 and 0.16 with no relation to R², because trading depends on the direction of the forecasts, not their size."));
add(FIGURE('fig3_complexity_sweep.png', 'Random-feature complexity sweep, test period. Left: out-of-sample R² on a symmetric-log scale. Right: net Sharpe ratio.'));
add(H2('5.7 Reinforcement learning'));
add(P("**Diagnosis.** From 1990 to 2014 bond prices rose almost steadily: the average risk-scaled monthly return was +0.18, 14 of the 18 market states had positive average returns in training, and which states did well in training said nothing about which did well later (correlation 0.06). The v1 agents therefore learned “be long” rather than “follow the signals”. Tabular Q-learning v1 held an average position of +0.37 and had a beta of 0.44 to simply holding bonds in 2000–2014 (it moved 0.44% for every 1% move of a buy-and-hold position); the planner’s beta was 0.64. Both lose in 2021–2024 (Sharpe ratios −0.51 and −0.21). This is the over-pruning bias of Lecture 16 (the agent stops trying actions that looked bad early on) and a real-data example of the “artificial stupidity” of Lecture 17."));
add(P("**Mirror augmentation removes the bias.** Training also on the sign-flipped copy of history moves Q-learning’s average position from +0.37 to −0.07 and lifts the 2021–24 Sharpe ratio from −0.51 to −0.09 for Q-learning and from −0.21 to 0.16 for the planner. But once the drift is gone, little remains. Table 6 reports all 18 variants: test-period Sharpe ratios range from −0.38 to 0.30 and 2021–24 Sharpe ratios from −0.84 to 0.85, and small design changes flip the sign (the DQN with mirroring earns −0.49 in 2021–24; the same network averaged over several training runs and trained at 10 bp earns 0.20)."));
add(P("**Selection.** Our rule, fixed in advance, picks the variant with the best 2000–2014 Sharpe ratio: the planner v1 (0.61). It earns 0.17 in the test period and −0.21 in 2021–2024, because a validation period in a bull market rewards agents that simply ride the rise. Selecting instead on performance beyond buy-and-hold would have picked a DQN that lost in the test period (−0.22). The best variant after the fact (a planner trained on a 10-year rolling window, 0.85 in 2021–24) had a 2000–14 Sharpe ratio of only 0.05, so nobody could have picked it in advance. Training on simulated data does not help either (test-period Sharpe ratios −0.06 for tabular Q-learning and −0.08 for the DQN): a simulator fitted to a weak and unstable relationship cannot create information the real data do not contain."));
add(TABLE('rl', 'Reinforcement-learning agents and benchmarks (out-of-sample from 2000, net of 2 bp)', 'Q = tabular Q-learning; Plan = planner; DQN = deep Q-network. 18 states = macro, trend and carry each in buckets; combo5 = five buckets of the combined signal; mirror = trained also on sign-flipped history; full-info = learns from the reward of every action; ensemble x3 = average of three trained networks; 10y window = trained on the last 10 years only. ★ overall choice and • best within each agent family, selected on 2000–2014 Sharpe only. Turnover = average amount traded per country-month.', [40, 13, 12, 12, 11, 12], 16));
add(P("Settings matter as much as design: making Q-learning’s random exploration fade 5 times more slowly or 50 times faster moves its 2000–14 Sharpe ratio anywhere between −0.01 and 0.40."));
add(H2('5.8 A synthetic-data laboratory: can these agents learn at all?'));
add(P("Do the agents fail because they are badly built, or because the signal is too weak? To find out, we follow the simulation approach of Dou, Goldstein and Ji (Lectures 17–18) and create artificial bond markets in which we know the true signal. The signal moves slowly, like our real combined signal (z(t) = 0.95 z(t−1) + e(t)), and next month’s return is y(t+1) = μ + b z(t) + u(t+1), where u is random noise and b is chosen so that the ideal position clip(z, −1, 1) has an annual Sharpe ratio of 0.2, 0.4 or 0.8. Each agent is trained on 25 to 750 asset-years of simulated data (our real training windows average about 75: three countries times about 25 years) and evaluated on a separate 300 years of simulated data, long enough that luck plays no role. Figure 4 shows the result. A simple linear regression reaches the ideal Sharpe ratio with any amount of data. The RL agents learn strong signals (about 0.64 out of an ideal 0.77, and 0.31–0.33 out of 0.39) but stay below the ideal, because they must learn the value of every action in every state rather than a single slope. A weak signal (ideal 0.19) they learn only a little, and erratically, from 75 asset-years. Our real combined signal implies an ideal Sharpe ratio of roughly 0.2, exactly the region where RL cannot learn reliably."));
add(FIGURE('fig7_rl_lab.png', 'Synthetic-data laboratory: out-of-sample net Sharpe ratio of each agent trained on simulated markets with a known signal, against the ideal position. Shaded: the amount of training data in our real study.'));
add(P("A second experiment recreates our real-data problem under controlled conditions (Table 7): the simulated training data contain a steady upward drift like 1990–2014 (μ = +0.18 a month in risk units) that disappears in the test data (μ = −0.10). Without mirroring, every agent learns to stay long (average position 0.8–0.9) and loses money; with mirroring, every agent earns close to the ideal."));
add(TABLE('labdrift', 'Synthetic-data laboratory: drift in training, no drift in testing (true Sharpe 0.4, 75 asset-years)', 'Averages over four simulated training samples (two for the DQN); ideal Sharpe ratio in the test sample ' + T.labdrift.oracle + '.', [34, 16, 16, 18, 16]));
add(H2('5.9 Regimes'));
add(P("Table 8 splits returns by real-time inflation (above or below 3%) and by whether central banks are raising or cutting rates (the 12-month change in the 3-month rate). Trend, the signal average and, to a lesser extent, macro momentum earn their returns when inflation is above 3%, while simply holding bonds loses. Grouping months into regimes by growth and inflation with k-means clustering (Lecture 15) confirms the pattern: in the high-inflation group (average growth −0.2%, inflation 6.3%) the signal average has a Sharpe ratio of 1.07, trend 0.84 and macro momentum 0.55. The linear and LSTM forecasting models do worst in high inflation (Ridge −0.62, LSTM −0.96)."));
add(TABLE('regimes', 'Sharpe ratio by regime (country-month returns, out-of-sample from 2000)', 'Inflation regime uses each country’s real-time year-over-year CPI. Policy regime: 12-month change in the 3-month rate above +25 bp (hiking), below −25 bp (cutting), otherwise on hold. k-means regimes are ex post and descriptive.', [28, 12, 12, 12, 12, 12, 12]));
add(H2('5.10 Costs, multiple testing and statistical power'));
add(P("The simple signals hold up under higher trading costs: at 10 bp the signal average still has a test Sharpe ratio of 0.35 and macro momentum 0.22. The RL agents suffer most because they trade two to five times as much. Across all layers we tested 60 strategy variants. When many strategies are tested, some look good by luck, so the Bonferroni correction raises the bar for significance from t = 1.645 to t = 3.14. Our best test-period t-statistic is 1.91 (3-month macro momentum)."));
add(P("Why is nothing significant? Table 9 applies the power calculation of Lecture 2 (power is the probability that a test detects an effect that really exists). The t-statistic grows only with the square root of the number of years (t ≈ SR · √years), so a strategy with a true Sharpe ratio of 0.4 would be detected in our 12-year test period only 39% of the time, and 4% of the time after the multiple-testing correction; detecting it with 80% probability would need 39 years of data, or 99 years after correction. Even the large look-ahead effect is not significant: revised data add 5.4% a year to macro momentum in 2021–24, with t = 1.34. “Not significant” here means the sample is too short to tell, not that the signals are worthless; the size of the effects, and the fact that the same mechanisms show up in every layer, carry the argument."));
add(TABLE('power', 'Statistical power: probability of detecting a true Sharpe ratio, and years of data needed', 'One-sided tests; t ≈ SR · √years. Bonferroni correction for the 60 variants tested (critical t = 3.14).', [16, 20, 22, 20, 22]));

// ------------------------------------------------------------------ 6 Discussion
add(H1('6. Discussion'));
add(P("**Data before models.** The biggest effect in this study comes not from choosing a model but from choosing data. Moving from revised to real-time inputs cut the 2021–24 Sharpe ratio of macro momentum by more than three quarters, far more than any difference between linear models, neural networks and RL agents. Revised data contain information that arrived months or years later, and 2021–24, with large and fast revisions, is exactly when this matters most."));
add(P("**What complexity buys.** Each step up in complexity improved one measure and failed another. The neural network forecast better but did not make more money; the very large models of the complexity sweep forecast badly and traded erratically; the RL agents fitted 2000–14 and failed afterwards, and small design changes flipped their results. The common cause is that monthly bond returns are mostly noise: with about 1,200 observations, a more flexible model mostly learns more noise. The one change that helped consistently, mirror augmentation, added no flexibility; it built in an economic belief (do not bet on the past drift), and it helped the RL agents, the Sharpe-trained network and every agent in the laboratory alike. Simulated data helped only when the simulator was the true model (in the laboratory), not when it was fitted to a weak and unstable real relationship."));
add(P("**Why macro momentum is weak in real time.** First releases of industrial production are noisy and later revised, so a 12-month change in a noisy first release is partly noise. The 3-month version reacts faster when the economy turns, which may explain why it holds up better, but it was one of several variants and does not pass the multiple-testing bar."));
add(P("**Limitations.** Returns computed from yield curves approximate, but are not, futures returns; our check against published yields is strong for the US and UK, and the futures comparison awaits a Bloomberg export. German and UK signals before 1999 use delayed revised data. The UK 3-month rate on FRED ends in January 2026 and is carried forward. The test period is dominated by one episode (2021–2024), so regime results rest on few independent events. With about twelve test years, the study cannot reliably detect Sharpe ratios below about 0.6, so we focus on the size of effects and on mechanisms rather than p-values. All model choices were made on 2000–2014, but which variants we tried was influenced by the course material and by what failed, which the multiple-testing count only partly captures."));
add(P("**Next steps.** Run the futures comparison on a Bloomberg export; replace momentum with surprises relative to economists’ forecasts on release dates; train the RL agent around individual CPI and payroll releases, as in Lecture 18; and select RL agents on a validation period that contains both rising and falling bond prices."));

// ------------------------------------------------------------------ 7 Conclusion
add(H1('7. Conclusion'));
add(P("Measured with the data investors actually had, macro momentum in G3 government bonds is a weak signal: it lost money for two decades and recovered only partly in the 2021–2024 inflation period. Built from revised data, the same signal looks excellent, which makes real-time measurement the most important issue for this question. A simple average of macro, carry and trend remained the best strategy after costs. Deep learning improved forecasts without improving profits, and reinforcement learning taught the most instructive lesson: a naive agent simply learns that bonds kept rising; removing that bias is possible, but what remains is too weak and too unstable for an agent to exploit reliably with thirty years of monthly data."));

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
