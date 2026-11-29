// Presentation deck. Run from Project/:  python3 report/export_deck_data.py && node report/build_deck.js
const path = require('path');
const fs = require('fs');
const pptxgen = require('pptxgenjs');
// Optional: path to the pptx skill's apply_theme.js (writes theme colours); skipped if unavailable.
let applyTheme = async () => console.warn('APPLY_THEME not set: theme colours not applied');
try { if (process.env.APPLY_THEME) ({ applyTheme } = require(process.env.APPLY_THEME)); } catch (e) { console.warn(e.message); }

const ROOT = path.resolve(__dirname, '..');
const D = JSON.parse(fs.readFileSync(path.join(__dirname, 'deck_data.json'), 'utf8'));
const FIG = n => path.join(ROOT, 'results', 'figures', n);
const OUT = path.join(ROOT, 'Presentation_Macro_Momentum_G3_Bonds.pptx');

const HEX = { navy: '14213D', ink: '1B2533', slate: '5B6577', mist: 'EEF2F7', amber: 'E09F3E', teal: '2A9D8F',
  red: 'B23A48', grid: 'D9DEE6', white: 'FFFFFF', steel: '6C8EAD' };
const THEME = { name: 'Bond Macro', headFontFace: 'Cambria', bodyFontFace: 'Calibri',
  colors: { dk1: HEX.ink, lt1: HEX.white, dk2: HEX.navy, lt2: HEX.mist, accent1: HEX.amber, accent2: HEX.teal,
    accent3: HEX.red, accent4: HEX.steel, accent5: '9AA5B4', accent6: '335C67', hlink: '2A6FB0', folHlink: '6B4E9B' } };

const pres = new pptxgen();
pres.layout = 'LAYOUT_16x9';           // 10 x 5.625 in
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
pres.title = 'Data Before Models';
pres.author = 'FNCE 237 team';
const C = pres.SchemeColor;

// ---------------------------------------------------------------- layouts
pres.defineSlideMaster({
  title: 'TITLE_DARK', background: { color: HEX.navy },
  objects: [
    { placeholder: { options: { name: 'title', type: 'title', x: 0.6, y: 1.5, w: 8.8, h: 1.3, fontFace: 'Cambria', fontSize: 38, bold: true, color: C.background1, valign: 'bottom', align: 'left' }, text: '' } },
    { placeholder: { options: { name: 'body', type: 'body', x: 0.6, y: 2.95, w: 8.8, h: 2.2, fontFace: 'Calibri', fontSize: 18, color: 'CADCFC', valign: 'top' }, text: '' } },
  ],
});
pres.defineSlideMaster({
  title: 'CONTENT', background: { color: HEX.white },
  objects: [
    { placeholder: { options: { name: 'title', type: 'title', x: 0.5, y: 0.25, w: 9.0, h: 0.88, fontFace: 'Cambria', fontSize: 24, bold: true, color: C.text2, valign: 'middle', align: 'left', margin: 0 }, text: '' } },
  ],
  slideNumber: { x: 9.1, y: 5.2, w: 0.5, h: 0.3, fontFace: 'Calibri', fontSize: 10, color: '8A93A3' },
});

let secName = '';
function section(t) { pres.addSection({ title: t }); secName = t; }
function slide(master, title, notes) {
  const s = pres.addSlide({ masterName: master, sectionTitle: secName });
  if (title) s.addText(title, { placeholder: 'title' });
  if (notes) s.addNotes(notes);
  return s;
}
function source(s, t) {
  s.addText(t, { x: 0.5, y: 5.2, w: 8.4, h: 0.3, fontSize: 10, color: '8A93A3', isTextBox: true, margin: 0, objectName: 'source' });
}
function stat(s, x, y, w, big, label, color) {
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h: 1.55, fill: { color: HEX.mist }, line: { color: HEX.mist }, rectRadius: 0.08, objectName: 'stat card' });
  s.addText(big, { x: x + 0.15, y: y + 0.1, w: w - 0.3, h: 0.8, fontFace: 'Cambria', fontSize: 34, bold: true, color: color || C.accent1, isTextBox: true, margin: 0, objectName: 'stat value' });
  s.addText(label, { x: x + 0.15, y: y + 0.88, w: w - 0.3, h: 0.6, fontSize: 12, color: C.text1, isTextBox: true, margin: 0, valign: 'top', objectName: 'stat label' });
}
function bullets(s, items, x, y, w, h, size = 15) {
  s.addText(items.map((t, i) => ({ text: t, options: { bullet: true, breakLine: i < items.length - 1 } })),
    { x, y, w, h, fontSize: size, color: C.text1, valign: 'top', paraSpaceAfter: 6, isTextBox: true, objectName: 'bullets' });
}
const AX = { catAxisLabelColor: HEX.slate, valAxisLabelColor: HEX.slate, catAxisLabelFontSize: 10, valAxisLabelFontSize: 10,
  catAxisLabelFontFace: '+mn-lt', valAxisLabelFontFace: '+mn-lt', valGridLine: { color: HEX.grid, size: 0.5 }, catGridLine: { style: 'none' },
  legendFontFace: '+mn-lt', legendFontSize: 11, legendColor: HEX.slate, dataLabelFontFace: '+mn-lt', dataLabelFontSize: 9, dataLabelColor: HEX.ink };

// ---------------------------------------------------------------- 1 title
section('Opening');
let s = slide('TITLE_DARK', null, 'Two questions. Does macro momentum in government bonds survive when you only use the data investors actually had? And when deep learning and reinforcement learning are asked to trade it, what do they actually learn? Our answer to the second is the main contribution: the models learned the regime, not the signal.');
s.addText('Data Before Models', { placeholder: 'title' });
s.addText('Real-time macro momentum in G3 government bonds, and what deep learning and reinforcement learning actually learn from it\nFNCE 237/537 · Prof. Winston Dou · Fall 2026', { placeholder: 'body' });

// ---------------------------------------------------------------- 1a the question
s = slide('CONTENT', 'The question: does the direction of the economy predict bond returns?',
  'Start with the economics. When growth and inflation have been rising, central banks tend to tighten and investors demand more compensation for inflation risk, so yields rise and bond prices fall. Macro momentum turns this into a trading signal: short bonds when growth and inflation trend up, long when they trend down. We test it on 10-year government bonds of the US, Germany and the UK. Brooks at AQR finds the signal pays, but economic data are revised for years after first release, so we ask whether it still works with data as investors actually saw them. After 2021 this became a live question: inflation drove the largest bond drawdown in modern history.');
const chain = [['Growth and inflation trending up', HEX.mist, C.text2], ['Central banks tighten, inflation risk rises', HEX.mist, C.text2],
  ['Bond yields rise', HEX.mist, C.text2], ['Bond prices fall: go short bonds', HEX.amber, C.background1]];
chain.forEach(([t, fill, col], i) => {
  const x = 0.5 + i * 2.33;
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 1.3, w: 1.95, h: 1.05, fill: { color: fill }, line: { color: fill }, rectRadius: 0.08, objectName: `chain step ${i + 1}` });
  s.addText(t, { x: x + 0.1, y: 1.3, w: 1.75, h: 1.05, align: 'center', valign: 'middle', fontSize: 13, bold: true, color: col, isTextBox: true, margin: 0, objectName: `chain text ${i + 1}` });
  if (i < 3) s.addText('→', { x: x + 1.95, y: 1.3, w: 0.38, h: 1.05, align: 'center', valign: 'middle', fontSize: 22, bold: true, color: HEX.slate, isTextBox: true, margin: 0, objectName: `chain arrow ${i + 1}` });
});
s.addText('…and the reverse: falling growth and inflation → go long bonds', { x: 0.5, y: 2.45, w: 9.0, h: 0.3, fontSize: 12, italic: true, color: HEX.slate, isTextBox: true, margin: 0, objectName: 'chain reverse' });
const qcards = [['What we trade', '10-year government bonds of the US (Treasuries), Germany (Bunds) and the UK (Gilts), monthly 1990–2026, each scaled to 10% annual risk'],
  ['What is known', 'Macro momentum pays across asset classes (Brooks, AQR), and carry and trend work in bonds'],
  ['Our twist', 'We rebuild the signal from data as first published, then ask what deep learning and RL actually learn when they trade it']];
qcards.forEach(([h, t], i) => {
  const x = 0.5 + i * 3.05;
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 3.05, w: 2.9, h: 1.85, fill: { color: HEX.mist }, line: { color: HEX.mist }, rectRadius: 0.08, objectName: `question card ${i}` });
  s.addText(h, { x: x + 0.15, y: 3.15, w: 2.6, h: 0.35, fontSize: 15, bold: true, color: i === 2 ? C.accent1 : C.text2, isTextBox: true, margin: 0, objectName: `question card title ${i}` });
  s.addText(t, { x: x + 0.15, y: 3.55, w: 2.6, h: 1.3, fontSize: 13, color: C.text1, isTextBox: true, margin: 0, valign: 'top', objectName: `question card text ${i}` });
});

// ---------------------------------------------------------------- 1b signals and questions
s = slide('CONTENT', 'Three signals, three questions',
  'The three signals we combine. Macro momentum: the 12-month change in growth, measured by industrial production, and in inflation, measured by CPI, with the sign flipped because rising growth and inflation are bad for bonds. Carry: what the bond earns if the yield curve does not move. Trend: the bond’s own return over the past year. Then three questions. The third is where we spend most of our time: when a model fails, we open it up and ask what it learned. We judge everything by the Sharpe ratio after trading costs.');
s.addText('The signals', { x: 0.5, y: 1.25, w: 4.3, h: 0.35, fontSize: 15, bold: true, color: C.text2, isTextBox: true, margin: 0 });
const sigs = [['Macro momentum', 'Past-year change in growth (industrial production) and inflation (CPI). Rising → short bonds'],
  ['Carry', 'What the bond earns if the yield curve stays where it is'],
  ['Trend', 'The bond’s own return over the past 12 months']];
sigs.forEach(([h, t], i) => {
  const y = 1.7 + i * 1.08;
  s.addShape(pres.shapes.RECTANGLE, { x: 0.5, y, w: 0.08, h: 0.88, fill: { color: [HEX.amber, HEX.steel, HEX.teal][i] }, line: { color: [HEX.amber, HEX.steel, HEX.teal][i] }, objectName: `signal marker ${i}` });
  s.addText(h, { x: 0.75, y, w: 4.0, h: 0.32, fontSize: 14, bold: true, color: C.text2, isTextBox: true, margin: 0, objectName: `signal name ${i}` });
  s.addText(t, { x: 0.75, y: y + 0.34, w: 4.0, h: 0.56, fontSize: 12, color: C.text1, isTextBox: true, margin: 0, valign: 'top', objectName: `signal text ${i}` });
});
s.addText('The questions', { x: 5.2, y: 1.25, w: 4.3, h: 0.35, fontSize: 15, bold: true, color: C.text2, isTextBox: true, margin: 0 });
const qs = [['1', 'Does macro momentum, measured in real time, predict bond returns and add to carry and trend?', C.accent4],
  ['2', 'Can deep learning or a reinforcement-learning agent trade the signals better than a simple average?', C.accent1],
  ['3', 'If not: what did the models actually learn, and are the models or the data to blame?', C.accent2]];
qs.forEach(([n, t, col], i) => {
  const y = 1.7 + i * 1.08;
  s.addShape(pres.shapes.OVAL, { x: 5.2, y: y + 0.1, w: 0.55, h: 0.55, fill: { color: col }, line: { color: col }, objectName: `question badge ${n}` });
  s.addText(n, { x: 5.2, y: y + 0.1, w: 0.55, h: 0.55, align: 'center', valign: 'middle', fontFace: 'Cambria', fontSize: 18, bold: true, color: C.background1, isTextBox: true, margin: 0, objectName: `question number ${n}` });
  s.addText(t, { x: 5.95, y, w: 3.55, h: 0.9, fontSize: 13, color: C.text1, isTextBox: true, margin: 0, valign: 'middle', objectName: `question text ${n}` });
});
source(s, 'Sharpe ratio = annual return ÷ annual volatility; 0.3–0.5 is respectable for a single bond signal. Real-time = data as published on the day.');

// ---------------------------------------------------------------- 2 answer first
s = slide('CONTENT', 'The answer up front: the models learned the regime, not the signal',
  'Three headline numbers. One: built from revised data, macro momentum earned a Sharpe ratio of 0.74 in 2021 to 24; built from what investors actually saw, 0.17. Data matter more than models. Two: all eight models we examined, networks and RL agents, ended up betting against macro momentum, because it had the wrong sign in their training data. Three: the simple average of macro, carry and trend, which estimates nothing, earned 0.38 in the test period and beat every trained model after costs.');
stat(s, 0.5, 1.35, 2.85, '0.74 → 0.17', 'Macro momentum Sharpe 2021–24: revised data vs the data investors actually had', C.accent3);
stat(s, 3.575, 1.35, 2.85, '8 of 8', 'Models examined that bet against macro momentum, just before it started to work', C.accent4);
stat(s, 6.65, 1.35, 2.85, '0.38', 'Test Sharpe of the simple macro + carry + trend average: ahead of every trained model after costs', C.accent2);
bullets(s, [
  'In the training data the only reliable pattern was “bonds go up” (t = 2.8), and unconstrained models learned exactly that',
  'Mirrored training removes that bias, unless an input such as the yield level reveals the regime',
  'In simulated markets with a stable signal the deep Q-network captures about 75–85% of the ideal: the data, not the algorithm, are the limit',
], 0.5, 3.2, 9.0, 1.8, 15);

// ---------------------------------------------------------------- 3 design
section('Design');
s = slide('CONTENT', 'Three layers on one panel: 3 countries × 442 months',
  'Data are all free: ALFRED vintages for the US, OECD real-time editions for Germany and the UK, central-bank zero curves for returns. We build synthetic 10-year excess returns, carry and trend. Then three layers of increasing complexity, all evaluated the same way.');
const layers = [
  ['1', 'Linear', 'Signals, spanning tests, OLS and Ridge forecasts, Lecture 5 turnover rule', C.accent4],
  ['2', 'Deep learning', 'Feedforward net, LSTM on raw real-time sequences, a network trained directly on the Sharpe ratio', C.accent1],
  ['3', 'Reinforcement learning', 'Tabular Q-learning, value-iteration planner, deep Q-network', C.accent2],
];
layers.forEach(([n, t, d, col], i) => {
  const y = 1.3 + i * 1.22;
  s.addShape(pres.shapes.OVAL, { x: 4.55, y: y + 0.12, w: 0.62, h: 0.62, fill: { color: col }, line: { color: col }, objectName: `layer ${n} badge` });
  s.addText(n, { x: 4.55, y: y + 0.12, w: 0.62, h: 0.62, align: 'center', valign: 'middle', fontFace: 'Cambria', fontSize: 20, bold: true, color: C.background1, isTextBox: true, margin: 0, objectName: `layer ${n} number` });
  s.addText(t, { x: 5.35, y, w: 4.15, h: 0.4, fontSize: 16, bold: true, color: C.text2, isTextBox: true, margin: 0, objectName: `layer ${n} name` });
  s.addText(d, { x: 5.35, y: y + 0.4, w: 4.15, h: 0.62, fontSize: 13, color: C.text1, isTextBox: true, margin: 0, valign: 'top', objectName: `layer ${n} text` });
});
s.addText([
  { text: 'Data', options: { bold: true, fontSize: 15, color: C.text2, breakLine: true } },
  { text: 'US macro: ALFRED vintage at every month-end since 1988', options: { bullet: true, breakLine: true } },
  { text: 'DE/UK macro: every OECD revisions-database edition since 1999', options: { bullet: true, breakLine: true } },
  { text: 'Returns: 10-year zero from Fed, Bundesbank and BoE curves', options: { bullet: true, breakLine: true } },
  { text: 'Carry = unchanged-curve return; trend = past 12 months', options: { bullet: true } },
], { x: 0.5, y: 1.3, w: 3.8, h: 3.6, fontSize: 13, color: C.text1, valign: 'top', paraSpaceAfter: 6, isTextBox: true, objectName: 'data list' });

// ---------------------------------------------------------------- 4 protocol
s = slide('CONTENT', 'One evaluation protocol: no look-ahead, test period not used for selection',
  'Every model is refitted every January on data up to the previous month, so all training targets are realised before the test year. All z-scores use expanding windows. Every model choice is made on 2000-2014; 2015 onward is the test period, and 2021-24 is the regime of interest. Costs of 2 bp per unit of notional.');
const tl = [[1990, 'Data start'], [2000, 'Out-of-sample'], [2015, 'Test period'], [2021, 'Inflation regime'], [2026, 'Oct 2026']];
const X = yr => 0.7 + (yr - 1990) / 36 * 8.6;
s.addShape(pres.shapes.LINE, { x: X(1990), y: 2.3, w: X(2026) - X(1990), h: 0, line: { color: HEX.slate, width: 1.5 }, objectName: 'timeline axis' });
s.addShape(pres.shapes.RECTANGLE, { x: X(2000), y: 2.12, w: X(2015) - X(2000), h: 0.36, fill: { color: HEX.steel, transparency: 70 }, line: { color: HEX.steel, transparency: 70 }, objectName: 'validation band' });
s.addShape(pres.shapes.RECTANGLE, { x: X(2015), y: 2.12, w: X(2026) - X(2015), h: 0.36, fill: { color: HEX.amber, transparency: 60 }, line: { color: HEX.amber, transparency: 60 }, objectName: 'test band' });
s.addText('validation 2000–14', { x: X(2000), y: 1.75, w: X(2015) - X(2000), h: 0.3, align: 'center', fontSize: 12, color: C.text2, isTextBox: true, margin: 0 });
s.addText('test 2015+', { x: X(2015), y: 1.75, w: X(2026) - X(2015), h: 0.3, align: 'center', fontSize: 12, color: C.text2, isTextBox: true, margin: 0 });
tl.forEach(([yr, lab]) => {
  s.addShape(pres.shapes.OVAL, { x: X(yr) - 0.07, y: 2.23, w: 0.14, h: 0.14, fill: { color: HEX.navy }, line: { color: HEX.navy }, objectName: `tick ${yr}` });
  s.addText(`${yr}`, { x: X(yr) - 0.5, y: 2.55, w: 1.0, h: 0.25, align: 'center', fontSize: 11, bold: true, color: C.text2, isTextBox: true, margin: 0 });
  s.addText(lab, { x: X(yr) - 0.6, y: 2.8, w: 1.2, h: 0.25, align: 'center', fontSize: 10, color: HEX.slate, isTextBox: true, margin: 0 });
});
const rules = [['Walk-forward', 'Refit each January on rows up to the previous month (Lecture 10)'],
  ['Real-time', 'Expanding z-scores; US ALFRED vintages; DE/UK OECD editions (Lecture 2)'],
  ['Metrics', 'R² vs historical mean; net Sharpe; HAC t; turnover (Lectures 2 and 5)']];
rules.forEach(([h, t], i) => {
  const x = 0.5 + i * 3.05;
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 3.35, w: 2.9, h: 1.6, fill: { color: HEX.mist }, line: { color: HEX.mist }, rectRadius: 0.08, objectName: `rule card ${i}` });
  s.addText(h, { x: x + 0.15, y: 3.45, w: 2.6, h: 0.35, fontSize: 15, bold: true, color: C.text2, isTextBox: true, margin: 0 });
  s.addText(t, { x: x + 0.15, y: 3.85, w: 2.6, h: 1.0, fontSize: 13, color: C.text1, isTextBox: true, margin: 0, valign: 'top' });
});

// ---------------------------------------------------------------- 5 signals
section('Layer 1');
s = slide('CONTENT', 'Real-time macro momentum lost money; carry did the work',
  'Cumulative net returns from 2000, all built from real-time data. Carry is the steady earner. Macro momentum lost money through the bond bull market and recovered only partly in 2022. The three-signal average is the best balance of return and drawdown.');
const series = Object.entries(D.cum.series).map(([name, values]) => ({ name, labels: D.cum.labels, values }));
s.addChart(pres.charts.LINE, series, { x: 0.5, y: 1.2, w: 9.0, h: 3.95, ...AX, chartColors: [HEX.navy, HEX.amber, HEX.teal, HEX.red],
  lineSize: 2, lineDataSymbol: 'none', showLegend: true, legendPos: 't', valAxisTitle: 'Cumulative net return, %', showValAxisTitle: true,
  valAxisTitleFontSize: 11, valAxisTitleColor: HEX.slate, valAxisTitleFontFace: '+mn-lt', catAxisLabelFrequency: 16, catAxisLabelPos: 'low', objectName: 'cumulative returns chart' });
source(s, 'Equal-weight US/DE/UK, 10% vol target per country, net of 2 bp. Quarterly points.');

// ---------------------------------------------------------------- 6 regimes / spanning
s = slide('CONTENT', 'Trend and the signal average earn their keep when inflation is high',
  'Split by real-time inflation: trend and the signal average earn their returns when inflation is above 3 percent; always-long bonds lose. Macro momentum helps a little. The spanning regression gives macro a test-period alpha over carry and trend of 1.4 percent a year, t of 1.0: weak.');
s.addChart(pres.charts.BAR, [
  { name: 'Inflation ≤ 3%', labels: D.regime.labels, values: D.regime.low },
  { name: 'Inflation > 3%', labels: D.regime.labels, values: D.regime.high },
], { x: 0.5, y: 1.2, w: 5.9, h: 3.95, barDir: 'col', barGrouping: 'clustered', ...AX, chartColors: [HEX.steel, HEX.amber],
  showLegend: true, legendPos: 't', showValue: true, dataLabelPosition: 'outEnd', dataLabelFormatCode: '0.00', valAxisLabelFormatCode: '0.0',
  showTitle: true, title: 'Sharpe ratio by real-time inflation regime', titleFontSize: 12, titleColor: HEX.ink, titleFontFace: '+mn-lt', objectName: 'regime chart' });
stat(s, 6.7, 1.35, 2.8, '1.4%', 'Test-period alpha of macro over carry and trend (t = 1.0)', C.accent1);
stat(s, 6.7, 3.15, 2.8, '1.07', 'Signal-average Sharpe in the k-means high-inflation cluster', C.accent2);
source(s, 'Country-month returns, out-of-sample from 2000. k-means regimes are descriptive (ex post).');

// ---------------------------------------------------------------- 7 real time
s = slide('CONTENT', 'Revised data would have quadrupled the 2021–24 result',
  'The most important slide. We rebuilt the signal from what investors actually saw: ALFRED vintages for the US and every OECD revisions-database edition since 1999 for Germany and the UK. With today’s revised data the signal looks excellent in 2021-24; in real time it earned 0.17. Our real-time signals match independent ALFRED copies of the OECD vintages with correlations of 0.99.');
const steps = [['0.74', 'Revised data, all three countries', HEX.navy], ['0.90', 'Revised data, Germany + UK', HEX.steel], ['0.17', 'Real-time vintages, all three countries', HEX.red]];
steps.forEach(([v, l, col], i) => {
  const y = 1.3 + i * 1.0;
  s.addText(v, { x: 0.5, y, w: 1.5, h: 0.8, fontFace: 'Cambria', fontSize: 34, bold: true, color: col, isTextBox: true, margin: 0, valign: 'middle', objectName: `step value ${i}` });
  s.addText(l, { x: 2.05, y, w: 2.3, h: 0.8, fontSize: 13, color: C.text1, isTextBox: true, margin: 0, valign: 'middle', objectName: `step label ${i}` });
});
s.addText('Macro-momentum Sharpe, 2021–24', { x: 0.5, y: 4.3, w: 3.9, h: 0.3, fontSize: 12, italic: true, color: HEX.slate, isTextBox: true, margin: 0 });
s.addImage({ path: FIG('fig6_us_realtime_vs_revised.png'), x: 4.6, y: 1.35, w: 4.9, h: 2.05, altText: 'US growth momentum: real-time vintages versus revised data, 1990-2026', objectName: 'US real-time figure' });
s.addText('UK growth: revised data correlate only 0.38 with what was published. Returns check: synthetic returns track US and UK month-end yields at 0.98–0.99.', { x: 4.6, y: 3.55, w: 4.9, h: 1.0, fontSize: 13, color: C.text1, isTextBox: true, margin: 0, valign: 'top' });
source(s, 'Lecture 2: a backtest becomes fiction when it uses information unavailable at the time.');

// ---------------------------------------------------------------- 8 deep learning
section('Layer 2');
s = slide('CONTENT', 'Deep learning improved accuracy, not portfolios',
  'The feedforward network has the best out-of-sample R squared of the forecasting models, 0.39 percent in the test period, but its test Sharpe is only 0.05. Lecture 13 warns that a better forecast need not make more money, so we also trained the network directly on the Sharpe ratio. It simply went long, in 99 percent of test-period months: great until 2014, losses after. Mirrored training barely helped, it was still long 89 percent of the time, because the yield-level input tells the network it is in the bull market. Without the yield-curve inputs the long bias disappears, and so does the performance.');
const rowsDL = [['Model', 'R² test, %', 'Sharpe 2005–14', 'Sharpe test', 'Months long'],
  ['Feedforward network', '0.39', '0.18', '0.05', '–'], ['LSTM on raw sequences', '−0.01', '−0.16', '−0.08', '–'],
  ['Network trained on Sharpe', '–', '0.75', '−0.12', '99%'], ['… + mirrored training', '–', '0.66', '−0.15', '89%'],
  ['… + mirror, no yield-curve inputs', '–', '0.30', '−0.35', '51%']];
s.addTable(rowsDL.map((r, i) => r.map((c, j) => ({ text: c, options: { bold: i === 0, fill: { color: i === 0 ? HEX.mist : HEX.white }, color: HEX.ink, align: j === 0 ? 'left' : 'center', fontSize: 13 } }))),
  { x: 0.5, y: 1.35, w: 6.0, colW: [2.5, 0.8, 0.95, 0.85, 0.9], rowH: 0.42, border: { type: 'solid', pt: 0.5, color: HEX.grid }, objectName: 'deep learning table' });
stat(s, 6.8, 1.35, 2.7, '99%', 'Share of test-period months the Sharpe-trained network is long: it learned “bonds go up”', C.accent3);
bullets(s, ['Even the forecasting network: trading the level of its forecast earns 0.66 before 2015, −0.08 after', 'Test Sharpe of the simple signal average: 0.38'], 6.8, 3.1, 2.7, 1.9, 13);
source(s, 'R² vs the historical mean. Months long: share of test months held long. Networks trade from Dec 2004 (LSTM Dec 2005). Net of 2 bp.');

// ---------------------------------------------------------------- 10 RL diagnosis
section('Layer 3');
s = slide('CONTENT', 'Naive RL learned the bond bull market, not the signals',
  'In training, the average bond return was strongly positive, 14 of 18 market states had positive means, and those state means had essentially zero correlation with the test period. The tabular agents learned to be long: betas of 0.44 to 0.64 to a long-only position. The cause is the sample, not too little exploration: the planner never explores and is the most long. Lecture 5 warns that trends and regime changes weaken historical evidence.');
stat(s, 0.5, 1.35, 2.85, '+0.18', 'Average vol-scaled monthly bond return in training, 1996–2014', C.accent3);
stat(s, 3.575, 1.35, 2.85, '14 / 18', 'Market states with a positive mean return in training', C.accent3);
stat(s, 6.65, 1.35, 2.85, '0.44–0.64', 'Beta of the v1 tabular agents to simply being long bonds', C.accent3);
s.addText([
  { text: 'What we tried (18 variants in total, selection on 2000–2014 only)', options: { bold: true, fontSize: 15, color: C.text2, breakLine: true } },
  { text: 'Mirror augmentation: a sign-flipped copy of history removes the long bias', options: { bullet: true, breakLine: true } },
  { text: 'Deep Q-network: continuous signals, target network, early stopping', options: { bullet: true, breakLine: true } },
  { text: 'Synthetic data: agents trained on a fitted market simulator; plus compact states, risk penalty, rolling window, 10 bp cost', options: { bullet: true } },
], { x: 0.5, y: 3.15, w: 9.0, h: 1.95, fontSize: 14, color: C.text1, valign: 'top', paraSpaceAfter: 5, isTextBox: true, objectName: 'fixes list' });

// ---------------------------------------------------------------- 11 RL results
s = slide('CONTENT', 'Mirroring removes the long bias, but no agent beats the signal average in the test period',
  'Each agent type in its first version and with mirrored training. Mirroring brings the average position to about zero for all three and improves all three in 2021 to 24, when the drift reversed: Q-learning from minus 0.51 to minus 0.09, the planner from minus 0.21 to plus 0.16, the deep Q-network from minus 0.34 to minus 0.18. But over the test period no agent beats the signal average: the best of 18 reaches 0.30 against 0.38. Across all 18 variants we tried, test Sharpe ratios range from minus 0.37 to 0.30, and our selection rule picked the first planner, which rides the drift.');
s.addChart(pres.charts.BAR, [
  { name: 'Test 2015+', labels: D.rl.labels, values: D.rl.test },
  { name: '2021–24', labels: D.rl.labels, values: D.rl.r2124 },
], { x: 0.5, y: 1.2, w: 9.0, h: 3.95, barDir: 'bar', barGrouping: 'clustered', ...AX, chartColors: [HEX.steel, HEX.teal],
  showLegend: true, legendPos: 't', showValue: true, dataLabelPosition: 'outEnd', dataLabelFormatCode: '0.00', valAxisLabelFormatCode: '0.0',
  catAxisOrientation: 'maxMin', catAxisLabelPos: 'low', objectName: 'RL results chart' });
source(s, 'Net Sharpe ratios, 2 bp. All 18 variants: test −0.37 to 0.30; 2021–24 −0.62 to 0.85.');

// ---------------------------------------------------------------- 11b simulation lab
s = slide('CONTENT', 'Simulation lab: with a stable signal, the agents learn',
  'Are the agents badly built? Like the Dou-Goldstein-Ji simulations in Lectures 17 and 18, we simulate bond markets where we know the true signal and train simplified one-signal versions of the same agents. With a stable relationship they work: with 75 asset-years, the upper end of our data, the deep Q-network captures about 75 to 85 percent of the ideal Sharpe ratio at every signal strength, even one as weak as ours. The tabular agents are less reliable for weak signals. The network trained on the Sharpe ratio also learns the signal in most simulated samples: 14 of 16 at a true Sharpe of 0.4. When it fails, the signal happened not to work in the last fifth of the sample, which it uses to decide when to stop training. So the algorithms are not the bottleneck on real data: the stability of the relationship is.');
s.addImage({ path: FIG('fig7_rl_lab.png'), x: 0.5, y: 1.2, w: 6.2, h: 2.73, altText: 'Simulation lab: agent Sharpe ratios against training data for true Sharpe 0.2, 0.4 and 0.8', objectName: 'lab figure' });
stat(s, 6.9, 1.2, 2.6, '75–85%', 'Share of the ideal Sharpe the deep Q-network captures with our amount of data', C.accent2);
s.addText('A simple regression finds the signal with any amount of data. The Sharpe-trained network learns it in 14 of 16 simulated samples (10 of 16 for the weakest signal). The tabular agents are erratic for the weak signal.', { x: 6.9, y: 2.95, w: 2.6, h: 2.0, fontSize: 12, color: C.text1, isTextBox: true, margin: 0, valign: 'top' });
source(s, 'Simulated z(t) = 0.95 z(t−1) + e(t); y(t+1) = μ + b z(t) + u(t+1). Test on a separate 300-year sample.');

// ---------------------------------------------------------------- 11c regime leak
s = slide('CONTENT', 'Mirroring fails when an input reveals the regime',
  'Our own contribution. Mirroring adds a sign-flipped copy of history so the drift cannot be learned. In the lab it works: with a drift in training, every agent goes long and loses; with mirroring every agent recovers most of the ideal. But add one input that carries no information and simply sits far below zero, as the yield level did for thirty years, and mirroring fails: the agent can tell the real history from the flipped one, and goes long 90 percent of the time. That is exactly what our Sharpe-trained network did on real data.');
stat(s, 0.5, 1.35, 2.85, '0.26', 'Lab: Q-learning Sharpe with mirroring when training has a drift (−0.16 without; ideal 0.27)', C.accent2);
stat(s, 3.575, 1.35, 2.85, '89%', 'Lab: months long for a mirrored deep Q-network once a regime-revealing input is added (46% without)', C.accent3);
stat(s, 6.65, 1.35, 2.85, '89%', 'Real data: test months long, mirrored Sharpe-trained network (51% without curve inputs)', C.accent3);
bullets(s, [
  'Mirroring is a prior (“do not bet on the past drift”), not extra model capacity',
  'It only works if no input lets the model recognise which history it is in',
  'Yield level: 1.3 standard deviations below its average for the whole training period',
], 0.5, 3.2, 9.0, 1.8, 15);

// ---------------------------------------------------------------- 11a what the models learned
s = slide('CONTENT', 'What the models learned: bet against macro momentum',
  'Why do the agents fail? Look at what the training data contained. Regressing next month\u2019s return on the three signals for 1993 to 2014, the only statistically reliable number is the intercept: bonds went up, t of 2.8. Macro momentum has a negative coefficient before 2015 and a positive one after. So all eight models shown here, tabular or neural, forecasting or RL, mirrored or not, puts a negative weight on macro momentum. The signal average cannot make this mistake because it estimates nothing: its signs come from economics. Honest caveat: none of these coefficients is significant, so this describes what the models learned, not a proven change in the world.');
s.addChart(pres.charts.BAR, [{ name: 'Weight on macro momentum', labels: D.loadings.labels, values: D.loadings.macro }],
  { x: 0.5, y: 1.2, w: 5.0, h: 3.95, barDir: 'bar', ...AX, chartColors: [HEX.steel], showLegend: false, showValue: true, dataLabelPosition: 'outEnd',
    dataLabelFormatCode: '0.00', valAxisLabelFormatCode: '0.0', catAxisOrientation: 'maxMin', catAxisLabelPos: 'low',
    showTitle: true, title: 'Weight of each model\u2019s positions on macro momentum', titleFontSize: 12, titleColor: HEX.ink, titleFontFace: '+mn-lt', objectName: 'loadings chart' });
const rowsST = [['Coefficient (t)', '1993–2014', '2015+'], ['Average return', '0.16 (2.8)', '−0.02 (−0.2)'], ['Macro momentum', '−0.05 (−1.0)', '0.10 (1.1)'], ['Carry', '0.05 (1.0)', '0.08 (1.0)'], ['Trend', '0.02 (0.3)', '0.01 (0.1)']];
s.addTable(rowsST.map((r, i) => r.map((c, j) => ({ text: c, options: { bold: i === 0, fill: { color: i === 0 ? HEX.mist : HEX.white }, color: HEX.ink, align: j === 0 ? 'left' : 'center', fontSize: 12 } }))),
  { x: 5.7, y: 1.35, w: 3.8, colW: [1.5, 1.15, 1.15], rowH: 0.38, border: { type: 'solid', pt: 0.5, color: HEX.grid }, objectName: 'stability table' });
s.addText('In training, the only reliable pattern was the drift. Macro momentum had the wrong sign, so all eight models shown learned to bet against it, in the test period too. Caveat: the signal coefficients are not significant, and all models share one sample.', { x: 5.7, y: 3.6, w: 3.8, h: 1.4, fontSize: 13, color: C.text1, isTextBox: true, margin: 0, valign: 'top', objectName: 'stability takeaway' });
source(s, 'Chart: each model\u2019s standardised positions regressed on the three signals. Table: next-month returns regressed on the signals.');

// ---------------------------------------------------------------- 11d remedy: sign restriction
s = slide('CONTENT', 'A remedy: let the data choose the size, not the sign',
  'If the mistake is an estimated sign, forbid it. This is the Campbell and Thompson idea from return forecasting: a regression on our three signals in which each weight must be zero or positive, the sign economics predicts. We specified it once, before seeing results, and tuned nothing. Without the restriction the regression gives macro momentum a negative weight in every yearly refit and earns minus 0.09 in the test period. With it, the test Sharpe is 0.27 and the out-of-sample R squared is the best of any model. But be honest about how: the restriction sets the weight on macro momentum to zero in all 24 refits, so the model becomes carry plus trend. It still earns less than the signal average, which fixes the weights in advance. None of this is statistically significant: the t is 0.97.');
stat(s, 0.5, 1.35, 2.85, '0.27', 'Test Sharpe of the sign-restricted regression (−0.09 without the restriction; t = 0.97)', C.accent2);
stat(s, 3.575, 1.35, 2.85, '24 of 24', 'Yearly refits in which the restriction sets the weight on macro momentum to zero', C.accent3);
stat(s, 6.65, 1.35, 2.85, '0.38', 'Test Sharpe of the signal average, which fixes all three weights in advance', C.accent4);
bullets(s, [
  'A prior on the sign stops the learner betting against the signal, and gives the best out-of-sample R² of any model (0.86%)',
  'But it works by dropping macro momentum: the model becomes carry plus trend',
  'With data like these, only a prior on the weight itself keeps the signal in the portfolio',
], 0.5, 3.2, 9.0, 1.8, 15);
source(s, 'Non-negative least squares on macro momentum, carry and trend; specified once, refitted every January; net of 2 bp.');

// ---------------------------------------------------------------- 12 robustness
section('Close');
s = slide('CONTENT', 'Why nothing clears the bar: twelve years cannot detect a Sharpe of 0.4',
  'Power analysis from Lecture 2. A strategy with a true Sharpe of 0.4 would be detected in our 12-year test period only 39 percent of the time, 4 percent after correcting for the 63 variants we tested; 80 percent power needs 39 years. Even the look-ahead effect, 5.4 percent a year in 2021-24, has a t of only 1.34. Costs barely move the simple signals.');
stat(s, 0.5, 1.35, 2.85, '39%', 'Power to detect a true Sharpe of 0.4 in the test period (4% after correction)', C.accent4);
stat(s, 3.575, 1.35, 2.85, '39 years', 'Needed for 80% power at a Sharpe of 0.4 (about 100 after correction)', C.accent4);
stat(s, 6.65, 1.35, 2.85, '1.91', 'Best test-period t across 63 variants (Bonferroni bar 3.16)', C.accent3);
const rowsC = [['Test Sharpe at cost', '0 bp', '2 bp', '10 bp'], ['Macro momentum (12m)', '0.27', '0.26', '0.22'], ['Macro + carry + trend', '0.38', '0.38', '0.35'], ['RL (validation-selected)', '0.18', '0.17', '0.11']];
s.addTable(rowsC.map((r, i) => r.map((c, j) => ({ text: c, options: { bold: i === 0, fill: { color: i === 0 ? HEX.mist : HEX.white }, color: HEX.ink, align: j === 0 ? 'left' : 'center', fontSize: 13 } }))),
  { x: 0.5, y: 3.2, w: 9.0, colW: [3.6, 1.8, 1.8, 1.8], rowH: 0.42, border: { type: 'solid', pt: 0.5, color: HEX.grid }, objectName: 'cost table' });

// ---------------------------------------------------------------- 13 conclusion
s = slide('TITLE_DARK', null, 'Conclusion. Measured in real time, macro momentum is a weak signal; revised data make it look excellent, so data quality is the first-order issue. Deep learning and RL did not beat a simple average, and we can say why: they learned what their training data contained, a thirty-year rise in bond prices and a macro signal with the wrong sign. Mirroring removes the first problem unless an input reveals the regime; only more data or a prior removes the second: forbidding the regression to pick the sign turns a loss into a gain, but only by dropping macro momentum. The agents themselves work when the relationship is stable. Next: more countries traded against each other, a design with no common drift to learn.');
s.addText('Data before models', { placeholder: 'title' });
s.addText([
  { text: 'Real-time macro momentum is weak; revised data make it look excellent', options: { bullet: true, breakLine: true } },
  { text: 'The models learned the regime, not the signal', options: { bullet: true, breakLine: true } },
  { text: 'Mirroring removes the drift bias, unless an input reveals the regime', options: { bullet: true, breakLine: true } },
  { text: 'A prior on the sign repairs the learner, but only by dropping macro momentum', options: { bullet: true, breakLine: true } },
  { text: 'The agents learn stable simulated signals: the limit is the data', options: { bullet: true } },
], { placeholder: 'body', fontSize: 16 });

// ---------------------------------------------------------------- backup slides for Q&A
section('Backup');
function tableSlide(title, notes, rows, colW, fs = 12) {
  const sl = slide('CONTENT', title, notes);
  sl.addTable(rows.map((r, i) => r.map((c, j) => ({ text: c, options: { bold: i === 0, fill: { color: i === 0 ? HEX.mist : HEX.white }, color: HEX.ink, align: (j === 0 || (colW.length <= 3 && j === 1)) ? 'left' : 'center', fontSize: fs } }))),
    { x: 0.5, y: 1.3, w: 9.0, colW, rowH: 0.34, border: { type: 'solid', pt: 0.5, color: HEX.grid }, objectName: 'backup table' });
  return sl;
}
s = slide('CONTENT', 'Backup: bigger models do not help (complexity sweep, Lecture 13)',
  'Random ReLU features of our eight signals. Ridgeless regression blows up near the interpolation threshold, as Lecture 13 predicts, but there is no benign second descent: eight correlated inputs give random features low effective rank. Ridge stays near the historical mean. Sharpe ratios are erratic and unrelated to R squared.');
s.addImage({ path: FIG('fig3_complexity_sweep.png'), x: 0.5, y: 1.2, w: 9.0, h: 3.56, altText: 'Complexity sweep: out-of-sample R squared and Sharpe against features per observation', objectName: 'complexity figure' });
source(s, 'Test period 2015+. Inputs winsorised at ±3; ridge penalty chosen on a time-ordered validation split.');

s = tableSlide('Backup: the RL problem and the three agents',
  'Use if asked how the RL problem is set up. The position is part of the state and trading is costly, so actions change future states: a sequential problem, not a bandit. All agents are refitted every January on data up to the previous month.',
  [['Element', 'Specification'],
   ['State', 'Macro tercile × trend sign × carry tercile (18) × current position (5)'],
   ['Action', 'Target position in {−1, −½, 0, ½, 1}, scaled to 10% annual risk'],
   ['Reward', 'Position × next-month excess return − 2 bp × notional traded (− optional risk penalty)'],
   ['Q-learning', 'ε-greedy, ε(t) = exp(−βt), (Lecture 16); visit-count learning rate'],
   ['Planner', 'Estimated transition matrix + shrunk mean returns, value iteration (model-based planning, Lecture 16)'],
   ['DQN', 'Neural Q-function on continuous signals, frozen target network, early stopping'],
   ['Mirror', 'Adds a sign-flipped copy of history so the pre-2015 drift cannot be learned'],
   ['Selection', 'Highest 2000–2014 Sharpe among 18 variants; 2015+ not used']], [2.0, 7.0], 13);
s = tableSlide('Backup: the real-time data and the returns are validated',
  'Use if asked whether the data are right. Our OECD-edition signals match independent ALFRED copies of the same vintages at 0.99 to 1.00. Synthetic 10-year zero returns match returns built from official month-end 10-year yields at 0.98 to 0.99. Germany only has monthly-average yields, which blur returns; the UK shows the same 0.68 with averages and 0.99 with month-end data.',
  [['Check', 'Series compared', 'Correlation'],
   ['Germany growth, 2013–24', 'Our real-time signal vs ALFRED vintages (revised: 0.72)', '0.99'],
   ['UK growth, 2013–24', 'Our real-time signal vs ALFRED vintages (revised: 0.38)', '0.99'],
   ['Germany inflation, 2013–24', 'Our real-time signal vs ALFRED vintages', '0.99'],
   ['UK inflation, 2013–24', 'Our real-time signal vs ALFRED vintages', '1.00'],
   ['US returns, 1990–2026', 'Synthetic 10y zero vs FRED DGS10 month-end par-yield return', '0.98'],
   ['UK returns, 1993–2026', 'Synthetic 10y zero vs BoE month-end par-yield return', '0.99'],
   ['Germany returns', 'Synthetic 10y zero vs OECD monthly-average yield return', '0.68'],
   ['Futures', 'TY1 / RX1 / G 1: module ready, needs a Bloomberg export', '–']], [2.6, 5.4, 1.0], 12);
s = tableSlide('Backup: Sharpe ratio by regime',
  'Use if asked about regimes. Inflation regime is each country’s real-time year-over-year CPI above or below 3 percent; policy regime is the 12-month change in the 3-month rate. k-means regimes are descriptive.',
  [['Strategy', 'Infl. ≤ 3%', 'Infl. > 3%', 'Cutting', 'Hiking', 'k-means high infl.'],
   ['Always long', '0.44', '−0.06', '0.12', '−0.16', '−0.57'],
   ['Carry', '0.31', '0.45', '0.36', '0.14', '0.66'],
   ['Trend', '−0.17', '0.55', '−0.14', '0.17', '0.84'],
   ['Macro momentum (12m)', '−0.21', '0.27', '−0.03', '−0.16', '0.55'],
   ['Macro + carry + trend', '−0.05', '0.68', '0.21', '0.16', '1.07'],
   ['MLP', '0.01', '0.26', '0.32', '0.26', '0.39'],
   ['LSTM', '0.22', '−0.64', '0.00', '−0.21', '−0.96'],
   ['RL (validation-selected)', '0.43', '0.07', '0.28', '−0.02', '−0.09']], [2.8, 1.2, 1.2, 1.2, 1.2, 1.4], 12);

(async () => {
  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log('wrote', OUT);
})();
