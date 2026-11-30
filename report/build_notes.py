# Builds Presentation_Notes_Macro_Momentum_G3_Bonds.docx (speaker and Q&A notes for the Beamer deck).
# Run from Project/:   python report/build_notes.py
# Renders the deck charts (presentation/figs/*.pdf) to PNG with report/render_pdf_png.swift (macOS PDFKit),
# then writes the notes to Project/Presentation_Notes_Macro_Momentum_G3_Bonds.docx.
# Optional arguments: [image_dir] [output.docx] to reuse already rendered PNGs or change the output path.
# Every result quoted in the text is a [[key]] placeholder filled from report/notes_numbers.py, which reads
# results/*.csv (and the panel). After rerunning run_all.py, rerun this script and the notes follow the data.
# A missing key stops the build. Design constants (2 bp, 10% risk, 3%, sample dates) are written in the text.
import re, sys, os, shutil, subprocess, tempfile
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
FIGS = os.path.join(ROOT, "presentation", "figs")
OUT = sys.argv[2] if len(sys.argv) > 2 else os.path.join(ROOT, "Presentation_Notes_Macro_Momentum_G3_Bonds.docx")
if len(sys.argv) > 1:
    IMG = sys.argv[1]
else:
    IMG = tempfile.mkdtemp(prefix="notes_img_")
    swift = os.path.join(ROOT, "report", "render_pdf_png.swift")
    for name in ("cumulative", "timing", "regimes", "rl", "loadings", "lab", "complexity"):
        subprocess.run(["swift", swift, os.path.join(FIGS, name + ".pdf"), os.path.join(IMG, name + ".png")], check=True)
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from notes_numbers import build as _build_numbers  # noqa: E402
NUM = _build_numbers()
NAVY = RGBColor(1, 31, 91)
BLUE = RGBColor(0, 94, 170)
GREY = RGBColor(91, 101, 119)
FONT = "Cambria"

doc = Document()
sec = doc.sections[0]
sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
for side in ("left_margin", "right_margin"):
    setattr(sec, side, Cm(2.6))
sec.top_margin, sec.bottom_margin = Cm(2.4), Cm(2.4)

st = doc.styles["Normal"]
st.font.name = FONT
st.font.size = Pt(10.5)
st.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
st.paragraph_format.space_after = Pt(5)
st.paragraph_format.line_spacing = 1.12
for name, size, color in (("Heading 1", 16, NAVY), ("Heading 2", 12, BLUE), ("Heading 3", 10.5, NAVY)):
    h = doc.styles[name]
    h.font.name = FONT
    h.font.size = Pt(size)
    h.font.bold = True
    h.font.italic = False
    h.font.color.rgb = color
    rf = h.element.rPr.rFonts
    for a in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rf.set(qn(a), FONT)
    for a in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
        if rf.get(qn(a)) is not None:
            del rf.attrib[qn(a)]
    h.paragraph_format.space_before = Pt(16 if name == "Heading 1" else 10)
    h.paragraph_format.space_after = Pt(6 if name == "Heading 1" else 4)
    h.paragraph_format.keep_with_next = True
for name in ("List Bullet", "List Number"):
    s = doc.styles[name]
    s.font.name = FONT
    s.font.size = Pt(10.5)
    s.paragraph_format.space_after = Pt(3)

# ------------------------------------------------------------------ helpers
TOKEN = re.compile(r"(\*\*.+?\*\*|_.+?_)")
PLACE = re.compile(r"\[\[(\w+)\]\]")
USED = set()


def fill(text):
    """Replace [[key]] with the value from notes_numbers.py; unknown keys stop the build."""
    def sub(m):
        k = m.group(1)
        if k not in NUM:
            raise KeyError(f"notes placeholder [[{k}]] has no value in notes_numbers.py")
        USED.add(k)
        return NUM[k]
    return PLACE.sub(sub, text)


def runs(p, text, italic=False, size=None, color=None):
    text = fill(text)
    for part in TOKEN.split(text):
        if not part:
            continue
        bold = part.startswith("**") and part.endswith("**")
        ital = part.startswith("_") and part.endswith("_") and len(part) > 2
        if bold:
            part = part[2:-2]
        elif ital:
            part = part[1:-1]
        r = p.add_run(part)
        r.bold = bold
        r.italic = italic or ital
        if size:
            r.font.size = Pt(size)
        if color:
            r.font.color.rgb = color
    return p


def para(text, italic=False, align=None, size=None, color=None, after=None, indent=None):
    p = doc.add_paragraph()
    runs(p, text, italic=italic, size=size, color=color)
    if align:
        p.alignment = align
    if after is not None:
        p.paragraph_format.space_after = Pt(after)
    if indent:
        p.paragraph_format.left_indent = Cm(indent)
    return p


def quote(text):
    p = para("“" + text + "”", italic=True, indent=0.8)
    p.paragraph_format.right_indent = Cm(0.8)
    p.paragraph_format.space_after = Pt(8)
    return p


def bullets(items, style="List Bullet"):
    for it in items:
        p = doc.add_paragraph(style=style)
        runs(p, it)


def qa(items):
    """Questions: list of (question, answer)."""
    for q, a in items:
        p = doc.add_paragraph(style="List Bullet")
        runs(p, "**“" + q + "”** " + a)


def asked(items):
    """Questions we asked ourselves: bold question as paragraph lead-in."""
    for q, a in items:
        p = doc.add_paragraph()
        runs(p, "**“" + q + "”** " + a)


def term(name, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(1)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(name)
    r.bold = True
    p2 = para(text, after=7)


def set_cell_border(cell, **kw):
    tcPr = cell._tc.get_or_add_tcPr()
    borders = tcPr.find(qn("w:tcBorders"))
    if borders is None:
        borders = OxmlElement("w:tcBorders")
        tcPr.append(borders)
    for edge, (sz, color) in kw.items():
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), str(sz))
        el.set(qn("w:color"), color)
        borders.append(el)


def no_borders(table):
    tblPr = table._tbl.tblPr
    b = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "nil")
        b.append(el)
    tblPr.append(b)


def table(header, rows, widths=None, align=None, caption=None, size=9.5, bold_last=False):
    """Booktabs-style table. align: string of l/r per column."""
    n = len(header)
    align = align or ("l" + "r" * (n - 1))
    t = doc.add_table(rows=1 + len(rows), cols=n)
    no_borders(t)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, row in enumerate([header] + rows):
        for j, val in enumerate(row):
            c = t.cell(i, j)
            c.text = ""
            p = c.paragraphs[0]
            p.paragraph_format.space_after = Pt(1)
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.line_spacing = 1.0
            bold_row = i == 0 or (bold_last and i == len(rows))
            runs(p, ("**" + val + "**") if bold_row and val else val, size=size)
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if align[j] == "r" else WD_ALIGN_PARAGRAPH.LEFT
            if i == 0:
                set_cell_border(c, top=(12, "000000"), bottom=(6, "000000"))
            if i == len(rows):
                set_cell_border(c, bottom=(12, "000000"))
            if bold_last and i == len(rows) - 1 and len(rows) > 1:
                set_cell_border(c, bottom=(4, "000000"))
    if widths:
        for j, w in enumerate(widths):
            for i in range(len(rows) + 1):
                t.cell(i, j).width = Cm(w)
    if caption:
        p = para(caption, size=9, color=GREY, after=10)
        p.paragraph_format.space_before = Pt(4)
    else:
        doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return t


fig_no = [0]


def figure(fname, caption, width=14.5):
    fig_no[0] += 1
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(f"{IMG}/{fname}", width=Cm(width))
    c = para(f"Figure {fig_no[0]}: {caption}", size=9, color=GREY, align=WD_ALIGN_PARAGRAPH.CENTER, after=10)


HEADS = []


def h1(t):
    t = fill(t)
    doc.add_heading(t, level=1)
    HEADS.append((1, t))


def h2(t):
    t = fill(t)
    doc.add_heading(t, level=2)
    HEADS.append((2, t))


def page_break():
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)


def add_field(p, instr):
    r = p.add_run()
    f1 = OxmlElement("w:fldChar"); f1.set(qn("w:fldCharType"), "begin")
    it = OxmlElement("w:instrText"); it.set(qn("xml:space"), "preserve"); it.text = instr
    f2 = OxmlElement("w:fldChar"); f2.set(qn("w:fldCharType"), "separate")
    t = OxmlElement("w:t"); t.text = "1"
    f3 = OxmlElement("w:fldChar"); f3.set(qn("w:fldCharType"), "end")
    r._r.append(f1); r._r.append(it); r._r.append(f2); r._r.append(t); r._r.append(f3)


# footer page numbers
fp = sec.footer.paragraphs[0]
fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
add_field(fp, "PAGE")
sec.different_first_page_header_footer = True

# ------------------------------------------------------------------ title page
for _ in range(9):
    doc.add_paragraph()
para("Data Before Models", align=WD_ALIGN_PARAGRAPH.CENTER, size=24, color=NAVY, after=6)
para("Real-time macro momentum in G3 government bonds, and what deep learning and reinforcement learning actually learn from it",
     align=WD_ALIGN_PARAGRAPH.CENTER, size=12.5, after=30)
para("**Presentation Notes**", align=WD_ALIGN_PARAGRAPH.CENTER, size=14, after=30)
para("[Team names]", align=WD_ALIGN_PARAGRAPH.CENTER, size=11.5, after=4)
para("FNCE 237/537 AI and Data Science in Finance – Prof. Winston Dou", align=WD_ALIGN_PARAGRAPH.CENTER, size=11.5, after=4)
para("Fall 2026", align=WD_ALIGN_PARAGRAPH.CENTER, size=11.5, after=150)
para("These notes explain every slide of the presentation: what it says, why, where the numbers come from, "
     "and the questions we asked while preparing it. Key terms are defined in Section 1.",
     align=WD_ALIGN_PARAGRAPH.CENTER, size=9.5, color=GREY)
page_break()

# ------------------------------------------------------------------ contents
para("**Contents**", size=14, color=NAVY, after=8)
TOC_ANCHOR = doc.add_paragraph()
para("**A note on the numbers.** Every result in these notes is read from the results files (results/*.csv) when the "
     "notes are built, so they always match the latest run (panel ending October 2026, fixed by END_DATE in "
     "src/config.py). If a number here differs from a slide, the slide is out of date. Sharpe ratios are net of 2 bp "
     "trading costs unless stated otherwise. The test period is January 2015 to September 2026 ([[n_test_months]] months). "
     "The slide numbers count the title slide as slide 1.", size=10)
page_break()

# ================================================================== 0 What we are showing
h1("What we are showing (read this first)")
para("**The question.** What can machine learning actually learn from 30 years of bond data? From 1990 to about 2020 "
     "bond yields fell, so bonds went up almost every year; after 2021 inflation caused the largest bond drawdown in "
     "decades. We give deep learning and RL the economic signals investors actually had, and ask what they learn. "
     "This is the opening of the talk (slide 3), and the answer comes right after it (slide 4).")
para("**Five words you need first.**")
bullets([
    "**Sharpe ratio:** return per unit of risk (yearly return divided by yearly volatility). 0 means the strategy earned "
    "nothing; 0.3–0.5 is respectable for a single bond signal; negative means it lost money.",
    "**Macro momentum:** a trading rule. If growth and inflation have been rising over the past year, bet that bond prices "
    "fall (go short); if they have been falling, go long.",
    "**Data as published vs. revised data:** economic statistics are first published with a delay and corrected for years "
    "afterwards. “As published” means only the numbers an investor could actually see on that day. “Revised” means today's "
    "corrected numbers, which nobody had at the time.",
    "**Trained model:** a model that learns its trading rule from past data (neural networks and reinforcement-learning "
    "agents). It is trained on 1993–2014 and tested on 2015 onward, which it has never seen.",
    "**Signal average:** the simplest possible rule: add up three signals (macro momentum, carry, trend) with equal weights "
    "and signs fixed by economics. It learns nothing from data, so it cannot learn anything wrong.",
])
para("**Finding 1: when the data arrive matters more than how they are later revised (slides 8–10).**")
bullets([
    "**What we did:** we rebuilt macro momentum three ways and asked how much it would have earned in 2021–24, the "
    "inflation shock: (a) with the numbers as they were published, (b) with today's corrected numbers but arriving just as "
    "late, and (c) with the first published numbers but one month earlier.",
    "**What we found:** (a) earns a Sharpe ratio of [[tm_rt_2124]]; (b) earns [[tm_rev_2124]], no better; (c) earns "
    "[[tm_first_2124]]. The usual backtest with today's data shows [[tm_revfresh_2124]].",
    "**What it means:** the corrections to the data did not matter. What mattered is that our German and UK data source "
    "(the OECD) publishes about one month later than the national statistics offices. One month of delay explains the whole "
    "gap between the usual backtest and reality.",
])
para("**Finding 2: the models learned the period, not the signal (slides 11–14).**")
bullets([
    "**What we did:** we trained neural networks and reinforcement-learning agents to trade the three signals, compared them "
    "with the signal average, and then looked inside them: for each model we measured whether its trades go with or against "
    "each signal.",
    "**What we found:** the signal average earned [[sr_avg_test]] from 2015 on; the best reinforcement-learning agent "
    "[[rl_best_test]], the best neural network [[sr_mlp_test]]. And all [[n_trained_neg]] trained models trade _against_ macro "
    "momentum ([[n_neg]] of them are on the chart).",
    "**What it means:** in their training years, 1993–2014, bonds went up almost every year and macro momentum happened to "
    "point the wrong way. The models learned exactly that: “be long bonds” and “bet against macro momentum”. That was a "
    "feature of that period, not a lasting rule, and it failed after 2015. The signal average could not make this mistake "
    "because it learns nothing from the data.",
])
para("**Finding 3: the algorithms work when the data allow it; mirroring fails if an input gives the period away "
     "(slides 15–16).**")
bullets([
    "**What we did:** to check that our models are not simply broken, we created artificial markets on the computer in which "
    "we decide the true rule (“this signal predicts returns, always”) and trained the same kinds of agents there. "
    "“Asset-years” is the amount of training data: one country for one year.",
    "**What we found:** with 75 asset-years of data, near the upper end of our real training windows (12 to 90), the deep Q-network earns "
    "[[lab_dqn75]] of the best Sharpe ratio possible in that market. So the algorithm can find a signal, if the signal is "
    "stable and there is enough data.",
    "**Mirroring** is our fix for the “bonds go up” problem: we also train the model on an upside-down copy of history "
    "(every rise becomes a fall), so “always be long” no longer pays. It works, except when the model gets an input that "
    "tells it which copy it is looking at. The level of interest rates did exactly that: it fell for thirty years, so the "
    "model could tell the real history from the flipped one and stayed long [[long_smir]]% of the time.",
])
para("**The lesson (slides 17 and 19).** In short samples, impose economic structure (signs, simple averages) instead of "
     "estimating it.")
para("**If someone asks “so you found nothing?”** We found why the learned models fail here, and that the simplest rule, "
     "fixed signs and equal weights, beat all of them. A negative result on its own is weak; a negative result with the "
     "mechanism, a control showing the algorithms work, and the case where the standard fix breaks, is a finding.")
h2("Where the project is strong")
bullets([
    "**The data work.** Rebuilding the signal from what was published at each date (ALFRED vintages, every OECD edition "
    "since 1999) is something most backtests skip, and splitting the gap into revisions and timing overturns the usual "
    "assumption that revisions are the problem.",
    "**The diagnosis.** Regressing each model's positions on the signals shows what it learned, not just that it lost.",
    "**The control.** The simulation lab rules out “your code is broken”, in the spirit of the laboratory approach of "
    "Lectures 17–18.",
    "**The honesty.** Power analysis, the multiple-testing correction and Diebold–Mariano tests say what the sample can "
    "and cannot show.",
    "**A usable positive result.** The signal average holds up when the data arrive a month earlier and earns "
    "[[rg_avg_km]] in the high-inflation group.",
])
h2("Where it is weaker, and what to answer")
qa([
    ("Is any of this significant?",
     "No. The best test-period t-statistic across [[n_var]] variants is [[best_t]], below the corrected bar of [[bon_bar]]; "
     "the timing effect has t = [[timing_t]]; the signal average t = [[t_avg_test]]. Twelve test years detect a true "
     "Sharpe of 0.4 only [[pow04]]% of the time (slide 18). We say “the sample is too short to tell”, not “it works”."),
    ("All the models bet against macro momentum: isn't that one result counted many times?",
     "Yes, it is one sample seen [[n_trained]] times. And the sign flip itself is not significant (macro coefficient "
     "[[st_tr_mac]] in 1993–2014, [[st_te_mac]] after 2015). So say it precisely: the models fitted noise that happened to "
     "point the wrong way. That still supports the lesson: with weak signals, estimated signs are fragile."),
    ("Isn't your real-time result just a slow data source?",
     "Partly, and we show it: the OECD editions arrive about a month after national releases, which is why we built the "
     "decomposition. With first releases one month earlier, 12-month macro momentum is better ([[tm_first_2124]] in "
     "2021–24), the 3-month version is worse, and the signal average barely moves. So the conclusions about the models "
     "do not depend on it."),
    ("Do the algorithms really work, or only with lots of data?",
     "With enough data. At 75 asset-years the exact algorithms reach [[lab_ex_q75]] of the ideal; at 25 asset-years with "
     "a weak signal only [[lab_ex_q25weak]]. The honest version is: data quantity and stability, not the algorithm design."),
    ("Is mirroring your invention?",
     "No: training on sign-flipped data is a known augmentation idea. Our part is showing when it fails: if an input such "
     "as the yield level reveals the period, the model learns the drift through that input."),
    ("Sixty-three variants: isn't that a fishing expedition?",
     "We count all of them in the multiple-testing correction, chose variants on 2000–2014 only, and say that some "
     "variants were tried after seeing what failed. The talk follows one story; the rest is in the backup slides."),
])
page_break()

# ================================================================== 1 Key terms
h1("1  Key terms")
terms = [
    ("Macro momentum",
     "A trading rule: when growth (industrial production) and inflation (CPI) have been rising over the past year, go short "
     "bonds; when they have been falling, go long. Rising growth and inflation usually lead central banks to tighten and "
     "investors to demand more compensation for inflation, so yields rise and bond prices fall. We use the 12-month change "
     "as the main version and the 3-month change as a variant."),
    ("Carry",
     "What the bond earns over the next month if the yield curve does not move: its yield above the funding rate, plus the "
     "gain from “rolling down” the curve as it gets one month shorter (Koijen, Moskowitz, Pedersen and Vrugt 2018)."),
    ("Trend (time-series momentum)",
     "The bond's own return over the past 12 months. If it has gone up, bet that it keeps going up for a while (Moskowitz, "
     "Ooi and Pedersen 2012)."),
    ("G3 bonds and the 10-year zero",
     "We trade 10-year government bonds of the US, Germany and the UK. We do not have futures prices for the whole sample, "
     "so we compute the return of a 10-year zero-coupon bond held for one month from the central banks' published yield "
     "curves (Fed, Bundesbank, Bank of England). That is a “synthetic” return: it is what such a bond would have earned, "
     "not a traded price. We use the excess return, i.e. the return above the 3-month interest rate."),
    ("Real-time data, vintages, revisions and publication delay",
     "Economic statistics are published with a delay (CPI about a month, industrial production about two) and revised for "
     "years afterwards. A vintage is the dataset exactly as it looked on one date. “Real-time” means at every month-end we "
     "use only the vintage available that day. “Revised” data are today's numbers, which nobody could have known at the time."),
    ("ALFRED and the OECD revisions database",
     "ALFRED (St. Louis Fed) stores every vintage of US series; we use the vintage available at each month-end since 1988. "
     "For Germany and the UK we use every monthly edition of the OECD's short-term statistics revisions database since "
     "February 1999. OECD editions appear about a month after the national statistics offices publish, which matters on slide 9."),
    ("First release",
     "The first published number for a given month, before any revision."),
    ("Sharpe ratio",
     "Annual return divided by annual volatility. Our main yardstick, always after trading costs. For a single bond signal, "
     "0.3–0.5 is respectable. Always long bonds earned [[sr_long_val]] in 2000–14 and [[sr_long_test]] after 2015."),
    ("Volatility target",
     "Each country's position is scaled so it has about 10% annual risk. This makes the three countries comparable and "
     "lets us compare Sharpe ratios rather than raw returns."),
    ("Trading costs and turnover",
     "We charge 2 basis points (0.02%) per unit of notional traded. Turnover is how much of the position changes each month. "
     "We also report 0, 5 and 10 bp (slide 18)."),
    ("t-statistic, HAC",
     "The t-statistic asks whether an average could be luck; above about 2 is significant at the 5% level. HAC (Newey–West) "
     "standard errors correct for months that are not independent, for example because positions are held for a while."),
    ("Walk-forward (expanding window)",
     "Every model is refitted each January using only data up to the previous month, then trades the next twelve months. "
     "All standardisation (z-scores) uses past data only. Nothing is fitted on the full sample."),
    ("Validation and test period",
     "Validation, 2000–2014: used to choose between model variants. Test, 2015 onward: reported, not used to choose. "
     "2021–24, the inflation shock, is the regime of interest inside the test period."),
    ("Out-of-sample R²",
     "How much better a forecast is than the historical average return, in percent of squared error (Lecture 2). Positive "
     "means it beats the average. After 2015 the historical average was a stale bull-market number, so beating it was easy: "
     "a forecast of zero scores +[[r2_zero]]%."),
    ("Diebold–Mariano test",
     "A test of whether one forecast is significantly more accurate than another."),
    ("Signal average (the benchmark)",
     "The simple average of the three standardised signals (macro momentum, carry, trend). It estimates nothing: each signal's "
     "sign comes from economics and the weights are fixed at one third. Every trained model has to beat it."),
    ("OLS and Ridge",
     "Linear regression; Ridge adds a penalty that shrinks the coefficients towards zero to reduce overfitting."),
    ("Feedforward network (MLP) and LSTM",
     "A feedforward network is a standard neural network that maps this month's inputs to a forecast. An LSTM is a network "
     "that reads a sequence (here the last 12 months of raw real-time data) and can remember patterns over time."),
    ("Network trained on the Sharpe ratio",
     "Instead of forecasting the return and then trading the forecast, the network outputs a position directly and is trained "
     "to maximise the Sharpe ratio of those positions (Lecture 13: a better forecast need not make more money)."),
    ("Reinforcement learning (RL): state, action, reward",
     "An agent learns a trading policy by trial and error. The state is what it sees (signal buckets and its current "
     "position), the action is the new position, the reward is next month's profit minus trading costs. Because the current "
     "position is part of the state and trading costs money, today's action changes tomorrow's situation: a sequential "
     "problem, not a one-shot bet."),
    ("Q-learning, ε-greedy",
     "Tabular Q-learning keeps a table of the value of each action in each state and updates it from experience. ε-greedy "
     "means the agent tries a random action with probability ε (which falls over time) and otherwise takes the best known one."),
    ("Planner (value iteration)",
     "A model-based agent: it estimates how states follow each other and what they pay on average, then solves for the best "
     "policy by value iteration. It never explores, it plans (Lecture 16)."),
    ("Deep Q-network (DQN), early stopping",
     "Q-learning where a neural network replaces the table, so it can use continuous signals (Mnih et al. 2015). Early "
     "stopping halts training when performance on a held-out slice of the training data stops improving, to avoid overfitting."),
    ("Drift and regime",
     "Drift is the average return. From 1990 to about 2020 yields fell, so bonds went up almost every year: a strong positive "
     "drift. A regime is a period with its own behaviour, for example the long bull market or the 2021–24 inflation shock."),
    ("Mirror augmentation",
     "Training on history plus a sign-flipped copy of it (every return and signal multiplied by −1). In the combined data the "
     "average return is zero, so a model cannot learn “bonds go up”; it can only learn how returns depend on the signals."),
    ("Loading (what a model learned)",
     "We regress a model's positions on the three signals. The coefficient on a signal is its loading: positive means the "
     "model trades with the signal, negative means against it."),
    ("Simulation lab, asset-years, ideal Sharpe",
     "Artificial markets where we decide the true relationship between signal and return. An asset-year is one country for "
     "one year of training data; our real training windows have 12 to 90. The ideal (oracle) Sharpe is what a trader who "
     "knows the true relationship would earn."),
    ("k-means",
     "A clustering method that groups months by similarity, here on inflation, growth and rates (Lecture 15). The groups are "
     "formed after the fact, so they describe the data, they are not a trading rule."),
    ("Spanning regression and alpha",
     "Regress the macro momentum return on the carry and trend returns. The intercept (alpha) is what macro adds beyond the "
     "other two."),
    ("Sign restriction (non-negative least squares)",
     "A regression in which each weight may only have the sign that economics predicts; a weight that wants the wrong sign is "
     "set to zero (in the spirit of Campbell and Thompson 2008)."),
    ("Multiple testing, Bonferroni",
     "If you test many variants, some look good by luck. Bonferroni raises the bar: with [[n_var]] variants, a t-statistic must be "
     "above [[bon_bar]] instead of about 1.65 (one-sided)."),
    ("Statistical power",
     "The probability that a test detects an effect that really exists. Low power means “not significant” tells you little."),
]
for n, t in terms:
    term(n, t)

# ================================================================== 2 Title and outline
h1("2  Title and outline (slides 1–2)")
para("The title slide states the two questions in the subtitle: does macro momentum in government bonds work with the data "
     "investors actually saw, and what do deep learning and RL learn when they trade it?")
quote("Two questions. Does macro momentum in government bonds survive when you only use the data that were available at "
      "the time? And when deep learning and reinforcement learning are asked to trade it, what do they actually learn?")
para("The talk is framed by one question, asked on slide 3: **what can machine learning learn from 30 years of bond "
     "data?** The answer, in one line: mostly that bonds went up, and every model learned exactly that.")
para("The outline slide (dark background) is the road map: Setup; Finding 1, when the data arrive; Finding 2, the models "
     "learned the period; Finding 3, the algorithms work when the data allow it; Lesson, limits and conclusion; Appendix. The bar at the top of every slide shows "
     "the five sections on the left and one circle per slide on the right, with the current one filled.")

# ================================================================== 3 Question
h1("3  What can machine learning learn from 30 years of bond data? (slide 3)")
para("This slide asks the question of the talk and introduces the signal the models are given. The top line sets the "
     "scene: from 1990 to about 2020 bond yields fell, so bonds went up almost every year; after 2021 inflation caused "
     "the largest bond drawdown in decades. That is a hard test for anything that learns from history.")
quote("Our question: what can machine learning actually learn from 30 years of bond data? For thirty years bonds went up "
      "almost every year; then inflation after 2021 caused the largest bond drawdown in decades. The signal we hand the "
      "models is macro momentum.")
para("Then the economics: if the audience understands the four boxes, they can follow the rest.")
h2("3.1  The chain of boxes")
para("Growth and inflation trending up → central banks tighten, inflation risk rises → bond yields rise → bond prices fall: "
     "**go short bonds**. And the reverse: falling growth and inflation → go long. That trading rule is macro momentum.")
bullets([
    "**Why yields rise:** a central bank that expects inflation raises short rates, and long rates follow. Investors also "
    "demand a higher premium for holding a long bond when inflation is uncertain.",
    "**Why it could be predictable:** macro data move slowly and are persistent. If last year's growth and inflation trend "
    "tells us something about next month's policy and yields, it should predict returns.",
])
h2("3.2  The four bullets")
bullets([
    "**What we trade:** 10-year government bonds of the US, Germany and the UK, monthly 1990–2026, each scaled to 10% "
    "annual risk.",
    "**What is known:** macro momentum pays across asset classes (Brooks, AQR, “A Half Century of Macro Momentum”); carry "
    "and trend work in bonds.",
    "**What we add:** we rebuild the signal from the data as first published, not today's revised numbers.",
    "When a model fails, we open it up and ask what it learned instead.",
])
para("Why it matters now: after 2021 inflation drove the largest bond drawdown in decades. A signal that is short bonds when "
     "inflation rises should have helped exactly then, so 2021–24 is the natural stress test.")
h2("3.3  Questions the audience will probably ask")
qa([
    ("Why only three countries?",
     "They are the three large bond markets with free, long real-time macro histories and free daily zero curves. We checked "
     "adding Japan, Canada and Sweden: feasible for most series, but Japan's real-time CPI stops in mid-2021, and France and "
     "Italy lack free month-end yields. It is the natural next step (slide 19)."),
    ("Why not trade futures?",
     "We have no free futures history back to 1990. The synthetic zero returns match returns built from official month-end "
     "10-year yields with correlations of [[fc_rng]] for the US and UK (appendix, data validation). A futures check is coded "
     "and needs only a Bloomberg export."),
])

# ================================================================== 4 Three findings
h1("4  Our answer in three findings (slide 4)")
para("The whole talk on one slide, right after the question. Each result section that follows is one of these findings, "
     "and the bar at the top of every slide names it.")
table(["Finding", "Evidence", "Slides"], [
    ["1. When the data arrive matters more than how they are later revised",
     "Macro momentum, Sharpe 2021–24: [[tm_rt_2124]] with the data as published, [[tm_first_2124]] with the same data one "
     "month earlier, [[tm_rev_2124]] with today's revised data at the same delay", "8–10"],
    ["2. The models learned the period, not the signal",
     "The simple signal average ([[sr_avg_test]] test Sharpe) beats every trained model; all [[n_trained_neg]] trained "
     "models bet against macro momentum", "11–14"],
    ["3. The algorithms work when the data allow it; mirroring fails if an input gives the period away",
     "In simulated markets the deep Q-network captures [[lab_dqn75]] of the ideal Sharpe; a mirrored network that sees the "
     "yield level is still long [[long_smir]]% of the time", "15–16"],
], widths=[5.2, 8.6, 1.6], align="lll",
    caption="Table 1 on the slide. Sharpe ratio net of 2 bp; test period 2015 onward; simulation with 75 asset-years.")
para("Box at the bottom: **“Lesson: in short samples, impose economic structure (signs, simple averages) instead of "
     "estimating it.”**")
quote("Here is the whole talk in three findings. One: when the data arrive matters more than how they are later revised. "
      "Two: the models learned the period, not the signal. Three: the algorithms themselves work when the data allow it, "
      "and the standard fix for the bull-market bias fails if an input tells the model which period it is in.")
bullets([
    "**Finding 1** is the timing decomposition on slide 9.",
    "**Finding 2:** the best of all [[n_rl]] RL variants reached [[rl_best_test]] in the test period, the best network "
    "[[sr_mlp_test]]. The chart on slide 14 shows [[n_neg]] models; the remaining trained model, an ensemble of deep "
    "Q-networks, is negative too. Their weights on macro momentum range from [[load_rng]] on the chart.",
    "**Finding 3** is slides 15–16; [[lab_dqn75]] is the deep Q-network with 75 asset-years of training data.",
])
h2("4.1  Questions the audience will probably ask")
qa([
    ("Why is [[sr_avg_test]] good enough to call a winner?",
     "It is not a strong result on its own (t = [[t_avg_test]] over the test period). The point is relative: a rule that "
     "estimates nothing beat every model that learned from data. Slide 18 explains why nothing here can be significant."),
    ("So you found nothing?",
     "We found why the learned models fail here, and that the simplest rule, fixed signs and equal weights, beat all of "
     "them. See “What we are showing” at the start of these notes for the weaker points and the answers."),
])

# ================================================================== 5 Data and signals
h1("5  Data and signals (slide 5)")
h2("5.1  Real-time data (left column, all free)")
bullets([
    "**US macro:** the ALFRED vintage available at every month-end since 1988.",
    "**Germany and UK macro:** every monthly edition of the OECD revisions database since 1999. Before 1999 we use the latest "
    "data lagged by the usual publication delay (industrial production 2 months, CPI 1 month).",
    "**Returns:** 10-year zero-coupon bonds from Fed, Bundesbank and Bank of England curves.",
    "**Panel:** 3 countries × [[n_months]] months.",
])
h2("5.2  Three signals (right column)")
table(["Signal", "Definition", "Why it should pay"], [
    ["Macro momentum", "Past-year change in industrial production and CPI; rising → short bonds",
     "Rising growth and inflation lead to tighter policy and higher yields"],
    ["Carry", "What the bond earns if the yield curve does not move", "Compensation for holding duration risk; works across asset classes"],
    ["Trend", "The bond's own return over the past 12 months", "Prices adjust slowly to news; trends persist for months"],
], widths=[3.2, 6.4, 6.0], align="lll", caption="Table 2 on the slide (the third column is ours). Each signal is standardised with past data only.")
para("Each signal is turned into a z-score using only past data (an expanding window), so the signal on any date could have "
     "been computed on that date. Macro momentum has its sign flipped, because rising growth and inflation are bad for bonds.")
para("Button: **“How we checked the data”** jumps to the appendix slide with the validation table (Section 20.4).")
h2("5.3  Questions the audience will probably ask")
qa([
    ("How do you know the OECD editions were read correctly?",
     "We compared our German and UK signals with independent ALFRED copies of the same OECD vintages for June 2013 to "
     "March 2024 ([[vint_months]] months): correlations [[vint_rng]], and the signals agree in sign in [[vint_sign_rng]] of months."),
    ("Are the yields compounded consistently?",
     "Not fully, and we document it. The Fed and Bank of England curves are continuously compounded; the Bundesbank zero rates "
     "are annually compounded and are used without conversion. A one-off check (README, not rerun) found that converting them "
     "lowers the German mean excess return from 2.75% to 2.58% a year and changes no signal Sharpe ratio by more than 0.03."),
    ("Why industrial production and not GDP?",
     "GDP is quarterly and published late. Industrial production is monthly, has long vintage histories in all three countries, "
     "and is what the macro momentum literature uses."),
])

# ================================================================== 6 Models
h1("6  Three layers of models, one simple benchmark (slide 6)")
table(["Layer", "Models", "Learns"], [
    ["1. Linear", "OLS and Ridge forecasts; one-asset version of the Lecture 5 trading rule", "A forecast of next month's return"],
    ["2. Deep learning", "Feedforward network; LSTM on raw real-time sequences; network trained directly on the Sharpe ratio",
     "A forecast, or a position"],
    ["3. Reinforcement learning", "Tabular Q-learning; model-based planner; deep Q-network", "A trading policy, with costs"],
    ["Benchmark", "Simple average of the three signals", "Nothing: signs from economics"],
], widths=[3.4, 7.6, 4.6], align="lll", bold_last=True,
    caption="Table 3 on the slide. All inputs are real-time and every model is refitted each January. Most models use the three signals (some add yield-curve factors); the LSTM reads raw real-time sequences instead.")
bullets([
    "**Why three layers:** they go from simple to complex, and from forecasting a return to choosing a position. If complexity "
    "helps, the deeper layers should do better.",
    "**The Lecture 5 rule:** forecasts are turned into positions with a turnover penalty, so the model does not trade every "
    "small change in its forecast.",
    "**Yield-curve inputs:** the deep learning models also see the level, slope and curvature of the yield curve (an "
    "expanding-window principal component analysis, Lecture 14). The level input matters on slide 16.",
    "**When a model fails we open it up:** we regress its positions on the signals to see what it learned (slide 14).",
    "**A simulation lab** then asks whether the agents can learn a signal we know is there (slides 15–16).",
])
para("Button: **“The RL problem in detail”** jumps to the appendix slide with states, actions and rewards (Section 20.3).")
h2("6.1  Questions the audience will probably ask")
qa([
    ("Why is a simple average the benchmark and not, say, always long?",
     "Always long is reported too (test Sharpe [[sr_long_test]]). But the fair question for a learning model is whether learning "
     "from the data beats not learning at all, using the same three signals. The average is the “no estimation” version of "
     "every model in the table."),
    ("Isn't RL overkill for a monthly bond position?",
     "Partly, and that is part of the finding. RL is the right tool when actions change future states, which they do here "
     "because trading is costly. But it needs a stable relationship and enough data, which slides 12–16 show we do not have."),
])

# ================================================================== 7 Evaluation
h1("7  How we test: no look-ahead (slide 7)")
para("The timeline: data start 1990; out-of-sample trading from 2000; validation 2000–14; test from 2015; the inflation "
     "shock from 2021; data end October 2026.")
bullets([
    "**Walk-forward:** every model is refitted each January on rows up to the previous month (Lecture 10). So all training "
    "targets are realised before the test year starts. There is no shuffled cross-validation; tuning uses the last 20% of each "
    "training window.",
    "**Real-time:** signals standardised with past data only; US ALFRED vintages; German and UK OECD editions (Lecture 2).",
    "**Metrics:** R² against the historical mean; Sharpe ratio net of 2 bp; HAC t-statistics; turnover.",
    "**Selection:** variants are chosen on 2000–2014 only.",
])
para("Takeaway line: **“2015 onward, including the 2021–24 inflation shock, is never used to select the reported model.”**")
h2("7.1  Questions we asked about this slide")
asked([
    ("Can we call the test period “untouched”?",
     "No, and an earlier version did. We never used 2015 onward to pick the reported model, but we did look at test results when "
     "deciding which further variants to try (for example mirroring). Say it this way: the test period was not used for "
     "selection, but it is not untouched."),
    ("Do the forecasting models really have a 2000–14 validation window?",
     "Not quite. They first need 10 years of training data and then 24 months of their own forecasts to standardise them, so "
     "the networks and Ridge trade only from December 2004 (the LSTM from December 2005). The README shows each model's own "
     "window and a common 2006–14 column so the rows are comparable."),
])

# ================================================================== 8 Cumulative
h1("8  In real time, macro momentum lost money; carry did the work (slide 8)")
figure("cumulative.png", "Chart on slide 8. Cumulative net return from 2000, built from real-time data only. Equal-weight US, "
       "Germany, UK; 10% volatility target per country; net of 2 bp. Shaded: test period.")
h2("8.1  The four lines")
bullets([
    "**Carry (blue):** the steady earner over 26 years. It stumbled around 2019–20 but kept going.",
    "**Macro momentum (red):** lost money for fifteen years, then recovered most of it in 2022 when inflation surged and "
    "bonds fell.",
    "**Trend (light blue):** flat to negative until 2021, then a large jump in 2022.",
    "**Macro + carry + trend (navy, thick):** the signal average. It lost less than macro in the bull market and gained strongly in "
    "2022.",
])
h2("8.2  What to notice")
bullets([
    "**Why macro lost money before 2015:** from 1990 to 2020 bonds rose almost every year. Any signal that is sometimes short "
    "loses against that drift. This is the regime the models will learn later (slide 12).",
    "**2022:** the year the signals were built for. Inflation rose, yields jumped, and both macro and trend were short.",
    "**The numbers:** test-period Sharpe ratios: carry [[sr_carry_test]], trend [[sr_trend_test]], macro [[sr_macro_test]], "
    "signal average [[sr_avg_test]].",
])
para("Takeaway line: **“On its own, real-time macro momentum is weak; combined with carry and trend it helps.”**")
h2("8.3  Questions the audience will probably ask")
qa([
    ("Carry made the most money. Why not just trade carry?",
     "Over the full period carry is the best single signal (Sharpe [[sr_carry_full2000]]). But it is weakest when the central "
     "banks hike (Sharpe [[rg_carry_hike]] in hiking months), which is exactly when macro and trend help. The average is the best "
     "balance of return and drawdown among the 12-month signals."),
    ("Is the recovery in 2022 one lucky year?",
     "Largely, yes. There is one inflation episode in the test period, which is a limitation we state on the conclusion slide."),
])

# ================================================================== 9 Timing
h1("9  One month of delay, not revisions, explains the backtest gap (slide 9)")
para("The most important slide for Result 1. It explains why the usual backtest makes macro momentum look much better than "
     "it was in real time.")
figure("timing.png", "Chart on slide 9. Sharpe ratio of 12-month macro momentum, all three countries, in four versions of the data.")
h2("9.1  The four versions")
table(["Version", "What it is", "Test 2015+", "2021–24"], [
    ["Real-time (OECD editions)", "What an investor using the OECD editions saw", "[[tm_rt_test]]", "[[tm_rt_2124]]"],
    ["Revised, same delay", "Today's numbers for exactly the months each edition contained", "[[tm_rev_test]]", "[[tm_rev_2124]]"],
    ["First release, one month earlier", "The first published numbers, used one month earlier", "[[tm_first_test]]", "[[tm_first_2124]]"],
    ["Revised, one month earlier", "The usual backtest: today's data at the usual publication lag", "[[tm_revfresh_test]]", "[[tm_revfresh_2124]]"],
], widths=[4.4, 6.8, 2.2, 2.2], align="llrr", caption="Source: results/layer1_realtime_vs_final.csv. Net of 2 bp.")
para("The usual backtest (revised data, one month fresher) differs from real time in **two** ways at once: the numbers are "
     "revised, and they arrive a month earlier. The two middle bars separate the two:")
bullets([
    "**Revisions alone do nothing.** Take today's revised numbers but with the same delay as the OECD editions: "
    "[[tm_rev_2124]] in 2021–24, no better than real time ([[tm_rt_2124]]). The revisions effect is [[rev_gap]]% a year "
    "(t = [[rev_t]]).",
    "**Timing does all the work.** Take the first-release numbers but use them one month earlier, as an investor following "
    "the national statistics offices could have: [[tm_first_2124]]. The timing effect is [[timing_gap]]% a year in 2021–24 "
    "(t = [[timing_t]]).",
    "**So our real-time baseline is conservative.** OECD editions appear about a month after national releases, so a real "
    "investor could have been a month faster than our real-time signal.",
])
para("Takeaway line: **“When the data arrive matters more than how they are later revised (gap [[timing_gap]]% a year, "
     "t = [[timing_t1]]).”**")
h2("9.2  Two cautions to say out loud")
bullets([
    "**Not significant.** Four years of data cannot establish a [[timing_gap]]% gap (t = [[timing_t]]). Even the full "
    "revised-minus-real-time gap in 2021–24 ([[tot_gap]]% a year) has t = [[tot_t]]; detecting the gaps reliably would take "
    "about [[tot_years]]–[[timing_years]] years of similar data (results/ext_lookahead_test.csv).",
    "**Timing cuts both ways.** With the fresher data, 3-month macro momentum _falls_ from [[sr_macro3_test]] to "
    "[[macro3_fresh_test]] in the test period, while the signal average barely moves ([[sr_avg_test]] to [[avg_fresh_test]]; "
    "results/ext_timing_other_signals.csv). One macro result is fragile to one month of timing; the average is not.",
])
h2("9.3  Questions we asked about this slide")
asked([
    ("Our real-time baseline is a month staler than national releases. Should we switch to the fresher data?",
     "We kept the real-time baseline (OECD editions) and added the decomposition. The baseline is what we can document as "
     "available on each date; the fresher version is a counterfactual built from first releases. Showing both, and saying the "
     "baseline is conservative, is more honest than switching to the better-looking number."),
    ("Is the gap really “revisions”, as the literature usually says?",
     "That was our hypothesis, and the data rejected it. Revised data with the same delay earn less than real time. The headline "
     "therefore changed to “one month of publication delay, not revisions”."),
])
h2("9.4  Questions the audience will probably ask")
qa([
    ("Is your real-time result too pessimistic?",
     "For the 12-month signal, yes, somewhat: with first releases a month earlier it earns [[tm_first_2124]] instead of "
     "[[tm_rt_2124]] in 2021–24. For our conclusions about the models, no: the signal average, the benchmark every model is "
     "judged against, is almost unchanged ([[sr_avg_test]] vs [[avg_fresh_test]])."),
    ("Does this apply to the US too?",
     "No. The US signal uses ALFRED vintages dated by their actual release, so it has no extra OECD delay; it is [[us_identical]] "
     "in all four versions. The whole difference comes from Germany and the UK."),
])

# ================================================================== 10 Regimes
h1("10  The signals pay off when inflation is high (slide 10)")
figure("regimes.png", "Chart on slide 10. Sharpe ratio by real-time inflation regime; country-months, out-of-sample from 2000.", width=11.5)
h2("10.1  The figure")
para("Every country-month since 2000 is put in one of two groups: real-time year-over-year CPI at most 3%, or above 3%. "
     "The bars show each strategy's Sharpe ratio within each group.")
bullets([
    "**Always long:** [[rg_long_lo]] when inflation is low, [[rg_long_hi]] when it is high. Bonds pay in calm times and lose "
    "in inflation.",
    "**Trend and macro** are negative in low inflation ([[rg_trend_lo]], [[rg_macro_lo]]) and positive in high inflation "
    "([[rg_trend_hi]], [[rg_macro_hi]]).",
    "**Signal average:** [[rg_avg_lo]] in low inflation, **[[rg_avg_hi]]** in high inflation, the best of all strategies there.",
    "**Carry** is positive in both ([[rg_carry_lo]] and [[rg_carry_hi]]).",
])
h2("10.2  The table on the right (Table 4)")
bullets([
    "**[[span_alpha]]% a year:** the test-period alpha of macro momentum over carry and trend, from the spanning regression "
    "(t = [[span_t]]). Macro adds a little beyond the other two signals, but not reliably.",
    "**[[rg_avg_km]]:** the signal average's Sharpe ratio in the high-inflation group found by k-means (Lecture 15). The groups "
    "are formed after the fact, so this describes when the average did well; it is not something an investor could have "
    "traded on.",
])
para("Takeaway line: **“The signals pay off in the high-inflation regime, exactly when always-long bonds lose.”**")
para("Button: **“All strategies by regime”** jumps to the appendix table (Section 20.5).")
h2("10.3  Questions the audience will probably ask")
qa([
    ("Why 3%?",
     "A round number just above the usual 2% targets. It splits the sample into about three quarters low and one quarter high "
     "inflation ([[n_lo]] and [[n_hi]] country-months). We did not search over thresholds."),
    ("So should one only trade the signals when inflation is high?",
     "Perhaps, but we did not test that as a rule, and with [[n_hi]] high-inflation country-months it would be another variant "
     "chosen after looking at the data."),
])

# ================================================================== 11 Deep learning
h1("11  Deep learning improved accuracy, not portfolios (slide 11)")
table(["Model", "R² test, %", "Sharpe to 2014", "Sharpe test", "Months long"], [
    ["Feedforward network", "[[r2_mlp]]", "[[sr_mlp_pre]]", "[[sr_mlp_test]]", "–"],
    ["LSTM on raw sequences", "[[r2_lstm]]", "[[sr_lstm_pre]]", "[[sr_lstm_test]]", "–"],
    ["Network trained on Sharpe", "–", "[[sr_snet_pre]]", "[[sr_snet_test]]", "[[long_snet]]%"],
    ["   + mirrored training", "–", "[[sr_smir_pre]]", "[[sr_smir_test]]", "[[long_smir]]%"],
    ["   + mirror, no yield-curve inputs", "–", "[[sr_snoc_pre]]", "[[sr_snoc_test]]", "[[long_snoc]]%"],
    ["Signal average (no estimation)", "–", "–", "[[sr_avg_test]]", "–"],
], widths=[5.6, 2.4, 2.6, 2.4, 2.6], bold_last=True,
    caption="Table 5 on the slide. R² against the historical mean. Networks trade from Dec 2004 (LSTM Dec 2005). Net of 2 bp. "
            "Sources: results/layer2_r2_oos.csv, layer2_strategies.csv, layer2_sharpe_net_positions.csv.")
h2("11.1  Row by row")
bullets([
    "**Feedforward network:** the best R² of the networks ([[r2_mlp]]%), but a test Sharpe of only [[sr_mlp_test]].",
    "**LSTM:** reads the last 12 months of raw real-time data. It learns nothing useful: R² about zero, negative Sharpe.",
    "**Network trained on Sharpe:** outputs positions directly. [[sr_snet_pre]] before 2015, [[sr_snet_test]] after. It is long "
    "in [[long_snet]]% of test months: it learned “bonds go up”.",
    "**+ mirrored training:** removes the drift from the training data, but the network is still long [[long_smir]]% of the "
    "time (why: slide 16).",
    "**+ mirror, no yield-curve inputs:** the long bias disappears ([[long_snoc]]% long), and so does the performance "
    "([[sr_snoc_test]]).",
])
h2("11.2  The caption and bullets")
bullets([
    "**R² is easy to beat after 2015:** the benchmark is the historical average return, which by then was a stale "
    "bull-market number. A forecast of zero scores +[[r2_zero]]%. So [[r2_mlp]]% is small.",
    "**Diebold–Mariano:** no model is significantly more accurate than the historical mean in the test period (network "
    "t = [[dm_mlp]]). OLS with the macro signals is significantly _worse_ (t = [[dm_olsmacro]]), and against a forecast of zero "
    "[[dm_zero_all_worse]] (results/ext_dm_test.csv).",
    "**Even the forecasting network rides the drift:** trading the level of its forecast (rather than its deviation from "
    "the average) earns [[lvl_pre]] before 2015 and [[lvl_test]] after.",
])
para("Takeaway line: **“A better forecast did not make a better portfolio; no network beats the signal average.”**")
para("Button: **“Do bigger models help?”** jumps to the complexity sweep in the appendix (Section 20.2).")
h2("11.3  Questions we asked about this slide")
asked([
    ("Earlier we reported the mirrored Sharpe network at 0.11 in the test and 0.62 in 2021–24. Why is it now [[sr_smir_test]]?",
     "The earlier number was an evaluation artifact: the network's positions were re-standardised before trading, which "
     "changed what it actually bet. The network now trades the positions it outputs. Do not quote the old numbers."),
])
h2("11.4  Questions the audience will probably ask")
qa([
    ("Did you tune the networks enough?",
     "We tuned on the last 20% of each training window, never on the test period. The complexity sweep in the appendix shows "
     "that bigger models do not help either. The deeper issue is that the training data rewarded being long (slide 14), and "
     "more capacity only learns that better."),
    ("Why does removing the yield-curve inputs hurt so much?",
     "Without them the network can no longer recognise the bull market, so it stops being long, but it also has nothing reliable "
     "left to learn from. That is consistent with slide 14: in training, the only reliable pattern was the drift."),
])

# ================================================================== 12 Naive RL
h1("12  Naive RL learned the bond bull market, not the signals (slide 12)")
h2("12.1  The table at the top (Table 6)")
bullets([
    "**[[train_drift]]:** the average risk-scaled monthly bond return in the agents' training data, Nov 1995–2014. Strongly "
    "positive: being long paid.",
    "**[[n_states_pos]] of [[n_states]]:** market states (combinations of macro, trend and carry buckets) with a positive "
    "average return in training. Whatever the signals said, being long usually paid.",
    "**[[beta_q]]–[[beta_plan]]:** the beta of the first tabular agents to simply being long bonds (Q-learning [[beta_q]], "
    "planner [[beta_plan]]). Their average position was +[[rl_avgpos_q]] and +[[rl_avgpos_plan]] (results/layer3_rl_summary.csv).",
])
para("Those state averages had essentially zero correlation ([[state_corr]]) with the same states' averages in the test "
     "period, so what the agents learned did not carry over (results/layer3_diagnosis.csv).")
h2("12.2  What we tried ([[n_rl]] variants; selection on 2000–2014 only)")
bullets([
    "**Mirror augmentation:** training also on a sign-flipped copy of history removes the long bias.",
    "**Deep Q-network:** continuous signals instead of buckets, a frozen target network, early stopping.",
    "**Simulated data:** training on a fitted market simulator; also compact states, a risk penalty, a rolling 10-year window, "
    "and training at 10 bp costs.",
])
para("Takeaway line: **“The agents learned what the training sample rewarded: being long bonds.”**")
h2("12.3  Questions we asked about this slide")
asked([
    ("Is the long bias a bug in the agents (too little exploration, “over-pruning”)?",
     "No. Earlier drafts used labels like that and we removed them. The planner never explores at all and is the most long of "
     "the three. The long bias is a property of the training sample, not of the algorithm. Lecture 5 warns that trends and "
     "regime changes weaken historical evidence; this is that warning in an RL setting."),
    ("Do the “months long” numbers count months in which the agent did not trade?",
     "They did in an earlier version, which overstated the long bias of agents that are often flat. They now count only "
     "months with a position."),
])
h2("12.4  Questions the audience will probably ask")
qa([
    ("Why not just remove the average return before training?",
     "That is essentially what mirroring does, in a way that also works for RL (next slide). Demeaning the returns by hand "
     "assumes you know the future average, which in 2014 nobody did."),
])

# ================================================================== 13 Mirroring RL
h1("13  No RL agent beats the signal average (slide 13)")
figure("rl.png", "Chart on slide 13. Net Sharpe ratios at 2 bp, each agent in its first version and with mirrored training. "
       "All [[n_rl]] variants: test [[rl_test_rng]]; 2021–24 [[rl_2124_rng]].")
h2("13.1  Reading the chart")
para("Each agent appears twice: its first version and the version trained with mirroring. Navy bars are the test period, grey "
     "bars 2021–24. The signal average is at the bottom for comparison.")
bullets([
    "**Mirroring brings the average position to about zero** for all three agents and improves all three in 2021–24, when the "
    "drift reversed: Q-learning from [[rl_q_2124]] to [[rl_qm_2124]], the planner from [[rl_plan_2124]] to [[rl_planm_2124]], "
    "the deep Q-network from [[rl_dqn_2124]] to [[rl_dqnm_2124]].",
    "**No agent beats the signal average over the test period:** the best of [[n_rl]] variants reaches [[rl_best_test]], "
    "against [[sr_avg_test]].",
    "**The selected agent:** our rule picks the highest 2000–14 Sharpe. That was the first planner (validation "
    "[[rl_sel_val]]), which rides the drift: test [[rl_plan_test]], 2021–24 [[rl_plan_2124]].",
])
para("Takeaway line: **“Best of [[n_rl]] agents in the test period: [[rl_best_test]], against [[sr_avg_test]] for the "
     "signal average.”**")
h2("13.2  Questions the audience will probably ask")
qa([
    ("One variant earned [[rl_best_2124]] in 2021–24. Why not use it?",
     "Its validation Sharpe was [[rl_best_2124_val]], so no rule that uses only the data before 2015 would have picked it. "
     "Choosing it now would be choosing with hindsight."),
    ("If mirroring helps in 2021–24, why does it not help over the whole test period?",
     "Mirroring removes the wrong lesson (“always long”) but does not add a right one. Without the drift, the agents are left "
     "with signals whose relationship to returns was weak and had the wrong sign in training (slide 14)."),
])

# ================================================================== 14 Loadings
h1("14  What the models learned: bet against macro momentum (slide 14)")
para("This slide closes Finding 2. We open up the models and ask what they actually learned.")
figure("loadings.png", "Chart on slide 14. Each model's standardised positions regressed on the three signals: weight on macro "
       "momentum (results/ext_position_loadings.csv).", width=12.5)
h2("14.1  The figure")
para("For each model we regress its positions on the three standardised signals. The bar is the weight on macro momentum. The "
     "signal average puts +[[load_avg]] on it, by construction. **All [[n_models]] trained models put a negative weight on it**, "
     "from [[load_mlp]] (forecasting network) to [[load_min]] (Sharpe-trained network, mirrored, without curve inputs): tabular "
     "or neural, forecasting or RL, mirrored or not. The one model in the results file that is not on the chart (a mirrored "
     "ensemble of three deep Q-networks) is negative too.")
h2("14.2  The table: why they learned that")
table(["Coefficient (t)", "1993–2014", "2015+"], [
    ["Average return (intercept)", "[[st_tr_int]]", "[[st_te_int]]"],
    ["Macro momentum", "[[st_tr_mac]]", "[[st_te_mac]]"],
    ["Carry", "[[st_tr_car]]", "[[st_te_car]]"],
    ["Trend", "[[st_tr_tre]]", "[[st_te_tre]]"],
], widths=[6.0, 3.5, 3.5], caption="Table 7 on the slide. Next-month return regressed on the three signals (results/ext_stability.csv).")
bullets([
    "**In training, the only reliable pattern was the drift:** the intercept, t = [[st_tr_int_t]]. Bonds went up.",
    "**Macro momentum had the wrong sign** in training and the right sign after 2015. A model fitted on 1993–2014 learns to "
    "bet against it.",
    "**Caveat:** none of the signal coefficients is significant, and all the models share one sample, so this is one finding "
    "seen [[n_models]] times, not [[n_models]] independent findings. It describes what the models learned, not a proven change "
    "in the world.",
])
para("Takeaway line: **“The signal average cannot make this mistake: it estimates nothing, its signs come from economics.”**")
h2("14.3  Questions we asked about this slide")
asked([
    ("Which positions do we regress for the forecasting network: its forecasts or its trades?",
     "Its traded positions, after the Lecture 5 turnover rule. An earlier version used the forecasts and showed −0.24; with the "
     "positions it actually traded the weight is [[load_mlp]]. The conclusion does not change."),
])
h2("14.4  Questions the audience will probably ask")
qa([
    ("If the coefficients are not significant, how can you say the models learned the wrong sign?",
     "The models do not test significance; they fit what the data show. A small negative coefficient in training is enough for "
     "every one of them to load negatively. That is the problem: with weak signals, estimated signs are fragile."),
    ("Isn't the positive sign after 2015 also just noise?",
     "It could be. Our claim is not that macro momentum works after 2015; it is that estimating its sign from the pre-2015 data "
     "gave the wrong answer, while fixing it from economics did not."),
])

# ================================================================== 15 Lab
h1("15  Simulation lab: with a stable signal, the agents learn (slide 15)")
para("If the agents fail on real data, maybe they are simply badly built. The lab checks that: we create markets where we "
     "know the true signal and see whether the same agents find it.")
figure("lab.png", "Chart on slide 15. Simulated z(t) = 0.95 z(t−1) + e(t), y(t+1) = μ + b z(t) + u(t+1); test on a separate "
       "300 years; one-signal versions of the agents. Shaded: our real training windows, 12 to 90 asset-years.")
h2("15.1  How the lab works")
bullets([
    "The signal z is persistent (0.95 month to month), like our macro signals. Next month's return depends on it with "
    "strength b, chosen so a trader who knows b would earn a Sharpe of 0.2, 0.4 or 0.8 (the dashed “ideal” line).",
    "Each agent is trained on 25, 75, 250 or 750 asset-years of simulated data and tested on a separate 300 years.",
    "This follows the laboratory approach of Lectures 17–18 (Dou, Goldstein and Ji, working papers on AI-powered trading).",
])
h2("15.2  What it shows")
bullets([
    "**With 75 asset-years** (the upper end of our data) the deep Q-network captures **[[lab_dqn75]]** of the ideal Sharpe at "
    "every signal strength, even one as weak as ours. With 25 asset-years it is [[lab_dqn25]] (results/lab_learnability.csv).",
    "**The exact real-data agents** (ε-greedy Q-learning of appendix Table 12, full-length network training): [[lab_ex_q75]] "
    "of the ideal at 75 asset-years, but only [[lab_ex_q25weak]] at 25 when the signal is weak (results/lab_exact_agents.csv). "
    "So our early refits, and the validation window that chose the RL variant, had too little data for a weak signal.",
    "**The Sharpe-trained network** also learns: with 75 asset-years it reaches at least 80% of the ideal in [[sn04]] simulated "
    "samples at a true Sharpe of 0.4, and [[sn02]] at 0.2. Failures happen when the signal did not work in the slice used for "
    "early stopping (results/lab_sharpe_net.csv).",
])
para("Takeaway line: **“The algorithms work when the relationship is stable: the obstacle on real data is the data.”**")
h2("15.3  Questions we asked about this slide")
asked([
    ("Earlier we concluded the signal was “too weak for RL to learn”. Is that still true?",
     "Only partly. Part of that result was a flaw in our deep Q-network: it overfitted because it had no early stopping. With "
     "early stopping it learns even weak signals at 75 asset-years. The remaining limit is data length, not signal strength alone."),
    ("We said “75 asset-years, like our data”. Is that right?",
     "Not exactly. Our real training windows range from about 12 asset-years (early refits) to 90 (the last ones), about 50 on "
     "average. The slide now says “12 to 90” and shades that range."),
])
h2("15.4  Questions the audience will probably ask")
qa([
    ("The lab is too easy: one signal, a linear relationship. Is that a fair test?",
     "It is the most favourable case, on purpose. If the agents failed here, the real-data failure would say nothing about the "
     "data. Since they succeed, the real-data failure points to what the lab lacks: a stable relationship."),
])

# ================================================================== 16 Leak
h1("16  Mirroring fails when an input reveals the regime (slide 16)")
para("Our own methodological contribution: when mirroring works, and when it fails.")
h2("16.1  The table (Table 8)")
bullets([
    "**[[drift_q_mir]]:** in the lab, Q-learning's Sharpe with mirroring when the training data contain a drift "
    "([[drift_q_nomir]] without mirroring; ideal [[drift_oracle]]). Mirroring works (results/lab_drift.csv).",
    "**[[leak_long]]%:** in the lab, the share of months a mirrored deep Q-network is long once we add one regime-revealing "
    "input ([[leak_long_no]]% without it). Its Sharpe then falls to about [[leak_sr]] (results/lab_leak.csv).",
    "**[[long_smir]]%:** on real data, the share of test months the mirrored Sharpe-trained network is long ([[long_snoc]]% "
    "without the yield-curve inputs). Same mechanism.",
])
h2("16.2  The mechanism (the bullets)")
bullets([
    "Mirroring is a prior (“do not bet on the past drift”), not extra model capacity.",
    "It only works if no input lets the model recognise which history it is in. In the mirrored copy the returns flip sign; if "
    "some input does not flip, or sits far from zero, the model can tell the real history from the copy and learn “in the real "
    "one, go long”.",
    "**The yield level** sat on average [[level_z]] standard deviations below its running average over 1993–2014 (computed "
    "from the panel). That is exactly such an input: it carries no information about next month's return, but it reveals the regime.",
])
para("Takeaway line: **“Our contribution: mirroring removes the drift bias, unless an input such as the yield level gives the "
     "regime away.”**")
h2("16.3  Questions the audience will probably ask")
qa([
    ("Why not mirror the yield level too?",
     "Flipping the level makes no economic sense (a yield of −5% is not the mirror image of +5%), and the network would "
     "still see that the real and flipped levels differ. The cleaner fix is to leave out inputs that only identify the regime, "
     "which is what the “no yield-curve inputs” variant does."),
    ("Is this specific to bonds?",
     "No. Any market with a long one-directional drift and a slow-moving input that tracks it (valuations in equities, for "
     "example) has the same risk. That is why we think it is worth reporting."),
])

# ================================================================== 17 Sign prior
h1("17  A remedy: let the data choose the size, not the sign (slide 17)")
para("If the mistake is an estimated sign, forbid it.")
h2("17.1  The table (Table 9)")
bullets([
    "**[[sr_sign_test]]:** the test Sharpe of the sign-restricted regression ([[sr_ols3_test]] without the restriction; "
    "t = [[t_sign_test]]).",
    "**[[n_macro_zero]] of [[n_refits]]:** the yearly refits in which the restriction sets the weight on macro momentum to zero. "
    "Without the restriction, the regression gives macro a negative weight in [[n_ols_neg]] of [[n_refits]] refits.",
    "**[[sr_avg_test]]:** the test Sharpe of the signal average, which fixes all three weights in advance.",
])
h2("17.2  The bullets")
bullets([
    "Non-negative least squares on the three signals (Campbell and Thompson 2008): each weight must have the sign economics "
    "predicts; refitted every January.",
    "A prior on the sign stops the learner betting against the signal. Its test R² is [[r2_sign]]%, the highest of any model "
    "(Diebold–Mariano t = [[dm_sign]] against the historical mean, still not significant).",
    "**But it works by dropping macro momentum:** the model becomes carry plus trend.",
])
para("Takeaway line: **“With data like these, only a prior on the weight itself keeps macro momentum in the portfolio.”**")
h2("17.3  Questions we asked about this slide")
asked([
    ("Was this tuned after seeing the results?",
     "We ran one specification and tuned nothing. But we chose to try it after seeing what the models had learned, so it is not "
     "a pre-registered test. Say both."),
])
h2("17.4  Questions the audience will probably ask")
qa([
    ("So the remedy just turns macro momentum off. What is the point?",
     "It shows what the data support: estimated from history, the best macro weight is zero or negative. Only a prior on the "
     "weight itself, like the fixed one third in the signal average, keeps macro in the portfolio. That is the “data before "
     "models” message in one line."),
])

# ================================================================== 18 Power
h1("18  Why nothing is significant: 12 years are too few (slide 18)")
h2("18.1  The power table (Table 10)")
bullets([
    "**[[pow04]]%:** the power to detect a true Sharpe of 0.4 in our 11.8-year test period at the ordinary one-sided 5% level; "
    "[[pow04_bon]]% after the multiple-testing correction (results/ext_power.csv).",
    "**[[yrs04]] years:** needed for 80% power at a Sharpe of 0.4 (about [[yrs04_bon]] after the correction).",
    "**[[best_t]]:** the best test-period t-statistic across all [[n_var]] variants we tested (3-month macro momentum). The "
    "Bonferroni bar is [[bon_bar]]. [[n_above_165]] variant passes the ordinary one-sided test (t > 1.65), none passes the "
    "corrected one (results/ext_multiple_testing.csv).",
])
h2("18.2  The cost table")
table(["Test Sharpe at a trading cost of", "0 bp", "2 bp", "10 bp"], [
    ["Macro momentum (12m)", "[[cost_macro_0]]", "[[cost_macro_2]]", "[[cost_macro_10]]"],
    ["Signal average", "[[cost_avg_0]]", "[[cost_avg_2]]", "[[cost_avg_10]]"],
    ["RL (validation-selected)", "[[cost_rl_0]]", "[[cost_rl_2]]", "[[cost_rl_10]]"],
], widths=[6.6, 2.2, 2.2, 2.2], caption="Table 11 on the slide (results/ext_costs.csv).")
para("Costs barely move the simple signals because they trade slowly (monthly turnover about [[turn_avg]] for the average). "
     "The RL agent trades more ([[turn_rl]]) and loses more to costs.")
para("Takeaway line: **“‘Not significant’ here means the sample is too short to tell, not that the signals are worthless.”**")
h2("18.3  Questions the audience will probably ask")
qa([
    ("Then why should anyone believe anything in this talk?",
     "Our claims are mostly about _what the models learned_ and _why_, which we can show directly (positions, loadings, the lab), "
     "not about which strategy will earn the most. On performance we say only that no trained model beat the simple average."),
    ("Why count [[n_var]] variants?",
     "Every strategy, model and RL variant we evaluated on the test period counts, including the ones we would not have "
     "reported. Being generous with the count is the conservative choice."),
])

# ================================================================== 19 Conclusion
h1("19  Conclusion: data before models (slide 19)")
para("The conclusion answers the question from slide 3 in one line, repeats the three findings, states the lesson, and "
     "answers the question everyone will think of.")
h2("19.1  The answer and the three findings")
para("Top box: **“What can machine learning learn from 30 years of bond data? Mostly that bonds went up, and every model "
     "learned exactly that.”**")
bullets([
    "When the data arrive matters more than how they are later revised.",
    "The models learned the period, not the signal.",
    "The algorithms work when the data allow it; mirroring fails if an input gives the period away.",
], style="List Number")
para("Lesson box: **“In short samples, impose economic structure (signs, simple averages) instead of estimating it.”** "
     "Slide 17 is that lesson in practice: fixing the sign repairs the regression; fixing the weights too (the signal "
     "average) does better still.")
h2("19.2  “So did we find nothing?” and limitations")
bullets([
    "**So did we find nothing?** We found why the learned models fail here, and that the simplest rule, fixed signs and "
    "equal weights, beat all of them (test Sharpe [[sr_avg_test]], not significant over 12 years).",
    "**Synthetic bond returns, not futures.** Validated against official yields ([[fc_rng]] for the US and UK), but not traded prices.",
    "**One inflation episode in the test period.** 2021–24 carries much of every result after 2015.",
    "**Nothing survives the multiple-testing correction.**",
    "**Next step:** more countries traded against each other (long the bonds with the strongest signal, short the weakest). "
    "Such a design has no common drift to learn, so the main failure we found cannot happen.",
])
quote("Back to our question: what can machine learning learn from 30 years of bond data? Mostly that bonds went up, and "
      "every model we trained learned exactly that. The lesson for anyone using machine learning in finance: in short "
      "samples, impose economic structure instead of estimating it.")
h2("19.3  Questions the audience will probably ask")
qa([
    ("What would you do differently with more time?",
     "The cross-country design above, and a futures check with a Bloomberg export. Both are coded or scoped; the cross-country "
     "data are feasible except Japan's real-time CPI after 2021."),
    ("What is the one lesson for someone using ML in finance?",
     "Before asking which model, ask what the data can teach: when the data were available, and whether the relationship was "
     "stable over the training sample. A model can only learn what its training sample rewarded."),
])

# ================================================================== 20 Appendix
h1("20  Appendix")
para("The talk ends on the conclusion slide, followed by a plain slide with only “Questions?”. Behind it are four backup "
     "slides, each reached by a button on a main slide and each with a Back button. They are not numbered as main slides.")
h2("20.1  Questions? (plain slide)")
para("No headline or footer. It sits at the start of the appendix so the backup slides follow it directly.")
h2("20.2  Bigger models do not help: complexity sweep (from slide 11)")
figure("complexity.png", "Chart on the backup slide. Regressions on random nonlinear features of the eight signals (R² on a log scale), test period 2015+, "
       "in the spirit of Lecture 13 (Hastie, Montanari, Rosset and Tibshirani 2022). Inputs winsorised at ±3; ridge penalty "
       "chosen on a time-ordered validation split.")
bullets([
    "We feed the eight inputs through more and more random ReLU features, from a few to many more than there are observations.",
    "**Without a penalty** the regression blows up near the point where the number of parameters equals the number of "
    "observations, as Lecture 13 predicts, and never comes back to a useful level.",
    "**With a ridge penalty** the forecast stays close to the historical mean.",
    "Sharpe ratios are erratic and unrelated to R². More complexity does not rescue the forecast.",
])
h2("20.3  The RL problem and the three agents (from slide 6)")
table(["", "Definition"], [
    ["State", "Macro tercile × trend sign × carry tercile (18) × current position (5)"],
    ["Action", "Target position in {−1, −½, 0, ½, 1}, scaled to 10% annual risk"],
    ["Reward", "Position × next-month excess return − 2 bp × notional traded (− optional risk penalty)"],
    ["Q-learning", "ε-greedy with ε(t) = exp(−βt) (Lecture 16); learning rate falls with visit count; discount 0.95"],
    ["Planner", "Estimated transition matrix and shrunk mean returns, solved by value iteration (model-based planning, Lecture 16)"],
    ["DQN", "Neural Q-function on continuous signals, trained offline with a frozen target and early stopping"],
    ["Mirror", "Adds a sign-flipped copy of history so the pre-2015 drift cannot be learned"],
    ["Selection", "Highest 2000–2014 Sharpe among [[n_rl]] variants; 2015+ not used"],
], widths=[2.8, 12.8], align="ll",
    caption="Table 12 on the backup slide. The position is part of the state and trading is costly, so actions change future states: a sequential problem, not a bandit.")
para("All agents are refitted every January on data up to the previous month. They learn offline from a fixed history, not by "
     "interacting with a live market. If asked whether exploration speed matters: we ran the mirrored Q-learner with the "
     "exploration-decay rate multiplied by 0.2 and by 50: validation Sharpe [[expl_lo]] and [[expl_hi]]. RL results are "
     "sensitive to hyperparameters, which is one more reason the simple average is the safer choice.")
h2("20.4  The real-time data and the returns are validated (from slide 5)")
table(["Check", "Series compared", "Correlation"], [
    ["Germany growth, 2013–24", "Our real-time signal vs ALFRED copies of the vintages", "[[vint_de_growth]]"],
    ["UK growth, 2013–24", "Our real-time signal vs ALFRED copies of the vintages", "[[vint_uk_growth]]"],
    ["Germany inflation, 2013–24", "Our real-time signal vs ALFRED copies of the vintages", "[[vint_de_inflation]]"],
    ["UK inflation, 2013–24", "Our real-time signal vs ALFRED copies of the vintages", "[[vint_uk_inflation]]"],
    ["US returns, 1990–2026", "Synthetic 10y zero vs month-end par-yield return (FRED)", "[[fc_us]]"],
    ["UK returns, 1993–2026", "Synthetic 10y zero vs month-end par-yield return (BoE)", "[[fc_uk]]"],
    ["Germany returns", "Synthetic 10y zero vs monthly-average yield return (OECD)", "[[fc_de]]"],
], widths=[4.4, 8.6, 2.6], align="llr",
    caption="Table 13 on the backup slide. Vintage check: June 2013 to March 2024 ([[vint_months]] months). Germany has only "
            "monthly-average yields, which blur returns; the UK gives [[fc_uk_avg]] with averages. Futures comparison: module "
            "ready, needs a Bloomberg export.")
bullets([
    "**What the vintage check shows:** we read the OECD editions correctly.",
    "**What it cannot show:** both sources share the same one-month delay relative to national releases, which is the timing "
    "effect on slide 9. A perfect match here does not mean our signal was as fresh as possible.",
    "**Germany [[fc_de]]:** not a data problem. Only monthly-average German yields are freely available for the comparison, and "
    "averaging blurs monthly returns. Doing the same with UK averages gives [[fc_uk_avg]].",
])
h2("20.5  Sharpe ratio by regime, all strategies (from slide 10)")
table(["Strategy", "Infl. ≤ 3%", "Infl. > 3%", "Cutting", "Hiking", "k-means high infl."], [
    [lab] + [f"[[rg_{k}_{c}]]" for c in ("lo", "hi", "cut", "hike", "km")]
    for lab, k in [("Always long", "long"), ("Carry", "carry"), ("Trend", "trend"), ("Macro momentum (12m)", "macro"),
                   ("Macro + carry + trend", "avg"), ("Feedforward network", "mlp"), ("LSTM", "lstm"),
                   ("RL (validation-selected)", "rl")]
], widths=[4.6, 2.0, 2.0, 2.0, 2.0, 3.0],
    caption="Table 14 on the backup slide (results/ext_regimes.csv). Pooled over country-months. Inflation regime: each country's "
            "real-time year-over-year CPI above or below 3%. Policy regime: 12-month change in the 3-month rate. k-means groups "
            "are formed after the fact.")
bullets([
    "The RL agent and the LSTM look like always long: good in low inflation, bad in high inflation. That is the drift they learned.",
    "The signal average is the mirror image: weak in calm times, strong when inflation is high.",
    "Policy regimes (cutting vs hiking) separate the strategies much less than inflation does.",
])

for lvl, t in HEADS:
    q = TOC_ANCHOR.insert_paragraph_before()
    q.paragraph_format.space_after = Pt(1 if lvl == 2 else 2)
    q.paragraph_format.space_before = Pt(0 if lvl == 2 else 6)
    q.paragraph_format.left_indent = Cm(0 if lvl == 1 else 0.9)
    r = q.add_run(fill(t).replace("  ", "   "))
    r.bold = lvl == 1
    r.font.size = Pt(10.5 if lvl == 1 else 9.5)
unused = sorted(set(NUM) - USED)
print(f"filled {len(USED)} numbers from results/; {len(unused)} loaded but unused")
doc.save(OUT)
print("saved", OUT)
