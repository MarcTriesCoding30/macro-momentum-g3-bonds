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
    for name in ("yields", "cumulative", "loadings", "mirror", "sign", "complexity", "regimes"):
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
TOKEN = re.compile(r"(\*\*.+?\*\*|(?<![\w/.])_[^_\s][^_]*?_(?!\w))")   # _italic_ only as a whole word, never inside file names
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
    if style == "List Number":   # numbered lists restart at 1 for every list
        for i, it in enumerate(items, 1):
            p = para(f"**{i}.** " + it, indent=0.6, after=3)
            p.paragraph_format.first_line_indent = Cm(-0.5)
        return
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
    c = para(caption, size=9, color=GREY, align=WD_ALIGN_PARAGRAPH.CENTER, after=10)   # slide figure numbers are in the caption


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
para("What can machine learning learn from bond data?", align=WD_ALIGN_PARAGRAPH.CENTER, size=22, color=NAVY, after=6)
para("Macro momentum, deep learning and reinforcement learning in US, German and UK government bonds, 1990–2026",
     align=WD_ALIGN_PARAGRAPH.CENTER, size=12.5, after=30)
para("**Presentation Notes**", align=WD_ALIGN_PARAGRAPH.CENTER, size=14, after=30)
para("[Team names]", align=WD_ALIGN_PARAGRAPH.CENTER, size=11.5, after=4)
para("FNCE 237/537 AI and Data Science in Finance – Prof. Winston Dou", align=WD_ALIGN_PARAGRAPH.CENTER, size=11.5, after=4)
para("Fall 2026", align=WD_ALIGN_PARAGRAPH.CENTER, size=11.5, after=150)
para("These notes follow the presentation slide by slide: what each slide says, why it follows from the previous one, "
     "where the numbers come from, and the questions we asked while preparing it. Key terms are defined in Section 1.",
     align=WD_ALIGN_PARAGRAPH.CENTER, size=9.5, color=GREY)
page_break()

# ------------------------------------------------------------------ contents
para("**Contents**", size=14, color=NAVY, after=8)
TOC_ANCHOR = doc.add_paragraph()
para("**A note on the numbers.** Every result in these notes is read from the results files (results/*.csv) when the "
     "notes are built, so they always match the latest run (panel ending October 2026, fixed by END_DATE in "
     "src/config.py). If a number here differs from a slide, the slide is out of date. Sharpe ratios are net of 2 bp "
     "trading costs unless stated otherwise. The test period is January 2015 to September 2026 ([[n_test_months]] months). "
     "Slide numbers count the title slide as slide 1; the main deck has 17 slides, followed by “Questions?” and seven backup slides. "
     "Table and figure numbers refer to the captions on the slides.", size=10)
page_break()

# ================================================================== 0 What we are showing
h1("What we are showing (read this first)")
para("**The question.** What can machine learning learn from monthly bond data since 1990 (January 1990 to October 2026)? From 1990 until 2020 "
     "bond yields fell, and falling yields mean rising bond prices, so simply holding bonds paid almost every year. From 2021 "
     "inflation pushed yields up and bond prices fell, the largest bond loss in decades: always holding bonds had a Sharpe ratio (defined below) of [[sr_long_2124]] in 2021–24. We give deep learning (neural networks) and reinforcement learning (RL) the economic signals investors actually had on each date, and ask what they learn.")
para("**The structure of the talk.** Five parts: (1) question and data (slides 3–8), (2) machine learning (slides 9–10), "
     "(3) diagnosis (slides 11–13), (4) remedies (slides 14–16), (5) conclusion (slide 17). Every main slide opens with one or two sentences "
     "saying why it follows from the previous slide, an “Approach” line where useful, and a takeaway box at the bottom.")
para("**Five words you need first.**")
bullets([
    "**Sharpe ratio:** return per unit of risk: the average yearly return divided by the yearly volatility (the standard deviation of returns, i.e. how much they swing). 0 means the strategy earned "
    "nothing; 0.3–0.5 is respectable for a single bond signal; negative means it lost money.",
    "**Macro momentum:** a trading rule. If growth (industrial production) and inflation (consumer prices) have risen over the past 12 months, bet that bond prices "
    "fall (go short), because rising growth and inflation usually push yields up; if they have fallen, go long (own the bond).",
    "**Data as published vs. revised data:** economic statistics are first published with a delay and corrected for years "
    "afterwards. “As published” means only the numbers an investor could actually see on that day. “Revised” means today's "
    "corrected numbers, which nobody had at the time.",
    "**Trained model:** a model that learns its trading rule from past data (regressions, neural networks and reinforcement-learning "
    "agents). It is refitted every January on all data up to then and judged on 2015 onward.",
    "**Signal average:** the benchmark: the three signals (macro momentum, carry and trend, defined in Section 1) with equal weights of one third each. The direction "
    "of each signal is set by economic theory (e.g. high carry means buy). No parameter is estimated from the data, so it cannot pick up a pattern that held only in the past.",
])
para("**Finding 1: standard backtests look better mainly because of timing, not revisions (slides 6–8).**")
para("**How the signal is used.** On the last day of every month we compute macro momentum and set the position for the "
     "next month. We can only use numbers that have already been published on that day. Industrial production and inflation "
     "for a given month are published weeks later. So in our German and UK data the newest industrial-production figure is 3 months old and the newest inflation figure 2 months old on the decision day ([[oecd_a_pct]]% of country-months; table below).")
para("**The four versions we compare (slide 8, Table 3).** They differ only for Germany and the UK; for the US all four use the same "
     "data from ALFRED, the St. Louis Fed archive that stores each US statistic exactly as it was published on each date. “3 months old” means: on 30 September we use the figure for June.")
table(["Version on slide 8", "Newest industrial production", "Newest inflation", "Values used", "Sharpe 2021–24"], [
    ["(a) Our data: the OECD data file (“edition”) released in the decision month", "3 months old", "2 months old",
     "as first published", "[[tm_rt_2124]]"],
    ["(b) Corrected values: same months as (a)", "3 months old", "2 months old",
     "today's corrected values", "[[tm_rev_2124]]"],
    ["(c) One month sooner: the next month's OECD edition, used as if known on the decision day", "2 months old", "1 month old",
     "as first published", "[[tm_first_2124]]"],
    ["(d) Standard backtest: today's corrected data, assuming each figure was known after the national office's normal delay", "2 months old", "1 month old",
     "today's corrected values", "[[tm_revfresh_2124]]"],
], widths=[5.6, 2.6, 2.6, 2.6, 2.0], align="lllll",
    caption="Sharpe ratio in 2021–24 of 12-month macro momentum, US, Germany and UK combined, after trading costs of 2 bp (0.02%) (results/layer1_realtime_vs_final.csv). "
            "How often the ages hold in the OECD files: in the edition of the decision month, industrial production is 3 months old and inflation "
            "2 months old in [[oecd_a]] of [[oecd_n]] country-months ([[oecd_a_pct]]%); the next edition is exactly one month newer "
            "in both in [[oecd_c]] ([[oecd_c_pct]]%).")
bullets([
    "**Example (Germany, decision on 30 September 2022):** version (a) uses industrial production for [[ex_a_ip]] and "
    "inflation for [[ex_a_cpi]], exactly as first published; version (c) uses [[ex_c_ip]] and [[ex_c_cpi]].",
    "**The standard backtest (d)** is the common shortcut when there is no archive of past releases: download today's data and assume each number "
    "became known after the national statistics office's normal delay (2 months for industrial production, 1 for inflation). "
    "It gives the best result of the four: a Sharpe ratio of [[tm_revfresh_2124]] in 2021–24, against [[tm_rt_2124]] for our data (a). But it uses corrected numbers nobody had at the time.",
    "**Why (c) is realistic:** the German and British statistics offices publish each figure before the OECD file carries it. The ages in version (c), 2 months for industrial production and 1 for inflation, are exactly the national offices' normal delays. "
    "So an investor reading the national releases directly would have had numbers close to version (c)'s: in [[oecd_c_pct]]% of country-months the next OECD edition is exactly one month newer in both series.",
    "**What it means (Sharpe ratios in 2021–24):** (a) and (b) differ only in the corrections: no gain ([[tm_rt_2124]] vs "
    "[[tm_rev_2124]]). (a) and (c) differ only in timing: the Sharpe ratio rises "
    "from [[tm_rt_2124]] to [[tm_first_2124]]. So the corrections did not help; one month less delay did. Neither difference is statistically significant (timing: t = [[timing_t]]; corrections: t = [[rev_t]]).",
])
para("**Finding 2: no trained model beats the signal average, because the models learned what paid in the training years (slides 9–12).**")
bullets([
    "**What we did:** we trained regressions, neural networks and reinforcement-learning agents on the three signals, compared them "
    "with the signal average in the test period, and then looked inside them: we regressed each model's monthly positions (2000 onward) on the three signals to see whether it trades with or against "
    "each signal.",
    "**What we found:** in the test period (January 2015 to September 2026) the signal average had a Sharpe ratio of [[sr_avg_test]]; the best of the [[n_rl]] reinforcement-learning variants "
    "[[rl_best_test]], the best neural network [[sr_mlp_test]]. All [[n_trained_neg]] trained models trade _against_ macro "
    "momentum: their position goes down when the signal says buy ([[n_neg]] of them are on the chart of slide 12).",
    "**Why:** in their training years, 1993–2014, bonds went up almost every year and following macro momentum lost slightly "
    "(in a regression of next-month returns on the three signals over 1993–2014, its coefficient is [[st_tr_mac]], t-statistic in brackets). The models learned both patterns: be long bonds, and bet against macro momentum. Neither held "
    "after 2014: from 2015 always holding bonds had a Sharpe ratio of [[sr_long_test]], and the macro coefficient turned positive, [[st_te_mac]]. The signal average could not learn these patterns "
    "because its directions are fixed in advance and it estimates nothing from the data.",
])
para("**Finding 3: the code works when a stable rule exists; the two remedies help only partly (slides 13–16).**")
bullets([
    "**Control experiment (slide 13):** in simulated markets where we set the true rule, the agents find it. "
    "We measure training data in “asset-years”: one country for one year is one asset-year, so 3 countries over 25 years are 75 asset-years. "
    "With 75 asset-years, near the upper end of what our real models are trained on (12 to 90), the deep Q-network (a reinforcement-learning agent that uses a neural network) earns "
    "[[lab_dqn75]] of the ideal Sharpe ratio, i.e. that of a trader who knows the true rule.",
    "**Mirroring (slides 14–15)** removes the reward for being long: we also train the model on a mirrored copy of history "
    "(every return and every signal multiplied by −1). In the combined data the average return is zero. It works, except when the model gets an input that "
    "tells real from mirrored months. The yield level did exactly that: it fell for thirty years, so it was negative in every real month and positive in every mirrored one. The mirrored network trained on the Sharpe ratio, with yield-curve inputs, was still long in [[long_smir]]% of test months; without those inputs, in [[long_snoc]]%.",
    "**Sign restrictions (slide 16)** fix each weight's direction in advance. They lift a regression's test Sharpe from [[sr_ols3_test]] to [[sr_sign_test]], but only by setting macro momentum's weight to zero; the signal average, which estimates nothing, earns [[sr_avg_test]].",
])
para("**The implication (slide 17).** When the data are this short (22 training years, 1993–2014) and the signals this weak, fix each signal's direction from economics and weight the signals equally, rather than estimate them.")
para("**If someone asks “so you found nothing?”** We show why the learned models fail here, that the code recovers a stable rule in a simulated market, "
     "and when the standard remedy (mirroring) fails. A loss on its own could reflect a coding error; a loss together with its mechanism, a control experiment and the limits of the remedy is a finding.")
h2("Where the project is strong")
bullets([
    "**The data work.** Rebuilding the signal from what was published at each date (every archived US release in ALFRED, every monthly OECD edition "
    "since February 1999) is exactly what the standard backtest skips. Splitting the gap between (a) and (d) into revisions and timing contradicts the common "
    "assumption that revisions are the problem: in our data the one-month timing difference moved the Sharpe ratio far more than the corrections did, though neither effect is statistically significant.",
    "**The diagnosis.** Regressing each model's positions on the signals shows what it learned, not just that it lost.",
    "**The control.** The simulation lab (artificial markets where we set the true rule) rules out “the code is broken”, because the same agents find the rule there; the approach follows Dou, Goldstein and Ji (working papers on AI-powered trading).",
    "**Checks on the evidence.** Three checks say what the sample can "
    "and cannot show: power analysis (how likely a real effect would be detected in 11.8 test years), the Bonferroni correction for having tried [[n_var]] variants, and Diebold–Mariano tests (is one forecast significantly more accurate than another).",
    "**A usable positive result.** The signal average barely changes when the macro data arrive one month sooner (test-period Sharpe ratio [[sr_avg_test]] with our data, [[avg_fresh_test]] with version (c) timing), and it has a Sharpe ratio of "
    "[[rg_avg_km]] in the high-inflation months: the 90 of 963 country-months in this comparison that a k-means clustering of growth and inflation puts in its high-inflation group (see Key terms).",
])
h2("Where it is weaker, and what to answer")
qa([
    ("Is any of this significant?",
     "No. Across all [[n_var]] variants we tried, the best t-statistic in the test period (2015 on) is [[best_t]]. Because we tried so many, the Bonferroni correction raises the bar for 5% significance from 1.65 to [[bon_bar]]; "
     "the timing effect (version c minus version a, 2021–24) has t = [[timing_t]]; the signal average has t = [[t_avg_test]] in the test period. With 11.8 test years, a strategy whose true Sharpe ratio is 0.4 "
     "would pass a one-sided 5% test only [[pow04]]% of the time (backup slide “Statistical power of the test”). We say “the sample is too short to tell”, not “it works”."),
    ("All the models bet against macro momentum: isn't that one result counted many times?",
     "Yes. All [[n_trained]] models learned from the same single history of three bond markets, so this is one pattern seen [[n_trained]] times, not [[n_trained]] independent findings. And the sign flip itself is not significant: in a regression of next-month bond returns on the three signals, the macro coefficient is "
     "[[st_tr_mac]] in 1993–2014 and [[st_te_mac]] from 2015 (t-statistics in brackets, both below 2). So say it precisely: the models fitted noise that happened to "
     "point the wrong way. That still supports the implication: when a signal is this weak (t-statistics around 1), a direction estimated from data can easily come out wrong."),
    ("Isn't your result just a slow data source?",
     "Partly, and we show it: the OECD file usually carries a figure one month after the national offices publish it (in [[oecd_c_pct]]% of country-months the next edition is exactly one month newer), which is why we built the "
     "four-version comparison of slide 8. With first releases one month sooner (version c), 12-month macro momentum improves (2021–24 Sharpe ratio [[tm_first_2124]] instead of [[tm_rt_2124]]), "
     "the 3-month version gets worse (test-period Sharpe ratio [[macro3_fresh_test]] instead of [[sr_macro3_test]]), and the signal average barely moves ([[avg_fresh_test]] instead of [[sr_avg_test]]). So the conclusions about the models "
     "do not depend on the slower OECD timing."),
    ("Do the algorithms really work, or only with lots of data?",
     "With enough data. In the simulation lab, the same ε-greedy Q-learning agent we use on real data reaches [[lab_ex_q75]] of the ideal Sharpe ratio with 75 asset-years of training data; with 25 asset-years and "
     "a weak signal (true Sharpe 0.2 or 0.4) only [[lab_ex_q25weak]]. In short: what limits the models is how much data there is and whether the rule stays the same over time, not the algorithm design."),
    ("Is mirroring your idea?",
     "No: training on sign-flipped data is a standard data-augmentation technique. Our part is showing when it fails: if an input such "
     "as the yield level reveals the period, the model learns the drift (the average return, positive in the real 1990–2020 history) through that input."),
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
     "What the bond earns over the next month if interest rates do not change: its yield above the 3-month interest rate (the cost of borrowing to buy it), plus the "
     "gain from “rolling down” the curve as it gets one month shorter (Koijen, Moskowitz, Pedersen and Vrugt 2018)."),
    ("Trend (time-series momentum)",
     "The bond's own return over the past 12 months. If it has gone up, bet that it keeps going up for a while (Moskowitz, "
     "Ooi and Pedersen 2012)."),
    ("G3 bonds and the 10-year zero",
     "We trade 10-year government bonds of the US, Germany and the UK. We do not have futures prices for the whole sample, "
     "so we compute the return of a 10-year zero-coupon bond held for one month from the central banks' published yield "
     "curves (Fed, Bundesbank, Bank of England). That is a “synthetic” return: it is what such a bond would have earned, "
     "not a traded price. We use the excess return, i.e. the return above the 3-month interest rate."),
    ("Data as published at the time, vintages, revisions and publication lag",
     "Economic statistics are published with a delay (by the national offices: 1 month for CPI, the consumer price index, and 2 months for industrial production; src/config.py) and revised for "
     "years afterwards. A vintage is the dataset exactly as it looked on one date. Our data use, at every month-end, "
     "only the vintage available that day (often called real-time data). “Revised” data are today's numbers, which nobody could have known at the time. "
     "Publication lag is the delay before a number can be used; revisions are later corrections of a published number."),
    ("ALFRED and the OECD revisions database",
     "ALFRED (St. Louis Fed) stores every vintage of US series; we use the vintage available at each month-end since 1988. "
     "For Germany and the UK we use every monthly edition of the OECD's short-term statistics revisions database since "
     "February 1999. An OECD edition usually carries a figure one month after the national statistics office publishes it (in [[oecd_c_pct]]% of country-months the next edition is exactly one month newer); slide 8 shows what that month costs."),
    ("First release",
     "The first published number for a given month, before any revision."),
    ("The standard backtest",
     "The common shortcut for testing a macro signal without an archive of past releases: download today's (corrected) data and assume each number became known after the "
     "national statistics office's normal publication delay (here 2 months for industrial production, 1 month for "
     "inflation). It uses numbers nobody had at the time, and its newest figures are one month newer than in our OECD data (2 vs 3 months old for industrial production, 1 vs 2 for inflation)."),
    ("Sharpe ratio",
     "Annual return divided by annual volatility. Our main yardstick, always after trading costs. For a single bond signal, "
     "0.3–0.5 is respectable. For comparison, always holding bonds had a Sharpe ratio of [[sr_long_val]] in 2000–14 and [[sr_long_test]] from 2015 to September 2026."),
    ("Volatility target",
     "Each country's position is scaled so that a full position targets 10% annual volatility. This makes the three countries comparable and "
     "lets us compare Sharpe ratios rather than raw returns."),
    ("Trading costs and turnover",
     "We charge 2 basis points (0.02%) per unit of notional traded. Turnover is how much of the position changes each month. "
     "We also report 0 and 10 bp (backup slide on statistical power)."),
    ("t-statistic, HAC",
     "The t-statistic asks whether an average could be luck: it is the average divided by its standard error. Above 1.96 is significant at the 5% level (1.65 if only one direction is tested). HAC (Newey–West) "
     "standard errors correct for months that are not independent, for example because positions are held for several months; without the correction one good spell would count as many separate pieces of evidence. We allow for dependence up to 6 months back."),
    ("Walk-forward (expanding window)",
     "Every model is refitted each January using only data up to the previous month, then trades the next twelve months. "
     "All standardisation (turning a signal into a z-score: minus its average, divided by its standard deviation) uses past data only. Nothing is fitted on the full sample, so no model ever sees data from after its trading date."),
    ("Validation and test period",
     "Validation, 2000–2014: used to choose between model variants. Test, 2015 onward: reported, not used to choose. "
     "2021–24, when inflation surged and bond prices fell, is the sub-period we look at most closely, because it is the opposite of the 1990–2020 years of rising bond prices the models trained on."),
    ("Out-of-sample R²",
     "How much better a forecast is than the historical average return, in percent of squared error. Positive "
     "means it beats the average. After 2015 the historical average (of all past returns) still mostly reflected the years when bonds rose, so it predicted gains that did not come. Beating it was easy: "
     "a forecast of zero scores +[[r2_zero]]% in the test period."),
    ("Diebold–Mariano test",
     "A test of whether one forecast is significantly more accurate than another."),
    ("Signal average (the benchmark)",
     "The simple average of the three standardised signals (macro momentum, carry, trend). No parameter is estimated: each signal's "
     "direction comes from economic theory and the weights are fixed at one third. All models are evaluated against it."),
    ("Fixed trading rule for forecasts",
     "How a forecast becomes a position: each forecast is standardised by the model's own past forecasts; the position is long when the forecast is above the model's own past average and short when below, "
     "and it changes only when the expected gain exceeds a threshold (0.25) that stands in for trading costs."),
    ("OLS and Ridge",
     "OLS (ordinary least squares) is plain linear regression. Ridge adds a penalty that shrinks the coefficients towards zero to reduce overfitting (fitting noise in the training data that does not repeat)."),
    ("Feedforward network (MLP) and LSTM",
     "A feedforward network is a standard neural network that maps this month's inputs to a forecast. An LSTM is a network "
     "that reads a sequence (here the last 12 months of raw data) and can remember patterns over time."),
    ("Network trained on the Sharpe ratio",
     "Instead of forecasting the return and then trading the forecast, the network outputs a position directly and is trained "
     "to maximise the Sharpe ratio of those positions (a better forecast need not make more money)."),
    ("Reinforcement learning (RL): state, action, reward",
     "An agent learns a trading policy (a rule from what it sees to a position) by trial and error. The state is what it sees: the signals sorted into a few ranges (“buckets”; 18 states in the first versions) and its current "
     "position, the action is the new position, the reward is next month's profit minus trading costs. Because the current "
     "position is part of the state and trading costs money, today's action changes tomorrow's situation: a sequential "
     "problem, not a one-shot bet."),
    ("Q-learning, ε-greedy",
     "Tabular Q-learning keeps a table of the value of each action in each state and updates it from experience. ε-greedy "
     "means the agent tries a random action with probability ε (which falls over time) and otherwise takes the best known one."),
    ("Planner (value iteration)",
     "A model-based agent: it estimates how states follow each other and what they pay on average, then solves for the best "
     "policy by value iteration (repeatedly recomputing each state's value from its payoff and the states that follow, until the values stop changing). It never tries random actions; it plans."),
    ("Deep Q-network (DQN), early stopping",
     "Q-learning where a neural network replaces the table, so it can use continuous signals (Mnih et al. 2015). Early "
     "stopping halts training when performance on a held-out slice of the training data stops improving, to avoid overfitting."),
    ("Drift and regime",
     "Drift is the average return. From 1990 until 2020 yields fell, so bonds went up almost every year: a positive "
     "drift (always holding bonds had a Sharpe ratio of [[sr_long_val]] in 2000–14). A regime is a stretch of years in which markets behave differently from other years, for example the 1990–2020 bull market (rising bond prices) or the 2021–24 inflation shock."),
    ("Mirroring (mirror augmentation)",
     "Training on history plus a mirrored copy of it (every return and signal multiplied by −1). In the combined data the "
     "average return is zero, so a model cannot profit from simply being long; it can only learn how returns depend on the signals."),
    ("Loading (what a model learned)",
     "We regress a model's monthly positions (standardised, all three countries, January 2000 onward) on the three signals. The coefficient on a signal is its loading: positive means the "
     "model trades with the signal, negative means against it."),
    ("Simulation lab, asset-years, ideal Sharpe",
     "Artificial markets where we decide the true relationship between signal and return. An asset-year is one country for "
     "one year of training data; our real training windows have 12 to 90. The ideal (oracle) Sharpe is what a trader who "
     "knows the true relationship would earn."),
    ("k-means",
     "A clustering method that sorts country-months into groups with similar values, here three groups based on 12-month growth and inflation: high inflation, recession/low growth, normal. The groups are "
     "formed after the fact, using the whole sample, so an investor could not have known them at the time: they describe the data, they are not a trading rule."),
    ("Spanning regression and alpha",
     "Regress the monthly return of the macro momentum strategy on the monthly returns of the carry and trend strategies. The intercept (alpha) is the part of macro's return that carry and trend cannot reproduce: what macro adds beyond the "
     "other two."),
    ("Sign restriction (non-negative least squares)",
     "A regression in which each weight may only have the sign that economics predicts; a weight that wants the wrong sign is "
     "set to zero (in the spirit of Campbell and Thompson 2008)."),
    ("Multiple testing, Bonferroni",
     "If you test many variants, some look good by luck. Bonferroni raises the bar: with [[n_var]] variants, a t-statistic must be "
     "above [[bon_bar]] instead of 1.65 for a one-sided test at 5%, because the 5% error rate is divided by the number of variants."),
    ("Statistical power",
     "The probability that a test detects an effect that really exists. Low power means “not significant” tells you little."),
]
for n, t in terms:
    term(n, t)

# ================================================================== 2 Title and outline
h1("2  Title and outline (slides 1–2)")
para("The title is the research question: **“What can machine learning learn from bond data?”** The subtitle names the setting: "
     "macro momentum, deep learning and reinforcement learning in US, German and UK government bonds, 1990–2026.")
quote("Our question is what machine learning can learn from thirty years of government bond data. We start with the data: "
      "which numbers an investor really had on each date. Then we let neural networks and reinforcement-learning agents trade "
      "the same signals, compare them with a simple fixed rule, and look inside the models to see what they learned.")
para("The outline slide (dark background) lists the five parts with one line each: Question and data (signals, backtest design "
     "and publication lags); Machine learning (trained models against a fixed benchmark); Diagnosis (training data, learned "
     "positions, control experiment); Remedies (mirroring and sign restrictions); Conclusion (main findings and implications); "
     "and the Appendix. The bar at the top of every slide shows the five parts on the left and, on the right, the subsections "
     "of the current part with one circle per slide, the current slide filled.")

# ================================================================== 3 Research question
h1("3  Research question: thirty years of falling yields, then a shock (slide 3)")
figure("yields.png", "Chart on slide 3 (Figure 1). Average 10-year government bond yield of the US, Germany and the UK, monthly, 1990–2026. "
       "Shaded: 2021–24. The labels give the Sharpe ratio of simply holding the bonds.", width=13.5)
para("The slide sets the scene before any result. From 1990 to about 2020 bond yields trended down, and a bond's price rises when its yield falls, so bonds earned a positive total return in 25 or 26 of those 31 years, depending on the country: "
     "always holding them had a Sharpe ratio of [[sr_long_val]] in 2000–14. After 2021 inflation caused the largest bond losses in decades (always long: [[sr_long_2124]] in 2021–24). "
     "That is a hard test for any model that learns from history, because its training years are dominated by years in which bonds went up.")
para("The two bullets say what we trade (10-year government bonds of the US, Germany and the UK, once a month, 1990–2026) and describe the falling yields and the 2021–24 shock. "
     "The box at the bottom states the question: **using only the information investors had on each date, can neural networks and reinforcement-learning agents beat a simple fixed rule, and what do they actually learn?**")
quote("Bonds rose almost every year from 1990 to 2020, and then fell sharply in 2021 to 2024. Any model trained on this history "
      "sees mostly the good years. Our question: given only the information investors really had, can neural networks and "
      "reinforcement-learning agents beat a simple fixed rule, and what do they learn?")
h2("3.1  Questions the audience will probably ask")
qa([
    ("Why only three countries?",
     "They are the three large bond markets with free, long real-time macro histories and free daily zero curves. We checked "
     "adding Japan, Canada and Sweden: the data exist for most of the series we need, but Japan's real-time CPI stops in mid-2021, and France and "
     "Italy lack free month-end yields. It is the natural next step."),
    ("Why not trade futures?",
     "We have no free futures history back to 1990. Instead our returns are synthetic: what a 10-year zero-coupon bond would have earned above the 3-month rate, computed from the central banks' yield curves, not a traded price. Over the full available sample these monthly returns are almost perfectly correlated (though about 20% larger) with returns built from official month-end "
     "10-year yields (FRED for the US, Bank of England for the UK): correlations of [[fc_rng]] (backup slide on data validation). A futures check is coded "
     "and needs only a Bloomberg export."),
])

# ================================================================== 4 Signals and benchmark
h1("4  Signals and benchmark (slide 4)")
para("Lead on the slide: to answer the question, the models need signals to learn from, and we need a simple rule to compare them with.")
table(["Signal", "Says “buy bonds” when …", "Economic reason"], [
    ["Macro momentum", "growth (industrial production) and inflation fell over the past year", "central banks ease, yields fall"],
    ["Carry", "the bond earns more than cash if rates stay where they are", "holding it earns income"],
    ["Trend", "the bond rose over the past 12 months", "price moves tend to continue"],
], widths=[3.2, 7.0, 5.4], align="lll", caption="Table 1 on the slide, with references Brooks (AQR), Koijen et al. (2018) and Moskowitz, Ooi and Pedersen (2012) as footnotes. Each signal also says “sell” in the opposite case and is scaled using past data only.")
h2("4.1  Why macro momentum should work")
para("Growth and inflation trending up (their year-over-year rates are higher than 12 months ago) → central banks tighten (raise interest rates), inflation risk rises → bond yields rise → bond prices fall: "
     "**go short bonds**. And the reverse: falling growth and inflation → go long.")
bullets([
    "**Why yields rise:** a central bank that expects inflation raises short rates, and long rates follow. Investors also "
    "demand a higher premium (extra expected return) for holding a long-maturity bond when inflation is uncertain, so they buy it only at a higher yield.",
    "**Why it could be predictable:** macro data move slowly and are persistent. If the change in growth and inflation over the past 12 months "
    "helps predict next month's central-bank decisions and yields, it should also predict next month's bond returns.",
    "**What is known:** an AQR study finds that macro momentum has earned positive returns across asset classes (Brooks, AQR, “A Half Century of Macro Momentum”); carry "
    "and trend have also earned positive returns in bonds in published studies.",
])
h2("4.2  How the signals are built")
para("Macro momentum is the change over the past 12 months in the year-over-year growth rate of industrial production and in year-over-year CPI inflation, each standardised, then averaged, with the sign flipped (rising means short bonds). "
     "Each signal is turned into a z-score (its value minus its average, divided by its standard deviation). The average and standard deviation use only months up to that date, needing at least 36 months (an expanding window), so the signal on any date could have "
     "been computed on that date.")
bullets([
    "**US macro:** the ALFRED vintage available at every month-end from the end of 1987 (two extra years to compute the 12-month change of a year-over-year rate).",
    "**Germany and UK macro:** every monthly edition of the OECD revisions database since February 1999. Before February 1999 there are no editions, so we use today's revised "
    "data, shifted by the normal national publication delay (industrial production 2 months, CPI 1 month).",
    "**Returns:** monthly excess returns of a 10-year zero-coupon bond, computed from the yield curves of the Fed, Bundesbank and Bank of England. Panel: 3 countries × [[n_months]] months (January 1990 to October 2026).",
])
para("The two bullets on the slide: macro momentum is about growth and inflation, not bond prices; and every signal uses only numbers already published on that date (slides 7–8 show why this matters). "
     "Box: **“Benchmark: the signal average: the three signals with equal weights, each direction set by economic theory. No parameter is estimated from the data; all models are evaluated against it.”** "
     "Button: **“How we checked the data”** jumps to the backup slide on data validation (Section 18.5).")
h2("4.3  Questions the audience will probably ask")
qa([
    ("Why is a simple average the benchmark and not, say, always long?",
     "Always long is reported too: Sharpe [[sr_long_val]] in 2000–14 but [[sr_long_test]] in the test period from 2015. But the fair question for a learning model is whether learning "
     "from the data beats not learning at all, using the same three signals. The average uses the same three signals but fits nothing: it is the “no estimation” version of "
     "every model."),
    ("How do you know the OECD editions were read correctly?",
     "We compared our German and UK signals with independent copies of the same OECD vintages that ALFRED stores as separate series, for June 2013 to "
     "March 2024 ([[vint_months]] months): the correlation is [[vint_rng]], and the two point the same way in [[vint_sign_rng]] of months."),
    ("Are the yields compounded consistently?",
     "Not fully, and we document it. The Fed and Bank of England curves are continuously compounded; the Bundesbank zero rates "
     "are annually compounded and are used without conversion. A one-off check (README) found that converting them "
     "lowers the German mean excess return from 2.75% to 2.58% a year and changes no signal Sharpe ratio by more than 0.03."),
    ("Why industrial production and not GDP?",
     "GDP is quarterly and published late. Industrial production is monthly, has long vintage histories in all three countries, "
     "and is what the macro momentum literature uses."),
])

# ================================================================== 5 Backtest design
h1("5  Backtest design: only past data at every date (slide 5)")
para("Lead on the slide: a fair comparison lets every strategy use only information it could have had on each date; this is how we test models and benchmark alike. "
     "The timeline (Figure 2): data start January 1990; models start trading in 2000; model versions are chosen on 2000–14; the test period runs from January 2015; the inflation "
     "shock 2021–24 is inside the test period; data end October 2026.")
bullets([
    "**Walk-forward:** at the end of each January every model is refitted on all rows up to December, then trades the next twelve months unchanged. Each row's target is the following month's return, so all training "
    "targets are known at the refit date. We never shuffle months randomly into training and checking sets, because that would let a model learn from future months; where a model needs a held-out check (for example when to stop training a network), it uses the last 20% of each "
    "training window.",
    "**Scoring:** Sharpe ratio after 2 bp (0.02%) costs per unit traded; for forecasting models also the out-of-sample R². t-statistics use HAC standard errors.",
])
para("Takeaway on the slide: **“For models with several versions (for example network size or RL settings), we report the version that did best in 2000–2014. The 2015–2026 test results played no part in that choice.”**")
h2("5.1  Questions we asked about this slide")
asked([
    ("Can we call the test period “untouched”?",
     "No. We never used 2015 onward to pick the reported model, but we did look at test results when "
     "deciding which further variants to try (for example mirroring). Say it this way: the test period was not used for "
     "selection, but it is not untouched."),
    ("Do the forecasting models really have a 2000–14 validation window?",
     "Not quite. They first need 10 years of training data and then 24 months of their own forecasts, because the trading rule standardises each forecast by its own past mean and volatility, so "
     "the networks and Ridge trade only from December 2004 (the LSTM from December 2005). The README shows each model's own "
     "window and a common 2006–14 column so the rows are comparable."),
])

# ================================================================== 6 Cumulative
h1("6  Cumulative net returns with data as published at the time, 2000–2026 (slide 6)")
para("Lead on the slide: using only information available on each date also means using only numbers already published. We first run the signals that way.")
figure("cumulative.png", "Chart on slide 6 (Figure 3). Cumulative net return from January 2000 to September 2026: the monthly net returns added up, in %. "
       "A line at +40 means the monthly returns since January 2000 add up to 40%. Data as published at the time. US, Germany and UK weighted equally; each country's position scaled to 10% annual volatility; "
       "net of 2 bp (0.02%) trading costs. Shaded: test period, from January 2015.")
h2("6.1  The four lines")
bullets([
    "**Carry (dark):** the steady earner. Its line fell to −9 by the end of 2000, then rose to +67 at the end of 2018, fell to +57 by the "
    "end of 2020, and ended at +73 in September 2026.",
    "**Macro momentum (red):** lost money from 2000 to 2011 (line at −27 at the end of 2011) and stayed between −24 and −27 "
    "until the end of 2015. It was still at −17 at the end of 2021. It gained 10 points in 2022, when inflation surged and bond "
    "prices fell, and ended at −8 in September 2026. So 2022 recovered only part of the earlier loss.",
    "**Trend (light blue):** below zero at every year-end up to 2021 (lowest −22 at the end of 2018, −12.5 at the end of "
    "2021). It then gained 28 points in 2022 alone, to +16, and ended at +17.",
    "**Signal average (thick blue):** from 2000 to 2013 its line stayed between −10 and +6 at every year-end, close to flat while macro lost "
    "money. It reached +13 at the end of 2014, stayed between +10 and +12 until 2021, gained 24 points in 2022 (to +36) and "
    "ended at +41.",
])
h2("6.2  What to notice")
bullets([
    "**Why macro lost money before 2015:** from 1990 to 2020 yields fell, so bond prices rose almost every year. A signal "
    "that is short some of the time loses money in those months. This long rise in bond prices is exactly what the trained models later learn instead of the signal "
    "(slides 11–12).",
    "**2022:** the kind of year macro momentum is designed for. Growth and inflation had been rising, so the rule said go "
    "short; then yields jumped and bond prices fell. Macro momentum was short in 34 of the 36 country-months of 2022 and "
    "trend in all 36.",
    "**The numbers:** Sharpe ratios in the test period (net of 2 bp): carry "
    "[[sr_carry_test]], trend [[sr_trend_test]], macro [[sr_macro_test]], signal average [[sr_avg_test]]. Always long earned [[sr_long_test]]. "
    "The signal average's worst fall since 2000 is about 10%, against 14% for carry.",
])
para("Takeaway on the slide: **“With the data available at the time, macro momentum alone is weak; standard backtests, which use today's data, show it much stronger.”** "
     "“Weak” means: test-period Sharpe [[sr_macro_test]] with t = [[t_macro_test]], and [[sr_macro_full]] over 1993–2026. The next two slides explain the gap to standard backtests.")
h2("6.3  Questions the audience will probably ask")
qa([
    ("Carry made the most money. Why not just trade carry?",
     "From January 2000 to September 2026 carry is the best single signal: Sharpe [[sr_carry_full2000]], against 0.27 for "
     "the signal average. Three reasons to combine anyway. First, in the test period (2015 onward) the order flips: carry "
     "[[sr_carry_test]], average [[sr_avg_test]]. Second, the average's worst fall from a previous peak since 2000 is smaller: "
     "−10.3% against −14.1% for carry. Third, carry is weakest when central banks raise rates: Sharpe [[rg_carry_hike]] in "
     "“hiking” country-months, against [[rg_carry_cut]] when rates are being cut."),
    ("Is the recovery in 2022 one lucky year?",
     "Largely, yes. In the test period macro momentum's line rose 18 points, and 10 of those came in 2022 alone. The test period contains only one inflation episode, 2021–24, so we cannot "
     "tell whether the signal works in inflation episodes in general or only in this one. We state this limitation on the "
     "conclusion slide."),
])

# ================================================================== 7 Publication lag
h1("7  Publication lag: what was known on 30 September 2022 (slide 7)")
para("Lead on the slide: standard backtests use today's data, which differ from ours in two ways. The first is timing: growth and inflation are published with a delay. "
     "This slide explains only how releases work; the versions of the data are introduced on the next slide.")
para("The four numbered steps on the slide:")
bullets([
    "The German statistics office publishes July industrial production in September: collecting the data takes time.",
    "August inflation is quicker to collect, so it is also published in September.",
    "The OECD copies both numbers into its database one month later, in October.",
    "On 30 September, the German website already has July and August; the OECD database does not yet.",
], style="List Number")
table(["On 30 September 2022, newest month in …", "Industrial production", "Inflation"], [
    ["US data (ALFRED archive)", "August", "August"],
    ["German statistics office website", "July", "August"],
    ["OECD database, September edition", "June", "July"],
], widths=[8.0, 3.6, 3.0], align="lrr", caption="Table 2 on the slide. The UK works the same way. The US needs no fix: ALFRED stores each US number with the day it was published. These delays are the usual case ([[oecd_a_pct]]% of German and UK country-months).")
para("Approach on the slide: no archive keeps the German and UK offices' own releases, so we use the OECD database as it was published each month (every edition since 1999). "
     "Takeaway: **“Our German and UK data are one month older than what an investor could read on the national websites.”**")
quote("Germany measures its industrial production for July. Collecting the data takes time, so the statistics office publishes "
      "the July number in September. Inflation is quicker to collect, so August inflation also comes out in September. The OECD "
      "copies both into its database in October. On 30 September the German website has July and August; the OECD database "
      "still ends in June and July. We have to use the OECD database, so our German and UK data are one month older than the "
      "national releases.")
h2("7.1  Questions the audience will probably ask")
qa([
    ("Does this apply to the US too?",
     "No. The US signal uses ALFRED, where each version of the data is dated by the day it was released. So there is no extra delay; the US data are [[us_identical]] "
     "in all versions on the next slide. The whole difference comes from Germany and the UK."),
    ("Why not use the national releases directly?",
     "Nobody archives them month by month for the whole sample, so we cannot show which numbers were on the national websites on each past date. "
     "Every monthly OECD edition since February 1999 is stored, so for the OECD data we can."),
])

# ================================================================== 8 Timing vs revisions
h1("8  Why standard backtests look better: timing, not revisions (slide 8)")
para("Lead on the slide: the second difference is revisions: statistics offices correct numbers after publishing them. To see which difference matters, we start from our data (a) and change one thing at a time.")
table(["Version", "What changes vs. (a)", "Tradable?", "Sharpe 2021–24", "Sharpe test 2015+"], [
    ["(a) Our data", "–", "yes", "[[tm_rt_2124]]", "[[tm_rt_test]]"],
    ["(b) Corrected values", "revisions only", "no", "[[tm_rev_2124]]", "[[tm_rev_test]]"],
    ["(c) One month sooner", "timing only", "yes", "[[tm_first_2124]]", "[[tm_first_test]]"],
    ["(d) Standard backtest", "both", "no", "[[tm_revfresh_2124]]", "[[tm_revfresh_test]]"],
], widths=[4.0, 3.6, 2.2, 2.8, 3.0], align="lllrr", caption="Table 3 on the slide. 12-month macro momentum, US, Germany and UK; after 2 bp trading costs; only the German and UK data differ. "
    "(a) the OECD database as published; (b) today's corrected values for the same months; (c) the numbers as first published, one month sooner (next month's OECD edition as a stand-in for the national releases); (d) today's data, one month sooner. "
    "Tradable: an investor could have had these numbers on the day (results/layer1_realtime_vs_final.csv).")
bullets([
    "**Revisions:** version (b) uses the same months as (a), but today's corrected values. Its "
    "Sharpe ratio in 2021–24 is [[tm_rev_2124]], no better than [[tm_rt_2124]]. The return of (b) minus the "
    "return of (a) averages [[rev_gap]]% a year in 2021–24 (t = [[rev_t]]).",
    "**Timing:** version (c) uses the same first-published values as (a), but one month sooner. "
    "Its Sharpe ratio in 2021–24 is [[tm_first_2124]] instead of [[tm_rt_2124]]. The return of (c) minus the return of (a) "
    "averages [[timing_gap]]% a year in 2021–24 (t = [[timing_t]]). The full gap between the standard backtest (d) and (a) "
    "is [[tot_gap]]% a year, so timing accounts for most of it, not all.",
    "**So our data are conservative for the 12-month signal:** an investor reading the national releases directly would have had roughly version (c)'s numbers. For the 3-month version the newer data hurt instead (see 8.1).",
])
para("Takeaway on the slide: **“Standard backtests look better mainly because their numbers are one month fresher, not because they are corrected. All further results use (a).”**")
h2("8.1  Two cautions to say out loud")
bullets([
    "**Not significant.** 2021–24 is only 48 months. The timing gap, (c) minus (a), is [[timing_gap]]% a "
    "year with t = [[timing_t]]; even the full gap, (d) minus (a), is [[tot_gap]]% a year with t = [[tot_t]]. A rough rule "
    "that treats months as independent says gaps of this size would reach t = 1.96 after [[tot_years]] years ((d) minus "
    "(a)) and [[timing_years]] years ((c) minus (a)) of similar data (results/ext_lookahead_test.csv).",
    "**Timing cuts both ways.** With first releases one month sooner, the 3-month version of macro "
    "momentum _falls_ from a Sharpe of [[sr_macro3_test]] to "
    "[[macro3_fresh_test]] in the test period. The signal average barely moves, from "
    "[[sr_avg_test]] to [[avg_fresh_test]] (results/ext_timing_other_signals.csv).",
])
h2("8.2  Questions we asked about this slide")
asked([
    ("Our data (OECD editions) are one month older than the national releases. Should we switch to version (c)?",
     "We kept the OECD editions as the main data and added the comparison. Reason: for (a) we can show, "
     "from the OECD's own files, which numbers were available on each date. Version (c) is a stand-in: it takes the next "
     "month's OECD edition and assumes an investor had those numbers one month earlier from the national releases; that "
     "edition is exactly one month newer in [[oecd_c_pct]]% of country-months, not all. Showing both is more transparent than switching to the better-looking number."),
    ("Is the gap really due to revisions, as is usually assumed?",
     "That was our hypothesis, and the data did not support it. Corrected data for the same months, version (b), earn less "
     "than (a): Sharpe [[tm_rev_test]] vs [[tm_rt_test]] in the test period and [[tm_rev_2124]] vs [[tm_rt_2124]] in "
     "2021–24."),
])
h2("8.3  Questions the audience will probably ask")
qa([
    ("Is your result too pessimistic?",
     "For the 12-month signal, yes, somewhat: with first releases one month sooner it earns a Sharpe of "
     "[[tm_first_2124]] instead of [[tm_rt_2124]] in 2021–24. For our conclusions about the models, no: the signal average, the benchmark every model is "
     "judged against, is almost unchanged: test-period Sharpe [[sr_avg_test]] with our data, [[avg_fresh_test]] with "
     "version (c) data."),
])

# ================================================================== 9 Models
h1("9  Models, inputs and trading rule (slide 9)")
para("Lead on the slide: **“Why machine learning? The signal average fixes all weights and directions in advance. Learned models could weight and combine the signals better and, with reinforcement learning, account for trading costs.”** "
     "This is the link from Part 1: the fixed rule is the benchmark, and this part asks whether learning from the data adds anything.")
para("Approach on the slide: every January we refit each model on all data up to then. It trades the next 12 months at 10% annual risk with 2 bp costs, and we score it by its test-period Sharpe ratio.")
table(["Model", "What it learns", "Inputs"], [
    ["**Forecast next month's return, then trade it with a fixed rule**", "", ""],
    ["Linear regression (OLS, ridge)", "one weight per input", "3 signals + 5 related series (8 inputs)"],
    ["Feedforward network", "nonlinear combinations", "the same 8 inputs"],
    ["LSTM", "patterns over time", "last 12 months of growth, inflation, carry, trend, returns"],
    ["**Choose the position directly**", "", ""],
    ["Network trained on the Sharpe ratio", "the position itself", "the same 8 inputs"],
    ["Reinforcement learning: Q-learning, planner, deep Q-network", "a trading policy", "the three signals, current position"],
], widths=[5.6, 3.8, 6.2], align="lll", caption="Table 4 on the slide. The 8 inputs: carry, trend, 12- and 3-month macro momentum, growth, inflation, yield level and yield slope. "
    "Fixed rule: long when the forecast is above the model's own past average, short when below; the position changes only when the gain beats the trading cost.")
bullets([
    "**Why two groups:** a good forecast need not make money, so besides forecasting models we train models that choose the position directly and are judged on what they earn.",
    "**Yield-curve inputs:** the 10-year yield level and the slope (10-year yield minus the 3-month rate), each standardised against its own past. The level input matters on slide 15: because yields fell for thirty years, it was on average [[level_z]] standard deviations below its own past over 1993–2014, so it tells a model which period it is in.",
    "**Why RL fits the problem:** the current position is part of what the agent sees and changing it costs money, so today's action changes tomorrow's situation. Button: **“The RL problem in detail”** jumps to the backup slide (Section 18.4).",
])
h2("9.1  Questions the audience will probably ask")
qa([
    ("Isn't RL overkill for a monthly bond position?",
     "Partly, and that is part of the finding. RL is built for problems where today's decision changes tomorrow's situation, which holds here "
     "because of trading costs. But RL needs the link between signals and returns to stay the same over time, and slides 11–12 show it did not. In simulated markets with a stable link and about as much data as we have, the deep Q-network reaches [[lab_dqn75]] of the ideal Sharpe (slide 13)."),
])

# ================================================================== 10 Results
h1("10  Test-period results: no model beats the signal average (slide 10)")
para("Lead on the slide: with models and benchmark defined, we compare them on the same test years, 2015–2026.")
table(["Strategy", "Sharpe ratio, test period"], [
    ["Signal average (fixed rule, nothing estimated)", "[[sr_avg_test]]"],
    ["Best of [[n_rl]] RL variants (known only after the test)", "[[rl_best_test]]"],
    ["RL agent picked on 2000–2014 data (the planner)", "[[rl_plan_test]]"],
    ["Feedforward network", "[[sr_mlp_test]]"],
    ["LSTM", "[[sr_lstm_test]]"],
    ["Network trained on the Sharpe ratio", "[[sr_snet_test]]"],
    ["Always long bonds", "[[sr_long_test]]"],
], widths=[10.0, 4.0], caption="Table 5 on the slide. January 2015 to September 2026, after 2 bp trading costs; each model refit every January on the data up to then.")
bullets([
    "**The RL agent we would have picked** on 2000–2014 data (the first planner, 2000–14 Sharpe [[rl_sel_val]]) earned [[rl_plan_test]]; the best of [[n_rl]] variants ([[rl_best_test]]) is known only after the test.",
    "**The feedforward network** forecast best of our networks, but barely (out-of-sample R² [[r2_mlp]]%), and earned [[sr_mlp_test]]: a better forecast did not mean better trades.",
    "**The network trained on the Sharpe ratio** was long in [[long_snet]]% of test months: it learned the upward drift of bond prices.",
])
para("Button: **“Do bigger models help?”** jumps to the backup slide on model size (Section 18.3). This slide has no takeaway box; the next part asks why the models lose.")
h2("10.1  Background: the networks (not on the slide)")
table(["Model", "R² test, %", "Sharpe to 2014", "Sharpe test", "Months long"], [
    ["Feedforward network", "[[r2_mlp]]", "[[sr_mlp_pre]]", "[[sr_mlp_test]]", "–"],
    ["LSTM on raw sequences", "[[r2_lstm]]", "[[sr_lstm_pre]]", "[[sr_lstm_test]]", "–"],
    ["Network trained on Sharpe", "–", "[[sr_snet_pre]]", "[[sr_snet_test]]", "[[long_snet]]%"],
    ["   + mirrored training", "–", "[[sr_smir_pre]]", "[[sr_smir_test]]", "[[long_smir]]%"],
    ["   + mirror, no yield-curve inputs", "–", "[[sr_snoc_pre]]", "[[sr_snoc_test]]", "[[long_snoc]]%"],
], widths=[5.6, 2.4, 2.6, 2.4, 2.6],
    caption="R² test: out-of-sample R² in the test period against the historical-average forecast. Sharpe to 2014: from the network's first trade (Dec 2004; LSTM Dec 2005) to Dec 2014. "
            "Sources: results/layer2_r2_oos.csv, layer2_strategies.csv, layer2_sharpe_net_positions.csv.")
bullets([
    "**R² is easy to beat after 2015:** the benchmark is the historical average return, by then a stale "
    "bull-market number. Forecasting a zero return every month scores +[[r2_zero]]% in the test period, more than the network's [[r2_mlp]]%.",
    "**Diebold–Mariano test:** in the test period no model is significantly more accurate than the historical mean (feedforward network "
    "t = [[dm_mlp]]). A linear regression on carry, trend, the yield curve and the macro signals is significantly _less_ accurate (t = [[dm_olsmacro]]). Against a forecast of zero, "
    "[[dm_zero_all_worse]] in the test period (results/ext_dm_test.csv).",
    "**Even the forecasting network rides the drift:** if we trade the raw level of its forecast rather than its deviation from its own past average, the Sharpe ratio is [[lvl_pre]] from Dec 2004 to Dec 2014 and [[lvl_test]] in the test period.",
    "**The LSTM** reads raw data with no hand-built momentum signal. It does not find momentum on its own: test R² [[r2_lstm]]% and a negative Sharpe ratio both before 2015 ([[sr_lstm_pre]]) and after ([[sr_lstm_test]]).",
])
h2("10.2  Background: the RL agents (not on the slide)")
bullets([
    "**[[n_rl]] variants**, chosen between only on their 2000–2014 Sharpe ratio: mirroring; a deep Q-network with a target network and early stopping; training on simulated histories from a VAR fitted to past data; compact states (the signal average in five buckets); a risk penalty; training only on the last 10 years; and 10 bp instead of 2 bp costs.",
    "**First versions lean long:** average position from 2000 to Sep 2026 (scale −1 to +1) +[[rl_avgpos_q]] for Q-learning, +[[rl_avgpos_plan]] for the planner, +[[rl_avgpos_dqn]] for the deep Q-network; beta to always long [[beta_q]]–[[beta_plan]] in 2000–14 (results/layer3_rl_summary.csv).",
    "**Mirroring brings the average position close to zero** and improves the 2021–24 Sharpe of all three agents: Q-learning from [[rl_q_2124]] to [[rl_qm_2124]], the planner from [[rl_plan_2124]] to [[rl_planm_2124]], "
    "the deep Q-network from [[rl_dqn_2124]] to [[rl_dqnm_2124]]. Range across all variants: test period [[rl_test_rng]]; 2021–24 [[rl_2124_rng]].",
    "**State persistence:** across the [[n_states]] states, the training-period average return had a correlation of only [[state_corr]] with the same state's average after 2015 (results/layer3_diagnosis.csv).",
])
h2("10.3  Questions we asked about these results")
asked([
    ("In an earlier draft we reported the mirrored Sharpe network at 0.11 in the test and 0.62 in 2021–24. Why is it now [[sr_smir_test]]?",
     "The earlier number came from a mistake in how we evaluated the network: before trading, we re-standardised its positions, which "
     "changed what it actually bet. The network now trades the positions it outputs. Do not quote the old numbers."),
    ("Is the long bias a bug in the agents (too little exploration)?",
     "No. The planner never explores (it computes its policy from estimated averages) and yet is the most long of "
     "the three first-version agents. So the long bias is a property of the training sample, not of the algorithm."),
    ("Do the “months long” numbers count months in which the agent did not trade?",
     "They did in an earlier version, which overstated the long bias. They now count only months with a position."),
])
h2("10.4  Questions the audience will probably ask")
qa([
    ("One variant earned [[rl_best_2124]] in 2021–24. Why not use it?",
     "That variant is the planner on the signal average in five buckets, mirrored, trained on the last 10 years only. Its 2000–14 Sharpe was [[rl_best_2124_val]], far below the [[rl_sel_val]] of the agent we selected, so our rule, which uses only data before 2015, would not have picked it. "
     "Choosing it now would be choosing with hindsight."),
    ("Did you tune the networks enough?",
     "Training of each network was stopped when its performance on the last 20% of its own training window stopped improving; the test period was never used for this. The model-size backup slide shows "
     "that bigger models do not help either. The training data rewarded being long (slide 11), and "
     "a bigger model only learns that pattern more precisely."),
])

# ================================================================== 11 Training data
h1("11  What the training data rewarded, 1993–2014 (slide 11)")
para("Lead on the slide: **“Why do the models lose? A model can only learn what its training data reward. So we first look at what the market paid in 1993–2014, the years the models trained on.”**")
table(["Coefficient (t-statistic)", "Training years 1993–2014", "Test years 2015 onward"], [
    ["Average return (bonds' upward drift)", "[[st_tr_int]]", "[[st_te_int]]"],
    ["Macro momentum", "[[st_tr_mac]]", "[[st_te_mac]]"],
    ["Carry", "[[st_tr_car]]", "[[st_te_car]]"],
    ["Trend", "[[st_tr_tre]]", "[[st_te_tre]]"],
], widths=[6.6, 4.0, 4.0], caption="Table 6 on the slide. No model involved: next month's bond excess return (in units of the bond's monthly volatility) regressed on the three standardised signals, three countries pooled; t-statistics in brackets, standard errors clustered by month (results/ext_stability.csv). Positive = following that signal paid.")
para("The two boxes on the slide, of equal size:")
bullets([
    "**Being long.** 1993–2014: paid; bonds rose almost every year (intercept t = [[st_tr_int_t]], the only t-statistic in the training column above 2). From 2015: no longer paid.",
    "**Betting against macro momentum.** 1993–2014: paid slightly (coefficient [[st_tr_mac]], not significant): bonds rose a little in the signal's “buy” months and more in its “sell” months. From 2015: no longer paid; following the signal earned ([[st_te_mac]]).",
])
para("Takeaway on the slide: **“Both patterns paid in the training years and reversed afterwards. Macro momentum is too weak for its direction to be learned reliably from 22 years of data.”**")
quote("Before looking inside the models, we look at what the market paid in their training years. No model is involved here. "
      "Bonds went up almost every year, the only significant number in the table, so being long paid. And following macro "
      "momentum lost slightly. From 2015 both reversed. Neither macro coefficient is significant: the signal is so weak that "
      "its direction learned from 22 years can easily come out wrong.")
h2("11.1  Questions the audience will probably ask")
qa([
    ("If the coefficients are not significant, how can you say the models learned the wrong sign?",
     "The models do not test significance; they fit what the data show. A small negative coefficient in training is enough for "
     "every one of them to load negatively. That is the problem: when a signal's true effect is small compared with the noise, the estimated sign can flip from one sample to the next."),
    ("Isn't the positive sign after 2015 also just noise?",
     "It could be. Our claim is not that macro momentum works after 2015; it is that estimating its sign from the pre-2015 data "
     "gave the wrong answer, while fixing the sign in advance from economic reasoning did not."),
])

# ================================================================== 12 Learned positions
h1("12  Learned positions: all trained models bet against macro momentum (slide 12)")
para("Lead on the slide: did the models learn these two patterns? We regress each model's monthly position on the three signals; the bar is the weight on macro momentum (negative = the model bets against it).")
figure("loadings.png", "Chart on slide 12 (Figure 4). Each model's standardised positions (from 2000, networks from Dec 2004, to Sep 2026) regressed on the three standardised signals: weight on macro "
       "momentum (results/ext_position_loadings.csv).", width=12.5)
para("The signal average puts +[[load_avg]] on macro momentum by construction. **All [[n_models]] trained models on the chart put a negative weight on it**, "
     "from [[load_mlp]] (forecasting network) to [[load_min]] (Sharpe-trained network, mirrored, without curve inputs). The ensemble of deep Q-networks, not shown, is negative too (in the caption).")
para("The two bullets separate two features of a position, which do not contradict each other:")
bullets([
    "**Response to the signal:** when macro momentum says “buy”, all trained models buy less, or sell: they trade against the signal. Reason: following the signal lost slightly in 1993–2014, and each model fits its weights to that sample. This is what the negative bars measure.",
    "**Average position:** without mirroring, the RL agents and the Sharpe-ratio network were long most of the time. Reason: bonds paid on average in [[n_states_pos]] of the [[n_states]] market situations the agents saw in training (average next-month return [[train_drift]] volatility units).",
])
para("Takeaway on the slide: **“Both hold at once: mostly long, but less long when macro momentum says buy. The models learned what paid in training; the signal average cannot, as its directions are fixed in advance.”**")
h2("12.1  Questions we asked about this slide")
asked([
    ("Which positions do we regress for the forecasting network: its forecasts or its trades?",
     "Its traded positions, after the fixed trading rule. An earlier version used the forecasts and showed −0.24; with the "
     "positions it actually traded the weight is [[load_mlp]]. The conclusion does not change."),
    ("Isn't this one finding counted many times?",
     "Yes: all models were trained on the same history, so it is one finding seen [[n_models]] times. It describes what the models learned, not a proven change in the world."),
])

# ================================================================== 13 Control experiment
h1("13  Control experiment: recovering a known signal (slide 13)")
para("Lead on the slide: a coding error could also explain the losses. To rule it out, we test the agents in a simulated market where we know the correct answer.")
para("The three steps on the slide:")
bullets([
    "**We set the rule:** next month's return = 0.1 × signal + noise, constant over time. The signal z is persistent: each month it keeps 0.95 times last month's value plus new noise.",
    "**Ideal strategy:** long when the signal is positive, short when negative: the best achievable Sharpe ratio. We set the strength so that this ideal Sharpe is about 0.2, 0.4 or 0.8. For comparison, in the real test period macro momentum earned [[sr_macro_test]] and the signal average [[sr_avg_test]].",
    "**Agents learn** from 25 or 75 asset-years of simulated data, without being told the rule, and are tested on a separate 300 simulated years. One asset-year = one country for one year; our real models trained on 12 to 90.",
], style="List Number")
table(["Agent, trained on", "75 asset-years", "25 asset-years"], [
    ["Deep Q-network", "[[lab_dqn75]]", "[[lab_dqn25]]"],
    ["Q-learning (as used on real data)", "[[lab_ex_q75]]", "[[lab_ex_q25weak]] (two weaker signals)"],
], widths=[6.6, 3.6, 4.6], caption="Table 7 on the slide: share of the ideal Sharpe ratio achieved, on separate simulated test years; range across three signal strengths, each averaged over 4 simulated samples "
    "(results/lab_learnability.csv, lab_exact_agents.csv). Approach following Dou, Goldstein and Ji (working papers, cited on the slide).")
para("Takeaway on the slide: **“When a stable rule exists, the agents find it, so the code works. The losses on real data come from the data, not the code.”**")
h2("13.1  Background")
bullets([
    "**The exact real-data agents:** the main lab agents are simplified for speed (for example, the lab's Q-learning updates every action at once). Run exactly as on real data, ε-greedy Q-learning earns [[lab_ex_q75]] of the ideal at 75 asset-years, but only [[lab_ex_q25weak]] at 25 asset-years when the true Sharpe is 0.2 or 0.4. "
    "Our first refit (January 2000) trained on about 12 asset-years, and the refits in the 2000–14 validation window on 12 to about 55. With a signal this weak, that is too little data to learn it reliably.",
    "**The network trained on the Sharpe ratio** also learns: with 75 asset-years it reaches at least 80% of the ideal Sharpe in [[sn04]] simulated "
    "training samples at a true Sharpe of 0.4, and in [[sn02]] at 0.2. It fails when, by chance, the signal did not pay off in the slice used for early stopping (results/lab_sharpe_net.csv).",
])
h2("13.2  Questions we asked about this slide")
asked([
    ("Earlier we concluded the signal was “too weak for RL to learn”. Is that still true?",
     "Only partly. Part of that earlier result came from a flaw in our first deep Q-network: it overfitted because it had no early stopping. With "
     "early stopping it earns [[lab_dqn75]] of the ideal Sharpe at 75 asset-years. What still limits it is the amount of training data: at 25 asset-years it earns [[lab_dqn25]]."),
    ("Is “75 asset-years, like our data” right?",
     "Not exactly. The RL agents train on all data from November 1995 up to each January refit, in 3 countries: about 12 asset-years at the first refit (January 2000), about 90 at the last (January 2026), 51 on average. The slide says “12 to 90”."),
])
h2("13.3  Questions the audience will probably ask")
qa([
    ("The lab is too easy: one signal, a linear relationship. Is that a fair test?",
     "It is the easiest case on purpose. If the agents failed even here, they would be badly built, and their failure on real data would tell us nothing about the "
     "data. They succeed, so the real-data failure must come from something the lab leaves out. The main candidate is that on real data the link between signal and return changed over time (slide 11)."),
])

# ================================================================== 14 Mirroring
h1("14  Mirroring: training on a sign-flipped copy of history (slide 14)")
para("Lead on the slide: **“Why remedies? The models learned to be long and to bet against macro momentum, and both patterns reversed after 2014. We try one remedy for each, starting with the long bias.”**")
para("Approach on the slide: to remove the reward for simply being long, we retrained the RL agents and the Sharpe-ratio network on real history plus a mirrored copy, in which every number is multiplied by −1 (a standard data-augmentation technique). Over both, the average return is zero.")
table(["Month", "Signal", "Yield input", "Bond return"], [
    ["Real 1", "+1", "−1.3", "+3%"],
    ["Real 2", "−1", "−1.3", "+1%"],
    ["Mirrored 1", "−1", "+1.3", "−3%"],
    ["Mirrored 2", "+1", "+1.3", "−1%"],
], widths=[4.0, 2.4, 2.8, 2.8], align="lrrr", caption="Table 8 on the slide (illustrative numbers). Grey rows on the slide: the mirrored copy. Yield input: interest-rate level relative to its own past; negative throughout 1993–2014 because yields fell.")
para("The three numbered steps on the slide:")
bullets([
    "**Real data only:** both months pay (+3%, +1%), whatever the signal says. The model learns: always be long.",
    "**Real plus mirrored:** the mirrored months pay the opposite (−3%, −1%), so being long earns zero on average. The signal still works: when it says buy, returns average +1%; when it says sell, −1%. The model learns: follow the signal.",
    "**Why it can fail:** the yield input flips too: −1.3 in real months, +1.3 in mirrored ones. A model that sees it can tell the two apart and learn “be long when the yield input is negative”. The long bias is back.",
], style="List Number")
para("Why −1.3: we feed the yield level as a z-score (today's 10-year yield minus the average of its past values, divided by their standard deviation). Over 1993–2014 it averaged [[level_z]] standard deviations, because yields kept falling below their own past average; it stayed below zero in about 99% of those months.")
h2("14.1  Questions the audience will probably ask")
qa([
    ("Why not just remove the average return before training?",
     "Mirroring has the same effect, but it does so by adding a copy of history that an RL agent can train on like any other history. Subtracting the average return by hand "
     "means choosing what the future average will be, which in 2014 nobody knew."),
])

# ================================================================== 15 Limits of mirroring
h1("15  Limits of mirroring: the yield level reveals the period (slide 15)")
para("Lead on the slide: mirroring removed the long bias in the example. We test it (A) in the lab, where bonds rise in training and fall in testing, and (B) with an input that tells real from mirrored months.")
figure("mirror.png", "Chart on slide 15 (Figure 5). A: Q-learning's Sharpe ratio in the lab, without and with mirroring (8 simulated samples). "
       "B: share of months with a long position for mirrored models, without and with a revealing input; 50% = no bias. Lab: deep Q-network with a fake input that sits far below zero, like the yield level. "
       "Real data: Sharpe-ratio network with yield level and slope, test months 2015 onward.", width=13.5)
bullets([
    "**A, mirroring works:** in a lab market whose training data drift up by [[train_drift]] standard deviations per month (like our real training data) and whose test data drift down, Q-learning without mirroring learns to be long and earns [[drift_q_nomir]]; with mirroring it earns [[drift_q_mir]], close to the ideal [[drift_oracle]] (true signal Sharpe 0.4, 75 asset-years; results/lab_drift.csv).",
    "**B, it fails with a revealing input:** in the lab we add one input with no predictive power that stays far below zero (it averages −1.3, like the real yield level). The mirrored deep Q-network is then long in [[leak_long]]% of test months, against [[leak_long_no]]% without it (results/lab_leak.csv). "
    "On real data the mirrored Sharpe-ratio network is long in [[long_smir]]% of test months with the yield-curve inputs and [[long_snoc]]% without them.",
    "**Why the yield level reveals the period:** it was negative in every real month (yields fell for 30 years) and positive in every mirrored one. It stayed negative after 2014, so the model treated the test years as real and stayed long.",
])
para("Takeaway on the slide: **“Mirroring works only without inputs that tell real from mirrored months, such as the yield level.”** This is what we add: not the technique, but when it breaks.")
h2("15.1  Questions the audience will probably ask")
qa([
    ("Why not mirror the yield level too?",
     "We already do: mirroring flips every input, the yield level included, on real data (src/layer2_utility.py) and in the lab (src/rl_lab.py). It does not help, because the network can "
     "still tell the real history (input near −1.3) from the mirrored one (near +1.3). The cleaner fix is to leave out inputs whose only use is to reveal the period, "
     "which is what the “no yield-curve inputs” variant does."),
    ("Is this specific to bonds?",
     "No. Any market with a long one-directional drift and a slow-moving input that tracks it (valuations in equities, for "
     "example) has the same risk, because the model can use that input to recognise the period and learn the drift through it."),
])

# ================================================================== 16 Sign restrictions
h1("16  Sign restrictions: fix the direction, estimate only the size (slide 16)")
para("Lead on the slide: mirroring addresses the long bias. The second problem was the direction: the models bet against macro momentum. A sign restriction rules that out (Campbell and Thompson 2008, cited on the slide).")
para("Approach on the slide: we forecast next month's return with three weights and trade the forecast; the three versions differ only in how the weights are set. The formula on the slide: "
     "**next month's return = w₁ × macro momentum + w₂ × carry + w₃ × trend.**")
figure("sign.png", "Chart on slide 16 (Figure 6). Test-period Sharpe ratio (2015 onward) after 2 bp costs. Versions 1 and 2 re-estimate the weights every January on past data ([[n_refits]] times); version 2 was specified once, not tuned.", width=13.5)
bullets([
    "**Version 1, all weights estimated:** [[sr_ols3_test]]. The free regression gives macro momentum a negative weight in [[n_ols_neg]] of [[n_refits]] refits.",
    "**Version 2, signs fixed (≥ 0), sizes estimated:** [[sr_sign_test]] (t = [[t_sign_test]]). Each weight must have the sign economics predicts. Because the estimated weight on macro momentum is negative in the training data, the restriction sets it to zero in [[n_macro_zero]] of [[n_refits]] refits: version 2 trades only carry and trend. "
    "Its out-of-sample R² is [[r2_sign]]%, the highest of any return-forecasting model (Diebold–Mariano t = [[dm_sign]], not significant).",
    "**Version 3, all weights fixed at one third (the signal average):** [[sr_avg_test]], the best of the three.",
])
para("Takeaway on the slide: **“The fewer weights are estimated from the data, the better the test result. The differences are not statistically significant (t = 0.97 for version 2).”**")
h2("16.1  Questions we asked about this slide")
asked([
    ("Was this tuned after seeing the results?",
     "We ran one specification and tuned nothing. But we chose to try it after seeing what the models had learned, so it is not "
     "a pre-registered test. Say both."),
])
h2("16.2  Questions the audience will probably ask")
qa([
    ("So the remedy just turns macro momentum off. What is the point?",
     "It shows what the data support: estimated from history, the best macro weight is zero or negative. Only fixing the "
     "weight in advance, like the one third in the signal average, keeps macro momentum in the portfolio."),
])

# ================================================================== 17 Conclusion
h1("17  Conclusion: data before models (slide 17)")
para("The answer at the top: **“What can machine learning learn from bond data since 1990? Mainly that bonds rose in the training years, a pattern that did not last.”** "
     "Each of the three findings states what we did and then the result, with one key number.")
table(["Finding", "What we did → Result", "Key number"], [
    ["1. Data", "Rebuilt the data as published at the time and compared it with standard backtest data → standard backtests look better mainly because their numbers are one month fresher, not because they are revised",
     "[[tm_rt_2124]] vs [[tm_first_2124]]: Sharpe 2021–24, our data vs one month fresher (not significant)"],
    ["2. Machine learning", "Trained regressions, neural networks and RL agents and tested them on 2015–2026 → none beat the fixed signal average; they learned to be long and to bet against macro momentum, which paid only in training",
     "[[sr_avg_test]] vs [[rl_best_test]]: test Sharpe, signal average vs best of [[n_rl]] RL variants"],
    ["3. Diagnosis and remedies", "Tested the code in a simulated market and tried two remedies → the code finds a stable signal; mirroring fails when the yield level reveals the period; sign restrictions help but drop macro momentum",
     "[[lab_dqn75]] of the ideal Sharpe recovered in the simulated market"],
], widths=[3.0, 8.4, 4.2], align="lll", caption="The three findings on slide 17.")
para("Box: **“Implication: with a short history and weak signals, fix each signal's direction from economics and weight the signals equally, rather than estimate them.”** "
     "Limitations line: 12 test years detect a true Sharpe ratio of 0.4 only [[pow04]]% of the time; returns are computed from yield curves, not traded futures; the test period contains one inflation episode (2021–24). "
     "Button: **“Statistical power”** jumps to the backup slide (Section 18.2).")
quote("Back to our question: what can machine learning learn from bond data since 1990? Mainly that bonds rose in the training "
      "years, a pattern that did not last. Standard backtests look better mainly because of timing, not revisions. No trained "
      "model beat the fixed signal average, because the models learned what paid in their training years. The code works when "
      "a stable rule exists, and the remedies help only partly. The implication: with short histories and weak signals, fix "
      "the directions from economics and weight the signals equally. Thank you.")
h2("17.1  Limitations in more detail")
bullets([
    "**Synthetic bond returns, not futures.** Their monthly correlation with returns built from the official month-end 10-year yields is [[fc_rng]] for the US and UK. A check against real futures prices is coded (src/futures_check.py) but needs a Bloomberg export.",
    "**Only one inflation episode in the test period.** Much of every strategy's test result comes from 2021–24. Example: the signal average has a Sharpe ratio of [[sr_avg_2124]] in 2021–24 but [[sr_avg_test]] over the whole test period.",
    "**Nothing survives the multiple-testing correction.** We evaluated [[n_var]] variants; the Bonferroni bar is t = [[bon_bar]]; our best variant, 3-month macro momentum, reaches t = [[best_t]].",
    "**Next step:** more countries (for example Japan, Canada and Sweden) traded against each other: long the countries with the strongest signal, short the weakest. A rise in all bond prices together then cancels out, so a model cannot profit from learning “bonds go up”.",
])
h2("17.2  Questions the audience will probably ask")
qa([
    ("So did you find nothing?",
     "No. A loss alone could reflect a coding error. We also show why the models lose, that the code recovers a stable rule in a simulated market, and when the standard remedy fails. "
     "The signal average's test Sharpe of [[sr_avg_test]] is not significant on its own (t = [[t_avg_test]]); the point is relative: the rule that estimates nothing beat every rule that learned from data."),
    ("What would you do differently with more time?",
     "The cross-country design above, and a check of our synthetic returns against real futures prices. For the cross-country design we checked the data: Japan, Canada and Sweden are "
     "feasible for most series, but Japan's real-time CPI stops in mid-2021."),
    ("What is the one lesson for someone using ML in finance?",
     "Before asking which model, ask what the data can teach: when the data were actually available to investors, and whether the relationship was "
     "stable over the training sample. A model can only learn what its training sample rewarded."),
])

# ================================================================== 18 Appendix
h1("18  Appendix (backup slides)")
para("After the conclusion comes a plain slide with only “Questions?”, then seven backup slides. Each is reached by a button on a main slide and has a Back button. They are numbered separately (1/7 to 7/7).")
h2("18.1  Questions? (plain slide)")
para("No headline or footer. It sits at the start of the appendix so the backup slides follow it directly.")

h2("18.2  Statistical power of the test (from slide 17)")
para("Lead on the slide: none of the key comparisons is statistically significant; this slide reports how much a 12-year test period can detect. "
     "Approach: power of a one-sided 5% test for a strategy with a true Sharpe ratio of 0.4 (close to the signal average) over 12 years, for a single test and after a Bonferroni correction for the [[n_var]] variants tried.")
table(["", "One test", "After [[n_var]] tries"], [
    ["Power: probability of a significant result", "[[pow04]]%", "[[pow04_bon]]%"],
    ["Years of data needed for 80% power", "[[yrs04]]", "[[yrs04_bon]]"],
    ["t-statistic required", "1.65", "[[bon_bar]]"],
], widths=[8.0, 3.0, 3.6], caption="Table 9 on the backup slide (results/ext_power.csv; src/power.py uses t ≈ Sharpe × √years).")
bullets([
    "**[[best_t]]:** the highest t-statistic in the test period among all [[n_var]] variants; it belongs to 3-month macro momentum. [[n_above_165]] variant passes the single test (t > 1.65), none passes the "
    "corrected one (results/ext_multiple_testing.csv).",
    "**Trading costs do not drive the results:** the slide gives the signal average's Sharpe at 0, 2 and 10 bp. Full table below; costs barely move the simple signals because they trade slowly (turnover [[turn_avg]] for the signal average, [[turn_rl]] for the selected RL agent).",
])
table(["Test Sharpe at a trading cost of", "0 bp", "2 bp", "10 bp"], [
    ["Macro momentum (12m)", "[[cost_macro_0]]", "[[cost_macro_2]]", "[[cost_macro_10]]"],
    ["Signal average", "[[cost_avg_0]]", "[[cost_avg_2]]", "[[cost_avg_10]]"],
    ["RL (validation-selected)", "[[cost_rl_0]]", "[[cost_rl_2]]", "[[cost_rl_10]]"],
], widths=[6.6, 2.2, 2.2, 2.2], caption="Not on the slide; results/ext_costs.csv.")
para("Takeaway on the slide: **“The test period is too short to confirm or rule out a Sharpe ratio of 0.4.”**")
qa([
    ("Then why should anyone believe anything in this talk?",
     "Our claims are mostly about _what the models learned_ and _why_, which we can show directly (their positions, their loadings and the lab experiments), "
     "not about which strategy will earn the most. On performance we say only that no trained model beat the simple average."),
    ("Why count [[n_var]] variants?",
     "Every strategy, model and RL variant we evaluated on the test period counts, including the ones we would not have "
     "reported. A bigger count raises the Bonferroni bar and makes it harder for us to claim significance: the conservative choice."),
])

h2("18.3  Model size: larger models do not help (from slide 10)")
figure("complexity.png", "Chart on the backup slide (Figure 7). Regressions on random nonlinear features of the eight inputs, test period 2015+ (Hastie, Montanari, Rosset and Tibshirani 2022, cited on the slide). Ridge penalty "
       "chosen on a time-ordered validation split.")
bullets([
    "What the chart tests: does a bigger, more flexible model forecast better? We turn the eight inputs into many random features (randomly weighted sums of the inputs with negative values set to zero, a ReLU). A regression on these features is a stand-in for a neural network whose size we control. The x-axis is the number of features divided by the number of training observations, from 0.1 to 10. Inputs are capped at ±3 standard deviations; models are refitted every 24 months.",
    "**Without a penalty** the forecast error explodes near the point where the number of features equals the number of "
    "observations: the regression can then fit every training month exactly, noise included. Its test-period R² is negative at every size (−39.5% for the smallest model, worse than −10,000% from 0.9 features per observation upward).",
    "**With a ridge penalty** the forecast stays close to the historical average: test R² between −0.2% and −2.6% at every size.",
    "Trading the forecasts gives test-period Sharpe ratios between −0.45 and 0.16 without the penalty, with no pattern, and between −0.43 and 0.00 with it. No size comes close to the signal average ([[sr_avg_test]]).",
])

h2("18.4  Reinforcement-learning set-up (from slide 9)")
table(["", "Definition"], [
    ["State", "Macro tercile × trend sign × carry tercile (18) × current position (5)"],
    ["Action", "Target position in {−1, −½, 0, ½, 1}, scaled to 10% annual risk"],
    ["Reward", "Position × next-month excess return − 2 bp × notional traded (− optional risk penalty)"],
    ["Q-learning", "ε-greedy with ε(t) = exp(−βt); learning rate falls with visit count; discount 0.95"],
    ["Planner", "Estimated transition matrix and shrunk mean returns, solved by value iteration"],
    ["DQN", "Neural Q-function on continuous signals, trained offline with a frozen target and early stopping"],
    ["Mirroring", "Adds a sign-flipped copy of history so the pre-2015 drift cannot be learned"],
    ["Selection", "Highest 2000–2014 Sharpe among [[n_rl]] variants; 2015+ not used"],
], widths=[2.8, 12.8], align="ll",
    caption="Table 10 on the backup slide states these in plain words. The position is part of the state and trading is costly, so actions change future states: a sequential problem.")
para("How to read it. Macro momentum and carry are each put in one of three buckets (cut at ±0.43 standard deviations, which splits a normal distribution into thirds) and trend in one of two: 3 × 3 × 2 = 18 market situations, times the agent's current position. "
     "ε(t) is the probability of trying a random action at step t; it falls towards 0 at speed β. Discount 0.95: a reward one month ahead counts 95% as much as one today. Shrunk mean returns: the planner's average return for each situation is pulled towards zero as if 24 extra months of zero return had been seen. "
     "All agents are refitted every January and learn offline from a fixed history. If asked whether exploration speed matters: with the exploration-decay rate β multiplied by 0.2 and by 50, the mirrored Q-learner's 2000–2014 Sharpe is [[expl_lo]] and [[expl_hi]], against 0.07 with the standard rate (results/layer3_rl_summary.csv): RL results are "
     "sensitive to tuning settings, one more reason the simple average, which has none, is the safer choice.")

h2("18.5  Data validation against independent sources (from slide 4)")
table(["Check", "Series compared", "Correlation"], [
    ["Germany growth, 2013–24", "Our signal vs ALFRED copies of the OECD vintages", "[[vint_de_growth]]"],
    ["UK growth, 2013–24", "Our signal vs ALFRED copies of the OECD vintages", "[[vint_uk_growth]]"],
    ["Germany inflation, 2013–24", "Our signal vs ALFRED copies of the OECD vintages", "[[vint_de_inflation]]"],
    ["UK inflation, 2013–24", "Our signal vs ALFRED copies of the OECD vintages", "[[vint_uk_inflation]]"],
    ["US returns, 1990–2026", "Synthetic 10y zero vs month-end par-yield return (FRED)", "[[fc_us]]"],
    ["UK returns, 1993–2026", "Synthetic 10y zero vs month-end par-yield return (BoE)", "[[fc_uk]]"],
    ["Germany returns", "Synthetic 10y zero vs monthly-average yield return (OECD)", "[[fc_de]]"],
], widths=[4.4, 8.6, 2.6], align="llr",
    caption="Detail behind Table 11 on the backup slide, which shows the ranges. Vintage check: June 2013 to March 2024 ([[vint_months]] months). Germany has only "
            "monthly-average yields, which blur returns; the UK gives [[fc_uk_avg]] with averages.")
bullets([
    "**What the vintage check shows:** we read the OECD editions correctly: correlation [[vint_rng]], same sign in [[vint_sign_rng]] of months.",
    "**What it cannot show:** whether our data were as up to date as possible. ALFRED's copies and our files are both OECD editions, so both share the same one-month delay; that delay is the timing "
    "effect on slide 8.",
    "**Germany [[fc_de]]:** not a problem with our data. The only free official German 10-year yield is the monthly average, which smooths and shifts returns; the same comparison with UK monthly averages gives [[fc_uk_avg]], just as low.",
])

h2("18.6  Sharpe ratio by inflation level (from slide 6)")
figure("regimes.png", "Chart on the backup slide (Figure 8). Sharpe ratio of each strategy in country-months with inflation, as published at the time, at most 3% vs above 3%; every country-month from January 2000 counts once; after 2 bp costs.", width=11.5)
bullets([
    "**Always long:** Sharpe [[rg_long_lo]] when inflation is at most 3%, [[rg_long_hi]] above 3%: bonds earn when inflation is low.",
    "**Trend and macro momentum** have negative Sharpe ratios in low inflation ([[rg_trend_lo]] and [[rg_macro_lo]]) and positive "
    "ones in high inflation ([[rg_trend_hi]] and [[rg_macro_hi]]). **Signal average:** [[rg_avg_lo]] and **[[rg_avg_hi]]**. **Carry** earns in both ([[rg_carry_lo]], [[rg_carry_hi]]).",
    "**Does macro add anything beyond carry and trend?** A little: regressing macro momentum's monthly return on carry's and trend's over the test period gives an alpha of [[span_alpha]]% a year, t = [[span_t]], so it could easily be luck.",
])
para("Takeaway on the slide: **“Trend, macro momentum and the signal average earn mainly when holding bonds loses.”** Why 3%: a round number just above the 2% inflation targets; it puts [[n_lo]] country-months in the low group and [[n_hi]] in the high group, and we tried no other threshold.")

h2("18.7  Sharpe ratios by inflation and interest-rate regime (from the previous backup slide)")
table(["Strategy", "Infl. ≤ 3%", "Infl. > 3%", "Cutting", "Hiking", "k-means high infl."], [
    [lab] + [f"[[rg_{k}_{c}]]" for c in ("lo", "hi", "cut", "hike", "km")]
    for lab, k in [("Always long", "long"), ("Carry", "carry"), ("Trend", "trend"), ("Macro momentum (12m)", "macro"),
                   ("Signal average", "avg"), ("Feedforward network", "mlp"), ("LSTM", "lstm"),
                   ("RL (validation-selected)", "rl")]
], widths=[4.6, 2.0, 2.0, 2.0, 2.0, 3.0],
    caption="Table 12 on the backup slide (results/ext_regimes.csv). Sharpe ratios after costs, three countries pooled, from January 2000. Hiking/cutting: the 3-month rate more than 0.25 points above/below its level 12 months earlier; months in between not shown. "
            "k-means groups are formed after the fact using the whole sample (90 country-months in the high-inflation group); no investor could have known them at the time.")
bullets([
    "The RL agent and the LSTM behave like always long: [[rg_rl_lo]] and [[rg_lstm_lo]] when inflation is at most 3%, [[rg_rl_hi]] and [[rg_lstm_hi]] above 3%. They learned the drift, which pays when inflation is low.",
    "The signal average does the opposite and is the best of all strategies in high inflation ([[rg_avg_hi]]).",
    "Whether central banks were cutting or hiking matters less than inflation: the signal average has [[rg_avg_cut]] versus [[rg_avg_hike]], compared with [[rg_avg_lo]] versus [[rg_avg_hi]].",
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
