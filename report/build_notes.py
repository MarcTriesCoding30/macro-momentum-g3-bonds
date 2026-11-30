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
para("**The question.** What can machine learning actually learn from monthly bond data since 1990 (January 1990 to October 2026)? From 1990 until 2020 "
     "bond yields fell, and falling yields mean rising bond prices, so simply holding bonds paid almost every year. From 2021 "
     "inflation pushed yields up and bond prices fell, the largest bond loss in decades: always holding bonds had a Sharpe ratio (defined below) of [[sr_long_2124]] in 2021–24. We give deep learning (neural networks) and reinforcement learning (RL) the economic signals investors actually had on each date, and ask what they learn. "
     "This is the opening of the talk (slide 3), and the answer comes right after it (slide 4).")
para("**Five words you need first.**")
bullets([
    "**Sharpe ratio:** return per unit of risk: the average yearly return divided by the yearly volatility (the standard deviation of returns, i.e. how much they swing). 0 means the strategy earned "
    "nothing; 0.3–0.5 is respectable for a single bond signal; negative means it lost money.",
    "**Macro momentum:** a trading rule. If growth (industrial production) and inflation (consumer prices) have risen over the past 12 months, bet that bond prices "
    "fall (go short), because rising growth and inflation usually push yields up; if they have fallen, go long (own the bond).",
    "**Data as published vs. revised data:** economic statistics are first published with a delay and corrected for years "
    "afterwards. “As published” means only the numbers an investor could actually see on that day. “Revised” means today's "
    "corrected numbers, which nobody had at the time.",
    "**Trained model:** a model that learns its trading rule from past data (neural networks and reinforcement-learning "
    "agents). It is trained on 1993–2014 and tested on 2015 onward, which it has never seen.",
    "**Signal average:** the simplest possible rule: average three signals with equal weights (one third each): macro momentum, carry (what the bond earns in a month if interest rates do not change) and trend (the bond's own return over the past 12 months). The direction "
    "of each signal is fixed in advance by economic reasoning (e.g. high carry means buy). It estimates nothing from past returns, so it cannot pick up a pattern that held only in the past.",
])
para("**Finding 1: when the data arrive matters more than how they are later revised (slides 8–10).**")
para("**How the signal is used.** On the last day of every month we compute macro momentum and set the position for the "
     "next month. We can only use numbers that have already been published on that day. Industrial production and inflation "
     "for a given month are published weeks later. So in our German and UK data the newest industrial-production figure is 3 months old and the newest inflation figure 2 months old on the decision day ([[oecd_a_pct]]% of country-months; table below).")
para("**The four versions we compare.** They differ only for Germany and the UK; for the US all four use the same real-time "
     "data from ALFRED, the St. Louis Fed archive that stores each US statistic exactly as it was published on each date. “3 months old” means: on 30 September we use the figure for June.")
table(["Version", "Newest industrial production", "Newest inflation", "Values used", "Sharpe 2021–24"], [
    ["(a) Real time, our baseline: the OECD data file (“edition”) released in the decision month", "3 months old", "2 months old",
     "as first published", "[[tm_rt_2124]]"],
    ["(b) Corrected data, same delay", "3 months old (same months as a)", "2 months old (same months as a)",
     "today's corrected values", "[[tm_rev_2124]]"],
    ["(c) First release, one month newer: the OECD edition released one month after the decision month, used as if known on the decision day", "2 months old", "1 month old",
     "as first published", "[[tm_first_2124]]"],
    ["(d) The usual backtest (common shortcut): today's corrected data, assuming each figure was known after the national office's normal delay", "2 months old", "1 month old",
     "today's corrected values", "[[tm_revfresh_2124]]"],
], widths=[5.6, 2.6, 2.6, 2.6, 2.0], align="lllll",
    caption="Sharpe ratio in 2021–24 of 12-month macro momentum, US, Germany and UK combined, after trading costs of 2 bp (0.02%) (results/layer1_realtime_vs_final.csv). "
            "How often the ages hold in the OECD files: in the real-time edition, industrial production is 3 months old and inflation "
            "2 months old in [[oecd_a]] of [[oecd_n]] country-months ([[oecd_a_pct]]%); the next edition is exactly one month newer "
            "in both in [[oecd_c]] ([[oecd_c_pct]]%).")
bullets([
    "**Example (Germany, decision on 30 September 2022):** version (a) uses industrial production for [[ex_a_ip]] and "
    "inflation for [[ex_a_cpi]], exactly as first published; version (c) uses [[ex_c_ip]] and [[ex_c_cpi]].",
    "**“The usual backtest” (d)** is the common shortcut when there is no archive of past releases: download today's data and assume each number "
    "became known after the national statistics office's normal delay (2 months for industrial production, 1 for inflation). "
    "It gives the best result of the four: a Sharpe ratio of [[tm_revfresh_2124]] in 2021–24, against [[tm_rt_2124]] for our real-time baseline (a). But it uses corrected numbers nobody had at the time.",
    "**Why (c) is realistic:** the German and British statistics offices publish each figure before the OECD file carries it. The ages in version (c), 2 months for industrial production and 1 for inflation, are exactly the national offices' normal delays (the same ones the usual backtest assumes). "
    "So an investor reading the national releases directly would have had numbers close to version (c)'s: in [[oecd_c_pct]]% of country-months the next OECD edition is exactly one month newer in both series.",
    "**What it means (Sharpe ratios in 2021–24):** (a) and (b) use the same months and differ only in the corrections: no gain ([[tm_rt_2124]] with first-published values vs "
    "[[tm_rev_2124]] with corrected values). (a) and (c) use the same first-published values and differ only in timing: the Sharpe ratio rises "
    "from [[tm_rt_2124]] to [[tm_first_2124]]. So the corrections did not help; one month less delay did. Neither difference is statistically significant (timing: t = [[timing_t]]; corrections: t = [[rev_t]]).",
])
para("**Finding 2: the models learned the period, not the signal (slides 11–14).**")
bullets([
    "**What we did:** we trained neural networks and reinforcement-learning agents to trade the three signals, compared them "
    "with the signal average, and then looked inside them: we regressed each model's monthly positions (2000 onward) on the three signals to see whether it trades with or against "
    "each signal.",
    "**What we found:** in the test period (January 2015 to September 2026) the signal average had a Sharpe ratio of [[sr_avg_test]]; the best of the [[n_rl]] reinforcement-learning variants "
    "[[rl_best_test]], the best neural network [[sr_mlp_test]]. And all [[n_trained_neg]] trained models trade _against_ macro "
    "momentum: their position goes down when the signal says buy ([[n_neg]] of them are on the chart).",
    "**What it means:** in their training years, 1993–2014, bonds went up almost every year and macro momentum happened to "
    "point the wrong way (in a regression of next-month returns on the three signals over 1993–2014, its coefficient is [[st_tr_mac]], t-statistic in brackets). The models learned exactly that: “be long bonds” and “bet against macro momentum”. That was a "
    "feature of that period, not a lasting rule: from 2015 always holding bonds had a Sharpe ratio of [[sr_long_test]], and the macro coefficient turned positive, [[st_te_mac]]. The signal average could not make this mistake "
    "because its signal directions are fixed in advance and it estimates nothing from the data.",
])
para("**Finding 3: the algorithms work when the data allow it; mirroring (explained below) fails if an input tells the model which period it is looking at "
     "(slides 15–16).**")
bullets([
    "**What we did:** to check that our models are not simply broken, we created artificial markets on the computer in which "
    "we decide the true rule (“this signal predicts returns, always”) and trained the same kinds of agents there. "
    "We measure training data in “asset-years”: one country for one year is one asset-year, so 3 countries over 25 years are 75 asset-years.",
    "**What we found:** with 75 asset-years of training data, near the upper end of what our real models are trained on (12 to 90 asset-years), the deep Q-network (a reinforcement-learning agent that uses a neural network) earns "
    "[[lab_dqn75]] of the ideal Sharpe ratio, i.e. that of a trader who knows the true rule (the range covers true signal strengths of 0.2, 0.4 and 0.8 Sharpe, each averaged over repeated simulations). So the algorithm can find a signal, if the signal is "
    "stable and there is enough data.",
    "**Mirroring** is our fix for the “bonds go up” problem: we also train the model on an upside-down copy of history "
    "(every return and every signal multiplied by −1, so every rise becomes a fall). In the combined data the average return is zero, so “always be long” no longer pays. It works, except when the model gets an input that "
    "tells it which copy it is looking at. The level of interest rates did exactly that: it fell for thirty years, so the "
    "model could tell the real history from the flipped one. The mirrored network trained on the Sharpe ratio, with yield-curve inputs, was still long in [[long_smir]]% of test months (2015 on); without those inputs, in [[long_snoc]]%.",
])
para("**The lesson (slides 17 and 19).** When the data are this short (22 training years, 1993–2014) and the signals this weak, fix the economic structure in advance (the direction of each signal, equal weights) instead of "
     "estimating it.")
para("**If someone asks “so you found nothing?”** We found why the learned models fail here, and that the simplest rule, "
     "fixed signs and equal weights, beat all of them in the test period. A negative result on its own proves little, because broken code could also produce it; a negative result with the "
     "mechanism (why the models fail), a control showing the algorithms work (the simulation lab), and the case where the standard fix (mirroring) breaks, is a finding.")
h2("Where the project is strong")
bullets([
    "**The data work.** Rebuilding the signal from what was published at each date (every archived US release in ALFRED, every monthly OECD edition "
    "since February 1999) is exactly what the usual backtest (version d) skips. Splitting the gap between (a) and (d) into revisions and timing contradicts the common "
    "assumption that revisions are the problem: in our data the one-month timing difference moved the Sharpe ratio far more than the corrections did, though neither effect is statistically significant.",
    "**The diagnosis.** Regressing each model's positions on the signals shows what it learned, not just that it lost.",
    "**The control.** The simulation lab (artificial markets where we set the true rule) rules out “your code is broken”, because the same agents find the rule there; this follows the laboratory approach of "
    "Lectures 17–18.",
    "**The honesty.** Three checks say what the sample can "
    "and cannot show: power analysis (how likely a real effect would be detected in 11.8 test years), the Bonferroni correction for having tried [[n_var]] variants, and Diebold–Mariano tests (is one forecast significantly more accurate than another).",
    "**A usable positive result.** The signal average barely changes when the macro data arrive one month sooner (test-period Sharpe ratio [[sr_avg_test]] with our real-time data, [[avg_fresh_test]] with version (c) timing), and it has a Sharpe ratio of "
    "[[rg_avg_km]] in the high-inflation months: the 90 of 963 country-months in this comparison that a k-means clustering of growth and inflation puts in its high-inflation group (see Key terms).",
])
h2("Where it is weaker, and what to answer")
qa([
    ("Is any of this significant?",
     "No. Across all [[n_var]] variants we tried, the best t-statistic in the test period (2015 on) is [[best_t]]. Because we tried so many, the Bonferroni correction raises the bar for 5% significance from 1.65 to [[bon_bar]]; "
     "the timing effect (version c minus version a, 2021–24) has t = [[timing_t]]; the signal average has t = [[t_avg_test]] in the test period. With 11.8 test years, a strategy whose true Sharpe ratio is 0.4 "
     "would pass a one-sided 5% test only [[pow04]]% of the time (slide 18). We say “the sample is too short to tell”, not “it works”."),
    ("All the models bet against macro momentum: isn't that one result counted many times?",
     "Yes. All [[n_trained]] models learned from the same single history of three bond markets, so this is one pattern seen [[n_trained]] times, not [[n_trained]] independent findings. And the sign flip itself is not significant: in a regression of next-month bond returns on the three signals, the macro coefficient is "
     "[[st_tr_mac]] in 1993–2014 and [[st_te_mac]] from 2015 (t-statistics in brackets, both below 2). So say it precisely: the models fitted noise that happened to "
     "point the wrong way. That still supports the lesson: when a signal is this weak (t-statistics around 1), a direction estimated from data can easily come out wrong."),
    ("Isn't your real-time result just a slow data source?",
     "Partly, and we show it: the OECD file usually carries a figure one month after the national offices publish it (in [[oecd_c_pct]]% of country-months the next edition is exactly one month newer), which is why we built the "
     "four-version comparison of Finding 1. With first releases one month sooner (version c), 12-month macro momentum improves (2021–24 Sharpe ratio [[tm_first_2124]] instead of [[tm_rt_2124]]), "
     "the 3-month version gets worse (test-period Sharpe ratio [[macro3_fresh_test]] instead of [[sr_macro3_test]]), and the signal average barely moves ([[avg_fresh_test]] instead of [[sr_avg_test]]). So the conclusions about the models "
     "do not depend on the slower OECD timing."),
    ("Do the algorithms really work, or only with lots of data?",
     "With enough data. In the simulation lab, the same ε-greedy Q-learning agent we use on real data reaches [[lab_ex_q75]] of the ideal Sharpe ratio (that of a trader who knows the true rule) with 75 asset-years of training data; with 25 asset-years and "
     "a weak signal (true Sharpe 0.2 or 0.4) only [[lab_ex_q25weak]]. The honest answer: what limits the models is how much data there is and whether the rule stays the same over time, not the algorithm design."),
    ("Is mirroring your invention?",
     "No: training on sign-flipped data is a known augmentation idea. Our part is showing when it fails: if an input such "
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
    ("Real-time data, vintages, revisions and publication delay",
     "Economic statistics are published with a delay (by the national offices: 1 month for CPI, the consumer price index, and 2 months for industrial production; src/config.py) and revised for "
     "years afterwards. A vintage is the dataset exactly as it looked on one date. “Real-time” means at every month-end we "
     "use only the vintage available that day. “Revised” data are today's numbers, which nobody could have known at the time."),
    ("ALFRED and the OECD revisions database",
     "ALFRED (St. Louis Fed) stores every vintage of US series; we use the vintage available at each month-end since 1988. "
     "For Germany and the UK we use every monthly edition of the OECD's short-term statistics revisions database since "
     "February 1999. An OECD edition usually carries a figure one month after the national statistics office publishes it (in [[oecd_c_pct]]% of country-months the next edition is exactly one month newer); slide 9 shows what that month costs."),
    ("First release",
     "The first published number for a given month, before any revision."),
    ("The usual backtest",
     "The common shortcut for testing a macro signal without an archive of past releases: download today's (corrected) data and assume each number became known after the "
     "national statistics office's normal publication delay (here 2 months for industrial production, 1 month for "
     "inflation). It uses numbers nobody had at the time, and its newest figures are one month newer than in our real-time OECD data (2 vs 3 months old for industrial production, 1 vs 2 for inflation)."),
    ("Sharpe ratio",
     "Annual return divided by annual volatility. Our main yardstick, always after trading costs. For a single bond signal, "
     "0.3–0.5 is respectable. For comparison, always holding bonds had a Sharpe ratio of [[sr_long_val]] in 2000–14 and [[sr_long_test]] from 2015 to September 2026."),
    ("Volatility target",
     "Each country's position is scaled so that a full position targets 10% annual volatility. This makes the three countries comparable and "
     "lets us compare Sharpe ratios rather than raw returns."),
    ("Trading costs and turnover",
     "We charge 2 basis points (0.02%) per unit of notional traded. Turnover is how much of the position changes each month. "
     "We also report 0, 5 and 10 bp (slide 18)."),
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
     "How much better a forecast is than the historical average return, in percent of squared error (Lecture 2). Positive "
     "means it beats the average. After 2015 the historical average (of all past returns) still mostly reflected the years when bonds rose, so it predicted gains that did not come. Beating it was easy: "
     "a forecast of zero scores +[[r2_zero]]% in the test period."),
    ("Diebold–Mariano test",
     "A test of whether one forecast is significantly more accurate than another."),
    ("Signal average (the benchmark)",
     "The simple average of the three standardised signals (macro momentum, carry, trend). It estimates nothing: each signal's "
     "sign comes from economics and the weights are fixed at one third. Every trained model has to beat it."),
    ("OLS and Ridge",
     "OLS (ordinary least squares) is plain linear regression. Ridge adds a penalty that shrinks the coefficients towards zero to reduce overfitting (fitting noise in the training data that does not repeat)."),
    ("Feedforward network (MLP) and LSTM",
     "A feedforward network is a standard neural network that maps this month's inputs to a forecast. An LSTM is a network "
     "that reads a sequence (here the last 12 months of raw real-time data) and can remember patterns over time."),
    ("Network trained on the Sharpe ratio",
     "Instead of forecasting the return and then trading the forecast, the network outputs a position directly and is trained "
     "to maximise the Sharpe ratio of those positions (Lecture 13: a better forecast need not make more money)."),
    ("Reinforcement learning (RL): state, action, reward",
     "An agent learns a trading policy (a rule from what it sees to a position) by trial and error. The state is what it sees: the signals sorted into a few ranges (“buckets”; 18 states in the first versions) and its current "
     "position), the action is the new position, the reward is next month's profit minus trading costs. Because the current "
     "position is part of the state and trading costs money, today's action changes tomorrow's situation: a sequential "
     "problem, not a one-shot bet."),
    ("Q-learning, ε-greedy",
     "Tabular Q-learning keeps a table of the value of each action in each state and updates it from experience. ε-greedy "
     "means the agent tries a random action with probability ε (which falls over time) and otherwise takes the best known one."),
    ("Planner (value iteration)",
     "A model-based agent: it estimates how states follow each other and what they pay on average, then solves for the best "
     "policy by value iteration (repeatedly recomputing each state's value from its payoff and the states that follow, until the values stop changing). It never tries random actions; it plans (Lecture 16)."),
    ("Deep Q-network (DQN), early stopping",
     "Q-learning where a neural network replaces the table, so it can use continuous signals (Mnih et al. 2015). Early "
     "stopping halts training when performance on a held-out slice of the training data stops improving, to avoid overfitting."),
    ("Drift and regime",
     "Drift is the average return. From 1990 until 2020 yields fell, so bonds went up almost every year: a positive "
     "drift (always holding bonds had a Sharpe ratio of [[sr_long_val]] in 2000–14). A regime is a stretch of years in which markets behave differently from other years, for example the 1990–2020 bull market (rising bond prices) or the 2021–24 inflation shock."),
    ("Mirror augmentation",
     "Training on history plus a sign-flipped copy of it (every return and signal multiplied by −1). In the combined data the "
     "average return is zero, so a model cannot learn “bonds go up”; it can only learn how returns depend on the signals."),
    ("Loading (what a model learned)",
     "We regress a model's monthly positions (standardised, all three countries, January 2000 onward) on the three signals. The coefficient on a signal is its loading: positive means the "
     "model trades with the signal, negative means against it."),
    ("Simulation lab, asset-years, ideal Sharpe",
     "Artificial markets where we decide the true relationship between signal and return. An asset-year is one country for "
     "one year of training data; our real training windows have 12 to 90. The ideal (oracle) Sharpe is what a trader who "
     "knows the true relationship would earn."),
    ("k-means",
     "A clustering method that sorts country-months into groups with similar values, here three groups based on 12-month growth and inflation (Lecture 15): high inflation, recession/low growth, normal. The groups are "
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
para("The title slide states the two questions in the subtitle: does macro momentum in government bonds work with the data "
     "investors actually had at each month-end (not today's corrected numbers), and what do deep learning and RL learn when they trade it?")
quote("Two questions. Does macro momentum in government bonds survive when you only use the data that were available at "
      "the time? And when deep learning and reinforcement learning are asked to trade it, what do they actually learn?")
para("The talk is framed by one question, asked on slide 3: **what can machine learning learn from 30 years of bond "
     "data?** The answer, in one line: mostly that bonds went up (a positive total return in about four of every five years from 1990 to 2020). All [[n_trained]] trained models absorbed this the same way: every one ended up betting against macro momentum, because in their training years macro momentum lost money (slides 11–14).")
para("The outline slide (dark background) is the road map: Setup; Finding 1, when the data arrive; Finding 2, the models "
     "learned the period; Finding 3, the algorithms work when the data allow it; Lesson, limits and conclusion; Appendix. “Learned the period” means: the models copied what happened to pay in their training years (mainly that bonds rose), not the economic signal. “When the data allow it” means: when the link between signal and return stays the same over time and there are enough data, as in the simulated markets of slides 15–16. The bar at the top of every slide shows "
     "the five sections on the left and one circle per slide on the right, with the current one filled.")

# ================================================================== 3 Question
h1("3  What can machine learning learn from bond data since 1990? (slide 3)")
para("This slide asks the question of the talk and introduces the signal the models are given. The top line sets the "
     "scene: from 1990 to about 2020 bond yields trended down, and a bond's price rises when its yield falls, so bonds earned a positive total return in 25 or 26 of those 31 years, depending on the country; after 2021 inflation caused "
     "the largest bond drawdown in decades (drawdown = the fall in value from the previous peak). That is a hard test for any model that learns from history, because its training years are dominated by years in which bonds went up.")
quote("Our question: what can machine learning actually learn from bond data since 1990? For thirty years bonds went up "
      "almost every year; then inflation after 2021 caused the largest bond drawdown in decades. The signal we hand the "
      "models is macro momentum.")
para("Then the economics: if the audience understands the four boxes, they can follow the rest.")
h2("3.1  The chain of boxes")
para("Growth and inflation trending up (their year-over-year rates are higher than 12 months ago) → central banks tighten (raise interest rates), inflation risk rises → bond yields rise → bond prices fall: "
     "**go short bonds**. And the reverse: falling growth and inflation → go long. That trading rule is macro momentum.")
bullets([
    "**Why yields rise:** a central bank that expects inflation raises short rates, and long rates follow. Investors also "
    "demand a higher premium (extra expected return) for holding a long-maturity bond when inflation is uncertain, so they buy it only at a higher yield.",
    "**Why it could be predictable:** macro data move slowly and are persistent (a rise in growth or inflation tends to continue for some time). If the change in growth and inflation over the past 12 months "
    "helps predict next month's central-bank decisions and yields, it should also predict next month's bond returns, because bond prices move opposite to yields.",
])
h2("3.2  The four bullets")
bullets([
    "**What we trade:** 10-year government bonds of the US, Germany and the UK, monthly 1990–2026, each bond scaled so that a full position has 10% "
    "annual risk.",
    "**What is known:** an AQR study finds that macro momentum has earned positive returns across asset classes, not only bonds (Brooks, AQR, “A Half Century of Macro Momentum”); carry "
    "and trend (both defined in Section 5.2) have also earned positive returns in bonds in published studies (Koijen et al. 2018; Moskowitz, Ooi and Pedersen 2012).",
    "**What we add:** we rebuild the signal from the data as they were published at each month-end (the vintage available then), not from today's revised numbers, which nobody knew at the time.",
    "When a model loses to the simple benchmark, we regress its positions on the three signals to see which signals it really follows, and in which direction (slide 14).",
])
para("Why it matters now: after 2021 inflation drove the largest bond drawdown in decades. A signal that is short bonds when "
     "inflation rises should have helped exactly then, so 2021–24 is the natural stress test (a period of extreme market moves that shows whether a strategy holds up).")
h2("3.3  Questions the audience will probably ask")
qa([
    ("Why only three countries?",
     "They are the three large bond markets with free, long real-time macro histories and free daily zero curves. We checked "
     "adding Japan, Canada and Sweden: the data exist for most of the series we need, but Japan's real-time CPI stops in mid-2021, and France and "
     "Italy lack free month-end yields. It is the natural next step (slide 19)."),
    ("Why not trade futures?",
     "We have no free futures history back to 1990. Instead our returns are synthetic: what a 10-year zero-coupon bond would have earned above the 3-month rate, computed from the central banks' yield curves, not a traded price. Over the full available sample these monthly returns are almost perfectly correlated (though about 20% larger) with returns built from official month-end "
     "10-year yields (FRED for the US, Bank of England for the UK): correlations of [[fc_rng]] (appendix, data checks). A futures check is coded "
     "and needs only a Bloomberg export."),
])

# ================================================================== 4 Three findings
h1("4  Our answer in three findings (slide 4)")
para("The whole talk on one slide, right after the question. Each result section that follows is one of these findings, "
     "and the bar at the top of every slide names it.")
table(["Finding", "Evidence", "Slides"], [
    ["1. When the data arrive matters more than how they are later revised",
     "Sharpe ratio of macro momentum in 2021–24 (three-country portfolio; German and UK data built three ways, US data identical in all three): [[tm_rt_2124]] with the data as they stood in the OECD database at each month-end (industrial production 3 months old, CPI 2 months old); [[tm_first_2124]] with first-release numbers one "
     "month newer, roughly when the national statistics offices released them; [[tm_rev_2124]] with today's revised numbers for exactly the same months as the real-time data. The one-month delay moves the Sharpe ratio far more than the revisions do", "8–10"],
    ["2. The models learned the period, not the signal",
     "The simple signal average (equal-weight average of macro momentum, carry and trend; Sharpe [[sr_avg_test]] in the test period from 2015) beats every trained model in that period; all [[n_trained_neg]] trained "
     "models bet against macro momentum", "11–14"],
    ["3. The algorithms work when the data allow it; mirroring fails if an input gives the period away",
     "In simulated markets with a stable signal and 75 asset-years of training data (one asset-year = one simulated bond market for one year, about what our real data give per refit: 3 countries × 25 years), the deep Q-network earns [[lab_dqn75]] of the Sharpe ratio that a trader who knows the true rule would earn. On real data in the test period, a network trained with mirroring (history plus a sign-flipped copy, so “bonds go up” cannot be learned) that also sees the "
     "yield level is still long in [[long_smir]]% of months (without the yield-curve inputs: [[long_snoc]]%)", "15–16"],
], widths=[5.2, 8.6, 1.6], align="lll",
    caption="Table 1 on the slide. Sharpe ratio = annual excess return divided by annual volatility, after trading costs of 2 bp (0.02%) per unit of position traded; test period January 2015 onward ([[n_test_months]] months); simulation trained on 75 asset-years (one asset-year = one simulated bond market for one year; our real data give about this many per refit, 3 countries × 25 years).")
para("Box at the bottom: **“Lesson: in short samples, impose economic structure (signs, simple averages) instead of "
     "estimating it.”** In plain words: fix the direction of each signal from economic reasoning and weight the signals equally, instead of letting a model estimate signs and weights, because with so few years of data the estimated signs and weights are mostly noise.")
quote("Here is the whole talk in three findings. One: when the data arrive matters more than how they are later revised. "
      "Two: the models learned the period, not the signal. Three: the algorithms themselves work when the data allow it, "
      "and the standard fix for the bull-market bias, training on history plus a sign-flipped copy of it, fails if an input such as the yield level tells the model which period it is in.")
bullets([
    "**Finding 1** comes from slide 9. It asks which of two differences between our real-time data and today's revised data drives the gap in returns: the one-month delay of the OECD data (timing) or later corrections of the numbers (revisions).",
    "**Finding 2:** the best of the [[n_rl]] RL variants had a Sharpe ratio of [[rl_best_test]] in the test period (2015 onward), below the signal average's [[sr_avg_test]]; the best deep-learning network (the feedforward network) had "
    "[[sr_mlp_test]]. The chart on slide 14 shows [[n_neg]] models; the remaining trained model, an ensemble of deep "
    "Q-networks, is negative too. Their loadings on macro momentum range from [[load_rng]] on the chart (loading = coefficient from regressing a model's standardised positions on the three signals, months from 2000 onward; the signal average itself has +[[load_avg]]).",
    "**Finding 3** is slides 15–16; [[lab_dqn75]] is the deep Q-network's share of the ideal (oracle) Sharpe ratio with 75 asset-years of training data; the range is over the three true signal strengths we simulated (true Sharpe 0.2, 0.4 and 0.8), each the average of 4 random seeds.",
])
h2("4.1  Questions the audience will probably ask")
qa([
    ("Why is [[sr_avg_test]] good enough to call a winner?",
     "On its own it is not statistically significant: its t-statistic over the test period (2015 onward) is [[t_avg_test]], below the 1.65 that a one-sided 5% test requires (the test used on slide 18). The point is relative: a rule that "
     "estimates nothing (fixed signs, equal weights) beat every model that learned from data. Slide 18 shows why nothing here can be significant: with [[n_test_months]] test months, a strategy whose true Sharpe ratio is 0.4 passes a one-sided 5% test only [[pow04]]% of the time."),
    ("So you found nothing?",
     "We found why the learned models fail here, and that the simplest rule, fixed signs and equal weights, beat all of "
     "them. See “What we are showing” at the start of these notes for the weaker points and the answers."),
])

# ================================================================== 5 Data and signals
h1("5  Data and signals (slide 5)")
h2("5.1  Real-time data (left column, all free)")
bullets([
    "**US macro:** the ALFRED vintage (the US dataset exactly as it looked on that day, stored by the St. Louis Fed) available at every month-end from the end of 1987. The extra two years before 1990 are needed to compute the 12-month change of a year-over-year rate.",
    "**Germany and UK macro:** every monthly edition of the OECD revisions database since February 1999 (each edition is a full copy of the data as published that month). Before February 1999 there are no editions, so we use today's revised "
    "data, shifted by the normal national publication delay (industrial production 2 months, CPI 1 month). Example: at the end of March we use January industrial production and February CPI.",
    "**Returns:** monthly excess returns (return above the 3-month interest rate) of a 10-year zero-coupon bond, computed from the yield curves published by the Fed, Bundesbank and Bank of England. These are not traded prices.",
    "**Panel:** 3 countries × [[n_months]] months (January 1990 to October 2026).",
])
h2("5.2  Three signals (right column)")
table(["Signal", "Definition", "Why it should pay"], [
    ["Macro momentum", "Change over the past 12 months in the year-over-year growth rate of industrial production and in year-over-year CPI inflation; each standardised, then averaged; rising → short bonds",
     "Rising growth and inflation lead to tighter policy and higher yields"],
    ["Carry", "What the bond earns over the next month if the yield curve does not move: yield above the 3-month rate plus the gain from rolling down the curve", "Compensation for duration risk (the risk of losing value when yields rise); has earned positive returns across asset classes in published studies"],
    ["Trend", "The bond's own return over the past 12 months", "Prices adjust slowly to news; trends persist for months"],
], widths=[3.2, 6.4, 6.0], align="lll", caption="Table 2 on the slide (the third column is ours). Each signal is standardised with past data only.")
para("Each signal is turned into a z-score (its value minus its average, divided by its standard deviation). The average and standard deviation use only months up to that date, starting from the first month and needing at least 36 months (an expanding window), so the signal on any date could have "
     "been computed on that date. Macro momentum has its sign flipped, because rising growth and inflation are bad for bonds.")
para("Button: **“How we checked the data”** jumps to the appendix slide with the data-check table, which compares our signals and returns with independent sources (Section 20.4).")
h2("5.3  Questions the audience will probably ask")
qa([
    ("How do you know the OECD editions were read correctly?",
     "We compared our German and UK signals with independent copies of the same OECD vintages that ALFRED stores as separate series, for June 2013 to "
     "March 2024 ([[vint_months]] months): for each country, and for growth and inflation separately, the correlation between the signal built from those copies and ours is [[vint_rng]] (1 would mean perfect lockstep), and the two point the same way (both positive or both negative) in [[vint_sign_rng]] of months."),
    ("Are the yields compounded consistently?",
     "Not fully, and we document it. A yield can be quoted under different compounding conventions, which give slightly different numbers for the same bond. The Fed and Bank of England curves are continuously compounded; the Bundesbank zero rates "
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
    "**The Lecture 5 rule:** each forecast is first standardised by its own past mean and standard deviation, which gives the cost-free ideal position; the actual position changes only when that ideal differs from the current position by more than a threshold (0.25) that stands in for trading costs, so the model does not trade every "
    "small change in its forecast.",
    "**Yield-curve inputs:** the deep learning models also see the level, slope and curvature of the yield curve (an "
    "**Yield-curve inputs:** the deep learning networks also see the level of the yield curve (the 10-year yield) and its slope (10-year yield minus the 3-month rate), each standardised against its own past. The level input matters on slide 16: because yields fell for thirty years, the level was on average [[level_z]] standard deviations below its own past over 1993–2014, so it tells a model which period it is in, and lets it tell real history apart from the sign-flipped copy used in mirroring.",
    "**When a model fails we open it up:** we regress its positions on the signals to see what it learned (slide 14). The coefficient on each signal (its loading) is positive if the model trades with the signal and negative if it trades against it.",
    "**A simulation lab** then asks whether the agents can learn a signal we know is there (slides 15–16): artificial markets in which we set the true link between signal and return, so we know what a trader who knows that link would earn.",
])
para("Button: **“The RL problem in detail”** jumps to the appendix slide with states, actions and rewards (what the agent sees, which position it picks, and what it earns after costs; Section 20.3).")
h2("6.1  Questions the audience will probably ask")
qa([
    ("Why is a simple average the benchmark and not, say, always long?",
     "Always long is reported too: Sharpe [[sr_long_val]] in 2000–14 but [[sr_long_test]] in the test period from 2015. But the fair question for a learning model is whether learning "
     "from the data beats not learning at all, using the same three signals. The average uses the same three signals but fits nothing (signs from economics, equal weights): it is the “no estimation” version of "
     "every model in the table."),
    ("Isn't RL overkill for a monthly bond position?",
     "Partly, and that is part of the finding. RL is built for problems where today's decision changes tomorrow's situation. That holds here "
     "because the current position is part of what the agent sees and changing it costs money. But RL needs the link between signals and returns to stay the same over time, and slides 12–16 show it did not: in the training years bonds mostly went up, and that reversed after 2021 (always long: Sharpe [[sr_long_val]] in 2000–14, [[sr_long_2124]] in 2021–24). In simulated markets with a stable link and about as much data as we have, the deep Q-network reaches [[lab_dqn75]] of the ideal Sharpe."),
])

# ================================================================== 7 Evaluation
h1("7  How we test: no look-ahead (slide 7)")
para("The timeline: data start January 1990; out-of-sample trading (with models fitted only on earlier data) from 2000; validation period 2000–14 (used to choose between model variants); test period from January 2015 (never used to select the reported model; see 7.1); the inflation "
     "shock 2021–24, inside the test period; data end October 2026.")
bullets([
    "**Walk-forward:** at the end of each January every model is refitted on all rows from the start of the data up to December, then trades the next twelve months unchanged (Lecture 10). Each row's target is the following month's return, so all training "
    "targets are known at the refit date. We never shuffle months randomly into training and checking sets, because that would let a model learn from future months; where a model needs a held-out check (for example when to stop training a network), it uses the last 20% of each "
    "training window.",
    "**Real-time:** signals standardised with past data only; US ALFRED vintages; German and UK OECD editions (Lecture 2).",
    "**Metrics:** out-of-sample R² (how much smaller the squared forecast error is than when forecasting the average of all past returns); Sharpe ratio after 2 bp (0.02%) costs per unit traded; HAC t-statistics (t-statistics whose standard errors allow neighbouring months to be correlated); turnover (how much of the position is traded per month).",
    "**Selection:** where we tried several versions of a model, the version reported is chosen on its 2000–2014 results only.",
])
para("Takeaway line: **“2015 onward, including the 2021–24 inflation shock, is never used to select the reported model.”**")
h2("7.1  Questions we asked about this slide")
asked([
    ("Can we call the test period “untouched”?",
     "No, and an earlier version did. We never used 2015 onward to pick the reported model, but we did look at test results when "
     "deciding which further variants to try (for example mirroring, training on history plus a sign-flipped copy). Say it this way: the test period was not used for "
     "selection, but it is not untouched."),
    ("Do the forecasting models really have a 2000–14 validation window?",
     "Not quite. They first need 10 years of training data and then 24 months of their own forecasts, because the Lecture 5 rule standardises each forecast by its own past mean and volatility, so "
     "the networks and Ridge trade only from December 2004 (the LSTM from December 2005). The README shows each model's own "
     "window and a common 2006–14 column so the rows are comparable."),
])

# ================================================================== 8 Cumulative
h1("8  In real time, macro momentum lost money; carry did the work (slide 8)")
figure("cumulative.png", "Chart on slide 8. Cumulative net return from January 2000 to September 2026: the monthly net returns added up, in %. "
       "A line at +40 means the monthly returns since January 2000 add up to 40%. Built from real-time data only (numbers as "
       "published at the time). US, Germany and UK weighted equally; each country's position scaled to 10% annual volatility; "
       "net of 2 bp (0.02%) trading costs. Shaded: test period, from January 2015.")
h2("8.1  The four lines")
bullets([
    "**Carry (blue):** the steady earner. Its line fell to −9 by the end of 2000, then rose to +67 at the end of 2018, fell to +57 by the "
    "end of 2020, and ended at +73 in September 2026.",
    "**Macro momentum (red):** lost money from 2000 to 2011 (line at −27 at the end of 2011) and stayed between −24 and −27 "
    "until the end of 2015. It was still at −17 at the end of 2021. It gained 10 points in 2022, when inflation surged and bond "
    "prices fell, and ended at −8 in September 2026. So 2022 recovered only part of the earlier loss.",
    "**Trend (light blue):** below zero at every year-end up to 2021 (lowest −22 at the end of 2018, −12.5 at the end of "
    "2021). It then gained 28 points in 2022 alone, to +16, and ended at +17.",
    "**Macro + carry + trend (navy, thick):** the signal average (the three signals added with equal weights, signs fixed "
    "in advance). From 2000 to 2013 its line stayed between −10 and +6 at every year-end, close to flat while macro lost "
    "money. It reached +13 at the end of 2014, stayed between +10 and +12 until 2021, gained 24 points in 2022 (to +36) and "
    "ended at +41.",
])
h2("8.2  What to notice")
bullets([
    "**Why macro lost money before 2015:** from 1990 to 2020 yields fell, so bond prices rose almost every year. A signal "
    "that is short some of the time loses money in those months, because it bets against a market that was rising most of "
    "the time. This long rise in bond prices is exactly what the trained models later learn instead of the signal "
    "(slide 12).",
    "**2022:** the kind of year macro momentum is designed for. Growth and inflation had been rising, so the rule said go "
    "short; then yields jumped and bond prices fell. Macro momentum was short in 34 of the 36 country-months of 2022 and "
    "trend in all 36, so both made money as bonds fell.",
    "**The numbers:** Sharpe ratios in the test period (January 2015 to September 2026, net of 2 bp): carry "
    "[[sr_carry_test]], trend [[sr_trend_test]], macro [[sr_macro_test]], signal average [[sr_avg_test]]. Simply holding "
    "the bonds (always long) earned [[sr_long_test]]. The average beats each single signal because the three signals do "
    "not lose in the same years, so averaging smooths the losses.",
])
para("Takeaway line: **“On its own, real-time macro momentum is weak; combined with carry and trend it helps.”** "
     "“Weak” means: test-period Sharpe [[sr_macro_test]] with t = [[t_macro_test]], far below the 2 needed to rule out luck, "
     "and [[sr_macro_full]] over 1993–2026. “Helps” means: in the test period carry plus trend alone earn 0.27, and adding "
     "macro raises this to [[sr_avg_test]]. Before 2015 it was the other way round (0.43 without macro, 0.22 with it).")
h2("8.3  Questions the audience will probably ask")
qa([
    ("Carry made the most money. Why not just trade carry?",
     "From January 2000 to September 2026 carry is the best single signal: Sharpe [[sr_carry_full2000]], against 0.27 for "
     "the signal average. Three reasons to combine anyway. First, in the test period (2015 onward) the order flips: carry "
     "[[sr_carry_test]], average [[sr_avg_test]]. Second, the average's worst fall from a previous peak since 2000 is smaller: "
     "−10.3% against −14.1% for carry. Third, carry is weakest when central banks raise rates: Sharpe [[rg_carry_hike]] in "
     "“hiking” country-months (the 3-month rate more than 0.25 percentage points above its level 12 months earlier), against "
     "[[rg_carry_cut]] when rates are being cut. In hiking months trend earns [[rg_trend_hike]], but macro momentum earns "
     "[[rg_macro_hike]], so the help in those months comes from trend, not from macro."),
    ("Is the recovery in 2022 one lucky year?",
     "Largely, yes. In the test period macro momentum's line rose 18 points (from −26 at the end of 2014 to −8 in September "
     "2026), and 10 of those came in 2022 alone. The test period contains only one inflation episode, 2021–24, so we cannot "
     "tell whether the signal works in inflation episodes in general or only in this one. We state this limitation on the "
     "conclusion slide."),
])

# ================================================================== 9 Timing
h1("9  One month of delay, not revisions, explains the backtest gap (slide 9)")
para("The most important slide for Finding 1. It explains why the usual backtest, version (d) below (today's corrected data, "
     "each number assumed known after the statistics office's normal delay), makes macro momentum look much better than it "
     "was in real time: Sharpe [[tm_revfresh_2124]] instead of [[tm_rt_2124]] in 2021–24.")
figure("timing.png", "Chart on slide 9. Sharpe ratio of 12-month macro momentum, all three countries, in four versions of the German and UK "
       "data (the US data are the same in all four). Grey bars: test period, January 2015 to September 2026; navy bars: 2021–24.")
h2("9.1  The four versions")
para("All four versions use the same rule (12-month macro momentum, computed on the last day of each month to set the next "
     "month's position); they differ only in which German and UK numbers are used "
     "(the US is identical in all four). See the table in “What we are showing” for how old the numbers are.")
table(["Version (bar on the chart)", "Which numbers", "Sharpe, Jan 2015–Sep 2026", "Sharpe, 2021–24"], [
    ["(a) Real time (OECD edition)", "Our baseline. The OECD edition published that month: newest industrial production "
     "figure 3 months old, newest inflation "
     "2 months old, as first published", "[[tm_rt_test]]", "[[tm_rt_2124]]"],
    ["(b) Corrected data, same months", "The same months as (a), but today's corrected values", "[[tm_rev_test]]", "[[tm_rev_2124]]"],
    ["(c) First release, one month newer", "The next month's OECD edition, used one month early: industrial production "
     "2 months old, inflation "
     "1 month old, as first published", "[[tm_first_test]]", "[[tm_first_2124]]"],
    ["(d) The usual backtest", "Today's corrected values, each assumed known after the national statistics office's "
     "normal delay (2 months for industrial production, 1 month for inflation)", "[[tm_revfresh_test]]", "[[tm_revfresh_2124]]"],
], widths=[4.2, 7.4, 2.0, 2.0], align="llrr", caption="Sharpe ratios of 12-month macro momentum, all three countries, net of 2 bp. "
    "Source: results/layer1_realtime_vs_final.csv. The stated ages hold exactly in [[oecd_a_pct]]% of German and UK "
    "country-months for (a) ([[oecd_a]] of [[oecd_n]]); (c) is exactly one month newer than (a) in [[oecd_c_pct]]%.")
para("The usual backtest (d) differs from real time (a) in **two** ways at once: its numbers are corrected, and they are "
     "one month newer. The two middle bars, (b) and (c), change one thing at a time:")
bullets([
    "**Corrections alone do nothing.** Version (b) uses the same months as real time, but today's corrected values. Its "
    "Sharpe ratio in 2021–24 is [[tm_rev_2124]], no better than real time's [[tm_rt_2124]]. The return of (b) minus the "
    "return of (a) averages [[rev_gap]]% a year in 2021–24 (t = [[rev_t]], so no detectable difference).",
    "**Timing explains most of the gap.** Version (c) uses the same first-published values as (a), but one month newer. "
    "Its Sharpe ratio in 2021–24 is [[tm_first_2124]] instead of [[tm_rt_2124]]. The return of (c) minus the return of (a) "
    "averages [[timing_gap]]% a year in 2021–24 (t = [[timing_t]]). The full gap between the usual backtest (d) and real "
    "time is [[tot_gap]]% a year, so timing accounts for most of it, not all.",
    "**So our real-time baseline is conservative: it probably understates what the 12-month signal could have earned.** "
    "The German and UK statistics offices publish each figure about one month before it appears in the OECD edition. An "
    "investor reading the national releases directly would therefore have had roughly version (c)'s numbers, one month "
    "before our real-time signal (a) sees them. For the 3-month version the newer data hurt instead (see 9.2).",
])
para("Takeaway line: **“When the data arrive matters more than how they are later revised: (c) earned [[timing_gap]]% "
     "a year more than (a) in 2021–24 (t = [[timing_t1]], not significant).”**")
h2("9.2  Two cautions to say out loud")
bullets([
    "**Not significant.** 2021–24 is only 48 months. Over those months the timing gap, (c) minus (a), is [[timing_gap]]% a "
    "year with t = [[timing_t]]; a t-statistic must be above 2 before luck can be ruled out at the 5% level. Even the full "
    "gap between the usual backtest and real time, (d) minus (a), is [[tot_gap]]% a year with t = [[tot_t]]. A rough rule "
    "that treats months as independent says gaps of this size would reach t = 1.96 after [[tot_years]] years ((d) minus "
    "(a)) and [[timing_years]] years ((c) minus (a)) of similar data. Our t-statistics correct for months that are not "
    "independent (HAC), and with that correction our 4 years give only t = [[tot_t]], so in practice it would take longer "
    "(results/ext_lookahead_test.csv).",
    "**Timing cuts both ways.** With first releases one month newer (version (c) data), the 3-month version of macro "
    "momentum (it uses the change over the past 3 months instead of 12) _falls_ from a Sharpe of [[sr_macro3_test]] to "
    "[[macro3_fresh_test]] in the test period (January 2015 to September 2026). The signal average barely moves, from "
    "[[sr_avg_test]] to [[avg_fresh_test]] (results/ext_timing_other_signals.csv). So a single macro signal can gain or "
    "lose a lot from one month of timing; the average of three signals does not.",
])
h2("9.3  Questions we asked about this slide")
asked([
    ("Our real-time data (OECD editions) are one month older than the national statistics offices' releases. Should we "
     "switch to the newer data, version (c)?",
     "We kept the OECD editions as the baseline and added the split into (b) and (c). Reason: for the baseline we can show, "
     "from the OECD's own files, which numbers were available on each date. Version (c) is a stand-in: it takes the next "
     "month's OECD edition and assumes an investor had those numbers one month earlier from the national releases; we cannot "
     "document that date by date. Showing both, and saying the baseline probably understates what was possible, is more "
     "honest than switching to the better-looking number."),
    ("Is the gap really due to “revisions” (later corrections of the data), as is usually assumed?",
     "That was our hypothesis, and the data did not support it. Corrected data for the same months, version (b), earn less "
     "than real time: Sharpe [[tm_rev_test]] vs [[tm_rt_test]] in the test period and [[tm_rev_2124]] vs [[tm_rt_2124]] in "
     "2021–24. The slide headline therefore changed to “one month of publication delay, not revisions”."),
])
h2("9.4  Questions the audience will probably ask")
qa([
    ("Is your real-time result too pessimistic?",
     "For the 12-month signal, yes, somewhat: with first releases one month newer (version (c)) it earns a Sharpe of "
     "[[tm_first_2124]] instead of "
     "[[tm_rt_2124]] in 2021–24. For our conclusions about the models, no: the signal average, the benchmark every model is "
     "judged against, is almost unchanged: test-period Sharpe [[sr_avg_test]] with real-time data, [[avg_fresh_test]] with "
     "version (c) data."),
    ("Does this apply to the US too?",
     "No. The US signal uses ALFRED, the St. Louis Fed's archive of every past version of US data, where each version is "
     "dated by the day it was actually released. So there is no extra OECD delay to remove; it is [[us_identical]] "
     "in all four versions. The whole difference comes from Germany and the UK."),
])

# ================================================================== 10 Regimes
h1("10  The signals pay off when inflation is high (slide 10)")
figure("regimes.png", "Chart on slide 10. Sharpe ratio of each strategy in low-inflation and high-inflation months (inflation as published "
       "at the time: at most 3% vs above 3%). Each country-month from January 2000 to September 2026 counts once (the "
       "feedforward network only from December 2004, when it starts trading); positions use only data available at the time.", width=11.5)
h2("10.1  The figure")
para("Every country-month (one country in one month) from January 2000 to September 2026 is put in one of two groups: "
     "consumer-price inflation over the past 12 months, as published at that date in that country, at most 3%, or above "
     "3%. The bars show each strategy's Sharpe ratio computed only from the months in each group.")
bullets([
    "**Always long (simply holding the bonds):** Sharpe [[rg_long_lo]] when inflation is low, [[rg_long_hi]] when it is "
    "high. Bonds earn money when inflation is low and lose slightly when it is high, because rising inflation pushes "
    "yields up and bond prices down.",
    "**Trend and macro** have negative Sharpe ratios in low inflation ([[rg_trend_lo]] and [[rg_macro_lo]]) and positive "
    "ones in high inflation ([[rg_trend_hi]] and [[rg_macro_hi]]). Both can go short bonds; being short loses money while "
    "bond prices rise and pays when inflation pushes them down.",
    "**Signal average:** Sharpe [[rg_avg_lo]] in low inflation, **[[rg_avg_hi]]** in high inflation, the highest of all "
    "eight strategies in the high-inflation group, including the trained models (Section 20.5).",
    "**Carry** has a positive Sharpe ratio in both groups ([[rg_carry_lo]] in low inflation, [[rg_carry_hi]] in high).",
])
h2("10.2  The table on the right (Table 4)")
bullets([
    "**[[span_alpha]]% a year:** what macro momentum earns that carry and trend do not already deliver. We regress the "
    "monthly macro momentum return on the carry and trend returns over the test period (January 2015 to September 2026, "
    "[[n_test_months]] months). The intercept, called alpha, is the part of macro's return that carry and trend cannot "
    "explain. Its t-statistic is [[span_t]] (corrected for correlated months), well below 2, so this extra return could "
    "easily be luck.",
    "**[[rg_avg_km]]:** the signal average's Sharpe ratio in the high-inflation group found by k-means (Lecture 15). "
    "k-means sorts all country-months into three groups by their growth (industrial production) and inflation over the "
    "past 12 months. The high-inflation group is centred on 6.2% inflation and 0.1% growth; 90 of the traded country-months "
    "from 2000 on fall in it. The groups are fitted on all country-months from 1990 to 2026 at once, so an investor at the "
    "time could not have known where the boundaries lie. The number shows when the average did well; it is not a rule "
    "anyone could have traded. These are not the same months as the 3% split in the chart.",
])
para("Takeaway line: **“The signals pay off in the high-inflation regime, exactly when always-long bonds lose.”** "
     "Here “high-inflation regime” simply means the country-months with inflation above 3%.")
para("Button: **“All strategies by regime”** jumps to the appendix table (Section 20.5).")
h2("10.3  Questions the audience will probably ask")
qa([
    ("Why 3%?",
     "A round number just above the 2% inflation target of the Fed, the ECB and the Bank of England. It puts [[n_lo]] "
     "country-months (74%) in the low group and [[n_hi]] (26%) in the high group. We did not try other thresholds, so the "
     "split was not tuned to make the results look good."),
    ("So should one only trade the signals when inflation is high?",
     "Perhaps, but we did not test that as a rule. Such a rule would be chosen after seeing this chart, so its backtest "
     "would flatter it. And there are only [[n_hi]] high-inflation country-months, 83 months per country on average, too "
     "few to judge it."),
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
    caption="Table 5 on the slide. R² test: out-of-sample R² in the test period (Jan 2015–Sep 2026), compared with a forecast equal to the historical average return. Sharpe to 2014: from the network's first trade (Dec 2004; LSTM Dec 2005) to Dec 2014. Sharpe test: Jan 2015–Sep 2026. Months long: share of the network's test-period positions that are long (above zero). All Sharpe ratios are annual and after 2 bp trading costs. "
            "Sources: results/layer2_r2_oos.csv, layer2_strategies.csv, layer2_sharpe_net_positions.csv.")
h2("11.1  Row by row")
bullets([
    "**Feedforward network:** forecasts next month's return from the hand-built signals (macro momentum, carry, trend) plus the 10-year yield level and the curve slope. It has the best test-period R² of the networks ([[r2_mlp]]%), but trading its forecasts earned a test Sharpe of only [[sr_mlp_test]], against [[sr_avg_test]] for the signal average.",
    "**LSTM:** reads the last 12 months of raw real-time inputs (year-on-year growth and inflation, carry, trend, past returns) with no hand-built momentum signal. The question was whether it finds momentum on its own. It does not: test R² [[r2_lstm]]% (no better than the historical average) and a negative Sharpe ratio both before 2015 ([[sr_lstm_pre]]) and after ([[sr_lstm_test]]).",
    "**Network trained on Sharpe:** outputs a position directly (between −1, fully short, and +1, fully long) and is trained to make the Sharpe ratio of the returns those positions earn as high as possible. Sharpe ratio [[sr_snet_pre]] from Dec 2004 to Dec 2014, [[sr_snet_test]] in the test period (Jan 2015–Sep 2026). It is long "
    "in [[long_snet]]% of its test-period positions. In other words it learned “bonds go up”: its training data (an expanding window that starts in the 1990s and is dominated by the bull market before 2015) rewarded being long on average.",
    "**+ mirrored training:** the network is also trained on an upside-down copy of history (every return and signal times −1), so in the training data the average return (the drift) is zero. Yet it is still long in [[long_smir]]% of its test-period positions "
    "(reason, slide 16: the 10-year yield level sat far below its running average for the whole training period, on average [[level_z]] standard deviations over 1993–2014, so the network can tell real history from the flipped copy and still learns “long”).",
    "**+ mirror, no yield-curve inputs:** we also drop the two yield-curve inputs (the 10-year yield level, which gave the period away, and the curve slope). Now the long bias disappears ([[long_snoc]]% of test-period positions are long, close to half), but so does the performance: test Sharpe "
    "[[sr_snoc_test]]. Without the drift, nothing reliable is left to learn (slide 14, Table 7).",
])
h2("11.2  The caption and bullets")
bullets([
    "**R² is easy to beat after 2015:** the benchmark is the historical average return, which by then was a stale "
    "bull-market number. Simply forecasting a zero return every month scores +[[r2_zero]]% in the test period. The network's [[r2_mlp]]% is below that, so it forecasts worse than “zero” would.",
    "**Diebold–Mariano test** (compares the squared forecast errors of two forecasts month by month; a t-statistic above 2 in absolute value means the difference is unlikely to be luck): in the test period no model is significantly more accurate than the historical mean (feedforward network "
    "t = [[dm_mlp]]: positive means slightly more accurate, but far from 2). A linear regression (OLS) on carry, trend, the yield curve and the macro signals is significantly _less_ accurate (t = [[dm_olsmacro]]). Against a forecast of zero, "
    "[[dm_zero_all_worse]] in the test period (results/ext_dm_test.csv).",
    "**Even the forecasting network rides the drift (the average return):** our trading rule uses each forecast minus the network's own past average forecast. If we instead trade the raw level of its forecast (rather than its deviation from "
    "that average), the Sharpe ratio is [[lvl_pre]] from Dec 2004 to Dec 2014 and [[lvl_test]] in the test period. So the raw forecasts mainly carried the “bonds go up” lesson: it paid before 2015 and stopped paying after.",
])
para("Takeaway line: **“A better forecast did not make a better portfolio; no network beats the signal average.”**")
para("Button: **“Do bigger models help?”** jumps to the complexity sweep in the appendix (Section 20.2).")
h2("11.3  Questions we asked about this slide")
asked([
    ("In an earlier draft we reported the mirrored Sharpe network at 0.11 in the test and 0.62 in 2021–24. Why is it now [[sr_smir_test]]?",
     "The earlier number came from a mistake in how we evaluated the network, not from the network itself: before trading, we re-standardised its positions (turned them into z-scores), which "
     "changed what it actually bet. The network now trades the positions it outputs. Do not quote the old numbers."),
])
h2("11.4  Questions the audience will probably ask")
qa([
    ("Did you tune the networks enough?",
     "Training of each network was stopped (early stopping) when its performance on the last 20% of its own training window stopped improving; the test period was never used for this. The complexity sweep in the appendix (Section 20.2: models with more and more parameters) shows "
     "that bigger models do not help either. The deeper issue is that the training data rewarded being long (slide 14), and "
     "a bigger model only learns that lesson more precisely."),
    ("Why does removing the yield-curve inputs hurt so much?",
     "The 10-year yield level sat far below its running average for the whole training period (on average [[level_z]] standard deviations over 1993–2014), so it told the network which period it was in. Without the yield-curve inputs the network can no longer recognise the bull market, so it stops being long, but it also has nothing reliable "
     "left to learn from. That is consistent with slide 14: in training, the only reliable pattern was the drift."),
])

# ================================================================== 12 Naive RL
h1("12  Naive RL learned the bond bull market, not the signals (slide 12)")
h2("12.1  The table at the top (Table 6)")
bullets([
    "**[[train_drift]]:** the average next-month bond excess return in the agents' training data (Nov 1995–Dec 2014, three countries pooled), measured in units of the bond's own monthly volatility (its standard deviation over the previous 36 months). So on average a bond earned [[train_drift]] of a typical monthly move each month. Clearly "
    "positive: in the regression on slide 14 the closely related average over 1993–2014 (the intercept) has t = [[st_tr_int_t]], well above 2. In training, simply being long paid.",
    "**[[n_states_pos]] of [[n_states]]:** market states with a positive average return in training (Nov 1995–Dec 2014). A state is what a tabular agent sees each month: macro momentum and carry are each sorted into three buckets (low, middle, high, split at ±0.43 standard deviations) and trend into two (up, down), so 3 × 3 × 2 = [[n_states]] states. A state's "
    "average return is the mean next-month return (in volatility units, as above) over all country-months in that state (three countries pooled). Whatever the signals said, being long paid in [[n_states_pos]] of the [[n_states]] states.",
    "**[[beta_q]]–[[beta_plan]]:** the beta of the first versions (no mirroring) of the two tabular agents to an always-long bond portfolio, 2000–2014: the agent's monthly return regressed on the always-long return. A beta of [[beta_plan]] means the agent gained [[beta_plan]]% for each 1% the always-long portfolio gained (Q-learning [[beta_q]], "
    "planner [[beta_plan]]). Their average position from 2000 to Sep 2026, on a scale from −1 (fully short) to +1 (fully long), was +[[rl_avgpos_q]] and +[[rl_avgpos_plan]]: both leaned long (results/layer3_rl_summary.csv).",
])
para("Across the [[n_states]] states, the training-period average return had a correlation of only [[state_corr]] (0 = no relation, 1 = perfect) with the same state's average in the test "
     "period (2015 on). So a state that paid in training was no more likely to pay after 2015: what the agents learned did not carry over (results/layer3_diagnosis.csv).")
h2("12.2  What we tried ([[n_rl]] variants; we chose between them using only their 2000–2014 Sharpe ratio)")
bullets([
    "**Mirror augmentation:** training also on a sign-flipped copy of history (every return and signal times −1) makes the average training return zero, which removes the long bias (average positions close to zero, slide 13).",
    "**Deep Q-network:** a neural network replaces the table, so the agent sees the signal values themselves instead of buckets. It uses two standard stabilisers: a target network (a copy of the network, updated only occasionally, that supplies the learning targets) and early stopping (training stops when results on the last 20% of the training data stop improving).",
    "**Simulated data:** training on artificial histories drawn from a simple statistical model (a VAR) fitted to past data. Other variants: compact states (the signal average in five buckets instead of [[n_states]] states), a risk penalty (reward reduced for large positions), training only on the last 10 years instead of all history, "
    "and training with 10 bp instead of 2 bp trading costs.",
])
para("Takeaway line: **“The agents learned what the training sample rewarded: being long bonds.”**")
h2("12.3  Questions we asked about this slide")
asked([
    ("Is the long bias a bug in the agents (too little exploration, “over-pruning”)?",
     "No. Earlier drafts used labels like that and we removed them. The planner never explores (it computes its policy from estimated averages) and yet is the most long of "
     "the three first-version agents (average position +[[rl_avgpos_plan]], against +[[rl_avgpos_q]] for Q-learning and +[[rl_avgpos_dqn]] for the deep Q-network). So the long bias cannot come from too little exploration; it is a property of the training sample, not of the algorithm. Lecture 5 warns that trends and "
     "regime changes weaken historical evidence; this is that warning in an RL setting."),
    ("Do the “months long” numbers count months in which the agent did not trade?",
     "They did in an earlier version, which overstated the long bias of agents that often hold no position (zero). They now count only "
     "months with a position."),
])
h2("12.4  Questions the audience will probably ask")
qa([
    ("Why not just remove the average return before training?",
     "Mirroring has the same effect (the average training return becomes zero), but it does so by adding a flipped copy of history that an RL agent can train on like any other history (next slide). Subtracting the average return by hand "
     "means choosing what the future average will be, which in 2014 nobody knew."),
])

# ================================================================== 13 Mirroring RL
h1("13  No RL agent beats the signal average (slide 13)")
figure("rl.png", "Chart on slide 13. Sharpe ratios after 2 bp trading costs, each agent in its first version and with mirrored training. "
       "Range across all [[n_rl]] variants: test period (Jan 2015–Sep 2026) [[rl_test_rng]]; 2021–24 [[rl_2124_rng]].")
h2("13.1  Reading the chart")
para("Each agent appears twice: its first version and the version trained with mirroring. Navy bars are the test period (Jan 2015–Sep 2026), grey "
     "bars 2021–24 (the inflation shock inside the test period). The signal average is at the bottom for comparison.")
bullets([
    "**Mirroring brings the average position close to zero** for all three agents (2000–Sep 2026, scale −1 to +1: Q-learning +[[rl_avgpos_q]] to −0.07, planner +[[rl_avgpos_plan]] to +0.07, deep Q-network +[[rl_avgpos_dqn]] to −0.01; results/layer3_rl_summary.csv) and improves the 2021–24 Sharpe of all three. In 2021–24 the "
    "drift reversed (bonds fell as yields rose; always long had a Sharpe of [[sr_long_2124]]): Q-learning from [[rl_q_2124]] to [[rl_qm_2124]], the planner from [[rl_plan_2124]] to [[rl_planm_2124]], "
    "the deep Q-network from [[rl_dqn_2124]] to [[rl_dqnm_2124]].",
    "**No agent beats the signal average over the test period:** the best of [[n_rl]] variants (Q-learning on the signal average in five buckets, mirrored, trained on the last 10 years only) reaches a Sharpe of [[rl_best_test]], "
    "against [[sr_avg_test]].",
    "**The selected agent:** our selection rule picks, among all [[n_rl]] variants, the one with the highest Sharpe ratio in 2000–14 (the validation period). That was the first planner (2000–14 Sharpe "
    "[[rl_sel_val]]). It got that high Sharpe by leaning long in a rising market, so it did worse once the market turned: Sharpe [[rl_plan_test]] in the test period (against [[sr_avg_test]] for the signal average) and [[rl_plan_2124]] in 2021–24.",
])
para("Takeaway line: **“Best of [[n_rl]] agents in the test period: [[rl_best_test]], against [[sr_avg_test]] for the "
     "signal average.”**")
h2("13.2  Questions the audience will probably ask")
qa([
    ("One variant earned [[rl_best_2124]] in 2021–24. Why not use it?",
     "That variant is the planner on the signal average in five buckets, mirrored, trained on the last 10 years only. Its 2000–14 Sharpe was [[rl_best_2124_val]], far below the [[rl_sel_val]] of the agent we selected, so our rule, which uses only data before 2015, would not have picked it. "
     "Choosing it now would be choosing with hindsight."),
    ("If mirroring helps in 2021–24, why does it not help over the whole test period?",
     "Mirroring removes the wrong lesson (“always long”) but does not add a right one. Without the drift, the agents are left "
     "with signals whose link to returns in training was small and not significant (Table 7 on slide 14, coefficient with t-statistic in brackets: macro momentum [[st_tr_mac]], carry [[st_tr_car]], trend [[st_tr_tre]]; no t above 2), and macro momentum's link had the wrong sign."),
])

# ================================================================== 14 Loadings
h1("14  What the models learned: bet against macro momentum (slide 14)")
para("This slide closes Finding 2. We open up the models and ask what they actually learned.")
figure("loadings.png", "Chart on slide 14. Each model's standardised positions (from 2000, networks from Dec 2004, to Sep 2026) regressed on the three standardised signals: weight on macro "
       "momentum (results/ext_position_loadings.csv).", width=12.5)
h2("14.1  The figure")
para("For each model we take its positions in every country and month from 2000 (networks from Dec 2004) to Sep 2026, standardise them (subtract the mean, divide by the standard deviation) and regress them on the three standardised signals. The bar is the weight on macro momentum (the loading): by how many standard deviations the position moves when macro momentum rises by one standard deviation. Positive means the model trades with the signal, negative against it. The "
     "signal average puts +[[load_avg]] on it, by construction, because macro momentum is one of its three equally weighted inputs. **All [[n_models]] trained models put a negative weight on it**, "
     "from [[load_mlp]] (forecasting network) to [[load_min]] (Sharpe-trained network, mirrored, without curve inputs): tabular "
     "or neural, forecasting or RL, mirrored or not. The one model in the results file that is not on the chart (a mirrored "
     "ensemble of three deep Q-networks) is negative too.")
h2("14.2  The table: why they learned that")
table(["Coefficient (t)", "1993–2014", "2015+"], [
    ["Average return (intercept)", "[[st_tr_int]]", "[[st_te_int]]"],
    ["Macro momentum", "[[st_tr_mac]]", "[[st_te_mac]]"],
    ["Carry", "[[st_tr_car]]", "[[st_te_car]]"],
    ["Trend", "[[st_tr_tre]]", "[[st_te_tre]]"],
], widths=[6.0, 3.5, 3.5], caption="Table 7 on the slide. Next-month bond excess return (in units of the bond's monthly volatility) regressed on the three standardised signals, three countries pooled; t-statistics in brackets, standard errors clustered by month. 1993–2014 is the data a model trained before 2015 sees; 2015+ is Jan 2015–Sep 2026 (results/ext_stability.csv).")
bullets([
    "**In training, the only reliable pattern was the drift:** the intercept (the average return when all three signals are at their usual level, zero) has t = [[st_tr_int_t]], the only t-statistic in the 1993–2014 column above 2. Bonds went up whatever the signals said.",
    "**Macro momentum had the wrong sign** in training ([[st_tr_mac]]: when the signal said “buy”, bonds did slightly worse) and the sign economics predicts after 2015 ([[st_te_mac]]). A model fitted on 1993–2014 learns to "
    "bet against it.",
    "**Caveat:** none of the signal coefficients is significant (every t-statistic is below 2 in absolute value), and all the models were trained on the same history, so this is one finding "
    "seen [[n_models]] times, not [[n_models]] independent findings. It describes what the models learned, not a proven change "
    "in the world.",
])
para("Takeaway line: **“The signal average cannot make this mistake: it estimates nothing; each signal's sign is fixed in advance by economic reasoning, not estimated from the data.”**")
h2("14.3  Questions we asked about this slide")
asked([
    ("Which positions do we regress for the forecasting network: its forecasts or its trades?",
     "Its traded positions, after the Lecture 5 turnover rule (the position moves towards the standardised forecast only when the expected gain is larger than a trading-cost threshold; otherwise it stays where it was). An earlier version used the forecasts and showed −0.24; with the "
     "positions it actually traded the weight is [[load_mlp]]. The conclusion does not change."),
])
h2("14.4  Questions the audience will probably ask")
qa([
    ("If the coefficients are not significant, how can you say the models learned the wrong sign?",
     "The models do not test significance; they fit what the data show. A small negative coefficient in training is enough for "
     "every one of them to load negatively. That is the problem: when a signal's true effect is small compared with the noise (here no t-statistic above 2), the estimated sign can flip from one sample to the next."),
    ("Isn't the positive sign after 2015 also just noise?",
     "It could be. Our claim is not that macro momentum works after 2015; it is that estimating its sign from the pre-2015 data "
     "gave the wrong answer, while fixing the sign in advance from economic reasoning (rising growth and inflation mean short bonds) did not."),
])

# ================================================================== 15 Lab
h1("15  Simulation lab: with a stable signal, the agents learn (slide 15)")
para("Slides 12 and 13 showed that the reinforcement-learning (RL) agents do not beat the simple signal average on real data. One possible reason is that the agents are simply badly built. The simulation lab tests that reason: we create artificial markets in which we "
     "decide the true link between a signal and next month's return, and check whether the same agents find that link. If they find it, the problem on real data is the data, not the agents.")
figure("lab.png", "Chart on slide 15. Simulated z(t) = 0.95 z(t−1) + e(t), y(t+1) = μ + b z(t) + u(t+1), where z is the signal, y next month's return, μ the average return (the drift), b the strength of the signal and e, u random noise. Test on a separate "
       "300 simulated years drawn from the same process, so chance in the test sample barely affects the result. One-signal versions of the agents: they see only the simulated signal z, not our three real signals. Shaded: the range of training-data sizes in our real refits, 12 to 90 asset-years (one asset-year = one country for one year of monthly data).")
h2("15.1  How the lab works")
bullets([
    "The signal z is persistent: each month it keeps 0.95 times last month's value plus new noise, so it changes slowly. That matches the persistence of our combined macro + carry + trend score. Next month's return depends on z with "
    "strength b. We set b so that a trader who knows the true relationship (position = z, capped at ±1) would earn an annual Sharpe ratio of 0.2, 0.4 or 0.8. What that trader earns on the test sample after 2 bp trading costs is the “ideal” Sharpe (the dashed line). For comparison, in the real test period (2015 onward) macro momentum earned [[sr_macro_test]] and the signal average [[sr_avg_test]], so 0.2 and 0.4 are realistic strengths.",
    "Each agent is trained on 25, 75, 250 or 750 asset-years of simulated data (the deep Q-network only on 25, 75 and 250) and tested on the separate 300 years. For each combination of signal strength and data size we draw 4 different simulated training samples and report the average.",
    "This follows the laboratory approach of Lectures 17–18 (Dou, Goldstein and Ji, working papers on AI-powered trading).",
])
h2("15.2  What it shows")
bullets([
    "**With 75 asset-years** (near the top of our real range of 12 to 90) the deep Q-network earns **[[lab_dqn75]]** of the ideal Sharpe. The range runs across the three signal strengths (0.2, 0.4, 0.8), each averaged over 4 simulated samples. So it learns most of the signal at "
    "every signal strength, even at 0.2, which is weaker than any of our real signals in the test period ([[sr_trend_test]] to [[sr_avg_test]]). With 25 asset-years (about twice the 12 of our first refits) it earns [[lab_dqn25]] of the ideal (results/lab_learnability.csv).",
    "**The exact real-data agents.** The lab agents above are simplified for speed: for example, the lab's Q-learning updates every possible action at once instead of learning by trial and error. We also ran the agents exactly as on real data: ε-greedy Q-learning (it tries a random action with a probability that falls over time; appendix Table 12) and the deep Q-network trained for the full real-data length. Q-learning then earns [[lab_ex_q75]] "
    "of the ideal at 75 asset-years, but only [[lab_ex_q25weak]] at 25 asset-years when the true Sharpe is 0.2 or 0.4 (results/lab_exact_agents.csv). "
    "Our first refit (January 2000) trained on about 12 asset-years, and the refits in the 2000–14 validation window (the period whose Sharpe ratio we used to pick which RL variant to report) trained on 12 to about 55. With a signal this weak, that is too little data for the agents to learn it reliably.",
    "**The network trained on the Sharpe ratio** (it outputs a position directly instead of a forecast) also learns: with 75 asset-years it reaches at least 80% of the ideal Sharpe in [[sn04]] simulated "
    "training samples at a true Sharpe of 0.4, and in [[sn02]] at 0.2. It fails when, by chance, the signal did not pay off in the slice of data used for "
    "early stopping, the last 20% of the training data: training keeps the network that scored best on that slice, so if the signal did not pay there, the kept network has not learned it (results/lab_sharpe_net.csv; src/layer2_utility.py).",
])
para("Takeaway line: **“The algorithms work when the relationship is stable: the obstacle on real data is the data.”**")
h2("15.3  Questions we asked about this slide")
asked([
    ("Earlier we concluded the signal was “too weak for RL to learn”. Is that still true?",
     "Only partly. Part of that earlier result came from a flaw in our first deep Q-network: it overfitted (it memorised noise in the training data) because it had no early stopping. Early stopping means we stop training when performance on the most recent 20% of the training data stops improving. With "
     "early stopping it earns [[lab_dqn75]] of the ideal Sharpe at 75 asset-years, even when the true Sharpe is only 0.2. What still limits it is the amount of training data: at 25 asset-years it earns [[lab_dqn25]]."),
    ("We said “75 asset-years, like our data”. Is that right?",
     "Not exactly. The RL agents train on all data from November 1995 up to each January refit, in 3 countries. So the first refit (January 2000) has about 4 years × 3 = 12 asset-years, the last (January 2026) about 30 × 3 = 90, and the 27 yearly refits have about 51 on "
     "average. The slide now says “12 to 90” and shades that range."),
])
h2("15.4  Questions the audience will probably ask")
qa([
    ("The lab is too easy: one signal, a linear relationship. Is that a fair test?",
     "Yes, it is the easiest case on purpose: one signal, a relationship that never changes, and enough test data to measure it precisely. If the agents failed even here, they would be badly built, and their failure on real data would tell us nothing about the "
     "data. They succeed, so the real-data failure must come from something the lab leaves out. The main candidate is that on real data the link between signal and return changed over time: before 2015 macro momentum lost money, so the trained models learned to bet against it, and after 2015 it made money (slide 14)."),
])

# ================================================================== 16 Leak
h1("16  Mirroring fails when an input reveals the regime (slide 16)")
para("Reminder: mirroring means training on history plus a sign-flipped copy of it (every return and signal multiplied by −1). In the combined data the average return is zero, so a model cannot learn “bonds go up”. This slide is our own methodological contribution: it shows when mirroring works and when it fails. “Regime” in the title means the period the data come from, here the 1990–2020 bond bull market, in which falling yields made bonds go up almost every year.")
h2("16.1  The table (Table 8)")
bullets([
    "**[[drift_q_mir]]:** Q-learning's test Sharpe in a lab experiment with a drift. The training data have an average return of [[train_drift]] standard deviations per month (like our real training data, Nov 1995–2014); in the test data the average turns to −0.10, as bonds fell after 2020. True signal Sharpe 0.4, 75 asset-years, average over 8 simulated samples. Trained with mirroring, Q-learning earns [[drift_q_mir]]. "
    "Without mirroring it earns [[drift_q_nomir]], because it learns to be long almost all the time and the reversed drift then works against it. The ideal trader earns [[drift_oracle]], so mirroring recovers almost all of the ideal (results/lab_drift.csv).",
    "**[[leak_long]]%:** the same drift experiment, now with a deep Q-network trained with mirroring. We add one extra input that has no predictive power for returns but stays far below zero all the time (it averages −1.3, set to match the real yield level, see below). With that input the network holds a long position in [[leak_long]]% of test months; "
    "without it, [[leak_long_no]]%, close to the 50% expected from a model that just follows the signal. Its test Sharpe falls from 0.25 without the extra input to [[leak_sr]] with it; the ideal is 0.39 (averages over 8 simulated samples, results/lab_leak.csv).",
    "**[[long_smir]]%:** on real data, the share of test months (2015 onward) in which the network trained on the Sharpe ratio, with mirroring, holds a long position. Without the two yield-curve inputs (the yield level, and the slope = 10-year minus 3-month rate) it is long in [[long_snoc]]% "
    "of test months. Same mechanism as in the lab: the yield-curve inputs let the network tell the real history from the flipped copy.",
])
h2("16.2  The mechanism (the bullets)")
bullets([
    "Mirroring is a prior, i.e. an assumption we build in before seeing the data: “do not bet on the past drift”. It does not make the model more flexible or more powerful; it only removes one thing the model could learn.",
    "It only works if no input lets the model recognise which history it is in. In the mirrored copy the returns flip sign; if "
    "some input sits far from zero (the yield level does; mirroring flips it on real data and in the lab alike, so about −1.3 in the real history becomes +1.3 in the copy), the model can tell the real history from the copy and learn “in the real "
    "one, go long”. That brings back the drift that mirroring was meant to remove.",
    "**The yield level** is such an input. We feed it as a z-score: today's 10-year yield minus the average of all its past values, divided by their standard deviation. Over 1993–2014 it averaged [[level_z]] standard deviations below zero, because yields kept falling below their own past average (computed "
    "from the panel, src/evaluation.py). It carries no information about next month's return, but because it stayed below zero in about 99% of months from 1993 to 2014, it tells the model which period it is in.",
])
para("Takeaway line: **“Our contribution: mirroring removes the drift bias, unless an input such as the yield level gives the "
     "regime away.”**")
h2("16.3  Questions the audience will probably ask")
qa([
    ("Why not mirror the yield level too?",
     "We already do: mirroring flips every signal input, the yield level included, on real data (src/layer2_utility.py) and in the lab (src/rl_lab.py). It does not help, because the network would "
     "still tell the real history (input near −1.3) from the flipped one (near +1.3). The cleaner fix is to leave out inputs whose only use is to reveal the period, "
     "which is what the “no yield-curve inputs” variant does: it drops the yield level and the slope."),
    ("Is this specific to bonds?",
     "No. Any market with a long one-directional drift and a slow-moving input that tracks it (valuations in equities, for "
     "example) has the same risk, because the model can use that input to recognise the period and learn the drift through it. That is why we think it is worth reporting."),
])

# ================================================================== 17 Sign prior
h1("17  A remedy: let the data choose the size, not the sign (slide 17)")
para("Slide 14 showed the mistake: estimated from pre-2015 data, the models gave macro momentum a negative weight, i.e. they bet against it, the opposite of what economics predicts. The remedy here: let the regression estimate how large each weight is, but do not let it choose the sign.")
h2("17.1  The table (Table 9)")
bullets([
    "**[[sr_sign_test]]:** the Sharpe ratio from 2015 onward, after 2 bp costs, of the sign-restricted regression on our three signals ([[sr_ols3_test]] for the same regression without the restriction). "
    "Its t-statistic is [[t_sign_test]], below the 1.65 needed for a one-sided 5% test, so we cannot rule out luck.",
    "**[[n_macro_zero]] of [[n_refits]]:** the yearly refits in which the restriction sets the weight on macro momentum to zero. "
    "Without the restriction, the regression gives macro a negative weight in [[n_ols_neg]] of [[n_refits]] refits. That is why the restriction sets it to zero every time: the free estimate always had the wrong sign.",
    "**[[sr_avg_test]]:** the Sharpe ratio from 2015 onward of the signal average, which estimates nothing: each of the three signals gets a fixed weight of one third. It beats both regressions.",
])
h2("17.2  The bullets")
bullets([
    "Non-negative least squares on the three signals (Campbell and Thompson 2008): each weight must have the sign economics "
    "predicts. Each signal is defined so that economics predicts a positive weight; a weight that would come out negative is set to zero. Refitted every January on all data up to the previous month.",
    "A prior on the sign (an assumption fixed before seeing the data) stops the regression from betting against a signal. Its out-of-sample R² from 2015 onward is [[r2_sign]]%: its forecasts have [[r2_sign]]% less squared error than the historical-average forecast. That bar is low (a forecast of exactly zero scores [[r2_zero]]%), but it is still the highest of any return-forecasting model "
    "(Diebold–Mariano t = [[dm_sign]]: the test of whether it is more accurate than the historical mean, still below the 1.96 needed for significance at 5%).",
    "**But it works by dropping macro momentum:** its weight is zero in all [[n_refits]] refits, so the forecast uses only carry and trend.",
])
para("Takeaway line: **“With data like these, only a prior on the weight itself keeps macro momentum in the portfolio.”**")
h2("17.3  Questions we asked about this slide")
asked([
    ("Was this tuned after seeing the results?",
     "We ran one specification and tuned nothing. But we chose to try it after seeing what the models had learned, so it is not "
     "a pre-registered test (one whose design is written down before any results are seen). Say both."),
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
    "**[[pow04]]%:** the power, i.e. the probability that a strategy whose true annual Sharpe ratio is 0.4 would come out significant in our 11.8-year test period (January 2015 to October 2026) with the ordinary one-sided 5% test (t above 1.65). For comparison, our signal average earned [[sr_avg_test]]. "
    "It is only [[pow04_bon]]% with the Bonferroni correction for the [[n_var]] variants we tested, which raises the bar to t above [[bon_bar]] (results/ext_power.csv; src/power.py uses t ≈ Sharpe × √years).",
    "**[[yrs04]] years:** the length of test period needed to detect a true Sharpe of 0.4 four times out of five (80% power) with the ordinary test; [[yrs04_bon]] years with the Bonferroni bar (rounded to the nearest 10). We have 11.8.",
    "**[[best_t]]:** the highest t-statistic in the test period (2015 onward) among all [[n_var]] variants we tested; it belongs to 3-month macro momentum. The t-statistics use HAC standard errors, which allow for neighbouring months not being independent. The "
    "Bonferroni bar is [[bon_bar]]: the 5% error chance is split across [[n_var]] tries, so the chance that any of them passes by luck is at most 5%. [[n_above_165]] variant passes the ordinary one-sided test (t > 1.65), none passes the "
    "corrected one (results/ext_multiple_testing.csv).",
])
h2("18.2  The cost table")
table(["Test Sharpe at a trading cost of", "0 bp", "2 bp", "10 bp"], [
    ["Macro momentum (12m)", "[[cost_macro_0]]", "[[cost_macro_2]]", "[[cost_macro_10]]"],
    ["Signal average", "[[cost_avg_0]]", "[[cost_avg_2]]", "[[cost_avg_10]]"],
    ["RL (validation-selected)", "[[cost_rl_0]]", "[[cost_rl_2]]", "[[cost_rl_10]]"],
], widths=[6.6, 2.2, 2.2, 2.2], caption="Table 11 on the slide: annual Sharpe ratio in the test period (2015 onward) when every unit of position change costs 0, 2 or 10 basis points (1 bp = 0.01%); 2 bp is our base case (results/ext_costs.csv).")
para("Costs barely move the simple signals because they trade slowly. Turnover is the average monthly change in notional exposure per country, as a fraction of capital (a full position is sized to 10% annual risk): [[turn_avg]] for the signal average. "
     "The RL agent in the table (“validation-selected”: the variant with the best 2000–14 Sharpe, the first planner) trades more, [[turn_rl]] per month. So when costs rise from 0 to 10 bp its Sharpe falls from [[cost_rl_0]] to [[cost_rl_10]], while the signal average falls only from [[cost_avg_0]] to [[cost_avg_10]].")
para("Takeaway line: **“‘Not significant’ here means the sample is too short to tell, not that the signals are worthless.”**")
h2("18.3  Questions the audience will probably ask")
qa([
    ("Then why should anyone believe anything in this talk?",
     "Our claims are mostly about _what the models learned_ and _why_, which we can show directly (their positions; their loadings, i.e. how strongly their positions move with each signal; and the lab experiments), "
     "not about which strategy will earn the most. On performance we say only that no trained model beat the simple average."),
    ("Why count [[n_var]] variants?",
     "Every strategy, model and RL variant we evaluated on the test period counts, including the ones we would not have "
     "reported. A bigger count raises the Bonferroni bar and makes it harder for us to claim significance. Erring in that direction is the safe (conservative) choice: it cannot make our results look better than they are."),
])

# ================================================================== 19 Conclusion
h1("19  Conclusion: data before models (slide 19)")
para("The conclusion answers the question from slide 3 in one line, repeats the three findings, states the lesson, and "
     "answers the question the audience is most likely to ask: “So did we find nothing?” (Section 19.2).")
h2("19.1  The answer and the three findings")
para("Top box: **“What can machine learning learn from bond data since 1990? Mostly that bonds went up, and every model "
     "learned exactly that.”**")
bullets([
    "When the data arrive matters more than how they are later revised. In plain words: the usual backtest (today's corrected data, assumed known after the national statistics offices' normal delay) makes 12-month macro momentum look better than our real-time version mainly because its numbers are one month newer, not because they are corrected. In 2021–24 one month of timing is worth [[timing_gap]]% a year, the corrections [[rev_gap]]% a year; neither gap is statistically significant (slide 9).",
    "The models learned the period, not the signal. In plain words: from 1990 to about 2020 bond prices rose almost every year, so the trained models mainly learned “be long bonds”, and all [[n_trained_neg]] trained models learned to bet against macro momentum, because in the 1993–2014 training data its sign was wrong. After 2015, and above all in 2021–24, both lessons lost money (slides 11–14).",
    "The algorithms work when the data allow it; mirroring fails if an input gives the period away. In plain words: in simulated markets with a stable signal, the deep Q-network captures [[lab_dqn75]] of the best Sharpe ratio achievable there, with 75 asset-years of training data (an asset-year is one country's data for one year; our real training windows have 12 to 90). Mirroring means also training on an upside-down copy of history, so the average return is zero and “bonds go up” cannot be learned. It fails when an input, such as the yield level, lets the model tell the real history from the copy: the mirrored network trained on real data is still long [[long_smir]]% of the test months (slides 15–16).",
], style="List Number")
para("Lesson box: **“In short samples, impose economic structure (signs, simple averages) instead of estimating it.”** "
     "“Economic structure” means taking the sign or the weight of each signal from economics instead of estimating it from the data. Why: in 1993–2014 the signals were weak and unstable, so an estimated sign easily comes out wrong (slide 14). Slide 17 shows the lesson in the test period (2015 onward), as Sharpe ratios after costs. A regression on the three signals that estimates both sign and size earns [[sr_ols3_test]]. Forcing each weight to have the sign economics predicts raises it to [[sr_sign_test]]. Fixing the weights too (the signal "
     "average, each signal weighted one third) does better still: [[sr_avg_test]]. None of the three is statistically significant.")
h2("19.2  “So did we find nothing?” and limitations")
bullets([
    "**So did we find nothing?** We found why the learned models fail here, and that the simplest rule, fixed signs and "
    "equal weights (the signal average), beat all of them: Sharpe ratio after costs of [[sr_avg_test]] over the test period, January 2015 to September 2026. That is not statistically significant: over those [[n_test_months]] months (just under 12 years) its t-statistic is [[t_avg_test]], below the usual bar of 2.",
    "**Synthetic bond returns, not futures.** We compute each month's return of a 10-year zero-coupon bond from central-bank yield curves; no one traded at these prices. Their monthly correlation with returns built from the official month-end 10-year yields is [[fc_rng]] for the US and UK (appendix Table 13). A check against real futures prices is coded but needs a Bloomberg export we do not have.",
    "**Only one inflation episode in the test period.** The test period (2015 onward) contains one stretch of high inflation, 2021–24, and much of every strategy's test result comes from those four years. Example: the signal average has a Sharpe ratio of [[sr_avg_2124]] in 2021–24 but [[sr_avg_test]] over the whole test period. One episode is too little to know whether the pattern will repeat.",
    "**Nothing survives the multiple-testing correction.** We evaluated [[n_var]] strategy, model and RL variants on the test period. When you try that many, some look good by luck, so the Bonferroni correction raises the bar for significance from a t-statistic of about 1.65 to [[bon_bar]]. Our best variant, 3-month macro momentum, reaches t = [[best_t]], so none passes.",
    "**Next step:** more countries (for example Japan, Canada and Sweden) traded against each other: long the bonds of the countries with the strongest signal, short those with the weakest. "
    "Because such a portfolio is long some bonds and short others, a rise in all bond prices together (the common drift, like the 1990–2020 bull market) cancels out and earns nothing. So a model cannot profit from learning “bonds go up”, which is the main failure we found.",
])
quote("Back to our question: what can machine learning learn from bond data since 1990? Mostly that bonds went up, and "
      "every model we trained learned exactly that. The lesson for anyone using machine learning in finance: in short "
      "samples, impose economic structure instead of estimating it.")
h2("19.3  Questions the audience will probably ask")
qa([
    ("What would you do differently with more time?",
     "Two things. First, the cross-country design above (long the countries with the strongest signal, short the weakest). Second, a check of our synthetic returns against real futures prices. The futures check is already coded (src/futures_check.py) and only needs a price export from Bloomberg. For the cross-country design we checked the data: Japan, Canada and Sweden are "
     "feasible for most series, but Japan's real-time CPI stops in mid-2021."),
    ("What is the one lesson for someone using ML in finance?",
     "Before asking which model, ask what the data can teach: when the data were actually available to investors (in our case one month of publication delay changed the result), and whether the relationship was "
     "stable over the training sample. A model can only learn what its training sample rewarded. Our 1993–2014 training data rewarded being long bonds and gave macro momentum the wrong sign, so all [[n_trained_neg]] trained models learned to bet against macro momentum, and most learned to be long bonds."),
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
    "What the chart tests: does a bigger, more flexible model forecast bond returns better? We take eight inputs (carry, trend, yield-curve slope, yield level, 12-month and 3-month macro momentum, 12-month growth, 12-month inflation) and turn them into many random features. Each feature is a randomly weighted sum of the inputs with negative values set to zero (a ReLU). A regression on these features is a simple stand-in for a neural network whose size we control. The x-axis is the number of features divided by the number of training observations, from 0.1 to 10. Inputs are first capped at ±3 standard deviations (winsorised), because some z-scores reached 9 in 2020. The models are refitted every 24 months on all data up to that point.",
    "**Without a penalty** (plain least squares) the forecast error explodes near the point where the number of parameters (here, features) equals the number of "
    "observations, as Lecture 13 predicts: with as many features as observations the regression can fit every training month exactly, noise included, so its coefficients become huge. Its test-period R² is negative at every size (−39.5% for the smallest model, worse than −10,000% from 0.9 features per observation upward). A negative R² means the forecast is worse than simply predicting the historical average return. It never comes back to a useful level.",
    "**With a ridge penalty** (a cost on large coefficients that pulls them towards zero; its strength is chosen by fitting on the first 80% of each training window and checking the error on the last 20%, in time order) the forecast stays close to the historical average return: test R² between −0.2% and −2.6% at every size, so slightly worse than the average and never better.",
    "Trading the forecasts gives test-period Sharpe ratios between −0.45 and 0.16 without the penalty, jumping around with no pattern, and between −0.43 and 0.00 with it, getting worse as the model grows. So making the model bigger does not rescue the forecast; no size comes close to the signal average ([[sr_avg_test]]).",
])
h2("20.3  The RL problem and the three agents (from slide 6)")
table(["", "Definition"], [
    ["State", "Macro tercile × trend sign × carry tercile (18) × current position (5)"],
    ["Action", "Target position in {−1, −½, 0, ½, 1}, scaled to 10% annual risk"],
    ["Reward", "Position × next-month excess return − 2 bp × notional traded (− optional risk penalty)"],
    ["Q-learning", "ε-greedy with ε(t) = exp(−βt) (Lecture 16); learning rate falls with visit count; discount 0.95"],
    ["Planner", "Estimated transition matrix and shrunk mean returns, solved by value iteration (model-based planning, Lecture 16)"],
    ["DQN", "Neural Q-function on continuous signals, trained offline with a frozen target and early stopping"],
    ["Mirror", "Adds a sign-flipped copy of history so the pre-2015 drift (the average rise in bond prices) cannot be learned"],
    ["Selection", "Highest 2000–2014 Sharpe among [[n_rl]] variants; 2015+ not used"],
], widths=[2.8, 12.8], align="ll",
    caption="Table 12 on the backup slide. The position is part of the state and trading is costly, so actions change future states: a sequential problem, not a bandit.")
para("How to read the table. State: what the agent sees each month. Macro momentum and carry are each put in one of three buckets (terciles: low, middle, high, cut at ±0.43 standard deviations, which splits a normal distribution into thirds) and trend in one of two (up or down): 3 × 3 × 2 = 18 market situations, times the agent's current position (5 possible). Action: −1 is fully short, 1 fully long. Reward: the position's profit next month minus 2 basis points (0.02%) per unit traded; some variants also subtract a penalty that grows with the square of the position. ε(t) is the probability of trying a random action at step t; it starts at 1 and falls towards 0 at speed β (the exploration-decay rate). The learning rate falls with visit count: the more often a state has been seen, the less each new month changes its value. Discount 0.95: a reward one month ahead counts 95% as much as one today. Shrunk mean returns: the planner's average return for each situation is pulled towards zero as if 24 extra months of zero return had been seen, so rarely seen situations do not get extreme values. Frozen target: the DQN computes the value of the next month with an older, fixed copy of itself, which keeps training stable. Selection: the variant with the highest Sharpe ratio in 2000–2014 (the validation period) is kept. All agents are refitted every January on data up to the previous month. They learn offline from a fixed history, not by "
     "interacting with a live market. If asked whether exploration speed matters: we ran the mirrored Q-learner with the "
     "exploration-decay rate β multiplied by 0.2 (it keeps exploring five times longer) and by 50 (it stops exploring almost at once). Its Sharpe ratio in the 2000–2014 validation period is then [[expl_lo]] and [[expl_hi]], against 0.07 with the standard rate (results/layer3_rl_summary.csv): one tuning setting alone moves the result across zero. RL results are "
     "sensitive to hyperparameters (tuning settings we choose rather than learn from data), which is one more reason the simple average is the safer choice: it has no tuning settings at all.")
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
    caption="Table 13 on the backup slide. A correlation of 1 means two series move in perfect step. The top four rows compare our real-time growth (industrial production) and inflation inputs with ALFRED's separately stored copies of the same OECD editions; the bottom three compare our synthetic 10-year zero-coupon returns, monthly, with returns computed from the officially published 10-year yield (a par yield: the yield of a bond priced at face value). Vintage check: June 2013 to March 2024 ([[vint_months]] months). Germany has only "
            "monthly-average yields, which blur returns; the UK gives [[fc_uk_avg]] with averages. Futures comparison: module "
            "ready (src/futures_check.py is written), but it needs futures prices exported from Bloomberg, which we do not have.")
bullets([
    "**What the vintage check shows:** we read the OECD editions correctly. The OECD publishes a new edition of its database every month; each edition is a vintage, the data exactly as they looked on that date. ALFRED (St. Louis Fed) also stores copies of these OECD vintages for Germany and the UK; our check covers the overlap from June 2013 to March 2024. For those [[vint_months]] months we compared ALFRED's copy with our growth and inflation inputs: the correlation is [[vint_rng]], and both have the same sign (both positive or both negative) in [[vint_sign_rng]] of months.",
    "**What it cannot show:** whether our data were as up to date as possible. ALFRED's copies and our files are both OECD editions, and the OECD shows the numbers about one month after the national statistics offices publish them (Section 9). So both sources share the same one-month delay; that delay is the timing "
    "effect on slide 9 (worth [[timing_gap]]% a year to 12-month macro momentum in 2021–24, not significant). A perfect match here therefore does not mean our signal was as recent as the national releases an investor could have read.",
    "**Germany [[fc_de]]** (the correlation of our synthetic German returns with returns built from official yields, much lower than [[fc_rng]] for the US and UK): not a problem with our data. For Germany the only free official 10-year yield for this comparison is the average over each month, not the yield on the last day, and "
    "a return built from monthly averages is smoothed and shifted in time compared with a true month-end return. The evidence: the same comparison with UK monthly averages gives [[fc_uk_avg]], just as low, although the UK month-end comparison gives [[fc_uk]].",
])
h2("20.5  Sharpe ratio by regime, all strategies (from slide 10)")
table(["Strategy", "Infl. ≤ 3%", "Infl. > 3%", "Cutting", "Hiking", "k-means high infl."], [
    [lab] + [f"[[rg_{k}_{c}]]" for c in ("lo", "hi", "cut", "hike", "km")]
    for lab, k in [("Always long", "long"), ("Carry", "carry"), ("Trend", "trend"), ("Macro momentum (12m)", "macro"),
                   ("Macro + carry + trend", "avg"), ("Feedforward network", "mlp"), ("LSTM", "lstm"),
                   ("RL (validation-selected)", "rl")]
], widths=[4.6, 2.0, 2.0, 2.0, 2.0, 3.0],
    caption="Table 14 on the backup slide (results/ext_regimes.csv). Each cell is a Sharpe ratio after costs over all country-months in that group, the three countries pooled together, from January 2000 on. A regime is a group of months with similar conditions. Inflation regime: each country's "
            "real-time year-over-year CPI above or below 3%. Policy regime: “hiking” if the country's 3-month interest rate rose by more than 0.25 percentage points over the past 12 months, “cutting” if it fell by more than that; months in between (“on hold”) are not shown. k-means groups "
            "are formed after the fact: all country-months are sorted into three groups by growth and inflation using the whole sample; the column shows the group with the highest inflation (90 country-months). No investor could have known these groups at the time.")
bullets([
    "The RL agent and the LSTM behave like always long: Sharpe [[rg_rl_lo]] and [[rg_lstm_lo]] when inflation is at most 3%, but [[rg_rl_hi]] and [[rg_lstm_hi]] above 3% (always long: [[rg_long_lo]] and [[rg_long_hi]]). Reason: they learned the drift, the average rise in bond prices before 2015, which pays when inflation is low and loses when it is high.",
    "The signal average does the opposite: [[rg_avg_lo]] when inflation is at most 3%, [[rg_avg_hi]] above 3%, the best of all strategies in high inflation.",
    "Whether central banks were cutting or hiking matters less than inflation: for seven of the eight strategies (all except carry) the Sharpe gap between cutting and hiking months is smaller than the gap between low- and high-inflation months. Example: the signal average has [[rg_avg_cut]] versus [[rg_avg_hike]], compared with [[rg_avg_lo]] versus [[rg_avg_hi]].",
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
