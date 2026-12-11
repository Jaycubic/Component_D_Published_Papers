"""Builds the Component D (Group 8) written report as a Word file.

Usage:  python tools/build_report.py        (needs python-docx; figures must already exist)
Output: CSIT332_Report_G8_D.docx   (export to PDF from Word as CSIT332_Report_G8_D.pdf)
"""
import os
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
REPO = "https://github.com/Jaycubic/Component_D_Published_Papers"
COMMIT = "2409b81"
SHARED = ("Applied studies routinely compare several classifiers on a few hundred samples and name the best one. "
          "This project measures how often such comparisons can be trusted. From real datasets we built a setting in which "
          "the true performance of every classifier is known, drew thousands of small simulated studies from it, and compared "
          "what each study would conclude with the truth. From this we derive how much data is needed to tell two classifiers "
          "apart, and we check published studies against that requirement. The work is divided into four components: A prepares "
          "the datasets, B runs the simulated studies, C computes the statistics and the calculator, and D audits the published literature.")

doc = Document()
sec = doc.sections[0]
sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
sec.left_margin = sec.right_margin = sec.top_margin = sec.bottom_margin = Cm(2)

normal = doc.styles["Normal"]
normal.font.name = "Calibri"
normal.element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")
normal.font.size = Pt(11)
normal.paragraph_format.space_after = Pt(5)
normal.paragraph_format.space_before = Pt(0)
normal.paragraph_format.line_spacing = 1.0
for name, size in (("Heading 1", 14), ("Heading 2", 11.5)):
    st = doc.styles[name]
    st.font.name = "Calibri"
    st.element.rPr.rFonts.set(qn("w:asciiTheme"), "minorHAnsi") if False else None
    st.font.size = Pt(size)
    st.font.bold = True
    st.font.color.rgb = RGBColor(0x1F, 0x2D, 0x3D)
    st.paragraph_format.space_before = Pt(10 if name == "Heading 1" else 6)
    st.paragraph_format.space_after = Pt(3)
    st.paragraph_format.keep_with_next = True
    rf = st.element.rPr.rFonts
    for a in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
        if rf.get(qn(a)) is not None:
            del rf.attrib[qn(a)]
    rf.set(qn("w:ascii"), "Calibri")
    rf.set(qn("w:hAnsi"), "Calibri")


def para(text="", bold=False, italic=False, size=None, align=None, after=None, style=None):
    p = doc.add_paragraph(style=style)
    if text:
        r = p.add_run(text)
        r.bold, r.italic = bold, italic
        if size:
            r.font.size = Pt(size)
    if align is not None:
        p.alignment = align
    if after is not None:
        p.paragraph_format.space_after = Pt(after)
    return p


def rich(parts, style=None, after=None):
    """parts: list of (text, 'b'|'i'|'') tuples"""
    p = doc.add_paragraph(style=style)
    for t, f in parts:
        r = p.add_run(t)
        r.bold = "b" in f
        r.italic = "i" in f
    if after is not None:
        p.paragraph_format.space_after = Pt(after)
    return p


def bullet(text, lead=None):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_after = Pt(2)
    if lead:
        r = p.add_run(lead)
        r.bold = True
    p.add_run(text)
    return p


def caption(text, keep_next=False):
    p = doc.add_paragraph()
    r = p.add_run(text)
    r.italic = True
    r.font.size = Pt(10)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = keep_next
    return p


def figure(fname, width_cm, cap):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(os.path.join(ROOT, fname), width=Cm(width_cm))
    caption(cap)


def shade(cell, hexcolor):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hexcolor)
    tcPr.append(shd)


def table(rows, widths_cm, header=True, size=9.5, bold_first_col=False, keep=True):
    t = doc.add_table(rows=len(rows), cols=len(rows[0]))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    for i, row in enumerate(rows):
        trPr = t.rows[i]._tr.get_or_add_trPr()
        trPr.append(OxmlElement("w:cantSplit"))
        for j, val in enumerate(row):
            c = t.cell(i, j)
            c.width = Cm(widths_cm[j])
            c.text = ""
            p = c.paragraphs[0]
            p.paragraph_format.space_after = Pt(1)
            p.paragraph_format.space_before = Pt(1)
            if keep and i < len(rows) - 1:
                p.paragraph_format.keep_with_next = True
            r = p.add_run(str(val))
            r.font.size = Pt(size)
            if header and i == 0:
                r.bold = True
                shade(c, "E8ECF0")
            if bold_first_col and j == 0 and i > 0:
                r.bold = True
    return t


def add_page_number_footer():
    p = sec.footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run()
    for tag, text in (("begin", None), (None, "PAGE"), ("end", None)):
        if tag:
            el = OxmlElement("w:fldChar")
            el.set(qn("w:fldCharType"), tag)
        else:
            el = OxmlElement("w:instrText")
            el.set(qn("xml:space"), "preserve")
            el.text = text
        run._r.append(el)
    run.font.size = Pt(9)


add_page_number_footer()

# ------------------------------------------------------------------ header block
t = para("What Published Classifier Comparisons Actually Show: An Audit of 107 Papers", bold=True, size=17, after=4)
rich([("Component: ", "b"), ("D (published literature)    ", ""), ("Group: ", "b"), ("8 (joint task with Group 3)", "")], after=1)
rich([("Members: ", "b"), ("Sahil (lead), Jofrey John, Aashvi", "")], after=1)
rich([("Repository: ", "b"), (REPO, "")], after=1)
p = rich([("Commit hash: ", "b")], after=8)
r = p.add_run(COMMIT)
pass

# ------------------------------------------------------------------ 1 Context
doc.add_heading("1. Context", level=1)
para(SHARED)

# ------------------------------------------------------------------ 2 Method
doc.add_heading("2. Method", level=1)
doc.add_heading("2.1 Inputs", level=2)
para("We started from the codebook v2 sheet issued in Week 3 and the project's inclusion rules. A paper counts only if it is an applied "
     "study on tabular data, compares two or more classifiers on the same data, names one of them as best, reports its sample size, "
     "is written in English and was published in 2019 or later.")
para("Group 8 supplied 55 papers: 40 carried over from Weeks 1 and 2 and recoded under codebook v2, and 15 new papers from 2023 to 2025. "
     "The new ones came from three scripted Europe PMC searches run on 28 November 2026, limited to open-access journal articles so that "
     "every results table could be read; 396 candidates were screened. Group 3 supplied its own 55 papers (kept in the repository under "
     "data/group3/) and searched 2019 to 2022 for its new additions. Both groups also coded the same ten calibration papers twice, once in "
     "Week 2 under the old column descriptions and once in Week 3 under codebook v2.")
doc.add_heading("2.2 Coding rules that mattered", level=2)
bullet(" is the model the paper itself names as best, even when another model scores slightly higher in the table. We are recording the "
       "claim, not re-judging it. This happens in three papers, which therefore have a negative gap.", "Winner")
bullet(" is the highest other score on the same metric, in the same table and on the same evaluation set. If a paper gives none, we write "
       "NR. We never fill it in from a different metric or guess it.", "Runner-up")
bullet(" counts the rows actually used to train and test the compared models, not the cohort that was recruited. When a paper reports "
       "several outcomes we used the first one in the abstract.", "Sample size")
bullet(" is the evaluation behind the headline scores. A 75/25 split with cross-validation used only for tuning is coded as holdout.", "Protocol")
doc.add_heading("2.3 Merging and cleaning", level=2)
para("We joined the two tables by DOI. Three papers appeared in both. For each of them we compared the 14 coded fields, re-read the full "
     "text, agreed one final value per field and recorded every difference. The merged table then went through these cleaning steps: "
     "AUROC, ROC-AUC and C-statistic became AUC; a score reported on the training set was set to gap_metric = other; every numeric "
     "column holds a number or NR; and we added observed_gap (winner minus runner-up, empty if either is NR) and year (from the citation). "
     "Each change is logged with what it was, what it became and why. There are only six, because both input tables were already close "
     "to the codebook.")
doc.add_heading("2.4 Measuring agreement and describing the corpus", level=2)
para("The Week 2 calibration answers are free text, so we normalised them before comparing: counts were read as integers, \"28.5%\" as 0.285, "
     "a score was split into its metric and its value, and model names were mapped to a family (for example \"Random Forest (RF)\" and \"RF\"). "
     "Two codings agree if counts are equal, prevalence is within 0.002, and scores use the same metric and are within 0.005. NR agrees "
     "with NR but not with a number. For yes/no fields we also report Cohen's kappa [1]. To check our rules, we reproduced the instructor's "
     "published table of Week 2 agreement (Section 4).")
para("For the descriptive statistics we report medians with quartiles and shares, and compare papers from 2019 to 2022 with papers from "
     "2023 to 2026 using the Mann-Whitney test [2] for numbers and Fisher's exact test for shares. The p-values are not adjusted for the "
     "many comparisons, so we treat them as pointers, not proof. Analysis used SciPy [3] and figures used Matplotlib [4].")
para("What we produced: audit_merged.csv and .xlsx (107 papers), the cleaning log, the three-paper comparison, the agreement tables and "
     "the descriptive statistics with three figures.")

# ------------------------------------------------------------------ 3 Results
doc.add_heading("3. Results", level=1)
doc.add_heading("3.1 The merged table and what Component C can use", level=2)
para("The merged table holds 107 unique papers (55 + 55 - 3). Of these, 89 report AUC and have a numeric sample size, winner score and "
     "runner-up score, so Component C can map them. The other 18 cannot: 8 compare on accuracy or another metric and 10 have an NR score. "
     "Of the 89 usable papers, 76 have a protocol that maps onto the calculator (61 holdout, 14 k-fold, 1 nested cross-validation); the "
     "other 13 used external validation or something else.")
doc.add_heading("3.2 What the literature looks like", level=2)
para("Table 1 summarises the 107 papers and splits them by period. Figure 1 shows the spread of sample sizes and the size of the gaps.")
caption("Table 1. Design of the 107 published comparisons, overall and by period (p = test of the difference between periods, unadjusted).", keep_next=True)
table([
    ["Statistic", "All 107", "2019-2022 (n=34)", "2023-2026 (n=73)", "p"],
    ["Median sample size (Q1-Q3)", "2,492 (708-7,777)", "3,597 (622-9,894)", "2,346 (768-7,389)", "0.41"],
    ["Share below 500 / below 1,000", "19% / 34%", "24% / 30%", "16% / 36%", ""],
    ["Models compared, median", "6 (range 2-19)", "5.5", "6", "0.10"],
    ["Single holdout split", "65%", "59%", "67%", "0.52"],
    ["k-fold cross-validation", "18%", "12%", "20%", "0.42"],
    ["Test or interval on the winner-runner-up difference", "17%", "15%", "18%", "0.79"],
    ["Intervals on individual models only", "32%", "41%", "27%", "0.18"],
    ["Claims: strong / hedged / negative", "83% / 15% / 2%", "68% / 26% / 6%", "90% / 10% / 0%", "0.005 (strong)"],
    ["AUC papers with a gap (n)", "90", "29", "61", ""],
    ["Median gap, AUC papers", "0.010", "0.010", "0.010", "0.53"],
    ["Gap below 0.02", "62%", "59%", "64%", ""],
], [6.2, 3.1, 3.1, 3.1, 1.9])
para("", after=2)
para("The typical paper is not tiny (median 2,492 samples), but one in three has fewer than 1,000, and the median paper compares six models. "
     "Two out of three evaluate on a single holdout split. Only 17% test or put an interval on the difference between the two best models; "
     "about half give no interval or test at all. The winning margin is small: the median AUC gap is 0.010, and 62% of AUC papers have a "
     "gap below 0.02. In three papers the declared winner actually scored below another model.")
figure("fig_sample_size_gap.png", 14,
       "Figure 1. Left: sample sizes on a log scale, by period; dotted and dashed lines mark 500 and 1,000. Right: observed AUC gap between "
       "winner and runner-up for the 90 AUC papers that report both scores; the dashed line is 0.02.")
doc.add_heading("3.3 Did anything change after 2022?", level=2)
para("Figure 2 compares the two periods. The clearest change is in how the results are described: strong claims rose from 68% to 90% and "
     "hedged claims fell from 26% to 10%. Sample size, number of models, protocol, statistical support and gap show no change we can detect, "
     "although with only 34 older papers a modest change would not show up. Section 5 explains why the claim-strength result needs care.")
figure("fig_design_by_period.png", 16,
       "Figure 2. Protocol, statistical support and claim strength, as a percentage of papers in each period.")

# ------------------------------------------------------------------ 4 Partner comparison
doc.add_heading("4. Comparison with Group 3", level=1)
doc.add_heading("4.1 The three papers both groups coded", level=2)
para("Only three papers were in both corpora. We differed on one or more fields in each. Table 2 lists the main differences and the value "
     "we settled on after re-reading the full texts; the rest of the 14 fields were identical or differed only in wording.")
caption("Table 2. The three overlapping papers: where Groups 3 and 8 differed, and the agreed value.", keep_next=True)
table([
    ["Paper", "Where we differed", "Agreed value"],
    ["Academic performance of public-health students, n = 922 (Sci Rep 2025) [5]",
     "Metric: we used accuracy (0.7143 vs 0.7013), Group 3 used AUC. Protocol: we said 5-fold, Group 3 said holdout. Group 3 gave an event count.",
     "AUC 0.87 vs 0.86; holdout with 0.25 test fraction; events and prevalence NR because the target has three classes."],
    ["Acute kidney disease in older patients, n = 22,005 (Front Med 2024) [6]",
     "We coded the mortality outcome (0.927, no runner-up); Group 3 coded acute kidney disease (0.781 vs 0.753).",
     "Kidney disease, the primary outcome: 0.781 vs 0.753; 4,434 events; holdout 0.2; intervals on individual models reported."],
    ["Pre-diabetes prediction, n = 8,277 (BMC Public Health 2025) [7]",
     "Scores: 0.939 vs 0.910 (mean over test folds) or 0.930 vs 0.907 (DeLong table). Protocol: 5-fold vs other. We had no event count.",
     "0.930 vs 0.907 from the DeLong table; 5-fold; 590 events; intervals and a test on the difference both reported."],
], [4.3, 6.6, 6.5], size=9)
para("", after=2)
para("Most of these differences were not carelessness. Two coders faced a real choice (which outcome, which table, which metric) that "
     "the codebook did not settle. For the kidney paper, the rule \"first outcome in the abstract\" would have settled it.")
doc.add_heading("4.2 Agreement on the ten calibration papers, before and after codebook v2", level=2)
para("Figure 3 shows how many of the ten papers the two groups agreed on, field by field. The new rules helped most of the fields they "
     "were written for: winner score went from 8 to 10, sample size from 9 to 10, winner from 8 to 9, event count from 7 to 8 and "
     "protocol from 6 to 7. The new yes/no fields also carry information that the old ones did not: the old claim_in_abstract was \"Yes\" "
     "for every paper, while the new claim_strength has kappa 1.00.")
figure("fig_agreement.png", 12.5,
       "Figure 3. Number of the ten calibration papers on which Groups 3 and 8 agreed, under the Week 2 column descriptions and under codebook v2.")
para("The field that matters most did not improve. Runner-up score agreed on 5 papers both times. On three of the five disagreements Group 3 "
     "wrote NR where we read a number from a results table; on paper 8 the groups picked different winners; and on paper 9 they handled a "
     "tie differently (the tied model's score, 0.71, against the next model's, 0.70). Because the calculator needs the gap, this field "
     "remains the weakest link in the corpus.")
para("The new yes/no fields agree only moderately: kappa is 0.62 for test_comparison, 0.55 for ci_individual and 0.41 for winner_tie. "
     "The old combined test_reported field had kappa 0.78, but it mixed two different ideas (an interval on each model and a test of the "
     "difference), so the two numbers are not a like-for-like comparison. We read the drop as the cost of asking a sharper question.")
para("Our \"before\" numbers reproduce seven of the ten rows of the instructor's Week 2 table exactly. The other three differ by one paper "
     "(prevalence 6 against 7, runner-up 5 against 4, protocol 6 against 7), which comes from rules the instructor's table does not state, "
     "such as how to compare a blank cell with a \"not identified\" cell. We treat our \"before\" column as accurate to about one paper per field.")

# ------------------------------------------------------------------ 5 Limitations
doc.add_heading("5. Limitations", level=1)
bullet(" Every paper outside the three overlaps was coded by one person. The ten-paper check shows the runner-up score still disagrees "
       "half the time, so gaps carry real error. This could matter a lot: the median gap is 0.010, which is about the size of a disagreement "
       "like 0.70 against 0.71. A second coder on the runner-up and gap fields is the most useful fix.", "One coder per paper.")
bullet(" Group 8 coded 92% of its papers as strong and Group 3 coded 73% (p = 0.018), and most 2023-2026 papers are Group 8's. Looking "
       "only at Group 3's papers, strong claims still rise from 65% (20 of 31) to 88% (21 of 24), but that difference is not clearly "
       "beyond chance (p = 0.07). So the rise is probably partly real and partly a difference between coders.", "Claim strength and coder are mixed up.")
bullet(" The agreement figures rest on ten papers, and our comparison rules are our own choices. A different rule for protocol, for instance, "
       "would give 9 of 10 agreeing instead of 6 (if any protocol mentioned counts).", "Small agreement sample.")
bullet(" The 107 papers are English, tabular-data studies, mostly open access, found mainly through Europe PMC. Closed-access papers "
       "may report differently. Some of our values are flagged for re-checking: full text was not retrieved for three of our papers, three more carry "
       "values marked for re-verification, and classifier counts that came from supplements were not independently checked.", "Coverage and unchecked values.")
bullet(" 31 of the 107 papers (29%) cannot be mapped: 18 are not AUC or have an NR score, and 13 more use external validation or "
       "another protocol the calculator does not cover. Gaps are measured on the declared winner, so three negative gaps pull the median "
       "slightly down. Scores may come from different evaluation sets (validation against test), which we did not adjust for.", "Mapping.")
bullet(" The period comparison uses 34 older and 73 newer papers, tests are unadjusted, and the split reflects how the two groups divided "
       "their searches. Treat it as exploratory.", "Period comparison.")

# ------------------------------------------------------------------ 6 Conclusion
doc.add_heading("6. Conclusion", level=1)
para("Published papers that name a best classifier mostly rest on a single train/test split, rarely test the difference between the top two "
     "models, and win by small margins: the median AUC gap is 0.010 and six in ten are under 0.02, yet over four in five describe the result "
     "as a clear win. Claims seem to have become more confident since 2022 while methods did not change, though some of that may be coder "
     "effect. Codebook v2 made most fields more consistent but not the runner-up score. Next steps: have a second person re-code the "
     "runner-up and gap for all 107 papers, fix the flagged values, and pass the final table to Component C so that the share of unreliable "
     "comparisons can be estimated.")

# ------------------------------------------------------------------ 7 Reproducibility
doc.add_heading("7. Reproducibility", level=1)
bullet(" " + REPO, "Repository:")
p = doc.paragraphs[-1]
bullet(" ", "Commit hash:")
r = doc.paragraphs[-1].add_run(COMMIT)
pass
bullet(" Python 3.12.7; numpy 1.26.4, scipy 1.16.0, matplotlib 3.9.2, openpyxl 3.1.2, python-docx 1.2.0 (pinned in requirements.txt).", "Versions:")
bullet(" pip install -r requirements.txt, then python tools/build_audit_merged.py, python tools/agreement_analysis.py, "
       "python tools/descriptive_stats.py and python tools/agreement_figure.py. All paths are relative to the repository.", "Commands:")
bullet(" about 7 seconds in total (1.5 + 1.3 + 4.2 seconds, plus the figure script), on a Windows 11 laptop with an Intel Core i7-8650U "
       "and 32 GB of memory.", "Run time and machine:")

# ------------------------------------------------------------------ References
doc.add_heading("References", level=1)
refs = [
    "Cohen, J. (1960). A coefficient of agreement for nominal scales. Educational and Psychological Measurement, 20(1), 37-46. https://doi.org/10.1177/001316446002000104",
    "Mann, H. B., & Whitney, D. R. (1947). On a test of whether one of two random variables is stochastically larger than the other. Annals of Mathematical Statistics, 18(1), 50-60. https://doi.org/10.1214/aoms/1177730491",
    "Virtanen, P., et al. (2020). SciPy 1.0: fundamental algorithms for scientific computing in Python. Nature Methods, 17, 261-272. https://doi.org/10.1038/s41592-019-0686-2",
    "Hunter, J. D. (2007). Matplotlib: a 2D graphics environment. Computing in Science & Engineering, 9(3), 90-95. https://doi.org/10.1109/MCSE.2007.55",
    "Sayed, A. F. A., Arafa, M. A., El-Nimr, N. A., Banawan, K. A. S., & Abdou, M. S. (2025). Comparison of machine learning classification and regression models for prediction of academic performance among postgraduate public health students. Scientific Reports, 15, 44056. https://doi.org/10.1038/s41598-025-31023-z",
    "Wang, X., Xu, L., Guan, C., et al. (2024). Machine learning-based risk prediction of acute kidney disease and hospital mortality in older patients. Frontiers in Medicine, 11, 1407354. https://doi.org/10.3389/fmed.2024.1407354",
    "Li, X., Ding, F., Zhang, L., et al. (2025). Interpretable machine learning method to predict the risk of pre-diabetes using a national-wide cross-sectional data: evidence from CHNS. BMC Public Health, 25, 1145. https://doi.org/10.1186/s12889-025-22419-7",
    "Europe PMC REST API (used for the 2023-2025 search and for full texts). https://europepmc.org/RestfulWebService",
    "Crossref REST API (used to check DOIs). https://api.crossref.org",
    "CSIT332 Principles of Machine Learning, course documents: Week 3 instructions (codebook v2) and Step 4 instructions.",
]
for i, t in enumerate(refs, 1):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(0.8)
    p.paragraph_format.first_line_indent = Cm(-0.8)
    p.paragraph_format.space_after = Pt(2)
    r = p.add_run("[%d] %s" % (i, t))
    r.font.size = Pt(10)

out = os.path.join(ROOT, "CSIT332_Report_G8_D.docx")
doc.save(out)
print("saved", out)
