"""Builds Person2_Report_Q3_Q4_Q5.docx from _results.pkl and the figures (run person2_analysis.py first)."""
import pandas as pd
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

X = pd.read_pickle("_results.pkl")
R = X["R"]; w = X["wide"]
q45, q52, q54, sD = R["q45"], R["q52"], R["q54"], R["sD"]

doc = Document()
sec = doc.sections[0]
sec.page_width, sec.page_height = Cm(21), Cm(29.7)
for m in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
    setattr(sec, m, Cm(2))
st = doc.styles["Normal"]; st.font.name = "Calibri"; st.font.size = Pt(11)
st.element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")
st.paragraph_format.space_after = Pt(6)
for name, size in (("Heading 1", 16), ("Heading 2", 13)):
    h = doc.styles[name]; h.font.name = "Calibri"; h.font.size = Pt(size); h.font.bold = True
    h.font.color.rgb = RGBColor(0x17, 0x36, 0x5D)
    h.element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")
    h.paragraph_format.space_before = Pt(14); h.paragraph_format.space_after = Pt(4)
    h.paragraph_format.keep_with_next = True


def para(text, bold_lead=None, italic=False):
    p = doc.add_paragraph()
    if bold_lead:
        p.add_run(bold_lead).bold = True
    r = p.add_run(text); r.italic = italic
    return p


def bullet(text, lead=None):
    p = doc.add_paragraph(style="List Bullet")
    if lead:
        p.add_run(lead).bold = True
    p.add_run(text)
    return p


def shade(cell, hexcolor):
    tcPr = cell._tc.get_or_add_tcPr()
    s = OxmlElement("w:shd"); s.set(qn("w:val"), "clear"); s.set(qn("w:color"), "auto"); s.set(qn("w:fill"), hexcolor)
    tcPr.append(s)


def table(df, caption, widths=None, size=9):
    cp = doc.add_paragraph(); r = cp.add_run(caption); r.bold = True; r.font.size = Pt(10)
    cp.paragraph_format.keep_with_next = True; cp.paragraph_format.space_after = Pt(2)
    t = doc.add_table(rows=1, cols=len(df.columns)); t.style = "Table Grid"
    for i, c in enumerate(df.columns):
        cell = t.rows[0].cells[i]; cell.text = ""
        run = cell.paragraphs[0].add_run(str(c)); run.bold = True; run.font.size = Pt(size)
        run.font.color.rgb = RGBColor(255, 255, 255); shade(cell, "17365D")
    for _, row in df.iterrows():
        cells = t.add_row().cells
        for i, v in enumerate(row):
            cells[i].text = ""
            if isinstance(v, float):
                v = f"{v:.1f}"
            cells[i].paragraphs[0].add_run(str(v)).font.size = Pt(size)
    for row in t.rows:
        for c in row.cells:
            for p in c.paragraphs:
                p.paragraph_format.space_after = Pt(0)
    if widths:
        t.autofit = False
        for i, wd in enumerate(widths):
            t.columns[i].width = Cm(wd)
        for row in t.rows:
            for c, wd in zip(row.cells, widths):
                c.width = Cm(wd)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return t


def figure(path, caption, width=11):
    doc.add_picture(path, width=Cm(width))
    doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    c = doc.add_paragraph(caption); c.alignment = WD_ALIGN_PARAGRAPH.CENTER
    c.runs[0].italic = True; c.runs[0].font.size = Pt(9)


# ================================================================== title
t = doc.add_paragraph(); r = t.add_run("Person 2 Report: Q3, Q4 and Q5"); r.bold = True; r.font.size = Pt(20)
r.font.color.rgb = RGBColor(0x17, 0x36, 0x5D)
para("AIRWAY-302 crossover trial (simulated data). Statistical analysis and interpretation. All results are "
     "descriptive: no hypothesis tests or p-values were calculated. PEF is in L/min and reported to one decimal "
     "place. Source: the Cleaned_Data sheet of Cleaned_Data.xlsx (48 period records, 24 participants), produced by "
     "Person 1. Code: person2_analysis.py.", italic=True)
doc.add_heading("Analysis sets used", 2)
bullet(" all 24 participants (one row each) for Q3.1; every period record with a non-missing value for Q3.2 to Q3.4. "
       "n therefore differs by variable (PEF_post: 22 Bronchavel and 24 placebo; rescue use: 23 and 22; PEF_pre: 24 and 23).",
       "Per-period set:")
bullet(" the 21 participants flagged Within_participant_eligible (both PEF_post values present and washout of at least "
       "10 days). Excluded: A302-07 and A302-11 (one PEF_post missing) and A302-16 (4-day washout). Used for Q4 and Q5, "
       "except Q4.5, which looks at change within period under Bronchavel across all 22 periods with a valid value.",
       "Within-participant set:")

# ================================================================== Q3
doc.add_heading("Q3. Descriptive statistics", 1)
doc.add_heading("Q3.1 Participant characteristics by sequence", 2)
table(X["t31"], "Table 1. Participant characteristics by sequence (one row per participant).",
      [2.2, 1.2, 3.0, 3.6, 3.0, 4.0])
sc = X["t31"]
para("The sequences are broadly similar but not identical. Mean age is 42.2 years in AB and 45.0 in BA, with a similar "
     "spread. AB has slightly more women (41.7% vs 33.3%, a difference of one participant). The largest gap is baseline "
     "airflow: Period 1 PEF_pre averages 341.9 L/min in AB and 368.2 in BA, about 26 L/min apart, with a wider spread in AB "
     "(SD 61.3 vs 46.8). With only 12 per sequence, chance imbalance of this size is expected from randomization. It is "
     "worth keeping in mind, but it does not affect the within-participant comparison because every participant is compared "
     "with themselves.")

doc.add_heading("Q3.2 Outcomes by treatment", 2)
table(X["t32"], "Table 2. Outcomes by treatment, all valid period records (IQR shown as Q1-Q3).",
      [4.6, 2.2, 0.9, 2.6, 3.4, 1.5, 1.5], size=8.5)
table(X["t32ae"], "Table 3. Periods with an adverse event.", [3, 4.5, 2.5, 2])
para("Under Bronchavel, PEF_post averages 391.5 L/min against 354.2 on placebo (a raw gap of 37.3 L/min). PEF_pre is "
     "similar under the two treatments (356.6 vs 353.0), so the periods started at comparable levels. The mean change within "
     "a period is +34.6 L/min on Bronchavel and 0.0 on placebo. Rescue use is lower on Bronchavel (2.1 vs 3.0 puffs/day). "
     "Adverse events were recorded in 7 of 24 Bronchavel periods (29.2%) and 2 of 24 placebo periods (8.3%). With counts "
     "this small, this is a signal to describe and flag, not something to interpret without formal analysis.")

doc.add_heading("Q3.3 The 2x2 cell-means table", 2)
table(X["t33"], "Table 4. Mean (SD) PEF_post by Sequence x Period, labelled by treatment received.", [2.5, 2.0, 4.0, 1.5, 4.5])
para("The BA Period 2 cell has n = 10 because A302-07 and A302-11 have no valid PEF_post in Period 2. Reading across: AB "
     "falls from 369.3 to 345.4 (Bronchavel then placebo), while BA rises from 362.9 to 418.2 (placebo then Bronchavel). The "
     "treatment effect pushes AB down and BA up between periods, and the table also hints that Period 2 is higher overall. "
     "Q5 separates the two.")

doc.add_heading("Q3.4 Box plot of PEF_post by treatment", 2)
figure("fig_Q3_4_boxplot.png", "Figure 1. PEF_post by treatment (all valid periods; each dot is one period).", 9)
para("The boxes are shifted, with Bronchavel higher (median 397.5 vs 345.5), but they overlap heavily and the ranges "
     "(195 to 464 on placebo, 248 to 472 on Bronchavel) are wide. This plot treats the 46 values as if they came from "
     "different people. In a crossover trial the same person appears in both boxes, and the plot does not show which dot "
     "pairs with which. Most of the spread is between-person differences in usual lung function (SD about 58 to 62 L/min), "
     "which hides the thing the design is built to reveal: how much each individual changed when switching treatments. "
     "The paired plot in Q4.4 shows that.")

# ================================================================== Q4
doc.add_heading("Q4. Within-participant differences", 1)
doc.add_heading("Q4.1 and Q4.2 Reshaped data and summary of D", 2)
para("The data were reshaped from long to wide (one row per participant, columns for Placebo and Bronchavel PEF_post) and "
     "D = PEF_post(Bronchavel) - PEF_post(Placebo) was computed for the 21 participants in the within-participant set. The "
     "full wide table (with D for every participant) is on sheet Q4.1_wide_D of Person2_Tables.xlsx.")
table(X["t42"], "Table 5. Summary of D (L/min); IQR as Q1-Q3 (width).", [1.2, 2, 2, 2, 4, 2, 2])
para(f"The SD of D is {sD['sd']:.1f} L/min, against {R['sdPost']['Bronchavel']:.1f} (Bronchavel) and "
     f"{R['sdPost']['Placebo']:.1f} (placebo) for PEF_post in Q3.2. The SD of PEF_post mostly reflects differences between "
     "people: someone with asthma that runs at 450 L/min will be high on both treatments, and someone at 250 will be low on both. "
     "Subtracting a person's placebo value from their Bronchavel value removes that stable personal level, leaving only the "
     "within-person change. That is the main statistical advantage of a crossover design. D is still not very small because "
     "individual responses vary and because D also contains a period effect that differs by sequence (Q5).")

doc.add_heading("Q4.3 Direction and size of the differences", 2)
bullet(" 18 of 21 participants (85.7%) had D > 0.", "Better on Bronchavel:")
bullet(" 14 of 21 (66.7%) had D of at least 20 L/min, the clinically meaningful difference.", "At or above 20 L/min:")
bullet(" 3 of 21 (14.3%): A302-01 (-18.0), A302-19 (-21.0) and A302-24 (-1.0). None had D = 0. All three are in sequence AB, "
       "which matters for Q5.", "Better on placebo (D < 0):")
para("Four more participants were better on Bronchavel but by less than 20 L/min (A302-02, A302-08, A302-15, A302-18: 14, 17, 17 "
     "and 8).")

doc.add_heading("Q4.4 Paired (spaghetti) plot", 2)
figure("fig_Q4_4_paired_plot.png", "Figure 2. Paired PEF_post, one line per participant joining their placebo and Bronchavel values.", 10)
para("Most lines slope upward, showing the improvement within the same person, and the group mean line rises from about "
     "356 to 393 L/min. The plot also shows what Figure 1 hid: the lines start at very different heights (195 to 464 L/min on placebo), "
     "yet the changes between the two ends of each line (SD 32.6) vary less than the levels themselves (SD about 60). The three red lines (better on placebo) are visible as individuals, "
     "and the size of the response clearly varies between people (from about -21 to +94 L/min), with a few steep lines "
     "(A302-21, A302-12, A302-23) pulling the average up. The consistency of direction is clearer here than in the box plot, "
     "where the overlap suggests no clear separation.")

doc.add_heading("Q4.5 Outlier check on change within period under Bronchavel", 2)
o = q45; oid = o["ids"][0]
para(f"Using the {o['n']} Bronchavel periods with a valid PEF_pre and PEF_post: mean change {o['mean']:.1f}, SD {o['sd']:.1f}; "
     f"Q1 = {o['q1']:.1f}, Q3 = {o['q3']:.1f}, so the 1.5 x IQR fences are {o['lo']:.2f} and {o['hi']:.2f}. One value falls outside: "
     f"{oid}, with a change of +{o['vals'][oid]:.1f} L/min (PEF_pre 321.0, PEF_post 439.0). Its z-score is {o['z'][oid]:.2f}, "
     "so it is flagged by both rules (|z| > 3). No other participant is flagged.")
para("Data error or genuine? The value looks genuine. PEF_pre (321) and PEF_post (439) are both inside the 150 to 700 L/min "
     "range, there is no extra digit, unit problem or date problem in the record, and Person 1's issue log has no query for this "
     "participant. Their Period 1 (placebo) readings were 345 and 345, so 439 on Bronchavel is a large but physiologically "
     "possible response. It is also the largest D in the group (+94.0), so the data are internally consistent. By rule 8 a genuine "
     "outlier is described rather than deleted, and it stays in all other analyses.", bold_lead=None)
para(f"Influence: without {oid} (n = {o['n_wo']}) the mean change is {o['mean_wo']:.1f} L/min instead of {o['mean']:.1f} "
     f"(down by {o['mean']-o['mean_wo']:.1f}), and the SD falls from {o['sd']:.1f} to {o['sd_wo']:.1f}, a drop of about "
     f"{100*(1-o['sd_wo']/o['sd']):.0f}%. One participant therefore moves the mean modestly but accounts for nearly half of the "
     "spread. The conclusion that Bronchavel raises PEF by roughly 30 L/min within a period does not depend on this person.")

doc.add_heading("Q4.6 Rescue-inhaler use: difference per participant", 2)
sR = R["sR"]
table(X["t46"], "Table 6. Difference in rescue puffs/day (Bronchavel - Placebo); negative = less rescue use on Bronchavel.",
      [1.2, 2, 2, 2, 3.5, 2, 2])
para(f"Computed for the within-participant set where both periods have a rescue value, so n = {sR['n']} (A302-14 and A302-15 "
     "each have one missing rescue value). Rescue use was lower on Bronchavel in 14 of 19 participants, higher in 3, and "
     f"identical in 2. The mean difference is {sR['mean']:.2f} puffs/day (SD {sR['sd']:.2f}). For reference, if A302-11 is also "
     f"included (their rescue values exist for both periods; only PEF_post is missing), n = {R['q46_alt']['n']} and the mean is "
     f"{R['q46_alt']['mean']:.2f}, so the choice makes little difference.")

# ================================================================== Q5
doc.add_heading("Q5. Period effect, carryover and interpretation", 1)
doc.add_heading("Q5.1 Period 2 minus Period 1 PEF_post, by sequence", 2)
table(X["t51"], "Table 7. Period 2 PEF_post - Period 1 PEF_post (L/min), within-participant set.", [2.5, 1.2, 2.2, 2.2, 2.2, 2.2, 2.2])
para(f"In sequence AB (Bronchavel then placebo) the mean change is {q52['mAB']:.1f} L/min; in BA (placebo then Bronchavel) it is "
     f"+{q52['mBA']:.1f} L/min. n is 11 and 10 because A302-07, A302-11 and A302-16 are excluded.")

doc.add_heading("Q5.2 Treatment and period effect", 2)
para(f"(a) Treatment effect = (mean BA - mean AB) / 2 = ({q52['mBA']:.1f} - ({q52['mAB']:.1f})) / 2 = {q52['treat']:.1f} L/min.")
para(f"(b) Period effect = (mean AB + mean BA) / 2 = ({q52['mAB']:.1f} + {q52['mBA']:.1f}) / 2 = {q52['period']:.1f} L/min.")
para("Why this works: for AB, the Period 2 minus Period 1 difference equals (placebo effect - Bronchavel effect) + period effect, "
     "i.e. minus the treatment effect plus the period effect. For BA, it equals (Bronchavel - placebo) + period effect, i.e. "
     "plus the treatment effect plus the period effect. Subtracting the two means and halving cancels the period effect and leaves "
     "the treatment effect. Adding the two means and halving cancels the treatment effect and leaves the period effect. "
     f"Meaning: Bronchavel raises PEF by about {q52['treat']:.1f} L/min once any order effect is balanced out, and, independent of "
     f"treatment, PEF in Period 2 is about {q52['period']:.1f} L/min higher than in Period 1. This estimate is close to the plain mean D "
     f"of {sD['mean']:.1f}. The two differ slightly because the sequences have unequal n (11 vs 10).")

doc.add_heading("Q5.3 Mean D by sequence", 2)
table(X["t53"], "Table 8. D (Bronchavel - Placebo PEF_post) by sequence.", [2.5, 1.2, 2.2, 2.2, 2.2, 2.2, 2.2])
para(f"Mean D is {R['q53']['AB']:.1f} L/min in AB and {R['q53']['BA']:.1f} in BA. In AB, Bronchavel is in Period 1 and placebo in "
     "Period 2, so a period effect that lifts Period 2 raises the placebo value and shrinks D (D = treatment - period effect). "
     "In BA, Bronchavel is in the later period, so the same period effect inflates D (D = treatment + period effect). The "
     f"gap between the sequences, {R['q53']['BA']-R['q53']['AB']:.1f} L/min, is twice the period effect estimated in Q5.2 "
     "(2 x 15.4 = 30.8). This also explains why all three participants better on placebo are in AB. A caution: the groups are small and "
     "the SD within each sequence is 26 to 32 L/min, so the period effect is estimated imprecisely.")

doc.add_heading("Q5.4 Carryover check using PEF_pre", 2)
table(X["t54"], "Table 9. PEF_pre in Period 1 and Period 2 by sequence (participants with both values).", [2.2, 1.2, 3, 3, 3.6, 2])
para("If Bronchavel carried over into Period 2, sequence AB (who took Bronchavel first) should start Period 2 with a higher "
     "PEF_pre than they started Period 1, and higher than BA's gain, because their lungs would still be partly improved. BA took "
     "placebo first and should show no such lift. The data do not show this: AB's Period 2 PEF_pre is 0.4 L/min above its Period 1 "
     "value, and BA's is 2.2 L/min above, both near zero. The visible gap between sequences in Period 2 PEF_pre (339.2 vs 374.9) "
     "was already present in Period 1 (338.8 vs 372.7), so it reflects who was randomized to each sequence and not carryover. "
     "A302-20 is not included in the Period 2 PEF_pre comparison, because their Period 2 PEF_pre is missing. This suggests there "
     "is no obvious carryover after the 14-day washout, though a PEF_pre comparison alone cannot rule out a small one.")

doc.add_heading("Q5.5 Participant excluded for a short washout: A302-16", 2)
a = R["q55"].copy()
a["Period_start"] = pd.to_datetime(a["Period_start"]).dt.strftime("%Y-%m-%d")
a["Period_end"] = pd.to_datetime(a["Period_end"]).dt.strftime("%Y-%m-%d")
a = a[["Period", "Treatment", "Period_start", "Period_end", "PEF_pre", "PEF_post", "PEF_change", "Rescue_puffs_day", "AdverseEvent"]]
a.columns = ["Period", "Treatment", "Start", "End", "PEF_pre", "PEF_post", "Change", "Rescue", "AE"]
table(a, "Table 10. A302-16 (sequence AB, washout 4 days).", [1.4, 2.4, 2.4, 2.4, 1.6, 1.7, 1.6, 1.6, 1.2], size=8.5)
para("A302-16 had a washout of only 4 days (Period 1 ended on 2026-03-12 and Period 2 began on 2026-03-16), against a protocol "
     "minimum of 10 and a planned 14. With so little time, Bronchavel may still have been acting in Period 2, so carryover cannot be "
     "ruled out and rule 6 excludes this person from within-participant summaries. Their two periods look unremarkable: PEF_post "
     "was 352.0 on Bronchavel and 315.0 on placebo (D = 37.0 L/min, almost the same as the group mean of 37.4), rescue use "
     "was 2.2 vs 4.0 puffs/day, and neither period had an adverse event. Their Period 2 PEF_pre (310.0) was no higher than "
     "Period 1 (317.0), so there is no sign of carryover in this record. Keeping them in would change the mean D from "
     f"{sD['mean']:.1f} (n = 21) to {R['D_with16'][1]:.1f} (n = {R['D_with16'][0]}), which is effectively no change. Their records "
     "do remain in the per-period summaries.")

doc.add_heading("Q5.6 Summary for the study team", 2)
summary = (
    "Among 21 participants with both treatments and an adequate washout, end-of-period morning PEF was higher on Bronchavel than "
    "on placebo by a mean of 37.4 L/min (SD 32.6, median 40.0). Eighteen participants did better on Bronchavel, 14 by at least the "
    "20 L/min threshold, and 3 did better on placebo, so the effect is large on average but not uniform. Rescue use was lower on "
    "Bronchavel (mean difference -0.8 puffs/day in 19 participants). Adverse events occurred in 7 of 24 Bronchavel periods and 2 "
    "of 24 placebo periods; the counts are too small to interpret. PEF was about 15 L/min higher in Period 2 regardless of "
    "treatment, so a period effect appears present; allowing for it, the treatment estimate is 38.1 L/min. Period 2 baseline PEF "
    "matched Period 1 in both sequences, giving no sign of carryover. One extreme responder (A302-21) was genuine and kept; "
    "removing them lowers the mean within-period gain from 34.6 to 30.7. Cleaning corrected mislabelled and swapped records and "
    "left three participants out of paired analyses (two missing outcomes, one 4-day washout); including the short-washout "
    "participant would not change the result. This is a descriptive analysis of 24 simulated participants. Without formal "
    "inference we cannot say whether the differences, or the period and carryover effects, exceed chance, nor give confidence intervals."
)
wc = len(summary.split())
para(summary)
para(f"(Word count: {wc}.)", italic=True)
doc.save("Person2_Report_Q3_Q4_Q5.docx")
print("saved; summary words:", wc)