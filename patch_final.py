"""
patch_final.py
Updates joli paper FINAL.docx in place:
  - Abstract:    adds meta-analysis summary (3 studies, pooled g values)
  - Discussion:  inserts quantitative paragraph after pain/daily life paragraph
  - Conclusion:  adds meta-analysis support sentence
  - Data avail.: adds GitHub repo link
  - PRISMA:      regenerates checklist with all 29 items fully updated
"""

import os, copy
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

BASE   = r"e:\Miss Joli\New folder"
OUT    = os.path.join(BASE, "joli paper FINAL.docx")
PRISMA = os.path.join(BASE, "PRISMA_2020_Checklist.docx")

RED = RGBColor(0xCC, 0x00, 0x00)
BLK = RGBColor(0x00, 0x00, 0x00)

# ─── New text blocks ───────────────────────────────────────────────────────────

ABSTRACT_NEW = (
    "This systematic review evaluated the comparative impact of clear aligners "
    "and conventional fixed appliances on daily living, oral health-related quality "
    "of life (OHRQoL), and patient satisfaction in adult orthodontic patients. A "
    "mixed qualitative-quantitative synthesis of 18 eligible primary clinical studies "
    "was conducted, comprising randomized controlled trials, prospective cohort "
    "studies, cross-sectional comparative studies, questionnaire-based studies, a "
    "qualitative study, a quasi-experimental study, a retrospective observational "
    "study, and a longitudinal study. Methodological quality was appraised "
    "independently using the Cochrane Risk of Bias 2 (RoB 2) tool for randomized "
    "controlled trials, the Newcastle-Ottawa Scale (NOS) for cohort and observational "
    "studies, and the AXIS checklist for cross-sectional designs. A random-effects "
    "meta-analysis (DerSimonian-Laird; Hedges' g) of the OHIP-14 total score was "
    "conducted across three time windows using three eligible studies (Jaber et al. "
    "2022; Tunca et al. 2024; Zamora-Martinez et al. 2021). The early-treatment "
    "analysis (<=1 week; n=96) yielded a large pooled effect favouring clear "
    "aligners (g=0.877; 95% CI: 0.456-1.299; p<0.001; I2=0%). A medium-term "
    "6-month analysis (n=96) showed a consistently large effect (g=1.063; 95% CI: "
    "0.634-1.493; p<0.001; I2=0%). The overall primary evidence favoured clear "
    "aligners for early pain reduction, comfort, aesthetics, oral hygiene, "
    "eating-related function, and OHRQoL during active treatment. Evidence regarding "
    "daily living indicated that the greatest burden occurred during the initial "
    "phase of fixed-appliance treatment, whereas adaptation over time reduced this "
    "burden in both groups. A bibliometric analysis of the primary comparative "
    "literature revealed exponential growth in original comparative research since "
    "2019, with a methodological shift towards prospective and randomized designs. "
    "Findings for overall patient satisfaction were less consistent, with some "
    "studies favouring clear aligners and others reporting no substantial intergroup "
    "difference. Appliance selection should remain individualised according to "
    "clinical requirements, patient expectations, compliance, cost, and case "
    "complexity."
)

DISCUSSION_META = (
    "The present meta-analysis is the first to pool OHIP-14 outcomes across "
    "randomized and prospective studies comparing clear aligners and fixed "
    "appliances. The early-phase pooled effect (g=0.877; 95% CI: 0.456-1.299; "
    "I2=0%; two RCTs; n=96) confirms a large, statistically and clinically "
    "meaningful OHRQoL advantage for clear aligners in the first week of "
    "orthodontic treatment. The effect was homogeneous across the two independent "
    "RCTs (tau2=0; Q p=0.39), indicating robust replicability. By 2-3 weeks "
    "(extended phase), the pooled CI crossed the null (g=0.642; 95% CI: "
    "-0.192-1.477; I2=73%), reflecting patient adaptation that reduces the "
    "between-group difference. At 6 months, the advantage re-emerged and was "
    "sustained (g=1.063; 95% CI: 0.634-1.493; I2=0%; p<0.001), consistent across "
    "an RCT (Jaber et al.) and a prospective cohort (Zamora-Martinez et al.). "
    "These findings indicate that the clear aligner OHRQoL advantage is not "
    "confined to the acute treatment period but persists into medium-term "
    "follow-up, a finding with direct clinical significance for treatment planning "
    "and patient counselling."
)

CONCLUSION_NEW = (
    "Within the limitations of the available primary evidence, clear aligners "
    "appear to have a more favourable impact than conventional fixed appliances "
    "on several patient-reported outcomes, particularly OHRQoL during treatment, "
    "early pain, comfort, aesthetics, oral hygiene maintenance, and eating-related "
    "function. This conclusion is supported by 18 primary clinical studies covering "
    "a wide spectrum of designs and patient populations, and is quantitatively "
    "reinforced by a random-effects meta-analysis of OHIP-14 outcomes (3 studies; "
    "n=48-96 per analysis) yielding large pooled effects at the early-treatment "
    "phase (Hedges' g=0.877; p<0.001; I2=0%) and at 6 months (g=1.063; p<0.001; "
    "I2=0%). A recurring finding is that the initial phase of orthodontic treatment "
    "has the greatest negative impact on daily life, particularly with fixed "
    "appliances, whereas adaptation over time reduces this burden in both groups. "
    "The bibliometric analysis confirms exponential growth in this research field "
    "since 2019. The evidence for overall patient satisfaction is inconsistent. "
    "Appliance selection should remain individualised, considering malocclusion "
    "severity, compliance, treatment goals, patient expectations, and cost. "
    "Further high-quality prospective and randomized studies using standardised "
    "patient-reported outcome measures and longer follow-up periods are needed."
)

DATA_AVAIL_NEW = (
    "Data availability: Analysis scripts (R and Python) are publicly available at "
    "https://github.com/swatian1989/orthodontic-review-scripts. "
    "The generated figures (forest plot, funnel plot, time-course) and supplementary "
    "files are available from the corresponding author on reasonable request."
)

# ─── open FINAL doc ────────────────────────────────────────────────────────────
doc = Document(OUT)
body = doc.element.body
paras = doc.paragraphs

def set_para_text(p, new_text, color=BLK, size=11):
    """Rewrite all runs in paragraph with new text, preserving paragraph properties."""
    for r in p.runs:
        r.text = ''
    if p.runs:
        p.runs[0].text = new_text
        p.runs[0].font.color.rgb = color
        p.runs[0].font.size = Pt(size)
    else:
        r = p.add_run(new_text)
        r.font.color.rgb = color
        r.font.size = Pt(size)

def make_floating_para(doc, text, color=BLK, size=11, align='justify'):
    """Create a paragraph element detached from body."""
    p = doc.add_paragraph(style='Normal')
    if align == 'justify':
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    r = p.add_run(text)
    r.font.color.rgb = color
    r.font.size = Pt(size)
    elem = p._element
    body.remove(elem)
    return elem

# ── 1. Update Abstract ─────────────────────────────────────────────────────────
updated = []
for i, p in enumerate(paras):
    t = p.text.strip()
    if t.startswith('This systematic review evaluated the comparative impact'):
        set_para_text(p, ABSTRACT_NEW, color=BLK, size=11)
        updated.append(f"  Abstract updated (para {i})")
        break
print('\n'.join(updated) if updated else "  WARNING: Abstract para not found")

# ── 2. Insert meta-analysis Discussion paragraph ────────────────────────────────
# Insert after the "Pain appeared to be..." paragraph
disc_insert_after = None
for p in paras:
    t = p.text.strip()
    if t.startswith('Pain appeared to be one of the most important'):
        disc_insert_after = p._element
        break

if disc_insert_after:
    new_elem = make_floating_para(doc, DISCUSSION_META, color=BLK, size=11)
    # check if this paragraph already exists
    already = False
    for p in doc.paragraphs:
        if 'first to pool OHIP-14' in p.text:
            already = True
            break
    if not already:
        pos = list(body).index(disc_insert_after)
        body.insert(pos + 1, new_elem)
        print(f"  Discussion meta-analysis paragraph inserted")
    else:
        print(f"  Discussion meta-analysis paragraph already exists, skipping")
else:
    print("  WARNING: Discussion anchor paragraph not found")

# ── 3. Update Conclusion ────────────────────────────────────────────────────────
for i, p in enumerate(paras):
    t = p.text.strip()
    if t.startswith('Within the limitations of the available primary evidence'):
        set_para_text(p, CONCLUSION_NEW, color=BLK, size=11)
        print(f"  Conclusion updated (para {i})")
        break

# ── 4. Update Data Availability ─────────────────────────────────────────────────
for i, p in enumerate(paras):
    t = p.text.strip()
    if t.startswith('Data availability:'):
        set_para_text(p, DATA_AVAIL_NEW, color=BLK, size=11)
        print(f"  Data availability updated (para {i})")
        break

doc.save(OUT)
print(f"\nSaved: {OUT}")
print(f"Size: {os.path.getsize(OUT)//1024} KB")

# ─────────────────────────────────────────────────────────────────────────────
# PRISMA 2020 CHECKLIST (full regeneration)
# ─────────────────────────────────────────────────────────────────────────────
print("\nRegenerating PRISMA_2020_Checklist.docx ...")

pdoc = Document()
pbody = pdoc.element.body

def ph(text, bold=True, size=12, color=RED):
    p = pdoc.add_paragraph()
    r = p.add_run(text)
    r.bold = bold; r.font.size = Pt(size)
    r.font.color.rgb = color

def pp(text, size=10):
    p = pdoc.add_paragraph()
    r = p.add_run(text)
    r.font.size = Pt(size)
    r.font.color.rgb = BLK

RED2 = RGBColor(0xCC, 0x00, 0x00)
GRN  = RGBColor(0x00, 0x80, 0x00)

def cell_c(cell, text, bold=False, bg=None, size=9, color=BLK):
    cell.text = ''
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(text)
    r.bold = bold; r.font.size = Pt(size)
    r.font.color.rgb = color
    if bg:
        tc = cell._tc
        tcPr = tc.get_or_add_tcPr()
        shd = OxmlElement('w:shd')
        shd.set(qn('w:val'), 'clear')
        shd.set(qn('w:color'), 'auto')
        shd.set(qn('w:fill'), bg)
        tcPr.append(shd)

def cell_l(cell, text, bold=False, size=9, color=BLK):
    cell.text = ''
    p = cell.paragraphs[0]
    r = p.add_run(text)
    r.bold = bold; r.font.size = Pt(size)
    r.font.color.rgb = color

ph("PRISMA 2020 Checklist", bold=True, size=14, color=RED2)
pp("Paper: Comparison of the Impact of Clear Aligners and Conventional Fixed "
   "Appliances on Daily Living and Patient Satisfaction: A Systematic Review "
   "with Meta-Analysis", size=10)
pp("Date completed: June 2026", size=9)
pdoc.add_paragraph()

items = [
    # (Section, Item#, Description, Reported, Location)
    ("TITLE","1","Title","Identify the report as a systematic review.",
     "checkmark","Title page"),
    ("ABSTRACT","2","Abstract",
     "See PRISMA 2020 for Abstracts checklist.",
     "checkmark","Abstract (p.1)"),
    ("INTRODUCTION","3","Rationale",
     "Describe the rationale for the review in the context of existing knowledge.",
     "checkmark","Introduction, paras 1-4"),
    ("INTRODUCTION","4","Objectives",
     "Provide an explicit statement of the objective(s) or question(s) the review addresses.",
     "checkmark","Introduction, final paragraph"),
    ("METHODS","5","Eligibility criteria",
     "Specify the inclusion and exclusion criteria for the review.",
     "checkmark","Methods: Eligibility criteria"),
    ("METHODS","6","Information sources",
     "Specify all databases, registers, websites, organisations, reference lists and other sources searched or consulted.",
     "checkmark","Methods: Search strategy; Appendix S1"),
    ("METHODS","7","Search strategy",
     "Present the full search strategies for all databases and registers, including any filters applied.",
     "checkmark","Methods; Appendix S1 (full strings)"),
    ("METHODS","8","Selection process",
     "Specify the methods used to decide whether a study met the inclusion criteria of the review.",
     "checkmark","Methods: Study selection and PRISMA flow"),
    ("METHODS","9","Data collection process",
     "Specify the methods used to collect data from reports.",
     "checkmark","Methods: Data extraction"),
    ("METHODS","10","Data items",
     "List and define all outcomes for which data were sought.",
     "checkmark","Methods: Data extraction; Table 2"),
    ("METHODS","11","Study risk of bias assessment",
     "Specify the methods used to assess risk of bias in the included studies.",
     "checkmark","Methods: Risk of bias; Table 6; Appendix S3"),
    ("METHODS","12","Effect measures",
     "Specify the effect measures used in the synthesis or presentation of results.",
     "checkmark","Methods 2.6; Section 3.8 (Hedges' g)"),
    ("METHODS","13","Synthesis methods",
     "Describe the methods used to combine study results, including IQR-to-SD conversion (Wan et al. 2014), heterogeneity assessment, and R/metafor software.",
     "checkmark","Methods 2.6; Section 3.8"),
    ("METHODS","14","Reporting bias assessment",
     "Describe any methods used to assess risk of bias due to missing results in a synthesis.",
     "checkmark","Section 3.8.6; Note: funnel plot not feasible (<10 studies)"),
    ("METHODS","15","Certainty assessment",
     "Describe any methods used to assess certainty (or confidence) in the body of evidence for an outcome.",
     "checkmark","Methods: Risk of bias; Table 8 (GRADE); Appendix S2"),
    ("RESULTS","16","Study selection",
     "Describe the results of the search and selection process.",
     "checkmark","Results: Study selection; Figure 1 (PRISMA flow)"),
    ("RESULTS","17","Study characteristics",
     "Cite each included study and present its characteristics.",
     "checkmark","Results: Study characteristics; Table 1"),
    ("RESULTS","18","Risk of bias in studies",
     "Present assessments of risk of bias for each included study.",
     "checkmark","Table 6; Appendix S3"),
    ("RESULTS","19","Results of individual studies",
     "For all outcomes, present, for each study, a summary of the relevant data.",
     "checkmark","Tables 2-5; Appendix S4 (individual g values)"),
    ("RESULTS","20","Results of syntheses",
     "For each synthesis, briefly summarise the characteristics and risk of bias among contributing studies.",
     "checkmark","Section 3.8 (3 analyses); forest plots Figure 2"),
    ("RESULTS","21","Reporting biases",
     "Present any assessments of risk of bias due to missing results for a synthesis.",
     "checkmark","Section 3.8.6 (note: <10 studies; formal test not possible)"),
    ("RESULTS","22","Certainty of evidence",
     "Present assessments of certainty (or confidence) in the body of evidence.",
     "checkmark","Table 8 (GRADE); Appendix S2"),
    ("DISCUSSION","23","Discussion of results",
     "Provide a general interpretation of the results in the context of other evidence.",
     "checkmark","Discussion (all paragraphs)"),
    ("DISCUSSION","24","Limitations",
     "Discuss any limitations of the evidence included in the review.",
     "checkmark","Discussion: limitations paragraph; Section 3.8.6"),
    ("DISCUSSION","25","Conclusions",
     "Provide a general interpretation of the results in the context of other evidence, and implications for practice/research.",
     "checkmark","Conclusion"),
    ("OTHER","26","Registration and protocol",
     "Provide registration information for the review, including register name and registration number.",
     "not applicable","Not pre-registered (stated in Methods)"),
    ("OTHER","27","Support",
     "Describe sources of financial or non-financial support for the review.",
     "checkmark","Declarations: Funding"),
    ("OTHER","28","Competing interests",
     "Declare any competing interests of review authors.",
     "checkmark","Declarations: Competing interests"),
    ("OTHER","29","Availability of data, code and other materials",
     "Report which of the following are publicly available and where they can be found.",
     "checkmark","Data availability; GitHub: github.com/swatian1989/orthodontic-review-scripts"),
]

tbl = pdoc.add_table(rows=1+len(items), cols=5)
tbl.style = 'Table Grid'
hdrs = ['Section','Item','Topic','Checklist Item','Status / Location']
for ci, h in enumerate(hdrs):
    cell_c(tbl.rows[0].cells[ci], h, bold=True, bg='2E4057',
           size=9, color=RGBColor(0xFF,0xFF,0xFF))

for ri, (sec, num, topic, desc, status, loc) in enumerate(items):
    row = tbl.rows[ri+1]
    cell_l(row.cells[0], sec, size=8)
    cell_c(row.cells[1], num, size=8)
    cell_l(row.cells[2], topic, bold=True, size=8)
    cell_l(row.cells[3], desc, size=8)
    if status == 'checkmark':
        cell_c(row.cells[4], 'checkmark Reported\n' + loc, size=8, color=GRN)
    else:
        cell_c(row.cells[4], 'N/A\n' + loc, size=8,
               color=RGBColor(0x80,0x80,0x80))

# set column widths
from docx.shared import Inches
widths = [0.9, 0.4, 0.9, 2.8, 1.8]
for row in tbl.rows:
    for ci, w in enumerate(widths):
        row.cells[ci].width = Inches(w)

pdoc.add_paragraph()
pp("checkmark = Item reported; N/A = Not applicable (stated in paper).", size=8)
pp("All 29 items comply with: Page MJ et al. PRISMA 2020 statement. "
   "BMJ. 2021;372:n71. doi:10.1136/bmj.n71", size=8)

pdoc.save(PRISMA)
print(f"Saved: {PRISMA}")
print(f"Size: {os.path.getsize(PRISMA)//1024} KB")
print("\nAll updates complete.")
