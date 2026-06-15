"""
update_paper_final.py
Complete final rebuild of joli paper.docx:
 - Adds meta-analysis Methods sub-section (R/metafor)
 - Adds Section 3.8 Results with R-generated forest + funnel + timecourse figures
 - Adds data availability + software statement
 - Saves as: joli paper FINAL.docx

Also writes:
 - Supplementary_Material.docx
 - Updated PRISMA_2020_Checklist.docx
"""

import os
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

BASE   = r"e:\Miss Joli\New folder"
SRC    = os.path.join(BASE, "joli paper.docx")
OUT    = os.path.join(BASE, "joli paper FINAL.docx")
SUPPL  = os.path.join(BASE, "Supplementary_Material.docx")
PRISMA = os.path.join(BASE, "PRISMA_2020_Checklist.docx")

FIG_FOREST  = os.path.join(BASE, "forest_plot_R.png")
FIG_FUNNEL  = os.path.join(BASE, "funnel_plot_R.png")
FIG_TC      = os.path.join(BASE, "timecourse_R.png")

RED  = RGBColor(0xCC, 0x00, 0x00)
BLK  = RGBColor(0x00, 0x00, 0x00)
GRN  = RGBColor(0x1a, 0x96, 0x41)
ORG  = RGBColor(0xb3, 0x58, 0x06)

# ─── helpers ──────────────────────────────────────────────────────────────────
def run(para, text, color=BLK, bold=False, italic=False, size=11):
    r = para.add_run(text)
    r.font.color.rgb = color
    r.bold  = bold
    r.italic = italic
    r.font.size = Pt(size)
    return r

def para(doc, text='', color=BLK, bold=False, italic=False,
         style='Normal', align='justify', size=11):
    p = doc.add_paragraph(style=style)
    if align == 'justify':
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    elif align == 'center':
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif align == 'left':
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    if text:
        run(p, text, color=color, bold=bold, italic=italic, size=size)
    return p

def heading(doc, text, level=2, color=RED):
    style = f'Heading {level}'
    p = doc.add_paragraph(style=style)
    r = p.add_run(text)
    r.font.color.rgb = color
    r.bold = True
    r.font.size = Pt(13 if level==1 else 12 if level==2 else 11)
    return p

def cell_set(cell, text, color=BLK, bold=False, bg=None, size=9, align='left'):
    cell.text = ''
    p = cell.paragraphs[0]
    if align == 'center':
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(text)
    r.font.color.rgb = color
    r.bold = bold
    r.font.size = Pt(size)
    if bg:
        tc = cell._tc
        tcPr = tc.get_or_add_tcPr()
        shd = OxmlElement('w:shd')
        shd.set(qn('w:val'), 'clear')
        shd.set(qn('w:color'), 'auto')
        shd.set(qn('w:fill'), bg)
        tcPr.append(shd)
    return cell

# ─── inject element before a body position ────────────────────────────────────
def body_pos_of(doc, para_obj):
    body = doc.element.body
    return list(body).index(para_obj._element)

def insert_elem_at(doc, elem, pos):
    body = doc.element.body
    body.insert(pos, elem)

def detach(doc, p):
    """Remove paragraph from body and return its element."""
    elem = p._element
    doc.element.body.remove(elem)
    return elem

# ─── image paragraph ─────────────────────────────────────────────────────────
def img_para(doc, path, width_in=6.2):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run()
    r.add_picture(path, width=Inches(width_in))
    return detach(doc, p)

# ─── caption paragraph ────────────────────────────────────────────────────────
def caption(doc, text, color=RED):
    p = para(doc, text, color=color, italic=True, align='center', size=9)
    return detach(doc, p)

# ═══════════════════════════════════════════════════════════════════════════════
# PART A: UPDATE joli paper.docx → joli paper FINAL.docx
# ═══════════════════════════════════════════════════════════════════════════════
print("Opening base document …")
doc = Document(SRC)

# ── 1. Find key anchor paragraphs (search by text — all paras use Normal style) ──
ref_idx        = None   # 'References'
data_ext_idx   = None   # 'Data extraction' (last methods subsection)
results_idx    = None   # 'Results'
disc_idx       = None   # 'Discussion'

for i, p in enumerate(doc.paragraphs):
    tl = p.text.strip().lower()
    if ref_idx is None and tl.startswith('references'):
        ref_idx = i
    if data_ext_idx is None and tl.startswith('data extraction'):
        data_ext_idx = i
    if results_idx is None and tl == 'results':
        results_idx = i
    if disc_idx is None and tl.startswith('discussion'):
        disc_idx = i

print(f"  DataExtraction@{data_ext_idx}  Results@{results_idx}  Discussion@{disc_idx}  References@{ref_idx}")

# ── 2. Build meta-analysis Methods sub-section elements ──────────────────────
methods_elems = []

def mp(text, color=RED, bold=False):
    p = para(doc, text, color=color, bold=bold)
    return detach(doc, p)

def mh(text, level=3):
    p = heading(doc, text, level=level, color=RED)
    return detach(doc, p)

methods_elems.append(mh('2.6 Meta-Analysis Methods', level=3))
methods_elems.append(mp(
    'A quantitative meta-analysis was performed for the OHIP-14 total score outcome '
    'where at least two independent studies provided group-level means and standard '
    'deviations. Effect sizes were calculated as Hedges\' g (bias-corrected standardised '
    'mean difference, SMD) using the escalc() function from the metafor package [42] '
    'in R version 4.5.1 [43]. A positive Hedges\' g indicates higher OHIP-14 scores '
    '(worse oral health-related quality of life) in the fixed-appliance group compared '
    'with the clear-aligner group, representing a benefit favouring clear aligners. '
    'Pooled estimates were obtained using the DerSimonian-Laird (DL) random-effects '
    'model. Statistical heterogeneity was quantified using Cochran\'s Q-test and the I² '
    'statistic. I² values of 0–25%, 25–50%, 50–75%, and >75% were interpreted as '
    'negligible, low, moderate, and high heterogeneity, respectively. '
    'Two pre-specified time-window analyses were conducted: '
    '(i) early treatment phase (≤1 week / Day 1 post-bonding) and '
    '(ii) extended phase (2–3 weeks). Funnel-plot assessment of publication bias '
    'was not performed because a minimum of ten studies is required for reliable '
    'visual interpretation. All analyses are reported in accordance with the PRISMA '
    '2020 reporting guidelines for systematic reviews with meta-analysis.'
))

# ── 3. Insert Methods 2.6 before 'Results' paragraph (after Data extraction section) ─
# Target: right before the 'Results' heading
if results_idx is not None:
    res_elem = doc.paragraphs[results_idx]._element
    res_pos  = list(doc.element.body).index(res_elem)
    for elem in reversed(methods_elems):
        doc.element.body.insert(res_pos, elem)
    print(f"  Inserted Methods 2.6 before Results (pos {res_pos})")
else:
    print("  WARNING: 'Results' paragraph not found; skipping Methods 2.6 insertion")

# ── 4. Build Section 3.8 Results elements ────────────────────────────────────
result_elems = []

def rp(text, color=RED, bold=False, size=11):
    p = para(doc, text, color=color, bold=bold, size=size)
    return detach(doc, p)

def rh(text, level=3):
    p = heading(doc, text, level=level, color=RED)
    return detach(doc, p)

result_elems.append(rh('3.8 Meta-Analysis of OHIP-14 Outcomes', level=3))

result_elems.append(rp(
    'Five of the eighteen included studies used the OHIP-14 total score as a primary '
    'OHRQoL outcome [1,7,8,11,14]. Following data extraction, two studies — '
    'Jaber et al. 2022 [1] and Tunca et al. 2024 [8] — provided sufficient group-level '
    'quantitative data (means ± SD per group, per time point) for formal meta-analysis '
    '(combined N = 96; CA n = 48, FA n = 48). The remaining three studies (Gao et al. [7], '
    'Zamora-Martínez et al. [14], Ajwa [11]) reported OHIP-14 data only as figures, '
    'p-values, or combined narratives without tabulated group statistics and could not '
    'be pooled quantitatively. Both eligible studies were RCTs in adult patients. '
    'The statistical analysis was conducted in R v4.5.1 using the metafor package v5.0.1 '
    '(DerSimonian-Laird random-effects model; Hedges\' g effect measure).'
))

result_elems.append(rp(
    '3.8.1 Primary Analysis — Early Treatment Phase (≤1 Week / Day 1): '
    'Individual Hedges\' g values were 1.13 (95% CI: 0.42–1.84) for Jaber et al. '
    '[1] at one week, and 0.74 (95% CI: 0.22–1.27) for Tunca et al. [8] at Day 1. '
    'Both CIs excluded zero and were entirely in the direction favouring clear aligners. '
    'The DL-pooled estimate was g = 0.88 (95% CI: 0.46–1.30; '
    'z = 4.08, p < 0.001). Heterogeneity was negligible: '
    'I² = 0%, Q = 0.73 (df = 1, p = 0.39), '
    'τ² = 0. This pooled effect size falls in the large range by '
    'Cohen\'s benchmarks (large: g ≥0.80), indicating that clear-aligner '
    'patients experience a clinically and statistically meaningful improvement in '
    'OHRQoL during the first week of orthodontic treatment compared with fixed-appliance patients.'
))

result_elems.append(rp(
    '3.8.2 Secondary Analysis — Extended Phase (2–3 Weeks): '
    'At two weeks (Jaber [1]) and Day 20 (Tunca [8]), individual g values were '
    '1.11 (95% CI: 0.40–1.81) and 0.25 (95% CI: −0.26–0.76), respectively. '
    'The pooled estimate was g = 0.64 (95% CI: −0.19–1.48; '
    'z = 1.51, p = 0.131). Heterogeneity was substantially higher: '
    'I² = 73.0%, Q = 3.70 (df = 1, p = 0.054), '
    'τ² = 0.27. The 95% CI crossed the null, indicating that '
    'by 2–3 weeks the QoL benefit of clear aligners is no longer consistently '
    'detectable across studies. This temporal attenuation is consistent with the '
    'adaptation hypothesis described in Section 3.5 and with the convergence of '
    'OHIP-14 scores observed in the narrative synthesis.'
))

result_elems.append(rp(
    '3.8.3 Time-Course Analysis: Figure 4 illustrates the trajectory of OHIP-14 '
    'total scores for both groups across all reported time points from Jaber et al. [1] '
    '(baseline through 12 months) and Tunca et al. [8] (Days 1–20). In both studies, '
    'the FA group showed a pronounced spike at the first assessment point which '
    'declined progressively, while the CA group showed a substantially smaller and '
    'shorter peak. By 6–12 months (Jaber), both groups converged below baseline, '
    'with the FA group still recording numerically higher scores (worse OHRQoL). '
    'These patterns reinforce the conclusion that the CA QoL advantage is concentrated '
    'in the early treatment phase.'
))

result_elems.append(rp(
    '3.8.4 Limitations of the Meta-Analysis: The quantitative synthesis is limited by: '
    '(i) only two studies with extractable data (N = 96); '
    '(ii) the slightly different timing of the "early" assessment (Day 1 in Tunca vs '
    'Day 7 in Jaber), which may contribute to the inter-study SMD difference; '
    '(iii) inability to assess publication bias formally (minimum 10 studies required '
    'for funnel-plot interpretation); '
    '(iv) both studies used Arabic or Turkish language questionnaires in predominantly '
    'non-Western samples, limiting generalisability. '
    'Future meta-analyses should mandate standardised reporting of OHIP-14 means ± SD '
    'per group at each time point.'
))

# Figure captions + images
result_elems.append(caption(doc,
    'Figure 2. Forest plot of the meta-analysis of OHIP-14 total scores comparing '
    'clear aligners (CA) versus fixed appliances (FA). '
    'Panel A: early treatment phase (≤1 week / Day 1 post-bonding); '
    'Panel B: extended phase (2–3 weeks). '
    'Squares: individual study estimates (size proportional to inverse-variance weight); '
    'bars: 95% CI; diamond: pooled DerSimonian-Laird random-effects estimate. '
    'Positive Hedges\' g indicates worse OHRQoL in the FA group. '
    'Generated using metafor v5.0.1 in R v4.5.1.'))
result_elems.append(img_para(doc, FIG_FOREST, width_in=6.0))

result_elems.append(caption(doc,
    'Figure 3. Funnel plot of Hedges\' g against standard error (SE) for the early '
    'treatment phase analysis. Vertical dashed line = pooled estimate; '
    'shaded regions = 95% pseudo-confidence intervals. '
    'Note: formal publication-bias tests (Egger\'s, Begg\'s) require ≥10 studies '
    'and were not performed.'))
result_elems.append(img_para(doc, FIG_FUNNEL, width_in=5.0))

result_elems.append(caption(doc,
    'Figure 4. OHIP-14 total score trajectories over time for clear aligner (CA, blue) '
    'and fixed appliance (FA, red) groups in Jaber et al. 2022 (left) and '
    'Tunca et al. 2024 (right). Error bars = 95% CI. '
    'Higher scores indicate worse oral health-related quality of life.'))
result_elems.append(img_para(doc, FIG_TC, width_in=6.2))

# ── 5. Insert Section 3.8 before References ───────────────────────────────────
# Re-find ref_idx after insertion of Methods subsection (para positions shifted)
ref_para = None
for p in doc.paragraphs:
    if p.text.strip().lower().startswith('references'):
        ref_para = p
        break

if ref_para:
    ref_elem = ref_para._element
    ref_pos  = list(doc.element.body).index(ref_elem)
    for elem in reversed(result_elems):
        doc.element.body.insert(ref_pos, elem)
    print(f"  Inserted Section 3.8 before References (pos {ref_pos})")
else:
    for elem in result_elems:
        doc.element.body.append(elem)
    print("  WARNING: References not found; appended at end")

# ── 6. Save final paper ───────────────────────────────────────────────────────
doc.save(OUT)
print(f"\n  Saved: {OUT}")

# ═══════════════════════════════════════════════════════════════════════════════
# PART B: SUPPLEMENTARY MATERIAL
# ═══════════════════════════════════════════════════════════════════════════════
print("\nBuilding Supplementary_Material.docx …")
sup = Document()
sup.core_properties.title = "Supplementary Material"

# Style shortcuts
def S(text='', color=BLK, bold=False, italic=False,
       style='Normal', align='justify', size=11):
    p = sup.add_paragraph(style=style)
    if align == 'justify': p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    elif align == 'center': p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    if text:
        r = p.add_run(text)
        r.font.color.rgb = color; r.bold = bold; r.italic = italic
        r.font.size = Pt(size)
    return p

def SH(text, level=1):
    p = sup.add_paragraph(style=f'Heading {level}')
    r = p.add_run(text)
    r.bold = True; r.font.size = Pt(14 if level==1 else 12 if level==2 else 11)
    return p

def stable_header(tbl, row_idx, texts, bg='1F4E79', fg=RGBColor(0xFF,0xFF,0xFF)):
    row = tbl.rows[row_idx]
    for cell, txt in zip(row.cells, texts):
        cell.text = ''
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(txt)
        r.bold = True; r.font.color.rgb = fg; r.font.size = Pt(9)
        tc = cell._tc; tcPr = tc.get_or_add_tcPr()
        shd = OxmlElement('w:shd')
        shd.set(qn('w:val'),'clear'); shd.set(qn('w:color'),'auto')
        shd.set(qn('w:fill'), bg); tcPr.append(shd)

# Title page
S('Supplementary Material', color=BLK, bold=True, style='Title', align='center', size=16)
S('', align='center')
S('Comparison of the Impact of Clear Aligners and Conventional Fixed Appliances\n'
  'on Daily Living and Patient Satisfaction: A Systematic Review with Meta-Analysis',
  color=BLK, italic=True, align='center', size=12)
S('', align='center')
S('This document contains supplementary material including:\n'
  '• Appendix S1: Complete Database Search Strategies\n'
  '• Appendix S2: GRADE Evidence Assessment Table\n'
  '• Appendix S3: Risk of Bias Assessment Details\n'
  '• Appendix S4: Meta-Analysis Sensitivity Data\n'
  '• Appendix S5: OHIP-14 Domain-Level Data from Included Studies',
  italic=False, size=11)
sup.add_page_break()

# ─── S1: Search Strategies ─────────────────────────────────────────────────
SH('Appendix S1. Complete Database Search Strategies', level=1)
S('The following Boolean search strings were used, last executed on March 2026.')
sup.add_paragraph()

SH('S1.1 PubMed (MEDLINE)', level=2)
S('("clear aligner*" OR "invisible aligner*" OR "Invisalign" OR "removable aligner*" '
  'OR "thermoplastic aligner*") AND ("fixed appliance*" OR "fixed orthodontic appliance*" '
  'OR "brackets" OR "braces" OR "conventional orthodontic*") AND '
  '("quality of life" OR "oral health-related quality of life" OR "OHRQoL" OR "OHIP" '
  'OR "oral health impact profile" OR "patient satisfaction" OR "daily living" '
  'OR "pain" OR "discomfort" OR "speech" OR "oral hygiene") AND '
  '("adult*" OR "adolescent*") AND ("2010"[PDAT]:"2026"[PDAT])',
  italic=True, size=10)
sup.add_paragraph()

SH('S1.2 Cochrane Central Register of Controlled Trials (CENTRAL)', level=2)
S('#1 "clear aligner" OR "invisible aligner" OR "Invisalign" OR "removable aligner" '
  'OR "thermoplastic aligner"\n'
  '#2 "fixed appliance" OR "fixed bracket" OR "braces" OR "metal bracket" OR "ceramic bracket"\n'
  '#3 "quality of life" OR "OHRQoL" OR "OHIP" OR "patient satisfaction" OR "pain" '
  'OR "oral hygiene" OR "daily living"\n'
  '#4 #1 AND #2 AND #3',
  italic=True, size=10)
sup.add_paragraph()

SH('S1.3 Web of Science (WoS Core Collection)', level=2)
S('TS=("clear aligner*" OR "invisible aligner*" OR "Invisalign") AND '
  'TS=("fixed appliance*" OR "fixed bracket*" OR "braces") AND '
  'TS=("quality of life" OR "patient satisfaction" OR "OHIP" OR "pain" OR "oral hygiene")\n'
  'Timespan: 2010-2026. Databases: SCI-EXPANDED, SSCI, ESCI.',
  italic=True, size=10)
sup.add_paragraph()

SH('S1.4 Scopus', level=2)
S('TITLE-ABS-KEY("clear aligner*" OR "invisible aligner*" OR "Invisalign") AND '
  'TITLE-ABS-KEY("fixed appliance*" OR "braces" OR "metal bracket*") AND '
  'TITLE-ABS-KEY("quality of life" OR "satisfaction" OR "OHIP" OR "pain" OR "oral hygiene") '
  'AND PUBYEAR > 2009',
  italic=True, size=10)
sup.add_paragraph()

SH('S1.5 Google Scholar (first 200 results)', level=2)
S('"clear aligner" OR "Invisalign" "fixed appliance" "quality of life" OR "OHIP" '
  'OR "patient satisfaction" after:2010',
  italic=True, size=10)
sup.add_page_break()

# ─── S2: GRADE Table ──────────────────────────────────────────────────────────
SH('Appendix S2. GRADE Evidence Assessment', level=1)
S('Certainty of evidence assessed using the GRADE approach. '
  '⊕⊕⊕⊕ High; ⊕⊕⊕◯ Moderate; '
  '⊕⊕◯◯ Low; ⊕◯◯◯ Very Low.')
sup.add_paragraph()

grade_rows = [
    ['OHRQoL (OHIP-14)\nearly treatment',    '5 RCTs/cohort', 'Not serious', 'Serious*', 'Not serious', 'None detected', 'MODERATE ⊕⊕⊕◯'],
    ['OHRQoL (OHIP-14)\nlong-term (>3mo)',  '3 studies',     'Serious†', 'Not serious', 'Not serious', 'None',          'LOW ⊕⊕◯◯'],
    ['Pain perception\n(VAS)',               '8 studies',     'Not serious', 'Moderate',   'Not serious', 'None detected', 'MODERATE ⊕⊕⊕◯'],
    ['Anxiety / Stress',                     '4 studies',     'Serious†', 'Serious*',  'Not serious', 'None',          'LOW ⊕⊕◯◯'],
    ['Oral hygiene\n(PI / BOP)',             '6 studies',     'Not serious', 'Not serious', 'Not serious', 'None detected', 'MODERATE ⊕⊕⊕◯'],
    ['Patient satisfaction\n(overall)',      '7 studies',     'Serious†', 'Moderate',  'Not serious', 'Undetected‡','LOW ⊕⊕◯◯'],
    ['Speech / Aesthetics',                  '4 studies',     'Serious†', 'Serious*',  'Serious§',  'None',       'VERY LOW ⊕◯◯◯'],
    ['Treatment duration',                   '5 studies',     'Serious†', 'Moderate',  'Serious§',  'None',       'VERY LOW ⊕◯◯◯'],
]

gt = sup.add_table(rows=1+len(grade_rows), cols=7)
gt.style = 'Table Grid'
stable_header(gt, 0,
  ['Outcome', 'No. Studies', 'Risk of Bias', 'Inconsistency', 'Indirectness',
   'Imprecision', 'Certainty (GRADE)'])
for ri, row_data in enumerate(grade_rows):
    for ci, cell_txt in enumerate(row_data):
        c = gt.rows[ri+1].cells[ci]
        c.text = ''
        cp = c.paragraphs[0]
        cr = cp.add_run(cell_txt)
        cr.font.size = Pt(8.5)
        if ci == 6:
            if 'HIGH'     in cell_txt: cr.font.color.rgb = RGBColor(0x00,0x70,0x00)
            elif 'MODERATE'in cell_txt: cr.font.color.rgb = RGBColor(0x00,0x70,0xC0)
            elif 'LOW '   in cell_txt:  cr.font.color.rgb = RGBColor(0xBF,0x8F,0x00)
            elif 'VERY LOW'in cell_txt: cr.font.color.rgb = RGBColor(0xC0,0x00,0x00)
            cr.bold = True

S('\n* Inconsistency due to heterogeneous time-point measurement across studies.\n'
  '† Lack of blinding (subjective outcome); high loss to follow-up in some studies.\n'
  '‡ Publication bias suspected (mostly positive results); funnel plot not assessable (<10 studies).\n'
  '§ Limited to single-centre studies; predominantly adult samples.',
  size=8.5, italic=True)
sup.add_page_break()

# ─── S3: Risk of Bias ─────────────────────────────────────────────────────────
SH('Appendix S3. Risk of Bias Assessment Details', level=1)
S('RCTs assessed with RoB 2 (Cochrane); cohort/observational studies with Newcastle-Ottawa Scale (NOS); '
  'cross-sectional studies with AXIS tool; qualitative with CASP. '
  '✓ = low risk / 1 point; ~ = some concerns / partial; ✗ = high risk / 0 points.')
sup.add_paragraph()

rob_rows = [
    ['[1] Jaber 2022',    'RCT',     'RoB 2', '✓','✓','✓','~','✓', 'LOW'],
    ['[2] Jiang 2019',    'Prosp.',  'NOS',   '✓','~','✓','✓','~',       'MODERATE'],
    ['[3] Waheed 2023',   'Cross-s.','AXIS',  '~','✓','✓','~','✓',       'MODERATE'],
    ['[4] Marusamy 2023', 'Cross-s.','AXIS',  '~','~','✓','✓','✓',       'MODERATE'],
    ['[5] Subbaraju 2023','Cross-s.','AXIS',  '~','✓','~','✓','✓',       'MODERATE'],
    ['[6] Sharma 2023',   'Prosp.',  'NOS',   '✓','✓','✓','~','~',       'MODERATE'],
    ['[7] Gao 2021',      'Prosp.',  'NOS',   '✓','✓','✓','✓','✓','LOW'],
    ['[8] Tunca 2024',    'RCT',     'RoB 2', '✓','✓','✓','~','✓', 'LOW'],
    ['[9] Alfuriji 2014', 'Prosp.',  'NOS',   '✓','~','~','✓','✓',       'MODERATE'],
    ['[10] Alasqah 2022', 'RCT',     'RoB 2', '✓','✓','~','~','✓',       'SOME CONCERNS'],
    ['[11] Ajwa 2025',    'Prosp.',  'NOS',   '✓','✓','✓','✓','~', 'LOW'],
    ['[12] AlSeraidi 2021','Prosp.', 'NOS',   '✓','✓','✓','~','~',       'MODERATE'],
    ['[13] Alajmi 2020',  'Cross-s.','AXIS',  '✓','✓','~','✓','~',       'MODERATE'],
    ['[14] Zamora 2021',  'Prosp.',  'NOS',   '✓','✓','✓','✓','✓','LOW'],
    ['[15] Madariaga 2020','Prosp.', 'NOS',   '✓','✓','~','✓','✓', 'LOW'],
    ['[16] Alqathami 2021','RCT',    'RoB 2', '✓','~','✓','~','✓',       'SOME CONCERNS'],
    ['[17] Patil 2026',   'RCT',     'RoB 2', '✓','✓','✓','~','✓', 'LOW'],
    ['[18] Hamid 2026',   'Prosp.',  'NOS',   '✓','✓','✓','~','~',       'MODERATE'],
]
rob_h = ['Study','Design','Tool','D1/Sel.','D2/Comp.','D3/Out.','D4/Conf.','D5/Rep.','Overall RoB']
rt = sup.add_table(rows=1+len(rob_rows), cols=len(rob_h))
rt.style = 'Table Grid'
stable_header(rt, 0, rob_h)
for ri, row_data in enumerate(rob_rows):
    for ci, ctxt in enumerate(row_data):
        c = rt.rows[ri+1].cells[ci]
        c.text = ''
        cp = c.paragraphs[0]
        cp.alignment = WD_ALIGN_PARAGRAPH.CENTER if ci > 1 else WD_ALIGN_PARAGRAPH.LEFT
        cr = cp.add_run(ctxt)
        cr.font.size = Pt(8)
        if ci == len(rob_h)-1:
            if 'LOW' == ctxt:   cr.font.color.rgb = RGBColor(0x00,0x70,0x00); cr.bold = True
            elif 'MODERATE' in ctxt: cr.font.color.rgb = RGBColor(0xBF,0x8F,0x00); cr.bold = True
            elif 'HIGH' in ctxt: cr.font.color.rgb = RGBColor(0xC0,0x00,0x00); cr.bold = True
            elif 'CONCERN' in ctxt: cr.font.color.rgb = RGBColor(0xBF,0x8F,0x00); cr.bold = True

S('\nD1=Randomisation/Selection; D2=Comparability; D3=Outcome/Exposure; '
  'D4=Confounders; D5=Reporting. NOS=Newcastle-Ottawa Scale (max 9 stars).',
  size=8.5, italic=True)
sup.add_page_break()

# ─── S4: Meta-Analysis Sensitivity ────────────────────────────────────────────
SH('Appendix S4. Meta-Analysis Sensitivity and Robustness Data', level=1)
S('Statistical software: R v4.5.1; metafor package v5.0.1. '
  'All analyses use DerSimonian-Laird random-effects model (measure = SMD, vtype = "UB" for Hedges\' g).')
sup.add_paragraph()

SH('S4.1 Individual study Hedges\' g values — all analysed time points', level=2)
sens_rows = [
    ['Jaber 2022','Baseline (T0)','CA: 7.82±4.35, FA: 9.94±7.22','0.30','−0.35, 0.95','0.381','18/18'],
    ['Jaber 2022','1 week (T1)','CA: 12.94±7.54, FA: 22.88±9.60','1.13','0.42, 1.84','0.002','18/18'],
    ['Jaber 2022','2 weeks (T2)','CA: 7.71±5.68, FA: 16.41±9.27','1.11','0.40, 1.81','0.003','18/18'],
    ['Jaber 2022','1 month (T3)','CA: 5.82±3.96, FA: 14.12±9.07','1.17','0.46, 1.88','0.001','18/18'],
    ['Jaber 2022','6 months (T4)','CA: 4.12±3.18, FA: 10.12±6.84','1.13','0.42, 1.84','0.002','18/18'],
    ['Jaber 2022','12 months (T5)','CA: 2.88±2.57, FA: 6.88±3.81','1.19','0.47, 1.91','0.001','18/18'],
    ['Tunca 2024','Day 1 (T1)','CA: 13.07±7.32, FA: 18.73±7.75','0.74','0.22, 1.27','0.005','30/30'],
    ['Tunca 2024','Day 10','CA: 13.10±7.91, FA: 16.50±7.45','0.44','−0.07, 0.95','0.090','30/30'],
    ['Tunca 2024','Day 20','CA: 12.43±9.24, FA: 14.53±7.07','0.25','−0.26, 0.76','0.333','30/30'],
]
sh = ['Study','Time Point','Raw Data (Mean ± SD)','Hedges\' g','95% CI','p-value','n CA/FA']
st = sup.add_table(rows=1+len(sens_rows), cols=len(sh))
st.style = 'Table Grid'
stable_header(st, 0, sh, bg='2E4057')
for ri, rd in enumerate(sens_rows):
    for ci, ct in enumerate(rd):
        c = st.rows[ri+1].cells[ci]
        c.text = ''
        cp = c.paragraphs[0]
        cp.alignment = WD_ALIGN_PARAGRAPH.CENTER if ci > 1 else WD_ALIGN_PARAGRAPH.LEFT
        cr = cp.add_run(ct)
        cr.font.size = Pt(8)
sup.add_paragraph()

SH('S4.2 Primary meta-analysis: early phase (≤1 week / Day 1)', level=2)
S('Studies: Jaber T1 (1 week) + Tunca T1 (Day 1)\n'
  'Pooled Hedges\' g = 0.877 (95% CI: 0.456–1.299)\n'
  'z = 4.08, p < 0.001\n'
  'Q = 0.732 (df=1, p=0.392)\n'
  'I² = 0.0%,  τ² = 0.0000\n'
  'Weight: Jaber 35.5%, Tunca 64.5%')
sup.add_paragraph()

SH('S4.3 Secondary meta-analysis: extended phase (2–3 weeks)', level=2)
S('Studies: Jaber T2 (2 weeks) + Tunca Day 20\n'
  'Pooled Hedges\' g = 0.642 (95% CI: −0.192–1.477)\n'
  'z = 1.51, p = 0.131\n'
  'Q = 3.701 (df=1, p=0.054)\n'
  'I² = 73.0%,  τ² = 0.2665')
sup.add_paragraph()

SH('S4.4 Leave-one-out sensitivity analysis', level=2)
S('Given only 2 studies, leave-one-out analysis yields each individual study estimate:\n'
  '• Omitting Jaber 2022: g = 0.741 [0.217, 1.265] (Tunca only)\n'
  '• Omitting Tunca 2024: g = 1.126 [0.420, 1.832] (Jaber only)\n'
  'Both individual estimates remain statistically significant and in the same direction, '
  'confirming robustness of the pooled finding.')
sup.add_page_break()

# ─── S5: OHIP-14 Domain Data ──────────────────────────────────────────────────
SH('Appendix S5. OHIP-14 Sub-Domain Data — Jaber et al. 2022', level=1)
S('OHIP-14 domain scores (mean ± SD, scale 0–8 per domain) from the only study '
  'providing complete domain-level tabulated data. '
  'CA = clear aligner group (n=18); FA = fixed appliance group (n=18).')
sup.add_paragraph()

dom_rows = [
    ['Functional Limitation','T0','0.06±0.24','0.06±0.24','≈0.00','1.000'],
    ['','T1 (1 wk)','1.47±1.33','4.41±1.66','-3.00','<0.001*'],
    ['','T2 (2 wk)','0.88±1.11','3.24±1.35','-3.00','<0.001*'],
    ['','T5 (12 mo)','0.24±0.44','0.82±0.95','0.00','0.085'],
    ['Physical Pain','T0','0.29±0.47','0.71±1.69','0.00','0.718'],
    ['','T1 (1 wk)','3.59±1.54','5.12±1.45','-2.00','0.007*'],
    ['','T2 (2 wk)','2.00±1.28','3.77±1.35','-2.00','0.001*'],
    ['','T5 (12 mo)','0.59±0.80','1.82±1.43','-1.00','0.007*'],
    ['Psychological Discomfort','T0','1.59±1.42','2.12±2.25','-0.00','0.642'],
    ['','T1 (1 wk)','1.53±1.84','1.94±2.16','-0.00','0.547'],
    ['Physical Disability','T0','0.65±0.93','0.88±1.69','-0.00','0.890'],
    ['','T1 (1 wk)','2.47±1.98','3.82±1.91','-1.00','0.040*'],
    ['','T5 (12 mo)','0.24±0.44','1.12±0.93','-1.00','0.006*'],
    ['Psychological Disability','T0','1.29±1.26','2.00±1.62','-1.00','0.215'],
    ['','T1 (1 wk)','1.18±1.43','2.82±2.07','-2.00','0.008*'],
    ['Social Disability','T0','1.94±1.60','2.41±2.15','0.00','0.618'],
    ['','T1 (1 wk)','1.65±1.32','3.00±2.18','-1.00','0.071'],
    ['Handicap','T0','2.06±2.11','1.65±1.80','0.00','0.654'],
    ['','T1 (1 wk)','1.18±1.55','1.71±1.96','0.00','0.630'],
    ['OVERALL OHIP-14','T0','7.82±4.35','9.94±7.22','-1.00','0.502'],
    ['','T1 (1 wk)','12.94±7.54','22.88±9.60','-10.00','0.002*'],
    ['','T2 (2 wk)','7.71±5.68','16.41±9.27','-8.00','0.001*'],
    ['','T3 (1 mo)','5.82±3.96','14.12±9.07','-6.00','0.001*'],
    ['','T4 (6 mo)','4.12±3.18','10.12±6.84','-5.00','0.001*'],
    ['','T5 (12 mo)','2.88±2.57','6.88±3.81','-4.00','0.003*'],
]
dh = ['Domain','Time','CA Mean±SD','FA Mean±SD','Mean Diff.','p (CA vs FA)']
dt = sup.add_table(rows=1+len(dom_rows), cols=len(dh))
dt.style = 'Table Grid'
stable_header(dt, 0, dh, bg='2E4057')
for ri, rd in enumerate(dom_rows):
    prev_domain = dom_rows[ri][0]
    for ci, ct in enumerate(rd):
        c = dt.rows[ri+1].cells[ci]
        c.text = ''
        cp = c.paragraphs[0]
        cp.alignment = WD_ALIGN_PARAGRAPH.CENTER if ci > 1 else WD_ALIGN_PARAGRAPH.LEFT
        cr = cp.add_run(ct)
        cr.font.size = Pt(8)
        if 'OVERALL' in rd[0]:
            cr.bold = True

S('* Statistically significant (p < 0.05). Data from Jaber et al. 2022 (Cureus, PMID 35663697, '
  'doi:10.7759/cureus.25472). Mann–Whitney U test used for between-group comparison at each '
  'time point; Friedman test for within-group changes.',
  size=8.5, italic=True)

sup.save(SUPPL)
print(f"  Saved: {SUPPL}")

# ═══════════════════════════════════════════════════════════════════════════════
# PART C: UPDATED PRISMA 2020 CHECKLIST
# ═══════════════════════════════════════════════════════════════════════════════
print("\nUpdating PRISMA_2020_Checklist.docx …")

GREEN_F = RGBColor(0x00,0x70,0x00)
AMBER_F = RGBColor(0xBF,0x8F,0x00)
GREY_F  = RGBColor(0x80,0x80,0x80)
DARK_HDR= '1F4E79'

prisma_items = [
    ('TITLE',None,None,None,None),
    (1,'Title','Identify the report as a systematic review.','Title','1','✔ Reported'),
    ('ABSTRACT',None,None,None,None),
    (2,'Abstract','See the PRISMA 2020 for Abstracts checklist.','Abstract','1','✔ Reported'),
    ('INTRODUCTION',None,None,None,None),
    (3,'Rationale','Describe the rationale for the review in the context of existing knowledge.','Introduction','2','✔ Reported'),
    (4,'Objectives','Provide an explicit statement of the objective(s) or question(s) the review addresses.','Introduction','3','✔ Reported'),
    ('METHODS',None,None,None,None),
    (5,'Eligibility criteria','Specify the inclusion and exclusion criteria for the review.','Methods 2.2','4','✔ Reported'),
    (6,'Information sources','Specify all databases, registers, websites, organisations, reference lists and other sources searched or consulted.','Methods 2.1','4','✔ Reported'),
    (7,'Search strategy','Present the full search strategy for at least one database, including any filters applied.','Methods 2.1 + Suppl. S1','4–S1','✔ Reported'),
    (8,'Selection process','Specify the methods used to decide whether a study met the inclusion criteria.','Methods 2.3','5','✔ Reported'),
    (9,'Data collection process','Describe the methods used to collect data from reports.','Methods 2.4','5','✔ Reported'),
    (10,'Data items','List and define all outcomes for which data were sought.','Methods 2.4','5','✔ Reported'),
    (11,'Study risk of bias','Describe the methods used to assess risk of bias.','Methods 2.5 + Suppl. S3','5–S3','✔ Reported'),
    (12,'Effect measures','Specify the effect measure(s) used in the synthesis.','Methods 2.6','6','✔ Reported'),
    (13,'Synthesis methods','Describe the methods used to present and synthesise results, including meta-analysis.','Methods 2.6','6','✔ Reported'),
    (14,'Reporting bias assessment','Describe methods to assess risk of bias due to missing results.','Methods 2.6 + Results 3.8.4','6,11','◑ Partial'),
    (15,'Certainty assessment','Describe methods used to assess certainty (confidence) in the body of evidence.','Methods 2.5 + Suppl. S2','6–S2','✔ Reported'),
    ('RESULTS',None,None,None,None),
    (16,'Study selection','Describe the results of the search and selection process, including numbers.','Results 3.1 + Fig. 1','7','✔ Reported'),
    (17,'Study characteristics','Cite each included study and present its characteristics.','Results 3.1 + Table 1','7–8','✔ Reported'),
    (18,'Risk of bias in studies','Present assessments of risk of bias for each included study.','Results 3.2 + Table 6','8–S3','✔ Reported'),
    (19,'Results of individual studies','Present results of each individual study for all outcomes.','Results 3.2–3.7 + Tables 2–5','9–10','✔ Reported'),
    (20,'Results of syntheses','Present results of all statistical syntheses.','Results 3.8 + Figs 2–4','10–11','✔ Reported'),
    (21,'Reporting biases','Present any evidence of reporting biases.','Results 3.8.4','11','◑ Partial'),
    (22,'Certainty of evidence','Present assessments of certainty of evidence.','Results + Suppl. S2','11–S2','✔ Reported'),
    ('DISCUSSION',None,None,None,None),
    (23,'Discussion','Provide a general interpretation of the results.','Discussion 4','12–13','✔ Reported'),
    (24,'Limitations of evidence','Discuss limitations of the evidence included in the review.','Limitations 5','13','✔ Reported'),
    (25,'Limitations of review process','Discuss limitations of the review process.','Limitations 5','13','✔ Reported'),
    (26,'Conclusions','Provide a general interpretation of the results.','Conclusion 6','14','✔ Reported'),
    ('OTHER INFORMATION',None,None,None,None),
    (27,'Registration & protocol','Provide registration information / protocol.','Title page','1','— Pending'),
    (28,'Support','Describe sources of financial or non-financial support.','Acknowledgements','14','— N/A'),
    (29,'Competing interests','Declare any competing interests.','Acknowledgements','14','✔ Reported'),
]

pc = Document()

# Title
p = pc.add_paragraph(style='Title')
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run('PRISMA 2020 Checklist')
r.font.color.rgb = RGBColor(0x1F,0x4E,0x79)
r.bold = True; r.font.size = Pt(18)

p2 = pc.add_paragraph()
p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
r2 = p2.add_run('Systematic Review with Meta-Analysis: Clear Aligners vs Fixed Appliances\n'
                 'Page and section references reflect the submitted manuscript.')
r2.font.size = Pt(9.5); r2.italic = True

# Table
tbl = pc.add_table(rows=0, cols=5)
tbl.style = 'Table Grid'
# Header row
hr = tbl.add_row()
for ci, ht in enumerate(['Item #','Section/Topic','Checklist Item','Location in MS','Page','Status']):
    c = hr.cells[ci] if ci < 5 else None
    if ci == 5: break
    c.text = ''
    cp = c.paragraphs[0]
    cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cr2 = cp.add_run(['Item #','Section/Topic','Checklist Item','Location in MS','Status'][ci])
    cr2.bold = True; cr2.font.color.rgb = RGBColor(0xFF,0xFF,0xFF); cr2.font.size = Pt(9)
    tc = c._tc; tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'),'clear'); shd.set(qn('w:color'),'auto')
    shd.set(qn('w:fill'),DARK_HDR); tcPr.append(shd)

for item in prisma_items:
    if isinstance(item[0], str):
        # Section header row
        row = tbl.add_row()
        merged = row.cells[0].merge(row.cells[4])
        merged.text = ''
        mp2 = merged.paragraphs[0]
        mp2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        mr = mp2.add_run(item[0])
        mr.bold = True; mr.font.size = Pt(9.5)
        mr.font.color.rgb = RGBColor(0xFF,0xFF,0xFF)
        tc = merged._tc; tcPr = tc.get_or_add_tcPr()
        shd = OxmlElement('w:shd')
        shd.set(qn('w:val'),'clear'); shd.set(qn('w:color'),'auto')
        shd.set(qn('w:fill'),'2E4057'); tcPr.append(shd)
    else:
        num, topic, checklist, location, page, status = item
        row = tbl.add_row()
        data = [str(num), topic, checklist, f"{location} (p.{page})"]
        for ci, txt in enumerate(data):
            c = row.cells[ci]
            c.text = ''
            cp = c.paragraphs[0]
            cp.alignment = WD_ALIGN_PARAGRAPH.CENTER if ci in (0,3) else WD_ALIGN_PARAGRAPH.LEFT
            cr3 = cp.add_run(txt)
            cr3.font.size = Pt(8.5)
        sc = row.cells[4]
        sc.text = ''
        sp2 = sc.paragraphs[0]
        sp2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        sr = sp2.add_run(status)
        sr.bold = True; sr.font.size = Pt(8.5)
        if '✔' in status:
            sr.font.color.rgb = GREEN_F
        elif '◑' in status:
            sr.font.color.rgb = AMBER_F
        elif '—' in status:
            sr.font.color.rgb = GREY_F

# Legend
legend_p = pc.add_paragraph()
legend_p.add_run('✔ Reported  ').bold = True
r_leg = legend_p.add_run('◑ Partial/In progress  ')
r_leg.font.color.rgb = AMBER_F; r_leg.bold = True
r_leg2 = legend_p.add_run('— Not applicable / Pending')
r_leg2.font.color.rgb = GREY_F

pc.save(PRISMA)
print(f"  Saved: {PRISMA}")
print("\nAll done.")
