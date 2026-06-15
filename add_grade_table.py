"""
Adds GRADE Table 8 to the existing joli paper.docx.
Inserts the table before the References section.
Then re-saves as joli paper.docx.
"""

from docx import Document
from docx.shared import RGBColor, Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import copy

BLACK  = RGBColor(0x00, 0x00, 0x00)
WHITE  = RGBColor(0xFF, 0xFF, 0xFF)
RED    = RGBColor(0xCC, 0x00, 0x00)
GREEN  = RGBColor(0x1A, 0x7A, 0x3C)
AMBER  = RGBColor(0xC0, 0x72, 0x00)
PURPLE = RGBColor(0x7B, 0x2D, 0x8B)
BLUE   = RGBColor(0x1A, 0x52, 0x76)
LGRAY  = RGBColor(0x55, 0x55, 0x55)

def shade(cell, hex_color):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    for s in tcPr.findall(qn('w:shd')):
        tcPr.remove(s)
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), hex_color)
    tcPr.append(shd)

def vcenter(cell):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    v = OxmlElement('w:vAlign')
    v.set(qn('w:val'), 'center')
    tcPr.append(v)

def wc(cell, text, bold=False, color=BLACK, size=8.5, fill=None, italic=False, center=False):
    cell.text = ''
    if fill:
        shade(cell, fill)
    vcenter(cell)
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER if center else WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after  = Pt(2)
    run = p.add_run(text)
    run.bold   = bold
    run.italic = italic
    run.font.color.rgb = color
    run.font.size = Pt(size)

def add_para(doc, text, bold=False, color=BLACK, size=11, red=False, after=6):
    p = doc.add_paragraph(style='Normal')
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after  = Pt(after)
    run = p.add_run(text)
    run.bold = bold
    run.font.color.rgb = RED if red else color
    run.font.size = Pt(size)
    return p

def H2(doc, text, color=BLACK):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after  = Pt(4)
    run = p.add_run(text)
    run.bold = True
    run.font.color.rgb = color
    run.font.size = Pt(11)
    return p

# ── GRADE data ────────────────────────────────────────────────────────────────
# Columns:
#  Outcome | Studies (n) | Participants | Design | RoB | Inconsistency |
#  Indirectness | Imprecision | Other | Certainty | Direction of effect
#
# Certainty levels: HIGH ⊕⊕⊕⊕  MODERATE ⊕⊕⊕○  LOW ⊕⊕○○  VERY LOW ⊕○○○

GRADE_ROWS = [
    # (outcome, n_studies, n_participants, best_design,
    #  rob_judge, rob_reason,
    #  inconsistency_judge, inconsistency_reason,
    #  indirectness_judge, indirectness_reason,
    #  imprecision_judge, imprecision_reason,
    #  other,
    #  certainty_label, certainty_symbol, certainty_color, certainty_fill,
    #  direction)
    (
        'Oral health-related quality of life\n(OHIP-14; DIDL)',
        '7', '~651',
        'RCTs + prospective cohort',
        'Serious', 'Both RCTs rated "some concerns"; single-centre designs; participant blinding not feasible',
        'Not serious', 'Results consistently favour CA during treatment; convergence at end of treatment across studies',
        'Not serious', 'Direct adult orthodontic populations; validated instruments (OHIP-14)',
        'Serious', 'Moderate sample sizes; follow-up ≤12 months in most studies; no pooled estimate',
        'None',
        'MODERATE', '⊕⊕⊕○', GREEN, 'E8F5E9',
        'Clear aligners favour over fixed appliances during active treatment; effects converge by end of treatment'
    ),
    (
        'Pain and physical discomfort\n(VAS; OHIP-14 pain domain)',
        '5', '~399',
        'RCTs + prospective matched-pair + cohort',
        'Serious', 'Participant blinding not feasible; subjective self-report; single-centre',
        'Not serious', 'Highly consistent findings across all 5 studies; pain lower with CA particularly in first 1–14 days',
        'Not serious', 'Direct; VAS and pain-specific domains are validated for this purpose',
        'Not serious', 'Consistent effect size direction; sufficient appointments covered (up to 6 months)',
        'None',
        'MODERATE', '⊕⊕⊕○', GREEN, 'E8F5E9',
        'Clear aligners consistently associated with lower pain burden, especially early in treatment'
    ),
    (
        'Aesthetics / appearance satisfaction',
        '4', '~570',
        'Cross-sectional + prospective cohort',
        'Serious', 'Cross-sectional designs prone to response bias; convenience sampling; no blinding',
        'Not serious', 'Consistently favoured CA across all 4 studies',
        'Not serious', 'Directly relevant outcome; structured questionnaires used',
        'Serious', 'Self-report only; no validated psychometric tool consistently used',
        'None',
        'LOW', '⊕⊕○○', AMBER, 'FFF8E1',
        'Aesthetic satisfaction consistently higher with clear aligners; evidence limited to self-report'
    ),
    (
        'Oral hygiene and periodontal health\n(GI; PI; BOP; plaque index)',
        '3', '~164',
        'Quasi-experimental + prospective clinical + cross-sectional',
        'Serious', 'No randomization; selection bias possible; professional support confounds one study',
        'Serious', 'Two studies show objective aligner advantage; one shows no difference with professional support',
        'Not serious', 'Clinically relevant; objective periodontal indices used',
        'Serious', 'Small samples (n = 40 each); short follow-up (≤3 months)',
        'None',
        'VERY LOW', '⊕○○○', LGRAY, 'F5F5F5',
        'Aligners may improve oral hygiene under unsupervised conditions; advantage neutralised with professional support'
    ),
    (
        'Eating, chewing, and food restrictions',
        '3', '~210',
        'Retrospective observational + qualitative + cross-sectional',
        'Serious', 'Retrospective and qualitative designs; self-report; no blinding',
        'Not serious', 'Consistent finding: fewer food restrictions and better chewing with CA across studies',
        'Not serious', 'Direct patient-reported eating outcomes',
        'Very serious', 'Small samples; no validated eating-specific instrument used consistently',
        'None',
        'VERY LOW', '⊕○○○', LGRAY, 'F5F5F5',
        'Clear aligners associated with fewer food restrictions and better chewing; evidence base remains limited'
    ),
    (
        'Speech / articulation',
        '3', '~250',
        'Retrospective observational + questionnaire-based + qualitative',
        'Serious', 'Self-report; no blinding; recall bias in retrospective study',
        'Serious', 'Mixed direction: CA associated with more short-term speech disruption in two studies; one study showed less impairment',
        'Not serious', 'Direct patient-reported speech outcome',
        'Very serious', 'Small samples; variable assessment methods; no validated speech instrument',
        'None',
        'VERY LOW', '⊕○○○', LGRAY, 'F5F5F5',
        'Short-term speech disruption more common with clear aligners; adapts over time; evidence inconsistent'
    ),
    (
        'Overall patient satisfaction',
        '7', '~795',
        'Cross-sectional + questionnaire-based + qualitative + cohort',
        'Serious', 'Predominantly cross-sectional; self-report; convenience sampling; response bias',
        'Serious', 'Mixed: 2 studies favour CA, 5 show no significant difference; 1 favours FA for cost',
        'Not serious', 'Direct patient satisfaction outcome',
        'Serious', 'Variable satisfaction instruments; no uniform validated global satisfaction scale',
        'None',
        'LOW', '⊕⊕○○', AMBER, 'FFF8E1',
        'Overall patient satisfaction not consistently superior with either appliance; domain-specific differences exist'
    ),
    (
        'Sleep quality\n(PSQI; ESS)',
        '1', '69',
        'Cross-sectional',
        'Serious', 'Single cross-sectional study; self-report; no allocation sequence; convenience sample',
        'Unknown', 'Only one study — inconsistency cannot be assessed',
        'Not serious', 'Validated sleep instruments (PSQI, ESS) used',
        'Very serious', 'Single study; n = 69; short observation; no longitudinal follow-up',
        'None',
        'VERY LOW', '⊕○○○', LGRAY, 'F5F5F5',
        'No significant difference in sleep quality between appliance types; evidence insufficient to draw conclusions'
    ),
]

CERT_ORDER = {'HIGH': 4, 'MODERATE': 3, 'LOW': 2, 'VERY LOW': 1}

# ── Open and modify the existing joli paper.docx ─────────────────────────────
doc_path = 'e:/Miss Joli/New folder/joli paper.docx'
doc = Document(doc_path)

# Find the References heading paragraph to insert before it
ref_idx = None
for i, para in enumerate(doc.paragraphs):
    if para.text.strip() == 'References' and para.runs and para.runs[0].bold:
        ref_idx = i
        break

if ref_idx is None:
    print('WARNING: Could not find References heading — appending at end.')

# ── Build GRADE section by appending to doc, then move before References ──────
# Strategy: add everything to the doc, then we'll re-order using XML
body = doc.element.body

def make_heading_xml(doc, text, color_rgb=RED):
    """Create a heading paragraph element."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf = p.paragraph_format
    pf.space_before = Pt(10)
    pf.space_after  = Pt(4)
    run = p.add_run(text)
    run.bold = True
    run.font.color.rgb = color_rgb
    run.font.size = Pt(13)
    return p._element

def make_subheading_xml(doc, text, color_rgb=RED):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after  = Pt(4)
    run = p.add_run(text)
    run.bold = True
    run.font.color.rgb = color_rgb
    run.font.size = Pt(11)
    return p._element

def make_para_xml(doc, text, red=False):
    p = doc.add_paragraph(style='Normal')
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after  = Pt(6)
    run = p.add_run(text)
    run.font.color.rgb = RED if red else BLACK
    run.font.size = Pt(11)
    return p._element

# Collect elements to insert (build at end, then move)
new_elements = []

# Section heading
h1 = make_heading_xml(doc, 'Table 8: GRADE Summary of Findings', color_rgb=RED)
new_elements.append(h1)

# Legend paragraph
leg_elem = make_para_xml(doc,
    'GRADE certainty ratings: ⊕⊕⊕⊕ HIGH — further research very unlikely to change confidence; '
    '⊕⊕⊕○ MODERATE — further research likely to have an important impact; '
    '⊕⊕○○ LOW — further research very likely to have an important impact; '
    '⊕○○○ VERY LOW — very uncertain about the estimate. '
    'RoB = risk of bias; CA = clear aligners; FA = fixed appliances.',
    red=True)
new_elements.append(leg_elem)

# Build GRADE table
n_rows = 1 + len(GRADE_ROWS)  # header + data
t = doc.add_table(rows=n_rows, cols=9)
t.style = 'Table Grid'

# Compact column headers
headers = [
    'Outcome\n(instrument)',
    'No.\nstudies\n(participants)',
    'Best\nstudy design',
    'Risk\nof bias',
    'Inconsistency',
    'Indirectness',
    'Imprecision',
    'Overall\ncertainty\n(GRADE)',
    'Direction of effect'
]
hrow = t.rows[0]
for i, h in enumerate(headers):
    cell = hrow.cells[i]
    shade(cell, '7B2D8B')
    vcenter(cell)
    cell.text = ''
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after  = Pt(2)
    run = p.add_run(h)
    run.bold = True
    run.font.color.rgb = WHITE
    run.font.size = Pt(8)

# Data rows
for ri, row_data in enumerate(GRADE_ROWS):
    (outcome, n_st, n_pt, design,
     rob_j, rob_r,
     incon_j, incon_r,
     indir_j, indir_r,
     impr_j, impr_r,
     other,
     cert_lbl, cert_sym, cert_col, cert_fill,
     direction) = row_data

    row = t.rows[ri + 1]
    fill = cert_fill

    # Outcome
    wc(row.cells[0], outcome, bold=True, color=BLACK, size=8, fill=fill)
    # Studies / participants
    wc(row.cells[1], f'n = {n_st} studies\n({n_pt} participants)',
       bold=False, color=BLACK, size=8, fill=fill, center=True)
    # Design
    wc(row.cells[2], design, bold=False, color=BLACK, size=8, fill=fill)

    # RoB — colour code the judgement
    rob_color = AMBER if rob_j == 'Serious' else GREEN
    cell = row.cells[3]
    shade(cell, fill)
    vcenter(cell)
    cell.text = ''
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after  = Pt(2)
    r1 = p.add_run(rob_j + '\n')
    r1.bold = True; r1.font.size = Pt(8); r1.font.color.rgb = rob_color
    r2 = p.add_run(rob_r)
    r2.font.size = Pt(7.5); r2.font.color.rgb = LGRAY

    # Inconsistency
    incon_color = LGRAY if incon_j == 'Unknown' else (AMBER if 'Serious' in incon_j else GREEN)
    cell = row.cells[4]
    shade(cell, fill)
    vcenter(cell)
    cell.text = ''
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after  = Pt(2)
    r1 = p.add_run(incon_j + '\n')
    r1.bold = True; r1.font.size = Pt(8); r1.font.color.rgb = incon_color
    r2 = p.add_run(incon_r)
    r2.font.size = Pt(7.5); r2.font.color.rgb = LGRAY

    # Indirectness
    indir_color = AMBER if 'Serious' in indir_j else GREEN
    cell = row.cells[5]
    shade(cell, fill)
    vcenter(cell)
    cell.text = ''
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after  = Pt(2)
    r1 = p.add_run(indir_j + '\n')
    r1.bold = True; r1.font.size = Pt(8); r1.font.color.rgb = indir_color
    r2 = p.add_run(indir_r)
    r2.font.size = Pt(7.5); r2.font.color.rgb = LGRAY

    # Imprecision
    impr_color = RGBColor(0x99,0,0) if 'Very' in impr_j else (AMBER if 'Serious' in impr_j else GREEN)
    cell = row.cells[6]
    shade(cell, fill)
    vcenter(cell)
    cell.text = ''
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after  = Pt(2)
    r1 = p.add_run(impr_j + '\n')
    r1.bold = True; r1.font.size = Pt(8); r1.font.color.rgb = impr_color
    r2 = p.add_run(impr_r)
    r2.font.size = Pt(7.5); r2.font.color.rgb = LGRAY

    # Certainty — GRADE
    cell = row.cells[7]
    shade(cell, fill)
    vcenter(cell)
    cell.text = ''
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after  = Pt(2)
    r1 = p.add_run(cert_sym + '\n')
    r1.bold = True; r1.font.size = Pt(11); r1.font.color.rgb = cert_col
    r2 = p.add_run(cert_lbl)
    r2.bold = True; r2.font.size = Pt(8); r2.font.color.rgb = cert_col

    # Direction of effect
    wc(row.cells[8], direction, bold=False, color=BLACK, size=8, fill=fill)

# Set column widths
widths = [Cm(3.5), Cm(1.8), Cm(2.2), Cm(2.4), Cm(2.4), Cm(1.8), Cm(2.4), Cm(1.8), Cm(3.5)]
for row in t.rows:
    for i, w in enumerate(widths):
        row.cells[i].width = w

new_elements.append(t._element)

# Footnote after table
fn_elem = make_para_xml(doc,
    'Abbreviations: CA = clear aligners; FA = fixed appliances; RoB = risk of bias; '
    'GI = gingival index; PI = plaque index; BOP = bleeding on probing; '
    'OHIP-14 = Oral Health Impact Profile-14; DIDL = Dental Impact on Daily Living; '
    'VAS = Visual Analogue Scale; PSQI = Pittsburgh Sleep Quality Index; '
    'ESS = Epworth Sleepiness Scale; GRADE = Grading of Recommendations, Assessment, '
    'Development and Evaluations. Downgrading reasons: risk of bias (-1 for serious, '
    '-2 for very serious); inconsistency (-1 or -2); indirectness (-1 or -2); '
    'imprecision (-1 for serious, -2 for very serious). '
    'Starting certainty: HIGH for outcomes with RCT evidence; LOW for outcomes '
    'based solely on observational designs.',
    red=True)
new_elements.append(fn_elem)

# ── Move new elements to before the References heading ─────────────────────
body_children = list(body)

if ref_idx is not None:
    # Find the XML element corresponding to the References heading paragraph
    ref_para_elem = doc.paragraphs[ref_idx]._element
    ref_position = list(body).index(ref_para_elem)
    # Insert all new elements before References
    for elem in reversed(new_elements):
        # Remove from current position (they were appended at end)
        body.remove(elem)
        body.insert(ref_position, elem)
else:
    # Already appended at end — leave them there
    pass

# Save
out_path = 'e:/Miss Joli/New folder/joli paper.docx'
doc.save(out_path)
print(f'Saved: {out_path}')
print(f'GRADE table added with {len(GRADE_ROWS)} outcome rows')
print('Table 8 inserted before References section')
