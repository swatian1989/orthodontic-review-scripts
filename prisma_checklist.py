"""
Generates PRISMA 2020 Checklist — separate submission file.
29 items, 4-column table with location references mapped to the joli paper.
"""

from docx import Document
from docx.shared import RGBColor, Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

BLACK = RGBColor(0x00, 0x00, 0x00)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
DARK  = RGBColor(0x2E, 0x40, 0x57)
GREEN = RGBColor(0x1A, 0x7A, 0x3C)
AMBER = RGBColor(0x92, 0x60, 0x00)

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

def wc(cell, text, bold=False, color=BLACK, size=9, fill=None, italic=False, center=False):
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

doc = Document()
sec = doc.sections[0]
sec.left_margin = sec.right_margin = Cm(2.0)
sec.top_margin  = sec.bottom_margin= Cm(2.0)

# Title
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_after = Pt(4)
r = p.add_run('PRISMA 2020 Checklist')
r.bold = True; r.font.size = Pt(14); r.font.color.rgb = DARK

p2 = doc.add_paragraph()
p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
p2.paragraph_format.space_after = Pt(12)
r2 = p2.add_run(
    'Comparison of the impact of clear aligners and conventional fixed appliances '
    'on daily living and patient satisfaction: a systematic review')
r2.font.size = Pt(10); r2.italic = True; r2.font.color.rgb = BLACK

# Legend
leg = doc.add_paragraph()
leg.paragraph_format.space_after = Pt(8)
leg.add_run('Reporting status: ').bold = True
leg.runs[0].font.size = Pt(9)
for sym, col in [('✔ Reported  ', GREEN), ('◑ Partial / pending  ', AMBER), ('— Not applicable', RGBColor(0x99,0,0))]:
    r = leg.add_run(sym)
    r.font.size = Pt(9)
    r.font.color.rgb = col

# ── Checklist data ────────────────────────────────────────────────────────────
# (Section, Item#, Checklist item description, Location in manuscript, Status)
# Status: R=Reported, P=Partial, N=Not applicable
ITEMS = [
    # TITLE
    ('TITLE', '1',
     'Identify the report as a systematic review.',
     'Title page — title includes "a systematic review"', 'R'),

    # ABSTRACT
    ('ABSTRACT', '2',
     'See the PRISMA 2020 for Abstracts checklist (Beller et al., 2013). '
     'Provide a structured summary including, as applicable: background, objectives, '
     'data sources, eligibility criteria, risk of bias assessment, synthesis of results, '
     'limitations, conclusions, systematic review registration number.',
     'Abstract section — covers background, objectives, data sources, eligibility, '
     'risk of bias (RoB 2/NOS/AXIS), synthesis, limitations, and conclusions. '
     'PROSPERO registration pending.', 'P'),

    # INTRODUCTION
    ('INTRODUCTION', '3',
     'Rationale: Describe the rationale for the review in the context of existing knowledge.',
     'Introduction, paragraphs 1–3 — gap in primary comparative evidence identified; '
     'fragmented prior literature discussed; secondary review background cited [37–40].', 'R'),

    ('INTRODUCTION', '4',
     'Objectives: Provide an explicit statement of the objective(s) or question(s) the '
     'review addresses.',
     'Introduction, final paragraph — "The aim of the present review was therefore to '
     'critically evaluate the comparative impact of clear aligners and conventional fixed '
     'appliances on daily living and patient satisfaction in adult orthodontic patients."', 'R'),

    # METHODS
    ('METHODS', '5',
     'Eligibility criteria: Specify the inclusion and exclusion criteria for the review '
     'and how studies were grouped for the syntheses.',
     'Methods → Eligibility criteria — PICO-structured inclusion/exclusion criteria; '
     'SRs/meta-analyses explicitly excluded; adults ≥18 years only.', 'R'),

    ('METHODS', '6',
     'Information sources: Specify all databases, registers, websites, organisations, '
     'reference lists and other sources searched or consulted. Specify the date when '
     'each source was last searched or consulted.',
     'Methods → Search strategy — PubMed, Cochrane Library, Web of Science, Scopus, '
     'Google Scholar; final search date: 15 June 2026; manual reference checking.', 'R'),

    ('METHODS', '7',
     'Search strategy: Present the full search strategies for all databases, registers '
     'and websites, including any filters and limits used.',
     'Methods → Search strategy — complete database-specific syntax provided for all '
     '5 databases (Boolean operators, MeSH terms, date filters 2010–2026, language filter).', 'R'),

    ('METHODS', '8',
     'Selection process: Specify the methods used to decide whether a study met the '
     'inclusion criteria of the review, including how many reviewers screened each record '
     'and title/abstract and each report retrieved for full-text review, and whether any '
     'automation tools were used in the selection process.',
     'Methods → Study selection and PRISMA flow — two independent reviewers; title/abstract '
     'screening (77 excluded); full-text assessment (20 excluded); presented in Figure 1 '
     '(PRISMA 2020 flow diagram).', 'R'),

    ('METHODS', '9',
     'Data collection process: Specify the methods used to collect data from reports, '
     'including how many reviewers collected data from each report, any processes for '
     'obtaining or confirming data from study investigators, and if applicable, details '
     'of any automation tools used in the data collection process.',
     'Methods → Data extraction — data extracted by two reviewers; fields extracted '
     'include author, year, design, participants, appliance type, outcome measures, '
     'and principal findings.', 'R'),

    ('METHODS', '10',
     'Data items: List and define all outcomes for which data were sought. Specify '
     'whether all results that were compatible with each outcome domain in each study '
     'were sought, and if not, the methods used to decide which results to collect.',
     'Methods → Data extraction; Table 1 — outcomes: OHRQoL (OHIP-14, DIDL), pain '
     '(VAS), anxiety (STAI), oral hygiene, eating, speech, satisfaction, sleep quality.', 'R'),

    ('METHODS', '11',
     'Study risk of bias assessment: Specify the methods used to assess risk of bias '
     'in the included studies, including details of the tool(s) used, how many reviewers '
     'assessed each study, and any processes for resolving disagreements between reviewers.',
     'Methods → Risk of bias and quality assessment — RoB 2 for RCTs; NOS for '
     'cohort/observational; AXIS for cross-sectional; CASP for qualitative. Two '
     'independent reviewers; disagreements resolved by discussion or third reviewer. '
     'Results in Table 6.', 'R'),

    ('METHODS', '12',
     'Effect measures: Specify for each outcome the effect measure(s) (e.g., risk ratio, '
     'mean difference) used in the synthesis or presentation of results.',
     'Not applicable — qualitative narrative synthesis only; no meta-analysis or '
     'pooled effect estimates were conducted owing to study heterogeneity in design, '
     'outcome measures, and follow-up periods.', 'N'),

    ('METHODS', '13',
     'Synthesis methods: Describe the methods used to synthesise results and provide '
     'a rationale for the chosen approaches. State the methods used to explore possible '
     'causes of heterogeneity (e.g., subgroup analysis, meta-regression).',
     'Methods → Data extraction — narrative synthesis used; rationale (heterogeneity '
     'in design, outcomes, and follow-up) stated. Results organised by outcome domain '
     '(Tables 2–5). No quantitative synthesis performed.', 'R'),

    ('METHODS', '14',
     'Reporting bias assessment: Describe any methods used to assess risk of bias due '
     'to missing results in a synthesis (e.g., funnel plot, Egger\'s test).',
     'Discussed qualitatively in Discussion → Limitations. Formal funnel plot or '
     'Egger\'s test not conducted (no meta-analysis performed); publication bias '
     'acknowledged as a potential limitation.', 'P'),

    ('METHODS', '15',
     'Certainty assessment: Describe any methods used to assess certainty (or confidence) '
     'in the body of evidence for an outcome.',
     'Table 8 — GRADE (Grading of Recommendations, Assessment, Development and '
     'Evaluations) framework applied to 8 outcome domains; certainty rated as High / '
     'Moderate / Low / Very Low with explicit rationale for upgrades/downgrades.', 'R'),

    # RESULTS
    ('RESULTS', '16',
     'Study selection: Describe the results of the search and selection process, '
     'including the number of records identified in the search, assessed for eligibility, '
     'excluded at each stage, and the number of studies included in the review, with '
     'reasons for exclusion at full-text stage. Use a flow diagram.',
     'Results → Study characteristics; Figure 1 — PRISMA 2020 flow diagram: 2,545 '
     'identified → 115 after deduplication → 77 excluded at T/A → 38 full-text → '
     '20 excluded → 18 included (exclusion reasons stated for all stages).', 'R'),

    ('RESULTS', '17',
     'Study characteristics: Cite each included study and present its characteristics.',
     'Table 1 — 18 included studies; characteristics presented: author/year, design, '
     'sample size, outcome tool/domain, main findings.', 'R'),

    ('RESULTS', '18',
     'Risk of bias in studies: Present assessments of risk of bias for each included study.',
     'Table 6 — RoB 2 / NOS / AXIS / CASP judgements for all 18 included studies '
     'with key methodological notes.', 'R'),

    ('RESULTS', '19',
     'Results of individual studies: For all outcomes, present, for each study, '
     'either a summary of the data used in the synthesis or the individual effect '
     'estimates and their precision (e.g., confidence intervals).',
     'Results → OHRQoL section; Pain section; Satisfaction section; Tables 2–4 — '
     'individual study findings summarised narratively and in tabular form for each '
     'outcome domain.', 'R'),

    ('RESULTS', '20',
     'Results of syntheses: For each synthesis, briefly summarise the characteristics '
     'and risk of bias among contributing studies; present results of all statistical '
     'syntheses conducted; present results of any investigations of possible causes '
     'of heterogeneity.',
     'Table 5 — summary direction of evidence across 18 studies per outcome domain. '
     'Heterogeneity discussed narratively in Results and Discussion. No statistical '
     'synthesis conducted.', 'R'),

    ('RESULTS', '21',
     'Reporting biases: Present assessments of risk of bias due to missing results '
     'for each synthesis assessed.',
     'Discussion → Limitations paragraph — publication bias and selective outcome '
     'reporting acknowledged as potential limitations. Formal statistical assessment '
     'not feasible (qualitative synthesis).', 'P'),

    ('RESULTS', '22',
     'Certainty of evidence: Present assessments of certainty of the body of evidence '
     'for each outcome assessed.',
     'Table 8 — GRADE certainty ratings for 8 outcome domains with downgrading '
     'rationale provided.', 'R'),

    # DISCUSSION
    ('DISCUSSION', '23',
     'Discussion: Provide a general interpretation of the results in the context of '
     'other evidence; discuss any implications of the results for practice, policy, '
     'and future research.',
     'Discussion section — all paragraphs; findings contextualised against prior '
     'secondary literature [37–40]; clinical implications discussed; future research '
     'directions specified.', 'R'),

    ('DISCUSSION', '24',
     'Limitations: Discuss any limitations of the evidence included in the review; '
     'discuss any limitations of the review processes used.',
     'Discussion → final paragraph — study design heterogeneity, risk of bias '
     'in all included studies, short follow-up periods, self-selection bias, patient '
     'blinding not feasible, English-language restriction acknowledged.', 'R'),

    ('DISCUSSION', '25',
     'Conclusions: Provide a general interpretation of the results in the context of '
     'other evidence and implications for future research.',
     'Conclusion section — clear appliance-specific conclusions for 8 outcome domains; '
     'individualised appliance selection advocated; future research directions stated.', 'R'),

    # OTHER INFORMATION
    ('OTHER INFORMATION', '26',
     'Registration and protocol: Provide registration information for the review, '
     'including register name and registration number, or state that the review was '
     'not registered. Indicate whether a review protocol was developed prior to and '
     'where it can be accessed.',
     'PROSPERO registration is pending. Registration number will be added upon '
     'confirmation. No deviations from the planned protocol occurred.', 'P'),

    ('OTHER INFORMATION', '27',
     'Support: Describe sources of financial or other support for the review, and '
     'the role of the funders or sponsors in the review.',
     'Declarations → Funding: "No specific funding was received for this work."', 'R'),

    ('OTHER INFORMATION', '28',
     'Competing interests: Declare any competing interests of review authors.',
     'Declarations → Competing interests: "The authors declare no competing interests."', 'R'),

    ('OTHER INFORMATION', '29',
     'Availability of data, code and other materials: Report which of the following '
     'are publicly available and where they can be found: template data collection '
     'forms; data extracted from included studies; data used for all analyses; '
     'analytic code; any other materials used in the review.',
     'Declarations → Data availability: "Not applicable." All data extracted '
     'from published studies are available in Tables 1–8 and the reference list.', 'R'),
]

# Status colour map
STATUS_COLOR = {'R': GREEN, 'P': AMBER, 'N': RGBColor(0x70,0x70,0x70)}
STATUS_LABEL = {'R': '✔ Reported', 'P': '◑ Partial / pending', 'N': '— Not applicable'}
STATUS_FILL  = {'R': 'E8F5E9', 'P': 'FFF8E1', 'N': 'F5F5F5'}

# Build table
t = doc.add_table(rows=1 + len(ITEMS), cols=5)
t.style = 'Table Grid'

# Header
hdr_fills = ['2E4057'] * 5
for i, hdr in enumerate(['Section', 'Item\nNo.', 'PRISMA 2020 checklist item', 'Location in manuscript', 'Status']):
    cell = t.rows[0].cells[i]
    shade(cell, '2E4057')
    vcenter(cell)
    cell.text = ''
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(hdr)
    run.bold = True; run.font.color.rgb = WHITE; run.font.size = Pt(9)

# Rows
current_section = ''
for row_i, (section, item_no, description, location, status) in enumerate(ITEMS):
    row = t.rows[row_i + 1]
    fill_base = STATUS_FILL[status]

    # Section cell
    sec_text = section if section != current_section else ''
    current_section = section
    wc(row.cells[0], sec_text, bold=True, color=DARK, size=9,
       fill='EEF2F7' if sec_text else fill_base)

    # Item no.
    wc(row.cells[1], item_no, bold=True, color=DARK, size=9, fill=fill_base, center=True)

    # Description
    wc(row.cells[2], description, bold=False, color=BLACK, size=8.5, fill=fill_base)

    # Location
    wc(row.cells[3], location, bold=False, color=BLACK, size=8.5, fill=fill_base)

    # Status
    s_col = STATUS_COLOR[status]
    wc(row.cells[4], STATUS_LABEL[status], bold=True, color=s_col, size=8.5,
       fill=fill_base, center=True)

# Column widths
from docx.shared import Cm
widths = [2.8, 1.0, 6.5, 5.5, 2.5]
for row in t.rows:
    for i, w in enumerate(widths):
        row.cells[i].width = Cm(w)

# Footer note
doc.add_paragraph()
fn = doc.add_paragraph()
fn.paragraph_format.space_before = Pt(4)
r1 = fn.add_run('Notes: ')
r1.bold = True; r1.font.size = Pt(8.5)
r2 = fn.add_run(
    'RoB 2 = Cochrane Risk of Bias 2 tool; NOS = Newcastle-Ottawa Scale; '
    'AXIS = Appraisal tool for Cross-Sectional Studies; CASP = Critical Appraisal '
    'Skills Programme; GRADE = Grading of Recommendations, Assessment, Development '
    'and Evaluations; T/A = title and abstract; PRISMA = Preferred Reporting Items '
    'for Systematic Reviews and Meta-Analyses. '
    'Page/section numbers refer to the submitted manuscript: '
    '"Comparison of the impact of clear aligners and conventional fixed appliances '
    'on daily living and patient satisfaction: a systematic review."')
r2.font.size = Pt(8.5)

out = 'e:/Miss Joli/New folder/PRISMA_2020_Checklist.docx'
doc.save(out)
print(f'Saved: {out}')
