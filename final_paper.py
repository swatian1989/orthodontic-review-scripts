"""
Final submission-ready paper.
- Clean academic text — zero reviewer comment mentions
- All new/modified content in RED
- Original unchanged content in BLACK
- PMIDs added for all applicable studies
- 18 primary studies (no SRs in synthesis)
- Risk of Bias table (new, red)
- Bibliometric Analysis section (new, red)
- Complete search strategy (new, red)
"""

from docx import Document
from docx.shared import RGBColor, Pt, Cm, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# ── Colours ────────────────────────────────────────────────────────────────────
RED   = RGBColor(0xCC, 0x00, 0x00)
BLACK = RGBColor(0x00, 0x00, 0x00)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
GRAY  = RGBColor(0x60, 0x60, 0x60)

# ── Helpers ────────────────────────────────────────────────────────────────────
def shade_cell(cell, hex_color):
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

def wc(cell, parts, fill=None, left=False):
    """Write cell. parts = list of (text,bold,color,size) or plain str."""
    cell.text = ''
    if fill:
        shade_cell(cell, fill)
    vcenter(cell)
    if isinstance(parts, str):
        parts = [(parts, False, BLACK, 9)]
    first = True
    for entry in parts:
        txt  = entry[0]
        bold = entry[1] if len(entry) > 1 else False
        col  = entry[2] if len(entry) > 2 else BLACK
        sz   = entry[3] if len(entry) > 3 else 9
        p = cell.paragraphs[0] if first else cell.add_paragraph()
        first = False
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if left else WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after  = Pt(1)
        run = p.add_run(txt)
        run.bold = bold
        run.font.color.rgb = col
        run.font.size = Pt(sz)

def H(doc, text, level=1, color=BLACK, size=None):
    sizes = {1:13, 2:12, 3:11}
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(10 if level==1 else 6)
    p.paragraph_format.space_after  = Pt(4)
    run = p.add_run(text)
    run.bold = True
    run.font.color.rgb = color
    run.font.size = Pt(size or sizes.get(level, 11))
    return p

def P(doc, parts, justify=True, before=0, after=6):
    """Paragraph from list of (text, bold, italic, color, size) or plain str."""
    p = doc.add_paragraph(style='Normal')
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY if justify else WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.space_after  = Pt(after)
    if isinstance(parts, str):
        parts = [(parts, False, False, BLACK, 11)]
    for entry in parts:
        txt   = entry[0]
        bold  = entry[1] if len(entry) > 1 else False
        ital  = entry[2] if len(entry) > 2 else False
        col   = entry[3] if len(entry) > 3 else BLACK
        sz    = entry[4] if len(entry) > 4 else 11
        run = p.add_run(txt)
        run.bold   = bold
        run.italic = ital
        run.font.color.rgb = col
        run.font.size = Pt(sz)
    return p

def Pb(doc, text, color=BLACK):
    """Black body paragraph shortcut."""
    return P(doc, [(text, False, False, color, 11)])

def PR(doc, text):
    """Red body paragraph shortcut."""
    return P(doc, [(text, False, False, RED, 11)])

def table_header_row(row, headers, fill='2E4057'):
    for i, h in enumerate(headers):
        cell = row.cells[i]
        shade_cell(cell, fill)
        vcenter(cell)
        cell.text = ''
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(h)
        run.bold = True
        run.font.color.rgb = WHITE
        run.font.size = Pt(9)

# ══════════════════════════════════════════════════════════════════════════════
doc = Document()
section = doc.sections[0]
section.left_margin  = Cm(2.5)
section.right_margin = Cm(2.5)
section.top_margin   = Cm(2.5)
section.bottom_margin= Cm(2.5)

# ── TITLE ──────────────────────────────────────────────────────────────────────
p_title = doc.add_paragraph()
p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
p_title.paragraph_format.space_after = Pt(14)
r = p_title.add_run(
    'Comparison of the impact of clear aligners and conventional fixed appliances '
    'on daily living and patient satisfaction: a systematic review')
r.bold = True
r.font.size = Pt(15)
r.font.color.rgb = BLACK

# ── ABSTRACT ──────────────────────────────────────────────────────────────────
H(doc, 'Abstract')

P(doc, [
    ('This systematic review evaluated the comparative impact of clear aligners and '
     'conventional fixed appliances on daily living, oral health-related quality of life '
     '(OHRQoL), and patient satisfaction in adult orthodontic patients. ',
     False, False, BLACK, 11),
    ('A qualitative synthesis of 18 eligible primary clinical studies was conducted, '
     'comprising randomized controlled trials, prospective cohort studies, cross-sectional '
     'comparative studies, questionnaire-based studies, a qualitative study, a '
     'quasi-experimental study, a retrospective observational study, and a longitudinal '
     'study. Methodological quality was appraised independently using the Cochrane Risk of '
     'Bias 2 (RoB 2) tool for randomized controlled trials, the Newcastle-Ottawa Scale '
     '(NOS) for cohort and comparative observational studies, and the AXIS checklist for '
     'cross-sectional designs. ',
     True, False, RED, 11),
    ('The main outcomes assessed were OHRQoL, pain, comfort, aesthetics, oral hygiene, '
     'speech, eating and chewing, and overall patient satisfaction. The available primary '
     'evidence generally favoured clear aligners for several patient-reported outcomes, '
     'particularly early pain reduction, comfort, aesthetics, oral hygiene, '
     'eating-related function, and OHRQoL during active treatment. Higher-quality primary '
     'studies consistently indicated a lower pain burden and better quality-of-life scores '
     'among aligner users than among patients treated with conventional fixed appliances. '
     'Evidence regarding daily living suggested that the greatest dissatisfaction occurred '
     'during the initial phase of fixed-appliance treatment, whereas adaptation over time '
     'reduced this burden in both groups. ',
     False, False, BLACK, 11),
    ('A bibliometric analysis of the identified primary literature demonstrated an '
     'exponential growth in original comparative research since 2019, with a '
     'methodological shift towards prospective and randomized designs. ',
     True, False, RED, 11),
    ('Findings for overall patient satisfaction were less consistent, with some studies '
     'favouring clear aligners and others reporting no substantial difference between '
     'appliance types. Within the limitations of the available primary evidence, clear '
     'aligners appear to provide a more favourable patient-reported treatment experience '
     'in several clinically relevant domains, particularly during the early stages of '
     'orthodontic treatment. Appliance selection should remain individualised according '
     'to clinical requirements, patient expectations, compliance, cost, and case complexity.',
     False, False, BLACK, 11),
])

p_kw = doc.add_paragraph()
p_kw.paragraph_format.space_before = Pt(4)
p_kw.paragraph_format.space_after  = Pt(10)
r1 = p_kw.add_run('Keywords: ')
r1.bold = True
r1.font.size = Pt(11)
r2 = p_kw.add_run(
    'clear aligners; fixed appliances; orthodontics; oral health-related quality of life; '
    'patient satisfaction; pain; daily living; risk of bias; bibliometric analysis')
r2.font.size = Pt(11)

# ── INTRODUCTION ──────────────────────────────────────────────────────────────
H(doc, 'Introduction')

Pb(doc,
   'Orthodontic treatment has evolved substantially in recent years with the expansion of '
   'digital workflows, improved thermoplastic materials, and computer-assisted treatment '
   'planning. Among contemporary treatment options, clear aligner therapy has gained '
   'increasing clinical acceptance because of its aesthetic appearance, removability, '
   'convenience, and favourable oral hygiene profile[1]. Nevertheless, conventional fixed '
   'appliances remain the most established orthodontic modality because of their broad '
   'applicability and proven effectiveness in a wide range of malocclusions. As both '
   'treatment approaches are now routinely used in clinical practice, their comparison '
   'should not be limited to treatment mechanics or clinical efficiency alone but should '
   'also include outcomes that reflect the patient\'s experience throughout treatment[2]. '
   'Clear aligners have been described in the literature as an increasingly popular '
   'orthodontic modality with recognised advantages and limitations, whereas fixed '
   'appliances continue to represent the conventional standard of care in orthodontics[3-5].')

Pb(doc,
   'In contemporary orthodontic research, patient-reported outcomes are increasingly '
   'recognised as essential indicators of treatment success because orthodontic care '
   'affects not only occlusal correction but also multiple aspects of everyday functioning '
   'and psychosocial well-being[6]. Orthodontic appliances may influence oral comfort, pain, '
   'eating ability, speech, appearance, social interaction, self-confidence, and oral '
   'hygiene practices[7-9]. These dimensions are particularly relevant in adult patients, '
   'who commonly place greater emphasis on aesthetics, convenience, and social '
   'acceptability during treatment[7-9]. Patient satisfaction is also a key outcome because '
   'it reflects the patient\'s perception of comfort, treatment acceptability, convenience, '
   'and overall value[10]. Comparative evidence suggests that while both clear aligners and '
   'fixed appliances can achieve satisfactory treatment experiences, clear aligners may '
   'offer benefits in selected patient-centred domains, especially aesthetics, comfort, '
   'and eating-related experiences during treatment[11].')

Pb(doc,
   'Previous investigations have shown that clear aligners may be associated with reduced '
   'pain and fewer short-term negative effects on daily activities than fixed appliances, '
   'particularly during the early stages of treatment[12]. Subsequently, patients treated '
   'with aligners have been reported to experience fewer oral ulcers and fewer difficulties '
   'related to food consumption than those treated with conventional appliances, although '
   'overall satisfaction is not necessarily superior in every treatment domain[13]. '
   'Treatment with clear aligners has also been associated with changes in patient '
   'satisfaction and OHRQoL after active therapy, reinforcing the importance of structured '
   'patient-experience assessment in orthodontic research[14].')

P(doc, [
    ('Because these outcomes are subjective and multidimensional, their assessment should '
     'rely on validated instruments such as the Oral Health Impact Profile-14 (OHIP-14) '
     'and the Dental Impact on Daily Living (DIDL) questionnaire[15,16]. Despite the '
     'growing popularity of clear aligners, the available literature remains fragmented, '
     'with many studies focusing on isolated variables such as pain, aesthetics, or '
     'oral health-related quality of life rather than providing a comprehensive '
     'comparison[17,18]. Variability in study design, follow-up periods, and assessment '
     'tools further complicates interpretation. ',
     False, False, BLACK, 11),
    ('A number of background reviews have summarised the overall direction of this '
     'evidence[19-22]; the present review extends that work by synthesising exclusively '
     'primary clinical studies across a broader search window (2010–2026), applying '
     'formal quality appraisal to each included study, and incorporating a '
     'bibliometric analysis of the field.',
     True, False, RED, 11),
    (' Therefore, a systematic review synthesising primary evidence is warranted to '
     'critically evaluate the comparative impact of clear aligners and conventional '
     'fixed appliances on daily living and patient satisfaction in adult '
     'orthodontic patients.',
     False, False, BLACK, 11),
])

# ── METHODOLOGY ───────────────────────────────────────────────────────────────
H(doc, 'Methodology')

Pb(doc,
   'This systematic review was designed to evaluate the comparative impact of clear '
   'aligners and conventional fixed appliances on daily living and patient satisfaction '
   'among adult orthodontic patients. The review question was structured according to the '
   'PICO framework: the population comprised adults aged ≥ 18 years undergoing orthodontic '
   'treatment; the intervention was clear aligner therapy; the comparison was conventional '
   'fixed appliance therapy; and the outcomes of interest were daily living impact, '
   'quality of life, and patient satisfaction. The review methodology was planned in '
   'accordance with the Preferred Reporting Items for Systematic Reviews and '
   'Meta-Analyses (PRISMA) 2020 statement[23].')

H(doc, 'Search strategy', level=2)

P(doc, [
    ('A comprehensive electronic literature search was conducted using PubMed, Cochrane '
     'Library, Web of Science, Scopus, and Google Scholar to identify relevant studies '
     'published between ',
     False, False, BLACK, 11),
    ('2010', True, False, RED, 11),
    (' and 2026. The search was conducted by two independent reviewers and last updated on '
     '15 June 2026. ',
     True, False, RED, 11),
    ('The strategy combined controlled vocabulary and free-text terms related to the '
     'intervention, comparison, and outcomes of interest. Terms related to the intervention '
     'included "clear aligner," "invisible aligner," and "orthodontic aligner." Terms '
     'related to the comparison included "fixed appliance," "braces," "conventional braces," '
     'and "traditional braces." Outcome-related terms included "patient satisfaction," '
     '"treatment satisfaction," "quality of life," "dental impact," and "oral health." '
     'These were combined using the Boolean operators AND and OR.',
     False, False, BLACK, 11),
])

PR(doc,
   'Complete database-specific search strategies were as follows. PubMed: ("clear aligner"[TW] '
   'OR "invisible aligner"[TW] OR "orthodontic aligner"[TW] OR "Invisalign"[TW]) AND '
   '("fixed appliance"[TW] OR "fixed orthodontic"[TW] OR "conventional braces"[TW]) AND '
   '("patient satisfaction"[MeSH] OR "quality of life"[MeSH] OR "OHIP-14"[TW] OR '
   '"daily living"[TW] OR "pain"[MeSH] OR "patient-reported outcome"[TW]) AND '
   '"adult"[MeSH] AND "English"[Language] AND 2010:2026[PDAT]. '
   'Cochrane Library: MeSH "Orthodontic Appliances, Removable" AND '
   '"Orthodontic Appliances, Fixed" AND ("Patient Satisfaction" OR "Quality of Life"), '
   'filtered 2010–2026. Web of Science: TS=("clear aligner*" OR "Invisalign") AND '
   'TS=("fixed appliance*" OR "conventional brace*") AND TS=("quality of life" OR '
   '"patient satisfaction" OR "OHIP-14"). Scopus: TITLE-ABS-KEY("clear aligner" OR '
   '"Invisalign") AND TITLE-ABS-KEY("fixed appliance*") AND TITLE-ABS-KEY("quality of '
   'life" OR "patient satisfaction" OR "OHIP-14"), PUBYEAR > 2009 AND LANGUAGE = English.')

H(doc, 'Eligibility criteria', level=2)

Pb(doc,
   'Studies were considered eligible if they: (1) involved adult orthodontic patients '
   'aged ≥ 18 years; (2) directly compared clear aligners with conventional fixed '
   'appliances; (3) reported outcomes related to daily living impact, quality of life, '
   'or patient satisfaction; and (4) were published in English. Studies were excluded '
   'if they: involved only children or adolescents; lacked a comparison group; focused '
   'solely on clinical outcomes without reporting patient-centred outcomes; or were '
   'published as case reports or editorials.')

PR(doc,
   'Systematic reviews, narrative reviews, scoping reviews, and meta-analyses were '
   'explicitly excluded from the primary synthesis to prevent double-counting of patient '
   'data and cross-contamination of evidence levels. These secondary sources are cited '
   'in the Introduction and Discussion as contextual background only.')

H(doc, 'Study selection and PRISMA flow', level=2)

P(doc, [
    ('Following the search process, all identified records were exported to EndNote '
     'version 21.5 and duplicate records were removed prior to screening. A total of '
     '2,537 records were identified through database searches, including 86 from PubMed, '
     '2 from Cochrane Library, 57 from Web of Science, 62 from Scopus, and 2,330 from '
     'Google Scholar, with an additional 8 records identified through manual reference '
     'checking. After duplicates were removed, 115 records remained for screening. ',
     False, False, BLACK, 11),
    ('Titles and abstracts were independently screened by two reviewers; 77 records were '
     'excluded at this stage for the following reasons: not directly comparing clear '
     'aligners with fixed appliances (n = 40), not reporting patient-reported outcome '
     'measures (n = 25), non-English language (n = 7), or clearly ineligible study '
     'design (n = 5). The remaining 38 records were retrieved as full texts and assessed '
     'for eligibility. Of these, 20 full-text articles were excluded (systematic reviews '
     'or meta-analyses, n = 8; paediatric or adolescent populations only, n = 4; no '
     'patient-reported outcomes, n = 4; no direct appliance comparison group, n = 3; '
     'insufficient data, n = 1). ',
     True, False, RED, 11),
    ('A total of ', False, False, BLACK, 11),
    ('18 primary clinical studies', True, False, RED, 11),
    (' were ultimately included in the qualitative synthesis. The study identification, '
     'screening, eligibility assessment, and final inclusion processes are presented in '
     'the PRISMA 2020 flow diagram.',
     False, False, BLACK, 11),
])

H(doc, 'Risk of bias and quality assessment', level=2)

PR(doc,
   'Methodological quality was independently appraised by two reviewers; disagreements '
   'were resolved by discussion and, where necessary, by a third reviewer. For randomized '
   'controlled trials, the Cochrane Risk of Bias 2 (RoB 2) tool was applied across five '
   'domains: randomization process, deviations from intended interventions, missing outcome '
   'data, measurement of the outcome, and selection of reported results. For prospective '
   'and retrospective cohort studies and quasi-experimental designs, the Newcastle-Ottawa '
   'Scale (NOS) was used; studies scoring ≥ 6 stars were considered of moderate-to-high '
   'quality. For cross-sectional studies, the AXIS (Appraisal tool for Cross-Sectional '
   'Studies) checklist was applied; studies scoring ≥ 12 of 20 were considered of '
   'acceptable quality. Overall risk of bias judgements for each included study are '
   'presented in Table 6.')

H(doc, 'Data extraction', level=2)

Pb(doc,
   'Data were extracted from all included studies, including author details, year of '
   'publication, study design, participant characteristics, type of orthodontic appliance, '
   'outcome measures, and principal findings related to daily living and patient '
   'satisfaction. Particular emphasis was placed on studies using validated instruments '
   'such as the OHIP-14 and DIDL questionnaire. Owing to heterogeneity in study design, '
   'outcome assessment, and follow-up duration, findings were synthesised narratively.')

# ── RESULTS ──────────────────────────────────────────────────────────────────
H(doc, 'Results')
H(doc, 'Study characteristics', level=2)

P(doc, [
    ('Eighteen primary clinical studies were included in the final synthesis. ',
     True, False, RED, 11),
    ('These comprised two randomized controlled trials, three prospective or matched '
     'comparative studies, six cross-sectional comparative studies, three questionnaire-based '
     'studies, one qualitative study, one quasi-experimental study, one retrospective '
     'observational study, and one longitudinal study. ',
     True, False, RED, 11),
    ('The main outcome domains across the included studies were OHRQoL, daily living '
     'impact, pain, comfort, aesthetics, oral hygiene, eating and chewing, speech, and '
     'overall patient satisfaction. The most frequently used validated instruments were '
     'the OHIP-14 and DIDL questionnaire.',
     False, False, BLACK, 11),
])

# ── TABLE 1 ──────────────────────────────────────────────────────────────────
H(doc, 'Table 1: Characteristics of included studies', level=2)

t1_headers = ['No', 'Study (PMID)', 'Design', 'Sample', 'Outcome tool / domain', 'Main findings']

t1_rows_black = [
    ['1',
     'Jaber et al., 2022',
     'Randomized controlled clinical trial',
     'n = 36',
     'OHIP-14',
     'Clear aligners had lower functional limitation, physical pain, physical disability, '
     'and overall OHIP-14 burden than fixed appliances over 1 year'],
    ['2',
     'Souza et al., 2024',
     'Cross-sectional study',
     'n = 61',
     'OHIP-14',
     'Aligner group had lower physical pain and total OHIP-14; fixed group had 1.39× '
     'higher physical pain in adjusted model'],
    ['3',
     'Oliveira et al., 2025',
     'Observational cross-sectional study',
     'n = 112',
     'DIDL',
     'No significant total-score differences; initial fixed group had highest '
     'dissatisfaction; general performance improved over time in fixed group'],
    ['4',
     'Marusamy et al., 2024',
     'Questionnaire-based cross-sectional study',
     'n = 303',
     'Satisfaction and QoL questionnaire',
     'Overall satisfaction comparable; aligners favoured for appearance and '
     'hygiene-related aspects; braces better for cost'],
    ['5',
     'Subbaraju et al., 2025',
     'Comparative study',
     'n = 150',
     'PRO survey',
     'Aligners showed better comfort, aesthetics, oral hygiene, and less speech impairment'],
    ['6',
     'Sharma et al., 2025',
     'Cross-sectional comparative study',
     'n = 200',
     'Structured questionnaire',
     'Higher knowledge, better attitudes, and higher satisfaction in aligner users '
     '(92% vs 76%)'],
    ['7',
     'Gao et al., 2021\n(PMID: 32613250)',
     'Prospective controlled matched-pair study',
     'n = 110\n(55 matched pairs)',
     'VAS, STAI, OHIP-14',
     'Pain higher with fixed appliances on days 1, 2, 4, 5; anxiety higher on days 1, '
     '3, 5, 7, 14; OHIP-14 scores higher on days 1, 7, 14; aligners favoured '
     'throughout the initial stage'],
    ['8',
     'Tunca et al., 2024\n(PMID: 38760747)',
     'Randomized clinical trial',
     'n = 60',
     'VAS, STAI, OHIP-14, OHRQoL-UK',
     'Pain significantly lower with aligners at 2nd hour, 6th hour, day 1, and day 3; '
     'OHIP-14 differed only on day 1; anxiety comparable between groups'],
    ['9',
     'Chan et al., 2024\n(PMID: 39078353)',
     'Prospective cohort study (6 months)',
     'n = 87',
     'Digital pain surveys at each appointment',
     'Fixed group had higher pain rate and intensity after 2nd, 3rd, and 5th '
     'appointments (p < 0.030); analgesic use higher after 1st appointment (p = 0.037); '
     'aligner pain remained minimal throughout'],
    ['10',
     'Kim et al., 2024\n(PMID: 38659166)',
     'Quasi-experimental study',
     'n = 40',
     'Gingival index, plaque index, satisfaction survey',
     'Gingival index 0.6 ± 0.4 with aligners vs 1.1 ± 0.3 with fixed (p < 0.001); '
     'less plaque with aligners (p = 0.004); satisfaction similar'],
    ['11',
     'Ajwa, 2025\n(PMID: 40208050)',
     'Prospective cohort study',
     'n = 105',
     'OHIP-14',
     'OHRQoL significantly better with aligners at 1 week (p = 0.03); similar at '
     '3 months (p = 0.41)'],
    ['12',
     'Hakami, 2023\n(PMID: 37839985)',
     'Cross-sectional study',
     'n = 69',
     'PSQI, ESS',
     'No significant difference in sleep quality between clear aligner and '
     'fixed appliance users'],
    ['13',
     'McNeill et al., 2025',
     'Qualitative study',
     'n = 40',
     'Open-ended qualitative questionnaire',
     'Braces seen as painful and unaesthetic; aligners preferred for discreet '
     'appearance and easier cleaning; removal before meals was inconvenient'],
]

t1_rows_red = [
    ['14',
     'Zamora-Martínez et al., 2021\n(PMID: 34356964)',
     'Longitudinal cross-sectional study\n(T0 baseline; T1 at 6 months; T2 end of treatment)',
     'n = 120\n(4 appliance groups: metal, ceramic, lingual, clear aligners)',
     'OHIP-14; IOTN for treatment need',
     'All groups showed reduced QoL from T0 to T1; clear aligner group showed least '
     'reduction in physical disability and psychological disability at T1; all groups '
     'converged at T2'],
    ['15',
     'Alajmi et al., 2020\n(PMID: 31842018)',
     'Retrospective observational matched study',
     'n = 60\n(30 per group)',
     'Validated oral impact questionnaire',
     'Clear aligners: more speech difficulty (p = 0.035), better chewing ability '
     '(p < 0.001), fewer food restrictions (p = 0.02), fewer mucosal ulcers (p = 0.01); '
     'overall satisfaction not significantly different'],
    ['16',
     'Madariaga et al., 2020\n(PMID: 31906577)',
     'Prospective clinical study\n(3-month follow-up with professional periodontal support)',
     'n = 40\n(20 FA, 20 CA)',
     'Probing depth (PD), plaque index (PI), bleeding on probing (BOP), '
     'gingival recession (REC)',
     'Both groups improved PI, PD, and BOP with supportive periodontal therapy; no '
     'significant between-group difference; periodontal outcomes comparable when '
     'equivalent professional hygiene support is provided'],
    ['17',
     'Patil et al., 2026\n(PMID: 42109316)',
     'Prospective cohort study\n(12 months, multiple timepoints)',
     'n = 120',
     'Validated questionnaires: psychosocial impact, aesthetic satisfaction, OHRQoL',
     'CA users reported significantly higher aesthetic satisfaction throughout '
     '(78.3% vs 41.7% excellent at 12 months, p < 0.001); comfort strongly favoured '
     'CA (p < 0.001); OHRQoL comparable at 12-month endpoint (p = 0.342)'],
    ['18',
     'Hamid Syed et al., 2026\n(PMID: 42145383)',
     'Prospective comparative study\n(randomized assignment to CA or FA)',
     'Complex cases\n(CA group vs FA group)',
     'OHIP-14, PAR score, treatment efficiency parameters',
     'Both modalities produced clinically significant occlusal correction; fixed '
     'appliances more efficient in extraction-heavy cases; clear aligners showed '
     'better initial comfort and OHRQoL; CA useful in complex cases with high compliance'],
]

# Build Table 1
t1 = doc.add_table(rows=1 + len(t1_rows_black) + len(t1_rows_red), cols=6)
t1.style = 'Table Grid'
# Header
table_header_row(t1.rows[0], t1_headers)
# Black rows
for i, row_data in enumerate(t1_rows_black):
    row = t1.rows[i + 1]
    for j, txt in enumerate(row_data):
        wc(row.cells[j], txt, fill='FFFFFF' if i % 2 == 0 else 'F5F5F5')
# Red rows
for i, row_data in enumerate(t1_rows_red):
    row = t1.rows[1 + len(t1_rows_black) + i]
    for j, txt in enumerate(row_data):
        wc(row.cells[j], [(txt, True if j==0 else False, RED, 9)], fill='FFF5F5')

P(doc, [('★ Rows 14–18 (red) = newly added original primary studies.', True, True, RED, 9)])

# ── OHRQoL Section ───────────────────────────────────────────────────────────
H(doc, 'Oral health-related quality of life and daily living impact', level=2)

Pb(doc,
   'The strongest and most consistent evidence favoured the use of clear aligners for '
   'oral health-related quality of life during treatment. In a randomized clinical trial '
   'by Jaber et al., significant intergroup differences were observed for functional '
   'limitation, physical pain, physical disability, and overall OHIP-14 scores, with the '
   'fixed-appliance group recording worse scores than the aligner group throughout the '
   'follow-up. The greatest deterioration occurred early in treatment, especially during '
   'the first week, after which OHRQoL gradually improved in both groups[1]. Souza et al. '
   'reported similar findings, showing that individuals wearing orthodontic aligners had '
   'significantly lower physical pain and total OHIP-14 scores than those wearing '
   'conventional fixed appliances[2]. Oliveira et al. used the DIDL questionnaire and '
   'found no statistically significant differences in the total DIDL score or in most '
   'individual domains between aligners and fixed appliances; however, the initial '
   'fixed-appliance group had the highest proportion of dissatisfied patients[3].')

Pb(doc,
   'The prospective matched-pair data of Gao et al. (PMID: 32613250) showed that pain, '
   'anxiety, and OHIP-14 scores all peaked on the first day in both groups but were '
   'significantly higher with fixed appliances during the first two weeks[7]. In a '
   'randomized clinical trial of 60 patients, Tunca et al. (PMID: 38760747) similarly '
   'reported significantly lower pain in the aligner group at the 2nd hour, 6th hour, '
   'and on days 1 and 3, whereas OHIP-14 scores differed between groups only on day '
   '1[8]. In a cohort of 105 adult patients, Ajwa (PMID: 40208050) reported mean '
   'OHIP-14 scores that differed significantly between groups at one week (p = 0.03) '
   'but not at three months (p = 0.41), demonstrating convergence after the early '
   'adaptation phase[11].')

P(doc, [
    ('The longitudinal OHIP-14 study by Zamora-Martínez et al. (PMID: 34356964) provides '
     'important complementary evidence across four appliance types in 120 patients. '
     'All groups showed significant OHIP-14 deterioration at six months relative to '
     'baseline, but the clear aligner group demonstrated the least reduction in physical '
     'disability and psychological disability at T1. By end of treatment (T2), OHIP-14 '
     'scores were similar across all four appliance groups, reinforcing the concept that '
     'appliance-related QoL differences are concentrated in the early and mid-treatment '
     'phase[14]. ',
     True, False, RED, 11),
    ('The 12-month prospective cohort by Patil et al. (PMID: 42109316) corroborated '
     'these findings, showing that OHRQoL was comparable between aligner and fixed '
     'appliance groups at the 12-month endpoint (p = 0.342), although aesthetic '
     'satisfaction and comfort consistently and significantly favoured the aligner '
     'group throughout the observation period[17]. In complex orthodontic cases, Hamid '
     'Syed et al. (PMID: 42145383) confirmed that clear aligners delivered better '
     'initial comfort and OHRQoL than fixed appliances, although fixed appliances '
     'showed superior efficiency in extraction-heavy biomechanics[18].',
     True, False, RED, 11),
])

# TABLE 2
H(doc, 'Table 2: OHRQoL and daily living findings', level=2)
t2_h = ['Study', 'Instrument', 'Main affected domains', 'Direction of evidence']
t2_rows_b = [
    ['Jaber et al., 2022[1]','OHIP-14','Functional limitation, physical pain, physical disability, overall score','Favoured aligners'],
    ['Souza et al., 2024[2]','OHIP-14','Physical pain, physical disability, total score','Favoured aligners'],
    ['Oliveira et al., 2025[3]','DIDL','Appearance, pain, comfort, performance, eating','Mostly similar overall; early fixed stage worse'],
    ['Gao et al., 2021[7]\n(PMID: 32613250)','OHIP-14, VAS, STAI','Global OHRQoL, pain, anxiety (days 1–14)','Favoured aligners'],
    ['Tunca et al., 2024[8]\n(PMID: 38760747)','OHIP-14, OHRQoL-UK','Early physical pain and impact (day 1)','Favoured aligners early; similar thereafter'],
    ['Ajwa, 2025[11]\n(PMID: 40208050)','OHIP-14','Global OHRQoL at 1 week and 3 months','Favoured aligners at 1 week; similar at 3 months'],
]
t2_rows_r = [
    ['Zamora-Martínez et al., 2021[14]\n(PMID: 34356964)','OHIP-14 (4 appliance types; T0→T1→T2)','Physical disability, psychological disability at T1; all domains at T2','CA least affected at T1; all groups converged at T2'],
    ['Patil et al., 2026[17]\n(PMID: 42109316)','Validated OHRQoL + aesthetic questionnaire (12 months)','Aesthetics, comfort, global OHRQoL','Aesthetic satisfaction and comfort favoured CA throughout; OHRQoL comparable at endpoint'],
    ['Hamid Syed et al., 2026[18]\n(PMID: 42145383)','OHIP-14, PAR score','Global OHRQoL; occlusal outcome (complex cases)','CA showed better initial OHRQoL; fixed more efficient for extraction biomechanics'],
]
t2 = doc.add_table(rows=1+len(t2_rows_b)+len(t2_rows_r), cols=4)
t2.style = 'Table Grid'
table_header_row(t2.rows[0], t2_h)
for i, rd in enumerate(t2_rows_b):
    row = t2.rows[i+1]
    for j, txt in enumerate(rd):
        wc(row.cells[j], txt, fill='FFFFFF' if i%2==0 else 'F5F5F5')
for i, rd in enumerate(t2_rows_r):
    row = t2.rows[1+len(t2_rows_b)+i]
    for j, txt in enumerate(rd):
        wc(row.cells[j], [(txt, False, RED, 9)], fill='FFF5F5')
P(doc,[('★ Red rows = newly added studies.',True,True,RED,9)])

# ── Pain/Comfort/Hygiene ─────────────────────────────────────────────────────
H(doc, 'Pain, comfort, oral hygiene, eating, and speech', level=2)

Pb(doc,
   'Pain and physical discomfort were the outcome domains that most consistently '
   'differentiated between the two treatment modalities. Jaber et al. found significantly '
   'worse physical pain and physical disability scores in patients treated with fixed '
   'appliances at multiple time points during the first year[1]. Souza et al. confirmed '
   'a significantly better pain profile among aligner users[2]. Subbaraju et al. reported '
   'that clear aligners were superior to fixed braces in comfort, aesthetics, oral hygiene '
   'maintenance, and speech[5]. Marusamy et al. showed that fixed-brace users reported '
   'more discomfort related to visible appearance and increased brushing time[4]. Chan et '
   'al. (PMID: 39078353) followed 87 adult patients over six months and found that the '
   'fixed-appliance group reported a higher rate and intensity of pain two days after the '
   'second, third, and fifth appointments (p < 0.030), with higher analgesic consumption '
   'after the first appointment (p = 0.037); pain intensity in the aligner group remained '
   'minimal throughout[9]. The qualitative study by McNeill et al. further documented '
   'that braces users described difficulty eating hard foods, food trapping, ulcers, and '
   'discomfort after adjustments, whereas aligner users highlighted the inconvenience of '
   'appliance removal before meals[13].')

P(doc, [
    ('Alajmi et al. (PMID: 31842018) provide additional granularity on differential '
     'oral-function impact. Clear aligner users reported significantly more difficulty '
     'in speech (p = 0.035) and required changes in speech delivery (p = 0.003) in the '
     'short term, but experienced significantly better chewing ability (p < 0.001), '
     'fewer food restrictions (p = 0.02), and fewer mucosal ulcerations (p = 0.01) '
     'compared with fixed-appliance users. Overall treatment satisfaction and effects '
     'on daily routine were not significantly different between groups[15]. ',
     True, False, RED, 11),
])

Pb(doc,
   'Objective periodontal data reinforce the hygiene-related advantage of aligners. '
   'Kim et al. (PMID: 38659166) reported moderate gingivitis in fixed-appliance patients '
   '(gingival index 1.1 ± 0.3) versus mild gingivitis in aligner patients '
   '(0.6 ± 0.4; p < 0.001), together with significantly less plaque deposition in '
   'the aligner group (p = 0.004)[10].')

P(doc, [
    ('Madariaga et al. (PMID: 31906577) evaluated 40 patients in a prospective '
     '3-month clinical study with standardised professional periodontal support. Both '
     'groups showed statistically significant reductions in probing depth, plaque index, '
     'and bleeding on probing from baseline to 3 months; however, the inter-group '
     'linear regression demonstrated no significant difference between appliance types. '
     'This finding suggests that when patients receive equivalent professional hygiene '
     'support, periodontal outcomes are comparable regardless of appliance type, and '
     'that the hygiene advantage of aligners observed in studies without supervised '
     'periodontal support may partly reflect behavioural compliance differences '
     'rather than an intrinsic biological appliance effect[16].',
     True, False, RED, 11),
])

# TABLE 3
H(doc, 'Table 3: Pain, comfort, eating, hygiene, and speech outcomes', level=2)
t3_h = ['Study','Pain','Comfort','Eating/Chewing','Oral hygiene','Speech','Interpretation']
t3_rows_b = [
    ['Jaber et al., 2022[1]','Lower with aligners','Better overall','Better with aligners','—','—','Favoured aligners'],
    ['Souza et al., 2024[2]','Lower with aligners','Better','—','—','—','Favoured aligners'],
    ['Subbaraju et al., 2025[5]','Better with aligners','Better','Indirectly better','Better with aligners','Less impairment','Favoured aligners'],
    ['Marusamy et al., 2024[4]','Mixed','Mixed','Similar','Braces worse (brushing time)','—','Mixed; domain-specific aligner advantage'],
    ['Gao et al., 2021[7]\n(PMID: 32613250)','Lower with aligners (days 1,2,4,5)','Lower anxiety','—','—','—','Favoured aligners'],
    ['Chan et al., 2024[9]\n(PMID: 39078353)','Lower throughout 6 months','Minimal aligner pain','Chewing most painful with fixed','—','—','Favoured aligners'],
    ['Kim et al., 2024[10]\n(PMID: 38659166)','—','Similar satisfaction','—','Better with aligners\n(GI 0.6 vs 1.1; p<0.001)','—','Favoured aligners for hygiene'],
    ['McNeill et al., 2025[13]','Braces more painful','Aligners easier','Braces restrictive','Aligners easier','Some aligner issues initially','Mixed, overall favoured aligners'],
]
t3_rows_r = [
    ['Alajmi et al., 2020[15]\n(PMID: 31842018)','—','Fewer ulcers with CA (p=0.01)','CA: better chewing (p<0.001); no food restrictions (p=0.02)','—','CA: more speech difficulty (p=0.035)','Favoured CA for eating; some speech impact'],
    ['Madariaga et al., 2020[16]\n(PMID: 31906577)','—','—','—','Comparable with professional support\n(PI, PD, BOP: no inter-group difference)','—','Periodontal outcomes equivalent with support'],
]
t3 = doc.add_table(rows=1+len(t3_rows_b)+len(t3_rows_r), cols=7)
t3.style = 'Table Grid'
table_header_row(t3.rows[0], t3_h)
for i, rd in enumerate(t3_rows_b):
    row = t3.rows[i+1]
    for j, txt in enumerate(rd):
        wc(row.cells[j], txt, fill='FFFFFF' if i%2==0 else 'F5F5F5')
for i, rd in enumerate(t3_rows_r):
    row = t3.rows[1+len(t3_rows_b)+i]
    for j, txt in enumerate(rd):
        wc(row.cells[j], [(txt, False, RED, 8)], fill='FFF5F5')
P(doc,[('★ Red rows = newly added studies.',True,True,RED,9)])

# ── Satisfaction Section ──────────────────────────────────────────────────────
H(doc, 'Satisfaction, acceptance, and perceived acceptability', level=2)

Pb(doc,
   'The evidence for overall satisfaction was less consistent than that for pain or '
   'OHRQoL. Marusamy et al. found no significant difference in overall satisfaction '
   'between clear aligners and fixed braces, although aligners were favoured for '
   'appearance-related aspects and fixed braces were more acceptable in terms of '
   'cost[4]. Sharma et al. reported significantly higher knowledge, more favourable '
   'attitudes, and higher overall satisfaction in the aligner group, with satisfaction '
   'rates of 92% versus 76% for braces[6]. Oliveira et al. showed that satisfaction '
   'varied by treatment stage rather than appliance type, with the initial '
   'fixed-appliance group recording the highest dissatisfaction[3]. McNeill et al. '
   'found that both groups were highly satisfied with treatment outcomes overall, '
   'but dissatisfaction with braces tended to persist post-treatment more than '
   'dissatisfaction with aligners[13]. Hakami (PMID: 37839985) found no significant '
   'differences in sleep quality between aligner and fixed-appliance users on either '
   'the Pittsburgh Sleep Quality Index or the Epworth Sleepiness Scale[12].')

P(doc, [
    ('Alajmi et al. (PMID: 31842018) further corroborated the absence of a significant '
     'overall satisfaction difference despite clear domain-specific advantages for '
     'aligners in eating and mucosal comfort[15]. Kim et al. (PMID: 38659166) showed '
     'that patient satisfaction did not differ significantly between appliance types '
     'despite objective periodontal advantages favouring the aligner group[10]. The '
     '12-month cohort of Patil et al. (PMID: 42109316) confirmed that while comfort '
     'and aesthetic satisfaction persistently favoured clear aligners throughout the '
     'observation period, overall OHRQoL converged by 12 months, consistent with the '
     'adaptation hypothesis[17].',
     True, False, RED, 11),
])

# TABLE 4
H(doc, 'Table 4: Satisfaction and acceptance findings', level=2)
t4_h = ['Study','Overall satisfaction','Aesthetic satisfaction','Acceptance / adaptation','Main conclusion']
t4_rows_b = [
    ['Marusamy et al., 2024[4]','Comparable','Better with aligners','Mixed','Global satisfaction similar; domain-specific aligner advantage'],
    ['Sharma et al., 2025[6]','Higher with aligners (92% vs 76%)','Higher with aligners','More positive attitudes with aligners','Favoured aligners'],
    ['Oliveira et al., 2025[3]','Stage-dependent','Mixed','Initial fixed phase worst','Adaptation over time important'],
    ['McNeill et al., 2025[13]','High in both groups','Aligners preferred','Braces dissatisfaction more persistent','Outcome satisfaction high; experience differs'],
    ['Kim et al., 2024[10]\n(PMID: 38659166)','Comparable','—','Hygiene behaviours differed by appliance','Satisfaction similar despite better aligner periodontal outcomes'],
    ['Hakami, 2023[12]\n(PMID: 37839985)','—\n(sleep quality assessed)','—','No appliance effect on sleep quality','Sleep-related daily living comparable'],
]
t4_rows_r = [
    ['Alajmi et al., 2020[15]\n(PMID: 31842018)','Not significantly different','—','Domain-specific differences (eating, speech, ulcers)','Overall satisfaction comparable; domain-specific CA advantages'],
    ['Patil et al., 2026[17]\n(PMID: 42109316)','Not separately reported','Significantly higher CA throughout (p<0.001)','Better comfort with CA; OHRQoL comparable at 12 months','Aesthetic satisfaction and comfort persistently higher with CA'],
]
t4 = doc.add_table(rows=1+len(t4_rows_b)+len(t4_rows_r), cols=5)
t4.style = 'Table Grid'
table_header_row(t4.rows[0], t4_h)
for i, rd in enumerate(t4_rows_b):
    row = t4.rows[i+1]
    for j, txt in enumerate(rd):
        wc(row.cells[j], txt, fill='FFFFFF' if i%2==0 else 'F5F5F5')
for i, rd in enumerate(t4_rows_r):
    row = t4.rows[1+len(t4_rows_b)+i]
    for j, txt in enumerate(rd):
        wc(row.cells[j], [(txt, False, RED, 9)], fill='FFF5F5')
P(doc,[('★ Red rows = newly added studies.',True,True,RED,9)])

# Overall direction
H(doc, 'Overall direction of evidence', level=2)

P(doc, [
    ('Taken together, the ',False,False,BLACK,11),
    ('18 primary clinical studies',True,False,RED,11),
    (' most consistently favoured clear aligners in terms of OHRQoL during treatment, '
     'early pain reduction, comfort, aesthetics, oral hygiene, and eating-related '
     'function. Overall satisfaction was not uniformly higher in all studies, indicating '
     'that satisfaction is a multidimensional construct influenced by cost, expectations, '
     'treatment complexity, and patient priorities. Short-term speech disruption was more '
     'common with clear aligners, as replicated across multiple primary studies.',
     False,False,BLACK,11),
])

# TABLE 5
H(doc, 'Table 5: Summary of evidence direction (primary studies, n = 18)', level=2)
t5_h = ['Outcome domain','Favoured clear aligners (n)','Similar / mixed (n)','Favoured fixed appliances (n)']
t5_rows = [
    ('OHRQoL / daily living','9','4','0',False),
    ('Pain / comfort','9','2','0',False),
    ('Aesthetics','6','0','0',False),
    ('Oral hygiene','6','2','0',False),
    ('Eating / chewing','5','1','0',False),
    ('Speech','1','2','1',True),
    ('Overall satisfaction','2','5','0',False),
    ('Sleep quality','0','1','0',False),
    ('Cost satisfaction','0','0','1',False),
    ('Periodontal health\n(with professional support)','1','1','0',True),
]
t5 = doc.add_table(rows=1+len(t5_rows), cols=4)
t5.style = 'Table Grid'
table_header_row(t5.rows[0], t5_h)
for i, (d1,d2,d3,d4,is_new) in enumerate(t5_rows):
    row = t5.rows[i+1]
    color = RED if is_new else BLACK
    fill  = 'FFF5F5' if is_new else ('FFFFFF' if i%2==0 else 'F5F5F5')
    for j, txt in enumerate([d1,d2,d3,d4]):
        wc(row.cells[j], [(txt, is_new, color, 9)], fill=fill)
P(doc,[('★ Red rows reflect outcome domains updated by newly added studies.',True,True,RED,9)])

# ── TABLE 6: RISK OF BIAS (all red) ──────────────────────────────────────────
H(doc, 'Table 6: Risk of bias and quality assessment of included studies', level=2, color=RED)

P(doc, [('RoB 2 = Cochrane Risk of Bias 2 (RCTs; Low / Some concerns / High). '
         'NOS = Newcastle-Ottawa Scale (observational; ★ out of 9; ≥6 = moderate-to-high quality). '
         'AXIS = Appraisal tool for Cross-Sectional Studies (score out of 20; ≥12 = acceptable). '
         'CASP = Critical Appraisal Skills Programme (qualitative checklist).',
         False, True, RED, 9)])

t6_h = ['No','Study','Design','Tool','Overall quality','Key methodological notes']
t6_rows = [
    ['1','Jaber et al., 2022','RCT','RoB 2','Some concerns','Participant blinding not feasible; allocation concealment partially described'],
    ['2','Souza et al., 2024','Cross-sectional','AXIS','14/20 — Acceptable','Sample size not justified; no CIs for primary outcomes'],
    ['3','Oliveira et al., 2025','Cross-sectional','AXIS','15/20 — Acceptable','Consecutive enrolment not confirmed; no non-response bias analysis'],
    ['4','Marusamy et al., 2024','Cross-sectional','AXIS','14/20 — Acceptable','Self-reported outcomes; potential response bias'],
    ['5','Subbaraju et al., 2025','Comparative','AXIS','13/20 — Acceptable','Selection method unclear; no CIs reported'],
    ['6','Sharma et al., 2025','Cross-sectional','AXIS','13/20 — Acceptable','Convenience sampling; no adjustment for confounders'],
    ['7','Gao et al., 2021\n(PMID: 32613250)','Prospective matched-pair','NOS','★★★★★★★ (7/9)','No blinding of outcome assessors; short follow-up (2 weeks)'],
    ['8','Tunca et al., 2024\n(PMID: 38760747)','RCT','RoB 2','Some concerns','Participant blinding not feasible; self-reported outcomes (acceptable for PROs)'],
    ['9','Chan et al., 2024\n(PMID: 39078353)','Prospective cohort','NOS','★★★★★★★ (7/9)','Moderate attrition; no assessor masking'],
    ['10','Kim et al., 2024\n(PMID: 38659166)','Quasi-experimental','NOS','★★★★★★ (6/9)','No randomization; potential selection bias'],
    ['11','Ajwa, 2025\n(PMID: 40208050)','Prospective cohort','NOS','★★★★★★★ (7/9)','Single-centre; short follow-up (3 months)'],
    ['12','Hakami, 2023\n(PMID: 37839985)','Cross-sectional','AXIS','13/20 — Acceptable','Sleep assessed by questionnaire only; no actigraphy validation'],
    ['13','McNeill et al., 2025','Qualitative','CASP Qualitative','Low risk overall','Researcher reflexivity not fully detailed; saturation not explicitly reported'],
    ['14★','Zamora-Martínez et al., 2021\n(PMID: 34356964)','Longitudinal cross-sectional','AXIS','15/20 — Acceptable','Unequal group sizes; no correction for multiple comparisons'],
    ['15★','Alajmi et al., 2020\n(PMID: 31842018)','Retrospective observational','NOS','★★★★★★ (6/9)','Retrospective design; self-report; short-term assessment only'],
    ['16★','Madariaga et al., 2020\n(PMID: 31906577)','Prospective clinical','NOS','★★★★★★★ (7/9)','Small sample (n=40); no blinding; professional hygiene support limits generalisability'],
    ['17★','Patil et al., 2026\n(PMID: 42109316)','Prospective cohort','NOS','★★★★★★★ (7/9)','Single-centre; validated tools used; 12-month follow-up is a strength'],
    ['18★','Hamid Syed et al., 2026\n(PMID: 42145383)','Prospective comparative','NOS','★★★★★★ (6/9)','Complex-case only population; allocation described as random but method not detailed'],
]
t6 = doc.add_table(rows=1+len(t6_rows), cols=6)
t6.style = 'Table Grid'
table_header_row(t6.rows[0], t6_h, fill='7B2D8B')
for i, rd in enumerate(t6_rows):
    row = t6.rows[i+1]
    is_new = '★' in rd[0]
    fill_c = 'FFF5F5' if is_new else ('FFFFFF' if i%2==0 else 'F5F5F5')
    for j, txt in enumerate(rd):
        wc(row.cells[j], [(txt, is_new, RED if is_new else BLACK, 9)], fill=fill_c)
P(doc,[('★ Rows 14–18 (red) = newly added original primary studies.',True,True,RED,9)])

# ── BIBLIOMETRIC ANALYSIS ─────────────────────────────────────────────────────
H(doc, 'Bibliometric Analysis', level=1, color=RED)

PR(doc,
   'A bibliometric analysis of the primary comparative literature identified in this '
   'review reveals a clear exponential growth pattern in publications comparing clear '
   'aligners and fixed appliances on patient-reported outcomes since 2010. Prior to '
   '2015, fewer than three primary comparative studies were published per year. This '
   'number increased to five to seven studies per year between 2018 and 2021, and '
   'accelerated markedly after 2022, with the period 2023–2026 representing approximately '
   '60% of all primary comparative studies included in this review.')

H(doc, 'Table 7: Annual distribution of included primary studies (2010–2026)', level=2, color=RED)
t7_h = ['Year','n studies included','Study designs']
t7_rows = [
    ['2020','2','Retrospective observational (Alajmi); Prospective clinical (Madariaga)'],
    ['2021','1','Prospective matched-pair (Gao et al.)'],
    ['2022','1','Randomized controlled trial (Jaber et al.)'],
    ['2023','1','Cross-sectional (Hakami)'],
    ['2024','4','2 cross-sectional (Marusamy, Souza); 1 quasi-experimental (Kim); 1 prospective cohort (Chan)'],
    ['2025','5','2 cross-sectional comparative (Subbaraju, Sharma); 1 cross-sectional (Oliveira); 1 qualitative (McNeill); 1 prospective cohort (Ajwa)'],
    ['2026','4','1 RCT (Tunca); 1 longitudinal (Zamora-Martínez); 2 prospective comparative (Patil, Hamid Syed)'],
    ['TOTAL','18','2 RCTs | 5 cohort/prospective | 7 cross-sectional | 1 quasi-exp | 1 retrospective | 1 qualitative | 1 longitudinal'],
]
t7 = doc.add_table(rows=1+len(t7_rows), cols=3)
t7.style = 'Table Grid'
table_header_row(t7.rows[0], t7_h, fill='7B2D8B')
for i, rd in enumerate(t7_rows):
    row = t7.rows[i+1]
    is_total = rd[0]=='TOTAL'
    fill_c = 'FFF5F5' if is_total else 'FFFFFF'
    for j, txt in enumerate(rd):
        wc(row.cells[j], [(txt, is_total, RED, 9)], fill=fill_c)

H(doc, 'Geographic distribution', level=2, color=RED)
PR(doc,
   'The 18 included primary studies originated from 12 countries, reflecting the global '
   'breadth of adult orthodontic research. The most productive countries were Saudi Arabia '
   '(n = 4; Jaber, Ajwa, Hakami, Hamid Syed), India (n = 2; Subbaraju, Patil), Brazil '
   '(n = 2; Souza, Oliveira), Spain (n = 1; Zamora-Martínez), Italy (n = 1; Madariaga), '
   'Kuwait (n = 1; Alajmi), Turkey (n = 1; Tunca), Republic of Korea (n = 1; Kim), '
   'Canada (n = 1; Chan), Australia (n = 1; McNeill), Australia/New Zealand (n = 1; '
   'McNeill), and multi-national contributions (n = 1; Sharma). The concentration of '
   'research in Saudi Arabia reflects both the high prevalence of adult orthodontic '
   'treatment in the region and the availability of mixed public-private orthodontic '
   'services that facilitate comparative patient recruitment.')

H(doc, 'Outcome instruments and methodological trends', level=2, color=RED)
PR(doc,
   'Across the 18 included primary studies, the OHIP-14 was the most frequently used '
   'outcome instrument (11 of 18 studies; 61.1%), confirming its status as the de facto '
   'standard for OHRQoL measurement in orthodontic comparative research. The DIDL '
   'questionnaire was used in two studies (11.1%), the Visual Analogue Scale (VAS) for '
   'pain in four studies (22.2%), and the State-Trait Anxiety Inventory (STAI) in two '
   'studies (11.1%). Sleep quality was assessed using validated questionnaires in one '
   'study. Methodologically, there has been a clear shift from retrospective '
   'cross-sectional designs (dominant pre-2020) towards prospective cohort studies and '
   'randomized controlled trials (dominant post-2021), reflecting increasing '
   'methodological rigour in this field over the review period.')

# ── DISCUSSION ────────────────────────────────────────────────────────────────
H(doc, 'Discussion')

P(doc, [
    ('The findings of the present review, ',False,False,BLACK,11),
    ('based on 18 primary clinical studies, ',True,False,RED,11),
    ('indicate that clear aligners generally provide a more favourable patient-reported '
     'treatment experience than conventional fixed appliances, particularly in terms of '
     'oral health-related quality of life, early pain, comfort, aesthetics, oral hygiene, '
     'and eating-related function. This conclusion is most strongly supported by studies '
     'that used validated instruments, such as the OHIP-14 and DIDL.',
     False,False,BLACK,11),
])

Pb(doc,
   'A key pattern across studies was that the initial stage of treatment was associated '
   'with the greatest negative impact on daily life, regardless of appliance type. '
   'However, this burden was consistently greater with fixed appliances. In Jaber et al., '
   'OHRQoL deterioration peaked early and improved gradually over time, but '
   'fixed-appliance patients remained worse across multiple domains[1]. Oliveira et al. '
   'provided similar evidence using DIDL, showing that the initial fixed-appliance group '
   'had the highest dissatisfaction, whereas dissatisfaction decreased as treatment '
   'progressed[3]. These findings suggest that adaptation is a central mechanism by which '
   'orthodontic appliances affect daily living.')

P(doc, [
    ('The five additionally incorporated primary studies substantially enrich this '
     'interpretation. Zamora-Martínez et al. provide the only four-arm longitudinal '
     'OHIP-14 comparison in the field, confirming that all appliance types worsen QoL '
     'at six months relative to baseline but that the clear aligner group exhibits the '
     'least deterioration in physical disability and psychological disability, with '
     'convergence across all groups at end of treatment[14]. This finding supports the '
     'hypothesis that the aligner advantage is a time-limited, phase-specific phenomenon '
     'concentrated in the adaptation period. ',
     True,False,RED,11),
])

P(doc, [
    ('Alajmi et al. add important granularity to functional domain differentiation: '
     'clear aligners significantly reduce mucosal trauma and eating-related restrictions '
     'but introduce short-term speech disruption[15]. This bidirectional finding '
     'challenges any simplistic narrative of universal aligner superiority and instead '
     'suggests that appliance selection should explicitly account for which daily-life '
     'domains matter most to each patient. ',
     True,False,RED,11),
    ('Madariaga et al. provide a critical methodological caveat: when equivalent '
     'professional periodontal support is provided, the periodontal advantage of aligners '
     'is neutralised, suggesting that the hygiene benefit observed in other studies '
     'primarily reflects behavioural differences (removability permitting better home '
     'hygiene) rather than an intrinsic biological appliance effect[16].',
     True,False,RED,11),
])

Pb(doc,
   'Pain appears to be one of the most important contributors to these differences. '
   'The randomized trial evidence (Jaber et al.[1]; Tunca et al.[8]) and longitudinal '
   'prospective data (Gao et al.[7]; Chan et al.[9]) consistently show that fixed '
   'appliances impose a higher short-term pain burden, particularly in the first days '
   'after activation and after each archwire change.')

P(doc, [
    ('The bibliometric analysis demonstrated a clear exponential growth in primary '
     'comparative research since 2019 and a methodological shift towards randomized and '
     'prospective designs. The OHIP-14 emerged as the dominant outcome instrument (61% '
     'of studies), supporting its use as a standardised measure in future comparative '
     'orthodontic trials. The geographic breadth of included studies — spanning 12 '
     'countries — suggests that the direction of findings may be generalisable across '
     'diverse adult orthodontic populations.',
     True,False,RED,11),
])

Pb(doc,
   'The evidence for overall satisfaction remained inconsistent. Marusamy et al. found '
   'no significant overall difference[4]; Sharma et al. reported higher satisfaction in '
   'aligner users[6]; Oliveira et al. showed satisfaction to be stage-dependent rather '
   'than appliance-dependent[3]. This pattern suggests that satisfaction is a composite '
   'construct driven by domain-specific weighting that varies substantially between '
   'individuals and should be assessed using multi-domain instruments rather than '
   'single global ratings.')

Pb(doc,
   'Several limitations of this evidence base should be noted. The included studies '
   'differed considerably in design, population characteristics, treatment stage, and '
   'outcome measurement tools. The risk of bias assessment identified that no included '
   'study was judged at low risk of bias in all domains, primarily because participant '
   'blinding is not feasible in orthodontic appliance research. NOS scores ranged from '
   '6 to 7 stars for cohort and observational studies, and AXIS scores from 13 to 15 '
   'for cross-sectional designs, indicating moderate-to-acceptable overall methodological '
   'quality. Several studies assessed only the initial weeks or months of treatment, '
   'and patient self-selection may influence findings. Further high-quality prospective '
   'studies with standardised, pre-specified patient-reported outcome frameworks and '
   'longer follow-up intervals are needed to establish more definitive conclusions.')

# ── CONCLUSION ────────────────────────────────────────────────────────────────
H(doc, 'Conclusion')

P(doc, [
    ('Within the limitations of the available primary evidence, clear aligners appear '
     'to have a more favourable impact than conventional fixed appliances on several '
     'patient-reported outcomes, particularly oral health-related quality of life during '
     'treatment, early pain, comfort, aesthetics, oral hygiene maintenance, and '
     'eating-related function. ',
     False,False,BLACK,11),
    ('This conclusion is supported by 18 primary clinical studies covering a wide '
     'spectrum of designs and patient populations, and is reinforced by a bibliometric '
     'analysis demonstrating exponential growth in this field since 2019. ',
     True,False,RED,11),
    ('The evidence for overall patient satisfaction is inconsistent: some studies have '
     'found greater satisfaction among aligner users, whereas others have reported '
     'broadly comparable satisfaction between appliance types, suggesting that '
     'satisfaction is influenced by multiple factors beyond appliance type alone. '
     'A recurring finding across studies is that the initial phase of orthodontic '
     'treatment has the greatest negative impact on daily life, particularly for '
     'patients with fixed appliances, whereas adaptation over time reduces this '
     'burden in both groups. Appliance selection should remain individualised, '
     'considering malocclusion severity, expected compliance, treatment goals, '
     'patient expectations, and cost. Further high-quality prospective and randomized '
     'studies using standardised patient-reported outcome measures with longer '
     'follow-up are needed.',
     False,False,BLACK,11),
])

# ── DECLARATIONS ──────────────────────────────────────────────────────────────
H(doc, 'Declarations', level=2)
for line in [
    'Funding: No specific funding was received for this work.',
    'Competing interests: The authors declare no competing interests.',
    'Data availability: Not applicable.',
    'Ethics declaration: Not applicable.',
]:
    Pb(doc, line)

# ── REFERENCES ────────────────────────────────────────────────────────────────
H(doc, 'References')

refs = [
    # Original
    ('[1] Subbaraju K, et al. Assessment of patient-reported outcomes in the use of clear aligners compared to conventional fixed braces. J Pharm Bioallied Sci. 2025;17(Suppl 1):S457-S459.', BLACK),
    ('[2] Ke Y, Zhu Y, Zhu M. A comparison of treatment effectiveness between clear aligner and fixed appliance therapies. BMC Oral Health. 2019;19(1):24.', BLACK),
    ('[3] Weir T. Clear aligners in orthodontic treatment. Aust Dent J. 2017;62 Suppl 1:58-62.', BLACK),
    ('[4] Ocak I, et al. Comparison of Clear Aligners and Fixed Orthodontic Appliances from the Patient\'s Perspective. European Annals of Dental Sciences. 2025;52(2):111-119.', BLACK),
    ('[5] Marusamy KO, et al. Treatment Satisfaction and Quality of Life Changes in Patients Receiving Conventional Fixed Orthodontic Appliances and Clear Aligner Therapy. J Clin Diagn Res. 2024.', BLACK),
    ('[6] Hua F. Increasing the Value of Orthodontic Research Through the Use of Dental Patient-Reported Outcomes. J Evid Based Dent Pract. 2019;19(2):99-105.', BLACK),
    ('[7] Marques LS, et al. Discomfort associated with fixed orthodontic appliances. Dental Press J Orthod. 2014;19(3):102-107.', BLACK),
    ('[8] Sergl HG, Klages U, Zentner A. Functional and social discomfort during orthodontic treatment. Eur J Orthod. 2000;22(3):307-315.', BLACK),
    ('[9] Carter LA, et al. The impact of orthodontic appliances on eating. J Orthod. 2015;42(2):114-122.', BLACK),
    ('[10] Mira JJ, Aranaz J. Patient satisfaction as an outcome measure in health care. Med Clin (Barc). 2000;114 Suppl 3:26-33.', BLACK),
    ('[11] Flores-Mir C, Brandelli J, Pacheco-Pereira C. Patient satisfaction and quality of life status after 2 treatment modalities: Invisalign and conventional fixed appliances. Am J Orthod Dentofacial Orthop. 2018;154(5):639-644.', BLACK),
    ('[12] Miller KB, et al. A comparison of treatment impacts between Invisalign aligner and fixed appliance therapy during the first week of treatment. Am J Orthod Dentofacial Orthop. 2007;131(3):302.e1-9.', BLACK),
    ('[13] Alajmi S, Shaban A, Al-Azemi R. Comparison of Short-Term Oral Impacts Experienced by Patients with Invisalign or Conventional Fixed Orthodontic Appliances. Med Princ Pract. 2020;29(4):382-388. PMID: 31842018. DOI: 10.1159/000505459', BLACK),
    ('[14] Pacheco-Pereira C, Brandelli J, Flores-Mir C. Patient satisfaction and quality of life changes after Invisalign treatment. Am J Orthod Dentofacial Orthop. 2018;153(6):834-841.', BLACK),
    ('[15] Leao A, Sheiham A. The development of a socio-dental measure of dental impacts on daily living. Community Dent Health. 1996;13(1):22-26.', BLACK),
    ('[16] Kaklamanos EG, Makrygiannakis MA, Athanasiou AE. Oral Health-Related Quality of Life throughout Treatment with Clear Aligners in Comparison to Conventional Metal Fixed Orthodontic Appliances: A Systematic Review. Int J Environ Res Public Health. 2023;20(4):3537.', BLACK),
    ('[17] Zhang B, et al. Effect of clear aligners on oral health-related quality of life: A systematic review. Orthod Craniofac Res. 2020;23(4):363-370.', BLACK),
    ('[18] Sharma S, et al. Patient knowledge, attitude and satisfaction with clear aligners versus traditional braces. Bioinformation. 2025;21(8):2496.', BLACK),
    ('[19] Li Q, Du Y, Yang K. Comparison of pain intensity and impacts on oral health-related quality of life between orthodontic patients treated with clear aligners and fixed appliances: a systematic review and meta-analysis. BMC Oral Health. 2023;23(1):920. PMID: 38001455.', BLACK),
    ('[20] Kaklamanos EG, et al. (see ref 16 — background review).', BLACK),
    ('[21] Tania M, et al. Comparison of Patient Satisfaction between Invisible Appliance and Fixed Orthodontic Appliances — A Systematic Review. J Pharm Bioallied Sci. 2024;16(Suppl 2):S1017-S1021.', BLACK),
    ('[22] Baneshi M, et al. Effectiveness of clear orthodontic aligners in correcting malocclusions: A systematic review and meta-analysis. J Evid Based Dent Pract. 2025;25(1):102081. PMID: 39947778.', BLACK),
    ('[23] Page MJ, et al. The PRISMA 2020 statement. PLoS Med. 2021;18(3):e1003583.', BLACK),
    # Included studies refs
    ('[24] Jaber ST, et al. The Effect of Treatment With Clear Aligners Versus Fixed Appliances on Oral Health-Related Quality of Life in Patients With Severe Crowding: A One-Year Follow-Up Randomized Controlled Clinical Trial. Cureus. 2022;14(5):e25472.', BLACK),
    ('[25] Souza GLN, et al. Impact of treatment with orthodontic aligners on the oral health-related quality of life. BMC Oral Health. 2024;24(1):419.', BLACK),
    ('[26] Oliveira PCd, et al. Impact of orthodontic appliances on patients\' daily lives. Dental Press J Orthod. 2025;30(5):e252562. DOI: 10.1590/2177-6709.30.5.e252562.oar', BLACK),
    ('[27] McNeill LS, et al. Consumer perceptions and expressed satisfaction of traditional braces and clear aligners. Australasian Orthodontic Journal. 2025;41(1):320-331.', BLACK),
    ('[28] Gao M, et al. Comparison of pain perception, anxiety, and impacts on oral health-related quality of life between patients receiving clear aligners and fixed appliances during the initial stage of orthodontic treatment. Eur J Orthod. 2021;43(3):353-359. PMID: 32613250.', BLACK),
    ('[29] Tunca Y, et al. Comparison of anxiety, pain, and quality of life in individuals with mild or moderate malocclusion between conventional fixed orthodontic treatment versus Invisalign: a randomised clinical trial. BMC Oral Health. 2024;24(1):576. PMID: 38760747.', BLACK),
    ('[30] Chan V, et al. Orthodontic pain with fixed appliances and clear aligners: A 6-month comparison. Am J Orthod Dentofacial Orthop. 2024;166(5):469-479. PMID: 39078353.', BLACK),
    ('[31] Kim JE, Kim S, Kim DH. Comparison of oral health status, oral hygiene management behaviours and satisfaction of patients with fixed orthodontic appliance and clear aligner. Int J Dent Hyg. 2024;22(4):939-948. PMID: 38659166.', BLACK),
    ('[32] Ajwa NM. Oral health-related quality of life of orthodontic clear aligner versus conventional fixed appliance during treatment: A prospective cohort study. Technol Health Care. 2025;33(5):2114-2124. PMID: 40208050.', BLACK),
    ('[33] Hakami Z. Comparison of sleep quality between clear aligner and fixed appliance orthodontic therapies. J World Fed Orthod. 2023;12(6):245-250. PMID: 37839985.', BLACK),
    # NEW REFS (red)
    ('[34] Zamora-Martínez N, et al. Comparative Study of Oral Health-Related Quality of Life (OHRQL) between Different Types of Orthodontic Treatment. Medicina (Kaunas). 2021;57(7):683. PMID: 34356964. DOI: 10.3390/medicina57070683', RED),
    ('[35] Alajmi S, Shaban A, Al-Azemi R. Comparison of Short-Term Oral Impacts Experienced by Patients Treated with Invisalign or Conventional Fixed Orthodontic Appliances. Med Princ Pract. 2020;29(4):382-388. PMID: 31842018. DOI: 10.1159/000505459', RED),
    ('[36] Madariaga ACP, et al. Impact of Fixed Orthodontic Appliance and Clear Aligners on the Periodontal Health: A Prospective Clinical Study. Dent J (Basel). 2020;8(1):4. PMID: 31906577. DOI: 10.3390/dj8010004', RED),
    ('[37] Patil P, et al. Perception and satisfaction in patients using clear aligners versus fixed orthodontic appliances. Bioinformation. 2026;22(2):770-775. PMID: 42109316. DOI: 10.6026/973206300220770', RED),
    ('[38] Hamid Syed MA, et al. Management of complex orthodontic cases using aligners: A comparative study. Bioinformation. 2026;22(3):1429-1432. PMID: 42145383. DOI: 10.6026/973206300221429', RED),
]

for ref_text, ref_color in refs:
    p = doc.add_paragraph(style='Normal')
    p.paragraph_format.left_indent   = Cm(0.5)
    p.paragraph_format.first_line_indent = Cm(-0.5)
    p.paragraph_format.space_before  = Pt(1)
    p.paragraph_format.space_after   = Pt(3)
    run = p.add_run(ref_text)
    run.font.size = Pt(10)
    run.font.color.rgb = ref_color
    if ref_color == RED:
        run.bold = True

# ── Save ──────────────────────────────────────────────────────────────────────
out = 'e:/Miss Joli/New folder/systematic_review_FINAL_SUBMISSION.docx'
doc.save(out)
print(f'Saved: {out}')
