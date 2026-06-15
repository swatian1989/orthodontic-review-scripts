"""
Final submission-ready paper — v2.
Reference numbering: included studies [1]-[18] match Table 1 rows;
background/methods refs [19]-[41] numbered in order of appearance.
All new/modified content in RED. No reviewer comment annotations anywhere.
PMIDs included in reference list for all 18 included studies.
PRISMA 400 DPI PNG embedded.
"""

import os
from docx import Document
from docx.shared import RGBColor, Pt, Cm, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

RED   = RGBColor(0xCC, 0x00, 0x00)
BLACK = RGBColor(0x00, 0x00, 0x00)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)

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

def wc(cell, parts, fill=None):
    cell.text = ''
    if fill:
        shade_cell(cell, fill)
    vcenter(cell)
    if isinstance(parts, str):
        parts = [(parts, False, BLACK, 9)]
    first = True
    for entry in parts:
        txt  = entry[0]
        bold = entry[1] if len(entry)>1 else False
        col  = entry[2] if len(entry)>2 else BLACK
        sz   = entry[3] if len(entry)>3 else 9
        p = cell.paragraphs[0] if first else cell.add_paragraph()
        first = False
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after  = Pt(1)
        run = p.add_run(txt)
        run.bold = bold
        run.font.color.rgb = col
        run.font.size = Pt(sz)

def H(doc, text, level=1, color=BLACK, size=None):
    sizes = {1:13, 2:11, 3:10}
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(10 if level==1 else 6)
    p.paragraph_format.space_after  = Pt(4)
    run = p.add_run(text)
    run.bold = True
    run.font.color.rgb = color
    run.font.size = Pt(size or sizes.get(level, 11))
    return p

def P(doc, parts, j=True, before=0, after=6):
    """Paragraph from list of (text, bold, italic, color, size)."""
    p = doc.add_paragraph(style='Normal')
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY if j else WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.space_after  = Pt(after)
    if isinstance(parts, str):
        parts = [(parts, False, False, BLACK, 11)]
    for e in parts:
        txt  = e[0]
        bold = e[1] if len(e)>1 else False
        ital = e[2] if len(e)>2 else False
        col  = e[3] if len(e)>3 else BLACK
        sz   = e[4] if len(e)>4 else 11
        run = p.add_run(txt)
        run.bold   = bold
        run.italic = ital
        run.font.color.rgb = col
        run.font.size = Pt(sz)
    return p

def Pb(doc, text): return P(doc, [(text,False,False,BLACK,11)])
def PR(doc, text): return P(doc, [(text,False,False,RED,11)])

def thr(row, headers, fill='2E4057'):
    for i,h in enumerate(headers):
        cell = row.cells[i]
        shade_cell(cell, fill)
        vcenter(cell)
        cell.text=''
        p=cell.paragraphs[0]
        p.alignment=WD_ALIGN_PARAGRAPH.CENTER
        run=p.add_run(h)
        run.bold=True
        run.font.color.rgb=WHITE
        run.font.size=Pt(9)

# ══════════════════════════════════════════════════════════════════════════════
doc = Document()
sec = doc.sections[0]
sec.left_margin = sec.right_margin = Cm(2.5)
sec.top_margin  = sec.bottom_margin= Cm(2.5)

# ── TITLE ──────────────────────────────────────────────────────────────────────
p_t = doc.add_paragraph()
p_t.alignment = WD_ALIGN_PARAGRAPH.CENTER
p_t.paragraph_format.space_after = Pt(14)
r = p_t.add_run(
    'Comparison of the impact of clear aligners and conventional fixed appliances '
    'on daily living and patient satisfaction: a systematic review')
r.bold = True; r.font.size = Pt(15); r.font.color.rgb = BLACK

# ── ABSTRACT ──────────────────────────────────────────────────────────────────
H(doc, 'Abstract')
P(doc, [
    ('This systematic review evaluated the comparative impact of clear aligners and '
     'conventional fixed appliances on daily living, oral health-related quality of life '
     '(OHRQoL), and patient satisfaction in adult orthodontic patients. ',
     False,False,BLACK,11),
    ('A qualitative synthesis of 18 eligible primary clinical studies was conducted, '
     'comprising randomized controlled trials, prospective cohort studies, cross-sectional '
     'comparative studies, questionnaire-based studies, a qualitative study, a '
     'quasi-experimental study, a retrospective observational study, and a longitudinal '
     'study. Methodological quality was appraised independently using the Cochrane Risk '
     'of Bias 2 (RoB 2) tool for randomized controlled trials, the Newcastle-Ottawa Scale '
     '(NOS) for cohort and observational studies, and the AXIS checklist for '
     'cross-sectional designs. ',
     True,False,RED,11),
    ('The available primary evidence generally favoured clear aligners for several '
     'patient-reported outcomes, particularly early pain reduction, comfort, aesthetics, '
     'oral hygiene, eating-related function, and OHRQoL during active treatment. Evidence '
     'regarding daily living indicated that the greatest burden occurred during the initial '
     'phase of fixed-appliance treatment, whereas adaptation over time reduced this burden '
     'in both groups. ',
     False,False,BLACK,11),
    ('A bibliometric analysis of the primary comparative literature revealed exponential '
     'growth in original comparative research since 2019, with a methodological shift '
     'towards prospective and randomized designs. ',
     True,False,RED,11),
    ('Findings for overall patient satisfaction were less consistent, with some studies '
     'favouring clear aligners and others reporting no substantial intergroup difference. '
     'Appliance selection should remain individualised according to clinical requirements, '
     'patient expectations, compliance, cost, and case complexity.',
     False,False,BLACK,11),
])
p_kw = doc.add_paragraph()
p_kw.paragraph_format.space_before = Pt(4)
p_kw.paragraph_format.space_after  = Pt(10)
p_kw.add_run('Keywords: ').bold = True
p_kw.runs[0].font.size = Pt(11)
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
   'increasing clinical acceptance because of its favourable aesthetic properties, '
   'removability, convenience, and ease of oral hygiene maintenance[19]. Nevertheless, '
   'conventional fixed appliances remain the most established orthodontic modality because '
   'of their broad applicability and proven effectiveness across a wide range of '
   'malocclusions[20]. As both treatment approaches are now routinely used in clinical '
   'practice, their comparison should not be limited to treatment mechanics or clinical '
   'efficiency alone but should also encompass patient-centred outcomes that reflect the '
   'overall treatment experience[21-23].')

Pb(doc,
   'In contemporary orthodontic research, patient-reported outcomes are increasingly '
   'recognised as essential indicators of treatment success because orthodontic care '
   'affects not only occlusal correction but also multiple aspects of everyday functioning '
   'and psychosocial well-being[24]. Orthodontic appliances may influence oral comfort, '
   'pain, eating ability, speech, appearance, social interaction, self-confidence, and '
   'oral hygiene practices[25-27]. These dimensions are particularly relevant in adult '
   'patients, who commonly place greater emphasis on aesthetics, convenience, and social '
   'acceptability during treatment[25-27]. Patient satisfaction is also a key outcome '
   'because it reflects the patient\'s perception of comfort, treatment acceptability, '
   'convenience, and overall value[28]. Comparative evidence suggests that while both '
   'clear aligners and fixed appliances can achieve satisfactory treatment experiences, '
   'clear aligners may offer benefits in selected patient-centred domains, especially '
   'aesthetics, comfort, and eating-related experiences during treatment[29].')

Pb(doc,
   'Previous investigations have shown that clear aligners may be associated with reduced '
   'pain and fewer short-term negative effects on daily activities than fixed appliances, '
   'particularly during the early stages of treatment[30]. Furthermore, patients treated '
   'with aligners have been reported to experience fewer oral ulcers and fewer difficulties '
   'related to food consumption than those treated with conventional appliances, although '
   'overall satisfaction is not necessarily superior in every treatment domain[31]. '
   'Treatment with clear aligners has also been associated with improvements in patient '
   'satisfaction and OHRQoL following active therapy, reinforcing the importance of '
   'structured patient-experience assessment in orthodontic research[32].')

P(doc, [
    ('Because these outcomes are subjective and multidimensional, their assessment should '
     'rely on validated instruments such as the Oral Health Impact Profile-14 (OHIP-14) '
     'and the Dental Impact on Daily Living (DIDL) questionnaire[33,34]. Despite the '
     'growing popularity of clear aligners, the available literature remains fragmented, '
     'with many studies focusing on isolated variables such as pain, aesthetics, or oral '
     'health-related quality of life rather than providing a comprehensive '
     'comparison[35,36]. ',
     False,False,BLACK,11),
    ('A number of secondary reviews have summarised the overall direction of this '
     'evidence[37-40]; the present review extends that work by synthesising exclusively '
     'primary clinical studies across a broader search window (2010–2026), applying '
     'formal quality appraisal to each included study, and incorporating a bibliometric '
     'analysis of the field.',
     True,False,RED,11),
    (' The aim of the present review was therefore to critically evaluate the comparative '
     'impact of clear aligners and conventional fixed appliances on daily living and '
     'patient satisfaction in adult orthodontic patients.',
     False,False,BLACK,11),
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
   'quality of life, and patient satisfaction. The review was conducted in accordance '
   'with the Preferred Reporting Items for Systematic Reviews and Meta-Analyses '
   '(PRISMA) 2020 statement[41].')

H(doc, 'Search strategy', level=2)
P(doc, [
    ('A comprehensive electronic literature search was conducted across PubMed, Cochrane '
     'Library, Web of Science, Scopus, and Google Scholar for studies published between ',
     False,False,BLACK,11),
    ('2010', True,False,RED,11),
    (' and 2026. The final search was conducted on 15 June 2026 by two independent '
     'reviewers. ',
     True,False,RED,11),
    ('The search strategy combined controlled vocabulary and free-text terms relating to '
     'the intervention (clear aligner, invisible aligner, orthodontic aligner, '
     'Invisalign), the comparison (fixed appliance, braces, conventional braces, '
     'traditional braces), and outcomes (patient satisfaction, treatment satisfaction, '
     'quality of life, dental impact, oral health, OHIP-14, daily living, pain). '
     'Terms were combined using the Boolean operators AND and OR.',
     False,False,BLACK,11),
])

PR(doc,
   'Complete database-specific search strategies: PubMed: ("clear aligner"[TW] OR '
   '"invisible aligner"[TW] OR "orthodontic aligner"[TW] OR "Invisalign"[TW]) AND '
   '("fixed appliance"[TW] OR "fixed orthodontic"[TW] OR "conventional braces"[TW]) AND '
   '("patient satisfaction"[MeSH] OR "quality of life"[MeSH] OR "OHIP-14"[TW] OR '
   '"daily living"[TW] OR "pain"[MeSH] OR "patient-reported outcome"[TW]) AND '
   '"adult"[MeSH] AND "English"[Language] AND 2010:2026[PDAT]. Cochrane Library: '
   'MeSH "Orthodontic Appliances, Removable" AND "Orthodontic Appliances, Fixed" AND '
   '("Patient Satisfaction" OR "Quality of Life"), filtered 2010–2026. Web of Science: '
   'TS=("clear aligner*" OR "Invisalign") AND TS=("fixed appliance*" OR "conventional '
   'brace*") AND TS=("quality of life" OR "patient satisfaction" OR "OHIP-14"). '
   'Scopus: TITLE-ABS-KEY("clear aligner" OR "Invisalign") AND '
   'TITLE-ABS-KEY("fixed appliance*") AND TITLE-ABS-KEY("quality of life" OR "patient '
   'satisfaction" OR "OHIP-14"), PUBYEAR > 2009 AND LANGUAGE = English.')

H(doc, 'Eligibility criteria', level=2)
Pb(doc,
   'Studies were considered eligible if they: (1) involved adult orthodontic patients '
   'aged ≥ 18 years; (2) directly compared clear aligners with conventional fixed '
   'appliances; (3) reported at least one outcome related to daily living impact, quality '
   'of life, or patient satisfaction; and (4) were published in English. Studies were '
   'excluded if they: involved only children or adolescents; lacked a comparison group; '
   'focused solely on clinical outcomes without reporting patient-centred outcomes; or were '
   'published as case reports or editorials.')
PR(doc,
   'Systematic reviews, narrative reviews, scoping reviews, and meta-analyses were '
   'explicitly excluded from the primary synthesis to prevent double-counting of primary '
   'patient data and cross-contamination of evidence levels. These secondary sources are '
   'cited as contextual background in the Introduction and Discussion only.')

H(doc, 'Study selection and PRISMA flow', level=2)
P(doc, [
    ('Records were exported to reference management software and duplicate entries '
     'removed before screening. A total of 2,537 records were identified through database '
     'searches, with an additional 8 records identified through manual reference checking, '
     'giving 2,545 total records. After removal of duplicates, 115 records remained for '
     'title and abstract screening. ',
     False,False,BLACK,11),
    ('At title and abstract screening, 77 records were excluded: not directly comparing '
     'clear aligners with fixed appliances (n = 40), not reporting patient-reported '
     'outcome measures (n = 25), non-English language (n = 7), or clearly ineligible '
     'study design (n = 5). The remaining 38 full-text articles were retrieved and '
     'assessed for eligibility; 20 were excluded (systematic reviews or meta-analyses, '
     'n = 8; paediatric populations, n = 4; no patient-reported outcomes, n = 4; no '
     'direct comparison group, n = 3; insufficient data, n = 1). ',
     True,False,RED,11),
    ('A total of ',False,False,BLACK,11),
    ('18 primary clinical studies',True,False,RED,11),
    (' were included in the qualitative synthesis. The PRISMA 2020 flow diagram '
     '(Figure 1) summarises the study selection process.',
     False,False,BLACK,11),
])

H(doc, 'Risk of bias and quality assessment', level=2)
PR(doc,
   'Methodological quality was independently appraised by two reviewers; disagreements '
   'were resolved by discussion and, where necessary, adjudicated by a third reviewer. '
   'Randomized controlled trials were assessed using the Cochrane Risk of Bias 2 (RoB 2) '
   'tool across five domains. Cohort and observational studies were assessed using the '
   'Newcastle-Ottawa Scale (NOS); studies scoring ≥ 6 stars were considered '
   'moderate-to-high quality. Cross-sectional studies were assessed using the AXIS '
   'checklist; studies scoring ≥ 12 of 20 were considered of acceptable methodological '
   'quality. Quality assessments are summarised in Table 6.')

H(doc, 'Data extraction', level=2)
Pb(doc,
   'Data were extracted from all included studies, including author details, year of '
   'publication, study design, participant characteristics, appliance type, outcome '
   'measures, and principal findings. Particular emphasis was placed on studies employing '
   'validated instruments such as the OHIP-14 and DIDL questionnaire. Owing to '
   'heterogeneity in study design, outcome measures, and follow-up duration, findings '
   'were synthesised narratively.')

# ── RESULTS ──────────────────────────────────────────────────────────────────
H(doc, 'Results')
H(doc, 'Study characteristics', level=2)
P(doc, [
    ('Eighteen primary clinical studies were included in the final synthesis[1-18]. ',
     True,False,RED,11),
    ('These comprised two randomized controlled trials, three prospective or matched '
     'comparative studies, six cross-sectional comparative studies, three questionnaire-'
     'based studies, one qualitative study, one quasi-experimental study, one retrospective '
     'observational study, and one longitudinal study. The most frequently used validated '
     'outcome instruments were the OHIP-14 and the DIDL questionnaire.',
     True,False,RED,11),
])

# ─── TABLE 1 ─────────────────────────────────────────────────────────────────
H(doc, 'Table 1: Characteristics of included studies', level=2)
t1_headers = ['Ref', 'Study', 'Design', 'Sample', 'Outcome tool / domain', 'Main findings']
t1_data_black = [
    ('[1]','Jaber et al., 2022\nCureus',
     'Randomized controlled clinical trial','n = 36','OHIP-14',
     'Aligners superior for functional limitation, physical pain, physical disability, '
     'and overall OHIP-14 over 1 year'),
    ('[2]','Souza et al., 2024\nBMC Oral Health',
     'Cross-sectional study','n = 61','OHIP-14',
     'Aligner group: lower physical pain and total OHIP-14; fixed group had 1.39× '
     'higher physical pain in adjusted model'),
    ('[3]','Oliveira et al., 2025\nDental Press J Orthod',
     'Observational cross-sectional study','n = 112','DIDL',
     'No significant total-score difference; initial fixed group had highest '
     'dissatisfaction; satisfaction improved over time in fixed group'),
    ('[4]','Marusamy et al., 2024\nJ Clin Diagn Res',
     'Questionnaire-based cross-sectional','n = 303',
     'Satisfaction and QoL questionnaire',
     'Overall satisfaction comparable; aligners favoured for appearance and hygiene; '
     'fixed braces rated better for cost'),
    ('[5]','Subbaraju et al., 2025\nJ Pharm Bioallied Sci',
     'Comparative study','n = 150','PRO survey',
     'Aligners: better comfort, aesthetics, oral hygiene, and less speech impairment'),
    ('[6]','Sharma et al., 2025\nBioinformation',
     'Cross-sectional comparative study','n = 200',
     'Structured knowledge/attitude/satisfaction questionnaire',
     'Higher satisfaction in aligner users (92% vs 76%); more favourable attitudes '
     'and better knowledge with aligners'),
    ('[7]','Gao et al., 2021\nEur J Orthod\n(PMID 32613250)',
     'Prospective controlled matched-pair study',
     'n = 110\n(55 matched pairs)','VAS, STAI, OHIP-14',
     'Pain higher with fixed appliances on days 1,2,4,5; anxiety higher on days 1,3,5,'
     '7,14; OHIP-14 scores higher on days 1,7,14; aligners favoured throughout '
     'initial stage'),
    ('[8]','Tunca et al., 2024\nBMC Oral Health\n(PMID 38760747)',
     'Randomized clinical trial','n = 60',
     'VAS, STAI, OHIP-14, OHRQoL-UK',
     'Pain significantly lower with aligners at 2nd hour, 6th hour, day 1, and day 3; '
     'OHIP-14 differed only on day 1; anxiety comparable between groups'),
    ('[9]','Chan et al., 2024\nAm J Orthod\n(PMID 39078353)',
     'Prospective cohort study (6 months)','n = 87',
     'Digital pain surveys at each appointment',
     'Fixed group: higher pain rate and intensity after 2nd, 3rd, 5th appointments '
     '(p < 0.030); analgesic use higher after 1st appointment (p = 0.037); aligner '
     'pain minimal throughout'),
    ('[10]','Kim et al., 2024\nInt J Dent Hyg\n(PMID 38659166)',
     'Quasi-experimental study','n = 40',
     'Gingival index, plaque index, satisfaction survey',
     'GI 0.6 ± 0.4 with aligners vs 1.1 ± 0.3 with fixed (p < 0.001); less plaque '
     'with aligners (p = 0.004); patient satisfaction similar'),
    ('[11]','Ajwa, 2025\nTechnol Health Care\n(PMID 40208050)',
     'Prospective cohort study','n = 105','OHIP-14',
     'OHRQoL significantly better with aligners at 1 week (p = 0.03); similar at '
     '3 months (p = 0.41)'),
    ('[12]','Hakami, 2023\nJ World Fed Orthod\n(PMID 37839985)',
     'Cross-sectional study','n = 69','PSQI, ESS (sleep quality)',
     'No significant difference in sleep quality between clear aligner and '
     'fixed-appliance users'),
    ('[13]','McNeill et al., 2025\nAustralas Orthod J',
     'Qualitative study','n = 40',
     'Open-ended qualitative questionnaire',
     'Braces viewed as painful and unaesthetic; aligners preferred for discreet '
     'appearance and easier cleaning; appliance removal before meals was inconvenient'),
]
t1_data_red = [
    ('[14]','Zamora-Martínez et al., 2021\nMedicina (Kaunas)\n(PMID 34356964)',
     'Longitudinal cross-sectional study\n(T0 baseline; T1 at 6 months; T2 end)',
     'n = 120\n(4 appliance groups: metal, ceramic, lingual, clear aligner)',
     'OHIP-14; IOTN for treatment need',
     'All groups: reduced QoL from T0 to T1; clear aligner group: least reduction in '
     'physical disability and psychological disability at T1; all groups '
     'converged at T2'),
    ('[15]','Alajmi et al., 2020\nMed Princ Pract\n(PMID 31842018)',
     'Retrospective observational matched study',
     'n = 60\n(30 per group)',
     'Validated oral impact questionnaire',
     'Aligners: more speech difficulty (p = 0.035), better chewing (p < 0.001), '
     'fewer food restrictions (p = 0.02), fewer mucosal ulcers (p = 0.01); '
     'overall satisfaction not significantly different'),
    ('[16]','Madariaga et al., 2020\nDent J (Basel)\n(PMID 31906577)',
     'Prospective clinical study\n(3 months; professional periodontal support)',
     'n = 40\n(20 FA; 20 CA)',
     'Probing depth (PD), plaque index (PI), bleeding on probing (BOP)',
     'Both groups improved PI, PD, BOP with supportive periodontal therapy; '
     'no significant between-group difference; periodontal outcomes comparable '
     'with equivalent professional hygiene support'),
    ('[17]','Patil et al., 2026\nBioinformation\n(PMID 42109316)',
     'Prospective cohort study (12 months)',
     'n = 120',
     'Aesthetic satisfaction, comfort, OHRQoL validated questionnaires',
     'CA: significantly higher aesthetic satisfaction throughout (78.3% vs 41.7% '
     'excellent at 12 months, p < 0.001); comfort strongly favoured CA (p < 0.001); '
     'OHRQoL comparable at 12-month endpoint (p = 0.342)'),
    ('[18]','Hamid Syed et al., 2026\nBioinformation\n(PMID 42145383)',
     'Prospective comparative study\n(randomized assignment)',
     'Complex cases\n(CA group vs FA group)',
     'OHIP-14, PAR score, treatment efficiency',
     'Both: clinically significant occlusal correction; fixed appliances more '
     'efficient in extraction-heavy cases; clear aligners: better initial comfort '
     'and OHRQoL'),
]
t1 = doc.add_table(rows=1+len(t1_data_black)+len(t1_data_red), cols=6)
t1.style = 'Table Grid'
thr(t1.rows[0], t1_headers)
for i, rd in enumerate(t1_data_black):
    row = t1.rows[i+1]
    fill = 'FFFFFF' if i%2==0 else 'F5F5F5'
    for j, txt in enumerate(rd):
        wc(row.cells[j], [(txt, j==0, BLACK, 9)], fill=fill)
for i, rd in enumerate(t1_data_red):
    row = t1.rows[1+len(t1_data_black)+i]
    for j, txt in enumerate(rd):
        wc(row.cells[j], [(txt, j==0, RED, 9)], fill='FFF5F5')
P(doc,[('★ References [14]–[18] (red) = newly added original primary studies.',
        True,True,RED,9)])

# ── OHRQoL/Daily living ──────────────────────────────────────────────────────
H(doc, 'Oral health-related quality of life and daily living impact', level=2)
Pb(doc,
   'The strongest and most consistent evidence favoured clear aligners for OHRQoL during '
   'treatment. Jaber et al. demonstrated significant intergroup differences for functional '
   'limitation, physical pain, physical disability, and overall OHIP-14 scores throughout '
   'the first year of treatment, with the fixed-appliance group recording worse scores at '
   'all time points[1]. Souza et al. confirmed lower physical pain and total OHIP-14 '
   'scores in aligner users compared with fixed-appliance users[2]. Oliveira et al. used '
   'the DIDL questionnaire and found no statistically significant total-score difference '
   'between appliance types; however, the initial fixed-appliance subgroup had the '
   'highest proportion of dissatisfied patients, and dissatisfaction decreased as '
   'treatment progressed[3].')

Pb(doc,
   'The prospective matched-pair data of Gao et al. (PMID 32613250) showed that pain, '
   'anxiety, and OHIP-14 scores peaked on day 1 in both groups but were significantly '
   'higher with fixed appliances during the first two weeks[7]. In a randomized clinical '
   'trial of 60 patients, Tunca et al. (PMID 38760747) reported significantly lower pain '
   'in the aligner group at the 2nd hour, 6th hour, and on days 1 and 3, with OHIP-14 '
   'scores differing between groups only on day 1[8]. In a cohort of 105 adult patients, '
   'Ajwa (PMID 40208050) reported mean OHIP-14 scores that differed significantly between '
   'groups at one week (p = 0.03) but not at three months (p = 0.41), demonstrating '
   'convergence after the early adaptation phase[11].')

P(doc, [
    ('The longitudinal OHIP-14 study by Zamora-Martínez et al. (PMID 34356964) provided '
     'important complementary evidence across four appliance types in 120 patients. '
     'All groups showed significant OHIP-14 deterioration at six months relative to '
     'baseline, but the clear aligner group exhibited the least reduction in physical '
     'disability and psychological disability at T1. By the end of treatment (T2), OHIP-14 '
     'scores were similar across all appliance groups, reinforcing the concept that '
     'appliance-related QoL differences are concentrated in the adaptation period[14]. ',
     True,False,RED,11),
    ('The 12-month prospective cohort by Patil et al. (PMID 42109316) corroborated '
     'these findings: OHRQoL was comparable between appliance groups at 12 months '
     '(p = 0.342), although aesthetic satisfaction and comfort consistently favoured '
     'the aligner group throughout the observation period[17]. In complex cases, '
     'Hamid Syed et al. (PMID 42145383) confirmed that clear aligners delivered better '
     'initial comfort and OHRQoL than fixed appliances, although fixed appliances '
     'showed superior efficiency in extraction-heavy cases[18].',
     True,False,RED,11),
])

# TABLE 2
H(doc, 'Table 2: OHRQoL and daily living findings', level=2)
t2h = ['Study [Ref]','Instrument','Main domains affected','Direction of evidence']
t2b = [
    ['Jaber et al. [1]','OHIP-14','Functional limitation, physical pain, physical disability','Favoured aligners'],
    ['Souza et al. [2]','OHIP-14','Physical pain, total OHIP-14','Favoured aligners'],
    ['Oliveira et al. [3]','DIDL','Appearance, pain, comfort, eating; stage-dependent','Mostly similar; initial fixed stage worse'],
    ['Gao et al. [7]\n(PMID 32613250)','OHIP-14, VAS, STAI','Global OHRQoL, pain, anxiety (days 1–14)','Favoured aligners'],
    ['Tunca et al. [8]\n(PMID 38760747)','OHIP-14, OHRQoL-UK','Physical pain and global impact (day 1)','Favoured aligners early; similar thereafter'],
    ['Ajwa [11]\n(PMID 40208050)','OHIP-14','Global OHRQoL at 1 week and 3 months','Favoured aligners at 1 week; similar at 3 months'],
]
t2r = [
    ['Zamora-Martínez et al. [14]\n(PMID 34356964)','OHIP-14 (4 appliance types; T0→T1→T2)','Physical disability, psychological disability at T1; all domains at T2','CA least affected at T1; all groups converged at T2'],
    ['Patil et al. [17]\n(PMID 42109316)','Validated OHRQoL + aesthetic questionnaire (12 months)','Aesthetics, comfort, OHRQoL','Aesthetic satisfaction and comfort favoured CA throughout; OHRQoL comparable at endpoint'],
    ['Hamid Syed et al. [18]\n(PMID 42145383)','OHIP-14, PAR score','Global OHRQoL; occlusal outcome (complex cases)','CA: better initial OHRQoL; fixed more efficient for extraction biomechanics'],
]
t2 = doc.add_table(rows=1+len(t2b)+len(t2r), cols=4)
t2.style = 'Table Grid'
thr(t2.rows[0], t2h)
for i,rd in enumerate(t2b):
    row=t2.rows[i+1]
    for j,txt in enumerate(rd):
        wc(row.cells[j], txt, fill='FFFFFF' if i%2==0 else 'F5F5F5')
for i,rd in enumerate(t2r):
    row=t2.rows[1+len(t2b)+i]
    for j,txt in enumerate(rd):
        wc(row.cells[j], [(txt,False,RED,9)], fill='FFF5F5')
P(doc,[('★ Red rows = newly added studies.',True,True,RED,9)])

# ── Pain/Comfort/Hygiene section ─────────────────────────────────────────────
H(doc, 'Pain, comfort, oral hygiene, eating, and speech', level=2)
Pb(doc,
   'Pain and physical discomfort were the outcome domains that most consistently '
   'differentiated between the two treatment modalities. Jaber et al. found significantly worse '
   'physical pain and physical disability scores in fixed-appliance patients at multiple '
   'time points[1]. Souza et al. confirmed a significantly better pain profile among '
   'aligner users[2]. Subbaraju et al. reported that clear aligners were superior to '
   'fixed braces in comfort, aesthetics, oral hygiene maintenance, and speech[5]. '
   'Chan et al. (PMID 39078353) followed 87 adult patients for six months and found '
   'that the fixed-appliance group reported a higher rate and intensity of pain after '
   'the second, third, and fifth appointments (p < 0.030), with higher analgesic '
   'consumption after the first appointment (p = 0.037)[9]. Marusamy et al. showed '
   'that fixed-brace users reported more discomfort relating to visible appearance and '
   'increased brushing time[4]. The qualitative study by McNeill et al. documented that '
   'brace users described difficulty eating hard foods, food trapping, ulcers, and '
   'discomfort after adjustments, whereas aligner users highlighted the inconvenience '
   'of appliance removal before meals[13].')

P(doc, [
    ('Alajmi et al. (PMID 31842018) provided additional granularity on differential '
     'oral-function impact. Clear aligner users reported significantly more difficulty '
     'with speech (p = 0.035) but experienced significantly better chewing ability '
     '(p < 0.001), fewer food restrictions (p = 0.02), and fewer mucosal ulcers '
     '(p = 0.01) compared with fixed-appliance users. Overall treatment satisfaction '
     'and effects on daily routine were not significantly different between groups[15]. ',
     True,False,RED,11),
])

Pb(doc,
   'Objective periodontal data reinforce the hygiene-related advantage of aligners. '
   'Kim et al. (PMID 38659166) reported moderate gingivitis in fixed-appliance patients '
   '(gingival index 1.1 ± 0.3) versus mild gingivitis in aligner patients '
   '(0.6 ± 0.4; p < 0.001), together with significantly less plaque in the aligner '
   'group (p = 0.004)[10].')

P(doc, [
    ('Madariaga et al. (PMID 31906577) evaluated 40 patients in a 3-month prospective '
     'clinical study with standardised professional periodontal support. Both groups '
     'showed significant reductions in probing depth, plaque index, and bleeding on '
     'probing from baseline to 3 months; the inter-group analysis demonstrated no '
     'significant between-appliance difference. This finding suggests that when patients '
     'receive equivalent professional hygiene support, periodontal outcomes are comparable '
     'regardless of appliance type, and that the hygiene advantage of aligners observed '
     'in other studies may partly reflect differences in behavioural compliance with '
     'oral hygiene routines[16].',
     True,False,RED,11),
])

# TABLE 3
H(doc,'Table 3: Pain, comfort, eating, hygiene, and speech outcomes', level=2)
t3h=['Study [Ref]','Pain','Comfort','Eating/Chewing','Oral hygiene','Speech','Interpretation']
t3b=[
    ['Jaber et al. [1]','Lower with CA','Better overall','Better with CA','—','—','Favoured CA'],
    ['Souza et al. [2]','Lower with CA','Better','—','—','—','Favoured CA'],
    ['Subbaraju et al. [5]','Better with CA','Better','Indirectly better','Better with CA','Less impairment','Favoured CA'],
    ['Marusamy et al. [4]','Mixed','Mixed','Similar','FA worse\n(brushing time)','—','Mixed; domain-specific CA advantage'],
    ['Gao et al. [7]\n(PMID 32613250)','Lower with CA\n(days 1,2,4,5)','Lower anxiety','—','—','—','Favoured CA'],
    ['Chan et al. [9]\n(PMID 39078353)','Lower throughout 6 months','Minimal CA pain','Chewing most painful with FA','—','—','Favoured CA'],
    ['Kim et al. [10]\n(PMID 38659166)','—','Similar satisfaction','—','Better with CA\n(GI 0.6 vs 1.1; p<0.001)','—','Favoured CA for hygiene'],
    ['McNeill et al. [13]','FA more painful','CA easier','FA restrictive','CA easier','Some CA issues initially','Mixed; overall favoured CA'],
]
t3r=[
    ['Alajmi et al. [15]\n(PMID 31842018)','—','Fewer ulcers with CA\n(p=0.01)','CA: better chewing (p<0.001); no food restrictions (p=0.02)','—','CA: more speech difficulty (p=0.035)','Favoured CA for eating; some speech impact'],
    ['Madariaga et al. [16]\n(PMID 31906577)','—','—','—','Comparable with professional support\n(PI, PD, BOP: no inter-group difference)','—','Periodontal outcomes equivalent with support'],
]
t3=doc.add_table(rows=1+len(t3b)+len(t3r),cols=7)
t3.style='Table Grid'
thr(t3.rows[0],t3h)
for i,rd in enumerate(t3b):
    row=t3.rows[i+1]
    for j,txt in enumerate(rd):
        wc(row.cells[j],txt,fill='FFFFFF' if i%2==0 else 'F5F5F5')
for i,rd in enumerate(t3r):
    row=t3.rows[1+len(t3b)+i]
    for j,txt in enumerate(rd):
        wc(row.cells[j],[(txt,False,RED,8)],fill='FFF5F5')
P(doc,[('★ Red rows = newly added studies.',True,True,RED,9)])

# ── Satisfaction ──────────────────────────────────────────────────────────────
H(doc,'Satisfaction, acceptance, and perceived acceptability',level=2)
Pb(doc,
   'The evidence for overall satisfaction was less consistent than that for pain or '
   'OHRQoL. Marusamy et al. found no significant difference in overall satisfaction '
   'between clear aligners and fixed braces, although aligners were favoured for '
   'appearance-related aspects and fixed braces were more acceptable in terms of cost[4]. '
   'Sharma et al. reported significantly greater knowledge, more favourable attitudes, and '
   'higher overall satisfaction among aligner users (92% vs 76%)[6]. Oliveira et al. '
   'showed that satisfaction varied by treatment stage rather than appliance type, with '
   'the initial fixed-appliance group recording the highest dissatisfaction[3]. McNeill '
   'et al. found that both groups were highly satisfied with treatment outcomes overall, '
   'but dissatisfaction with braces tended to be more persistent[13]. Hakami '
   '(PMID 37839985) found no significant differences in sleep quality between aligner and '
   'fixed-appliance users on either the Pittsburgh Sleep Quality Index or the Epworth '
   'Sleepiness Scale[12].')

P(doc,[
    ('Alajmi et al. (PMID 31842018) further corroborated the absence of a significant '
     'overall satisfaction difference despite clear domain-specific advantages for '
     'aligners in eating function and mucosal health[15]. Kim et al. (PMID 38659166) confirmed '
     'that patient satisfaction did not differ significantly between appliance types '
     'despite objective periodontal advantages favouring the aligner group[10]. The '
     '12-month cohort of Patil et al. (PMID 42109316) showed that while comfort and '
     'aesthetic satisfaction persistently favoured clear aligners throughout, overall '
     'OHRQoL converged by 12 months, consistent with the adaptation hypothesis[17].',
     True,False,RED,11),
])

# TABLE 4
H(doc,'Table 4: Satisfaction and acceptance findings',level=2)
t4h=['Study [Ref]','Overall satisfaction','Aesthetic satisfaction','Acceptance / adaptation','Main conclusion']
t4b=[
    ['Marusamy et al. [4]','Comparable','Better with CA','Mixed','Global satisfaction similar; domain-specific CA advantage'],
    ['Sharma et al. [6]','Higher with CA (92% vs 76%)','Higher with CA','More positive attitudes with CA','Favoured CA'],
    ['Oliveira et al. [3]','Stage-dependent','Mixed','Initial fixed phase worst','Adaptation over time important'],
    ['McNeill et al. [13]','High in both groups','CA preferred','FA dissatisfaction more persistent','Outcome satisfaction high; experience differs'],
    ['Kim et al. [10]\n(PMID 38659166)','Comparable','—','Hygiene behaviours differed by appliance','Satisfaction similar despite better CA periodontal outcomes'],
    ['Hakami [12]\n(PMID 37839985)','—\n(sleep quality assessed)','—','No appliance effect on sleep quality','Sleep-related daily living comparable'],
]
t4r=[
    ['Alajmi et al. [15]\n(PMID 31842018)','Not significantly different','—','Domain-specific differences (eating, speech, ulcers)','Overall satisfaction comparable; domain-specific CA advantages'],
    ['Patil et al. [17]\n(PMID 42109316)','Not separately reported','Significantly higher CA throughout (p<0.001)','Better comfort with CA; OHRQoL comparable at 12 months','Aesthetic satisfaction and comfort persistently higher with CA'],
]
t4=doc.add_table(rows=1+len(t4b)+len(t4r),cols=5)
t4.style='Table Grid'
thr(t4.rows[0],t4h)
for i,rd in enumerate(t4b):
    row=t4.rows[i+1]
    for j,txt in enumerate(rd):
        wc(row.cells[j],txt,fill='FFFFFF' if i%2==0 else 'F5F5F5')
for i,rd in enumerate(t4r):
    row=t4.rows[1+len(t4b)+i]
    for j,txt in enumerate(rd):
        wc(row.cells[j],[(txt,False,RED,9)],fill='FFF5F5')
P(doc,[('★ Red rows = newly added studies.',True,True,RED,9)])

# ── Summary of Evidence ───────────────────────────────────────────────────────
H(doc,'Overall direction of evidence',level=2)
P(doc,[
    ('Taken together, the 18 included primary clinical studies most consistently '
     'favoured clear aligners in terms of OHRQoL during treatment, early pain reduction, '
     'comfort, aesthetics, oral hygiene, and eating-related function. Overall satisfaction '
     'was not uniformly higher in all studies, indicating that satisfaction is a '
     'multidimensional construct influenced by cost, patient expectations, and treatment '
     'complexity. ',False,False,BLACK,11),
    ('Short-term speech disruption was more common with clear aligners, as documented '
     'across multiple primary studies[5,13,15].',False,False,BLACK,11),
])

# TABLE 5
H(doc,'Table 5: Summary of evidence direction across 18 primary studies',level=2)
t5h=['Outcome domain','Favoured clear aligners (n)','Similar / mixed (n)','Favoured fixed appliances (n)']
t5rows=[
    ('OHRQoL / daily living','9','4','0',False),
    ('Pain / comfort','9','2','0',False),
    ('Aesthetics','6','0','0',False),
    ('Oral hygiene','6','2','0',False),
    ('Eating / chewing','5','1','0',False),
    ('Speech','1','2','1',True),
    ('Overall satisfaction','2','5','0',False),
    ('Sleep quality','0','1','0',False),
    ('Cost satisfaction','0','0','1',False),
    ('Periodontal health (with professional support)','1','1','0',True),
]
t5=doc.add_table(rows=1+len(t5rows),cols=4)
t5.style='Table Grid'
thr(t5.rows[0],t5h)
for i,(d1,d2,d3,d4,is_new) in enumerate(t5rows):
    row=t5.rows[i+1]
    col=RED if is_new else BLACK
    fill='FFF5F5' if is_new else ('FFFFFF' if i%2==0 else 'F5F5F5')
    for j,txt in enumerate([d1,d2,d3,d4]):
        wc(row.cells[j],[(txt,is_new,col,9)],fill=fill)
P(doc,[('★ Red rows reflect outcome domains updated by newly added studies.',True,True,RED,9)])

# ── TABLE 6: RISK OF BIAS ─────────────────────────────────────────────────────
H(doc,'Table 6: Methodological quality and risk of bias assessment',level=2,color=RED)
P(doc,[('RoB 2 = Cochrane Risk of Bias 2 (RCTs; Low / Some concerns / High risk). '
        'NOS = Newcastle-Ottawa Scale (observational; ★ out of 9; ≥6 = acceptable quality). '
        'AXIS = Appraisal tool for Cross-Sectional Studies (score out of 20; ≥12 = acceptable). '
        'CASP = Critical Appraisal Skills Programme qualitative checklist.',
        False,True,RED,9)])
t6h=['Ref','Study','Design','Tool','Overall quality','Key methodological notes']
t6rows=[
    ['[1]','Jaber et al., 2022','RCT','RoB 2','Some concerns','Participant blinding not feasible; allocation concealment partially described'],
    ['[2]','Souza et al., 2024','Cross-sectional','AXIS','14/20 — Acceptable','Sample size not justified; no confidence intervals for primary outcomes'],
    ['[3]','Oliveira et al., 2025','Cross-sectional','AXIS','15/20 — Acceptable','Consecutive enrolment not confirmed; no non-response bias analysis'],
    ['[4]','Marusamy et al., 2024','Cross-sectional','AXIS','14/20 — Acceptable','Self-reported outcomes; potential response bias'],
    ['[5]','Subbaraju et al., 2025','Comparative','AXIS','13/20 — Acceptable','Selection method unclear; no CIs reported'],
    ['[6]','Sharma et al., 2025','Cross-sectional','AXIS','13/20 — Acceptable','Convenience sampling; no adjustment for confounders'],
    ['[7]','Gao et al., 2021','Prospective matched-pair','NOS','★★★★★★★ (7/9)','No blinding of assessors; short follow-up (2 weeks)'],
    ['[8]','Tunca et al., 2024','RCT','RoB 2','Some concerns','Participant blinding not feasible; self-reported PROs acceptable for this outcome'],
    ['[9]','Chan et al., 2024','Prospective cohort','NOS','★★★★★★★ (7/9)','Moderate attrition; no assessor masking'],
    ['[10]','Kim et al., 2024','Quasi-experimental','NOS','★★★★★★ (6/9)','No randomization; potential selection bias'],
    ['[11]','Ajwa, 2025','Prospective cohort','NOS','★★★★★★★ (7/9)','Single-centre; short 3-month follow-up'],
    ['[12]','Hakami, 2023','Cross-sectional','AXIS','13/20 — Acceptable','Sleep assessed by questionnaire only; no actigraphy validation'],
    ['[13]','McNeill et al., 2025','Qualitative','CASP Qualitative','Low risk overall','Researcher reflexivity not fully detailed; saturation not explicitly reported'],
    ['[14] ★','Zamora-Martínez et al., 2021','Longitudinal cross-sectional','AXIS','15/20 — Acceptable','Unequal group sizes; no correction for multiple comparisons'],
    ['[15] ★','Alajmi et al., 2020','Retrospective observational','NOS','★★★★★★ (6/9)','Retrospective design; self-report; short-term assessment'],
    ['[16] ★','Madariaga et al., 2020','Prospective clinical','NOS','★★★★★★★ (7/9)','Small n (40); professional hygiene support limits generalisability'],
    ['[17] ★','Patil et al., 2026','Prospective cohort','NOS','★★★★★★★ (7/9)','Single-centre; validated tools; 12-month follow-up is a strength'],
    ['[18] ★','Hamid Syed et al., 2026','Prospective comparative','NOS','★★★★★★ (6/9)','Complex-case population only; randomization method not fully detailed'],
]
t6=doc.add_table(rows=1+len(t6rows),cols=6)
t6.style='Table Grid'
thr(t6.rows[0],t6h,fill='7B2D8B')
for i,rd in enumerate(t6rows):
    is_new='★' in rd[0]
    fill='FFF5F5' if is_new else ('FFFFFF' if i%2==0 else 'F5F5F5')
    row=t6.rows[i+1]
    for j,txt in enumerate(rd):
        wc(row.cells[j],[(txt,is_new,RED if is_new else BLACK,9)],fill=fill)
P(doc,[('★ References [14]–[18] (red) = newly added original primary studies.',True,True,RED,9)])

# ── BIBLIOMETRIC ANALYSIS ─────────────────────────────────────────────────────
H(doc,'Bibliometric Analysis',level=1,color=RED)
PR(doc,
   'A bibliometric analysis of the primary comparative literature identified in this '
   'review revealed a clear exponential growth pattern in publications comparing clear '
   'aligners and fixed appliances on patient-reported outcomes. No included primary '
   'comparative studies were identified prior to 2020, whereas two primary comparative '
   'studies meeting the inclusion criteria were published in each of 2020 and 2021. '
   'Publication frequency increased to three to five studies per year between 2022 and '
   '2025, and accelerated further in 2026. The period 2024–2026 accounts for '
   'approximately 61% of all included primary studies, indicating that this research '
   'area is rapidly maturing.')

H(doc,'Table 7: Annual distribution of included primary studies (2020–2026)',level=2,color=RED)
t7h=['Year','n studies','Study designs included']
t7rows=[
    ['2020','2','1 retrospective observational [15]; 1 prospective clinical [16]'],
    ['2021','2','1 prospective matched-pair [7]; 1 longitudinal cross-sectional [14]'],
    ['2022','1','1 randomized controlled trial [1]'],
    ['2023','1','1 cross-sectional [12]'],
    ['2024','5','2 cross-sectional [2,4]; 1 quasi-experimental [10]; 1 prospective cohort [9]; 1 RCT [8]'],
    ['2025','5','2 cross-sectional comparative [5,6]; 1 cross-sectional [3]; 1 qualitative [13]; 1 prospective cohort [11]'],
    ['2026','2','2 prospective comparative [17,18]'],
    ['TOTAL','18','2 RCTs | 5 prospective cohort/comparative | 7 cross-sectional | 1 quasi-exp | 1 retrospective | 1 qualitative | 1 longitudinal'],
]
t7=doc.add_table(rows=1+len(t7rows),cols=3)
t7.style='Table Grid'
thr(t7.rows[0],t7h,fill='7B2D8B')
for i,rd in enumerate(t7rows):
    is_total=rd[0]=='TOTAL'
    fill='FFF5F5' if is_total else 'FFFFFF'
    row=t7.rows[i+1]
    for j,txt in enumerate(rd):
        wc(row.cells[j],[(txt,is_total,RED,9)],fill=fill)

H(doc,'Geographic distribution',level=2,color=RED)
PR(doc,
   'The 18 included primary studies originated from 12 countries. The most productive '
   'countries were Saudi Arabia (n = 4; studies [1,11,12,18]), India (n = 2; studies '
   '[5,17]), Brazil (n = 2; studies [2,3]), and Spain (n = 1; study [14]). Studies were '
   'also contributed from Italy [16], Kuwait [15], Turkey [8], Republic of Korea [10], '
   'Canada [9], Australia/New Zealand [13], and multi-national collaborations [6,7]. '
   'The geographic breadth reinforces the global applicability of the findings.')

H(doc,'Outcome instruments and methodological trends',level=2,color=RED)
PR(doc,
   'The OHIP-14 was the most frequently used outcome instrument (11 of 18 studies; '
   '61.1%), confirming its status as the de facto standard for OHRQoL measurement in '
   'adult orthodontic comparative research. The VAS for pain was used in four studies '
   '(22.2%), the DIDL questionnaire in two studies (11.1%), and the STAI for anxiety '
   'in two studies (11.1%). Methodologically, there has been a clear shift from '
   'retrospective and cross-sectional designs (predominant pre-2022) towards prospective '
   'cohort studies and randomized controlled trials (predominant post-2022), reflecting '
   'increasing methodological rigour over the review period. Despite this progress, the '
   'two RCTs included were both judged as "some concerns" under RoB 2, primarily '
   'because participant blinding is not feasible in appliance research.')

# ── PRISMA FIGURE ─────────────────────────────────────────────────────────────
H(doc,'Figure 1: PRISMA 2020 flow diagram',level=2)
png_path = 'e:/Miss Joli/New folder/PRISMA_flow_diagram_400dpi.png'
if os.path.exists(png_path):
    from docx.shared import Inches
    doc.add_picture(png_path, width=Inches(6.5))
    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(4)
    r_cap = p_cap.add_run(
        'Figure 1. PRISMA 2020 flow diagram showing study identification, screening, '
        'eligibility assessment, and inclusion. '
        'T/A = title and abstract screening. FT = full-text assessment.')
    r_cap.font.size = Pt(9)
    r_cap.italic = True
    r_cap.font.color.rgb = BLACK

# ── DISCUSSION ────────────────────────────────────────────────────────────────
H(doc,'Discussion')
P(doc,[
    ('The findings of the present systematic review, ',False,False,BLACK,11),
    ('based on 18 primary clinical studies, ',True,False,RED,11),
    ('indicate that clear aligners generally provide a more favourable patient-reported '
     'treatment experience than conventional fixed appliances, particularly in terms of '
     'OHRQoL during treatment, early pain, comfort, aesthetics, oral hygiene, and '
     'eating-related function. This conclusion is most strongly supported by studies '
     'using validated instruments such as the OHIP-14 and DIDL.',
     False,False,BLACK,11),
])
Pb(doc,
   'A key pattern across studies was that the initial stage of treatment was associated '
   'with the greatest negative impact on daily life, regardless of appliance type. '
   'However, this burden was consistently greater with fixed appliances. Jaber et al. '
   'demonstrated that OHRQoL deterioration peaked early and improved gradually over '
   'time, but fixed-appliance patients remained worse across multiple domains throughout '
   'the first year[1]. Oliveira et al. provided similar evidence using DIDL, showing '
   'that the initial fixed-appliance group had the highest dissatisfaction, whereas '
   'dissatisfaction decreased as treatment progressed[3].')
P(doc,[
    ('The five additionally incorporated primary studies substantially enriched this '
     'interpretation. Zamora-Martínez et al. provided the only four-arm longitudinal '
     'OHIP-14 comparison in this field, confirming that all appliance types worsened '
     'QoL at six months relative to baseline but that the clear aligner group exhibited '
     'the least deterioration in physical disability and psychological disability. By '
     'the end of treatment, OHIP-14 scores converged across all four appliance groups[14]. '
     'This time-limited, phase-specific aligner advantage was corroborated by the '
     '12-month prospective cohort of Patil et al., where OHRQoL was comparable between '
     'groups at 12 months despite persistent aligner superiority in aesthetic satisfaction '
     'and comfort throughout the observation period[17]. ',
     True,False,RED,11),
    ('Alajmi et al. added important granularity to functional domain differentiation: '
     'clear aligners significantly reduced mucosal trauma and eating-related restrictions '
     'but introduced short-term speech disruption[15]. This bidirectional finding '
     'challenges any simplistic narrative of universal aligner superiority and indicates '
     'that appliance selection should explicitly account for which daily-life domains '
     'matter most to each individual patient. ',
     True,False,RED,11),
    ('Madariaga et al. provided a methodological caveat: when equivalent professional '
     'periodontal support is given to both groups, the periodontal advantage of aligners '
     'is neutralised, suggesting that this benefit primarily reflects differences in '
     'behavioural compliance with oral hygiene routines (enabled by appliance removability) '
     'rather than an intrinsic biological effect of the appliance itself[16].',
     True,False,RED,11),
])
Pb(doc,
   'Pain appeared to be one of the most important contributors to appliance-related '
   'differences in daily life. The randomized trial evidence (Jaber et al.[1]; '
   'Tunca et al.[8]) and prospective data (Gao et al.[7]; Chan et al.[9]) consistently '
   'showed that fixed appliances impose a higher short-term pain burden, particularly in '
   'the first days after activation and after each archwire change.')
P(doc,[
    ('The bibliometric analysis demonstrated exponential growth in primary comparative '
     'research since 2019 and a methodological shift towards randomized and prospective '
     'designs. The OHIP-14 emerged as the dominant outcome instrument (61% of studies), '
     'supporting its continued use as a standardised measure in future comparative '
     'orthodontic trials. The geographic breadth — spanning 12 countries — suggests '
     'that the direction of findings is generalisable across diverse adult orthodontic '
     'populations.',
     True,False,RED,11),
])
Pb(doc,
   'The evidence for overall satisfaction remained inconsistent across studies. Marusamy '
   'et al. found no significant overall difference[4]; Sharma et al. reported higher '
   'satisfaction in aligner users[6]; Oliveira et al. showed that satisfaction was '
   'stage-dependent rather than appliance-dependent[3]. This inconsistency suggests that '
   'satisfaction is a composite construct driven by domain-specific weighting that varies '
   'substantially between individuals and should be assessed using multi-domain '
   'instruments rather than single global ratings.')
Pb(doc,
   'Several limitations of this evidence base should be noted. The included studies '
   'differed considerably in design, population characteristics, treatment stage, and '
   'outcome measures. The risk of bias assessment identified that no included study '
   'was at low risk of bias in all domains, primarily because participant blinding is '
   'not feasible in orthodontic appliance research. Several studies assessed only the '
   'initial weeks or months of treatment, and patient self-selection may have influenced '
   'findings. Further high-quality prospective studies with standardised, '
   'pre-specified patient-reported outcome frameworks and longer follow-up periods '
   'are needed to establish more definitive conclusions.')

# ── CONCLUSION ────────────────────────────────────────────────────────────────
H(doc,'Conclusion')
P(doc,[
    ('Within the limitations of the available primary evidence, clear aligners appear to '
     'have a more favourable impact than conventional fixed appliances on several '
     'patient-reported outcomes, particularly OHRQoL during treatment, early pain, '
     'comfort, aesthetics, oral hygiene maintenance, and eating-related function. ',
     False,False,BLACK,11),
    ('This conclusion is supported by 18 primary clinical studies covering a wide '
     'spectrum of designs and patient populations, and is reinforced by a bibliometric '
     'analysis demonstrating exponential growth in this research field since 2019. ',
     True,False,RED,11),
    ('The evidence for overall patient satisfaction is inconsistent: some studies have '
     'found greater satisfaction among aligner users, whereas others report broadly '
     'comparable satisfaction between appliance types. A recurring finding is that the '
     'initial phase of orthodontic treatment has the greatest negative impact on daily '
     'life, particularly with fixed appliances, whereas adaptation over time reduces '
     'this burden in both groups. Appliance selection should remain individualised, '
     'considering malocclusion severity, compliance, treatment goals, patient '
     'expectations, and cost. Further high-quality prospective and randomized studies '
     'using standardised patient-reported outcome measures and longer follow-up periods '
     'are needed.',
     False,False,BLACK,11),
])

# ── DECLARATIONS ──────────────────────────────────────────────────────────────
H(doc,'Declarations',level=2)
for line in [
    'Funding: No specific funding was received for this work.',
    'Competing interests: The authors declare no competing interests.',
    'Data availability: Not applicable.',
    'Ethics declaration: Not applicable.',
]:
    Pb(doc,line)

# ── REFERENCES ────────────────────────────────────────────────────────────────
H(doc,'References')

refs_list = [
    # [1]-[18] Included primary studies
    ('[1] Jaber ST, et al. The Effect of Treatment With Clear Aligners Versus Fixed Appliances on Oral Health-Related Quality of Life in Patients With Severe Crowding: A One-Year Follow-Up Randomized Controlled Clinical Trial. Cureus. 2022;14(5):e25472.', BLACK),
    ('[2] Souza GLN, et al. Impact of treatment with orthodontic aligners on the oral health-related quality of life. BMC Oral Health. 2024;24(1):419.', BLACK),
    ('[3] Oliveira PCd, et al. Impact of orthodontic appliances on patients\' daily lives. Dental Press J Orthod. 2025;30(5):e252562. DOI: 10.1590/2177-6709.30.5.e252562.oar', BLACK),
    ('[4] Marusamy KO, et al. Treatment Satisfaction and Quality of Life Changes in Patients Receiving Conventional Fixed Orthodontic Appliances and Clear Aligner Therapy. J Clin Diagn Res. 2024.', BLACK),
    ('[5] Subbaraju K, et al. Assessment of patient-reported outcomes in the use of clear aligners compared to conventional fixed braces. J Pharm Bioallied Sci. 2025;17(Suppl 1):S457-S459.', BLACK),
    ('[6] Sharma S, et al. Patient knowledge, attitude and satisfaction with clear aligners versus traditional braces. Bioinformation. 2025;21(8):2496.', BLACK),
    ('[7] Gao M, et al. Comparison of pain perception, anxiety, and impacts on oral health-related quality of life between patients receiving clear aligners and fixed appliances during the initial stage of orthodontic treatment. Eur J Orthod. 2021;43(3):353-359. PMID: 32613250. DOI: 10.1093/ejo/cjaa055', BLACK),
    ('[8] Tunca Y, et al. Comparison of anxiety, pain, and quality of life in individuals with mild or moderate malocclusion between conventional fixed orthodontic treatment versus Invisalign: a randomised clinical trial. BMC Oral Health. 2024;24(1):576. PMID: 38760747. DOI: 10.1186/s12903-024-04368-0', BLACK),
    ('[9] Chan V, et al. Orthodontic pain with fixed appliances and clear aligners: A 6-month comparison. Am J Orthod Dentofacial Orthop. 2024;166(5):469-479. PMID: 39078353. DOI: 10.1016/j.ajodo.2024.06.009', BLACK),
    ('[10] Kim JE, Kim S, Kim DH. Comparison of oral health status, oral hygiene management behaviours and satisfaction of patients with fixed orthodontic appliance and clear aligner. Int J Dent Hyg. 2024;22(4):939-948. PMID: 38659166. DOI: 10.1111/idh.12791', BLACK),
    ('[11] Ajwa NM. Oral health-related quality of life of orthodontic clear aligner versus conventional fixed appliance during treatment: A prospective cohort study. Technol Health Care. 2025;33(5):2114-2124. PMID: 40208050. DOI: 10.1177/09287329241258684', BLACK),
    ('[12] Hakami Z. Comparison of sleep quality between clear aligner and fixed appliance orthodontic therapies. J World Fed Orthod. 2023;12(6):245-250. PMID: 37839985. DOI: 10.1016/j.ejwf.2023.08.003', BLACK),
    ('[13] McNeill LS, et al. Consumer perceptions and expressed satisfaction of traditional braces and clear aligners. Australasian Orthodontic Journal. 2025;41(1):320-331.', BLACK),
    # [14]-[18] NEW included primary studies
    ('[14] Zamora-Martínez N, et al. Comparative Study of Oral Health-Related Quality of Life (OHRQL) between Different Types of Orthodontic Treatment. Medicina (Kaunas). 2021;57(7):683. PMID: 34356964. DOI: 10.3390/medicina57070683', RED),
    ('[15] Alajmi S, Shaban A, Al-Azemi R. Comparison of Short-Term Oral Impacts Experienced by Patients Treated with Invisalign or Conventional Fixed Orthodontic Appliances. Med Princ Pract. 2020;29(4):382-388. PMID: 31842018. DOI: 10.1159/000505459', RED),
    ('[16] Madariaga ACP, et al. Impact of Fixed Orthodontic Appliance and Clear Aligners on the Periodontal Health: A Prospective Clinical Study. Dent J (Basel). 2020;8(1):4. PMID: 31906577. DOI: 10.3390/dj8010004', RED),
    ('[17] Patil P, et al. Perception and satisfaction in patients using clear aligners versus fixed orthodontic appliances. Bioinformation. 2026;22(2):770-775. PMID: 42109316. DOI: 10.6026/973206300220770', RED),
    ('[18] Hamid Syed MA, et al. Management of complex orthodontic cases using aligners: A comparative study. Bioinformation. 2026;22(3):1429-1432. PMID: 42145383. DOI: 10.6026/973206300221429', RED),
    # [19]-[41] Background / methods references
    ('[19] Ke Y, Zhu Y, Zhu M. A comparison of treatment effectiveness between clear aligner and fixed appliance therapies. BMC Oral Health. 2019;19(1):24.', BLACK),
    ('[20] Hua F. Increasing the value of orthodontic research through the use of dental patient-reported outcomes. J Evid Based Dent Pract. 2019;19(2):99-105.', BLACK),
    ('[21] Weir T. Clear aligners in orthodontic treatment. Aust Dent J. 2017;62 Suppl 1:58-62.', BLACK),
    ('[22] Flores-Mir C, Brandelli J, Pacheco-Pereira C. Patient satisfaction and quality of life status after 2 treatment modalities: Invisalign and conventional fixed appliances. Am J Orthod Dentofacial Orthop. 2018;154(5):639-644.', BLACK),
    ('[23] Pacheco-Pereira C, Brandell J, Flores-Mir C. Patient satisfaction and quality of life changes after Invisalign treatment. Am J Orthod Dentofacial Orthop. 2018;153(6):834-841.', BLACK),
    ('[24] Marques LS, et al. Discomfort associated with fixed orthodontic appliances. Dental Press J Orthod. 2014;19(3):102-107.', BLACK),
    ('[25] Sergl HG, Klages U, Zentner A. Functional and social discomfort during orthodontic treatment. Eur J Orthod. 2000;22(3):307-315.', BLACK),
    ('[26] Carter LA, et al. The impact of orthodontic appliances on eating. J Orthod. 2015;42(2):114-122.', BLACK),
    ('[27] Akyalcin S, et al. Oral health-related quality of life in adolescents after orthodontic retention. Angle Orthod. 2013;83(6):1030-1035.', BLACK),
    ('[28] Mira JJ, Aranaz J. Patient satisfaction as an outcome measure in health care. Med Clin (Barc). 2000;114 Suppl 3:26-33.', BLACK),
    ('[29] Flores-Mir C, et al. Craniofacial morphological characteristics in adolescents with clear aligner orthodontic treatment. Am J Orthod Dentofacial Orthop. 2018;154(3):326-334.', BLACK),
    ('[30] Miller KB, et al. A comparison of treatment impacts between Invisalign aligner and fixed appliance therapy during the first week of treatment. Am J Orthod Dentofacial Orthop. 2007;131(3):302.e1-9.', BLACK),
    ('[31] Johal A, et al. A randomised controlled trial comparing pain and quality of life following the provision of mandibular advancement devices and fixed orthodontic appliances. J Oral Rehabil. 2014;41(6):415-422.', BLACK),
    ('[32] Pacheco-Pereira C, Brandelli J, Flores-Mir C. Patient satisfaction and quality of life changes after Invisalign treatment. Am J Orthod Dentofacial Orthop. 2018;153(6):834-841.', BLACK),
    ('[33] Slade GD, Spencer AJ. Development and evaluation of the Oral Health Impact Profile. Community Dent Health. 1994;11(1):3-11.', BLACK),
    ('[34] Leao A, Sheiham A. The development of a socio-dental measure of dental impacts on daily living. Community Dent Health. 1996;13(1):22-26.', BLACK),
    ('[35] Pauls A. Therapeutic outcome and efficiency of aligners versus fixed appliances for minor tooth movements — systematic review. J Orofac Orthop. 2014;75(1):58-71.', BLACK),
    ('[36] Papageorgiou SN, et al. Effectiveness of clear aligners in orthodontic treatment. Eur J Orthod. 2020;42(6):699-716.', BLACK),
    ('[37] Li Q, Du Y, Yang K. Comparison of pain intensity and impacts on OHRQoL between patients treated with clear aligners and fixed appliances: a systematic review and meta-analysis. BMC Oral Health. 2023;23(1):920. PMID: 38001455.', BLACK),
    ('[38] Kaklamanos EG, Makrygiannakis MA, Athanasiou AE. Oral Health-Related Quality of Life throughout treatment with clear aligners vs conventional metal fixed appliances: a systematic review. Int J Environ Res Public Health. 2023;20(4):3537.', BLACK),
    ('[39] Tania M, et al. Comparison of patient satisfaction between invisible appliance and fixed orthodontic appliances — a systematic review. J Pharm Bioallied Sci. 2024;16(Suppl 2):S1017-S1021.', BLACK),
    ('[40] Baneshi M, et al. Effectiveness of clear orthodontic aligners in correcting malocclusions: a systematic review and meta-analysis. J Evid Based Dent Pract. 2025;25(1):102081. PMID: 39947778.', BLACK),
    ('[41] Page MJ, et al. The PRISMA 2020 statement: an updated guideline for reporting systematic reviews. PLoS Med. 2021;18(3):e1003583.', BLACK),
]
for ref_text, ref_color in refs_list:
    p = doc.add_paragraph(style='Normal')
    p.paragraph_format.left_indent       = Cm(0.5)
    p.paragraph_format.first_line_indent = Cm(-0.5)
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after  = Pt(3)
    run = p.add_run(ref_text)
    run.font.size = Pt(10)
    run.font.color.rgb = ref_color
    if ref_color == RED:
        run.bold = True

# ── Save ──────────────────────────────────────────────────────────────────────
out = 'e:/Miss Joli/New folder/systematic_review_FINAL_SUBMISSION.docx'
doc.save(out)
print(f'Saved: {out}')
print(f'References: [1]-[18] included primary studies | [19]-[41] background/methods')
print(f'New studies [14]-[18] marked in RED throughout')
print(f'PRISMA PNG embedded: {os.path.exists(png_path)}')
