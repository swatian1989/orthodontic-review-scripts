"""
patch_meta.py
Rebuilds joli paper FINAL.docx from the base joli paper.docx with:
  - Methods 2.6 (3-analysis meta-analysis, Wan et al. IQR method)
  - Section 3.8 (6 subsections, 3 studies: Jaber + Tunca + Zamora)
  - Figures 2 (3-panel forest), 3 (funnel), 4 (timecourse)
"""

import os
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

BASE     = r"e:\Miss Joli\New folder"
SRC      = os.path.join(BASE, "joli paper.docx")
OUT      = os.path.join(BASE, "joli paper FINAL.docx")
FIG_F    = os.path.join(BASE, "forest_plot_R.png")   # 3-panel
FIG_FUN  = os.path.join(BASE, "funnel_plot_R.png")
FIG_TC   = os.path.join(BASE, "timecourse_R.png")

RED = RGBColor(0xCC, 0x00, 0x00)
BLK = RGBColor(0x00, 0x00, 0x00)

def mkp(doc, text, color=RED, bold=False, italic=False, align='justify', size=11):
    p = doc.add_paragraph(style='Normal')
    if align == 'justify': p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    elif align == 'center': p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(text)
    r.font.color.rgb = color; r.bold = bold
    r.italic = italic; r.font.size = Pt(size)
    e = p._element; doc.element.body.remove(e); return e

def mkh(doc, text, level=3):
    p = doc.add_paragraph(style='Normal')
    r = p.add_run(text)
    r.font.color.rgb = RED; r.bold = True
    r.font.size = Pt(12 if level == 2 else 11)
    e = p._element; doc.element.body.remove(e); return e

def mki(doc, path, w=6.0):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run().add_picture(path, width=Inches(w))
    e = p._element; doc.element.body.remove(e); return e

def mkc(doc, text):
    return mkp(doc, text, color=RED, italic=True, align='center', size=9)

# ── open base doc ─────────────────────────────────────────────
doc = Document(SRC)
body = doc.element.body

# locate anchors
results_pos = ref_pos = None
for i, p in enumerate(doc.paragraphs):
    t = p.text.strip().lower()
    if results_pos is None and t == 'results':
        results_pos = list(body).index(p._element)
    if ref_pos is None and t.startswith('references'):
        ref_pos = list(body).index(p._element)

print(f"Results body-pos={results_pos}  References body-pos={ref_pos}")

# ═══════════════════════════════════════════════════════════
# 1. METHODS 2.6
# ═══════════════════════════════════════════════════════════
m_elems = [
    mkh(doc, '2.6 Meta-Analysis Methods', level=3),
    mkp(doc,
        'A quantitative meta-analysis was conducted for the OHIP-14 total score '
        'where at least two independent studies provided extractable group-level data. '
        'Effect sizes were calculated as Hedges\' g (bias-corrected SMD) using the '
        'escalc() function from the metafor package [42] in R v4.5.1 [43]. Positive '
        'Hedges\' g indicates worse OHRQoL in the fixed-appliance group (favours clear '
        'aligners). Pooled estimates used the DerSimonian-Laird random-effects model. '
        'For Zamora-Martinez et al. [14], which reported medians and interquartile '
        'ranges (IQRs), medians were used as mean proxies and SDs were estimated as '
        'SD = IQR/1.35 (Wan et al. 2014 [44]). Heterogeneity was assessed by '
        'Cochran\'s Q and I² (0-25% negligible, 25-50% low, 50-75% moderate, '
        '>75% high). Three pre-specified time-window analyses were conducted: '
        '(i) early phase (≤1 week/Day 1), (ii) extended phase (2-3 weeks), '
        'and (iii) medium-term phase (6 months). Publication-bias assessment '
        'via funnel plot requires ≥10 studies and was therefore not performed. '
        'Analyses comply with PRISMA 2020 guidelines.'),
]

# insert before Results
if results_pos:
    for e in reversed(m_elems):
        body.insert(results_pos, e)
    print(f"  Inserted Methods 2.6 ({len(m_elems)} elements)")

# ═══════════════════════════════════════════════════════════
# 2. SECTION 3.8
# ═══════════════════════════════════════════════════════════
s_elems = [
    mkh(doc, '3.8 Meta-Analysis of OHIP-14 Outcomes', level=3),

    mkp(doc,
        'Five of the 18 included studies used the OHIP-14 total score as a primary '
        'OHRQoL outcome [1,7,8,11,14]. Three provided sufficient data for quantitative '
        'pooling across three time-window analyses: Jaber et al. 2022 [1] (RCT, n=18/group; '
        'means ±SD at six time points), Tunca et al. 2024 [8] (RCT, n=30/group; '
        'means ±SD at three time points), and Zamora-Martinez et al. 2021 [14] '
        '(prospective cohort, n=30/group; medians and IQRs converted to SDs via '
        'Wan et al. 2014 [44]). Gao et al. 2021 [7] reported OHIP-14 in figures only '
        '(no tabulated values); Ajwa 2025 [11] reported only between-group p-values. '
        'Both are included in the narrative synthesis. '
        'All pooling used DerSimonian-Laird random-effects (R v4.5.1; metafor v5.0.1).'),

    mkp(doc,
        '3.8.1 Primary Analysis — Early Treatment Phase (≤1 Week / Day 1): '
        'Jaber et al. [1] at 1 week (CA: 12.94±7.54 vs FA: 22.88±9.60; n=18/group) '
        'yielded Hedges\' g = 1.13 (95% CI: 0.42-1.84). Tunca et al. [8] at Day 1 '
        '(CA: 13.07±7.32 vs FA: 18.73±7.75; n=30/group) yielded g = 0.74 '
        '(95% CI: 0.22-1.27). Both CIs excluded zero. '
        'DL-pooled: g = 0.877 (95% CI: 0.456-1.299; z = 4.08, p < 0.001). '
        'I² = 0%, Q = 0.73 (df=1, p = 0.39), τ² = 0 — '
        'negligible heterogeneity. This large effect (Cohen benchmark: large ≥0.80) '
        'confirms a clinically meaningful OHRQoL advantage for clear aligners '
        'in the first week of orthodontic treatment.'),

    mkp(doc,
        '3.8.2 Secondary Analysis — Extended Phase (2-3 Weeks): '
        'Jaber et al. [1] at 2 weeks (g = 1.11; 95% CI: 0.40-1.81) and '
        'Tunca et al. [8] at Day 20 (g = 0.25; 95% CI: −0.26-0.76). '
        'DL-pooled: g = 0.642 (95% CI: −0.192-1.477; z = 1.51, p = 0.131). '
        'I² = 73.0%, Q = 3.70 (df=1, p = 0.054), τ² = 0.27. '
        'The pooled CI crossed the null, indicating that by 2-3 weeks the CA '
        'OHRQoL benefit is no longer consistently detectable, consistent with '
        'progressive patient adaptation described in Section 3.5.'),

    mkp(doc,
        '3.8.3 Tertiary Analysis — Medium-Term Phase (6 Months): '
        'Jaber et al. [1] at 6 months (CA: 4.12±3.18 vs FA: 10.12±6.84; '
        'n=18/group; g = 1.10; 95% CI: 0.39-1.81) and Zamora-Martinez et al. [14] '
        'at 6 months (CA: median 15.0, IQR 10-21; FA metal: median 24.0, IQR 19-31; '
        'imputed SD≈ CA 8.15, FA 8.89; n=30/group; g = 1.04; 95% CI: 0.50-1.58). '
        'DL-pooled: g = 1.063 (95% CI: 0.634-1.493; z = 4.85, p < 0.001). '
        'I² = 0%, Q = 0.016 (df=1, p = 0.898), τ² = 0. '
        'The CA OHRQoL advantage persists at 6 months with a large pooled effect, '
        'consistent across an RCT and a prospective cohort. '
        'Caution: Zamora values are based on median-to-mean and IQR-to-SD imputation.'),

    mkp(doc,
        '3.8.4 Time-Course Analysis: Figure 4 shows OHIP-14 trajectories in '
        'Jaber et al. [1] (baseline to 12 months) and Tunca et al. [8] (Days 1-20). '
        'The FA group showed a pronounced initial spike then gradual decline; the '
        'CA group showed a far smaller, shorter peak. Both groups fell below baseline '
        'by 12 months (Jaber), but the FA group maintained consistently higher scores '
        '(worse OHRQoL) at every time point.'),

    mkp(doc,
        '3.8.5 Studies Not Pooled: Gao et al. 2021 [7] (n=110, matched cohort, '
        'European Journal of Orthodontics) presented OHIP-14 only in graphical form '
        'without tabulated descriptive statistics; the paper is not open-access. '
        'Ajwa 2025 [11] (n=105, three groups, Technology and Health Care) reported '
        'between-group p-values only. Both studies\' directional findings (CA > FA '
        'at 1 week) are consistent with the pooled result and are discussed narratively.'),

    mkp(doc,
        '3.8.6 Limitations: (i) Three studies, N=48-96 per analysis; limited power. '
        '(ii) Zamora-Martinez 2021 data required IQR-to-SD conversion (assumes '
        'approximate normality). (iii) Early-phase time points differ (Day 1 vs Day 7). '
        '(iv) Publication bias cannot be formally assessed (<10 studies). '
        '(v) Studies span Syria, Turkey, Spain and Saudi Arabia; '
        'cultural/clinical variability limits generalisability. '
        'Standardised OHIP-14 reporting (means ±SD per group per time point) '
        'should be mandated in future orthodontic trials.'),

    # Figure 2 caption + image (3-panel forest)
    mkc(doc,
        'Figure 2. Forest plots — OHIP-14 total score meta-analysis: '
        'clear aligners (CA) vs fixed appliances (FA). '
        'Panel A: early phase (≤1 week/Day 1; Jaber 2022 + Tunca 2024). '
        'Panel B: extended phase (2-3 weeks; Jaber 2022 + Tunca 2024). '
        'Panel C: medium-term phase (6 months; Jaber 2022 + Zamora-Martinez 2021*). '
        'Square size ∝ inverse-variance weight; bar = 95% CI; '
        'diamond = pooled DL random-effects estimate. '
        'Positive Hedges\' g = FA group has worse OHRQoL. '
        '*Zamora-Martinez 2021: median as mean proxy; SD = IQR/1.35 (Wan et al. 2014). '
        'Software: metafor v5.0.1, R v4.5.1.'),
    mki(doc, FIG_F, w=6.0),

    # Figure 3 caption + image (funnel)
    mkc(doc,
        'Figure 3. Funnel plot (early phase analysis). '
        'Vertical dashed line = pooled estimate; shaded regions = 95% pseudo-CI. '
        'Note: formal publication-bias tests require ≥10 studies and were not performed.'),
    mki(doc, FIG_FUN, w=4.8),

    # Figure 4 caption + image (timecourse)
    mkc(doc,
        'Figure 4. OHIP-14 total score over time: CA (blue, solid) vs FA (red, dashed). '
        'Left: Jaber et al. 2022 (RCT, n=18/group; baseline to 12 months). '
        'Right: Tunca et al. 2024 (RCT, n=30/group; Days 1-20). '
        'Error bars = 95% CI. Higher scores = worse OHRQoL.'),
    mki(doc, FIG_TC, w=6.2),
]

# insert before References (re-find after Methods insertion shifted positions)
ref_para = None
for p in doc.paragraphs:
    if p.text.strip().lower().startswith('references'):
        ref_para = p; break

if ref_para:
    rp = list(body).index(ref_para._element)
    for e in reversed(s_elems):
        body.insert(rp, e)
    print(f"  Inserted Section 3.8 ({len(s_elems)} elements) before References")

doc.save(OUT)
print(f"\nSaved: {OUT}")
sz = os.path.getsize(OUT)
print(f"Size: {sz//1024} KB")
