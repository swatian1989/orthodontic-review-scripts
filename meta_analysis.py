"""
meta_analysis.py
OHIP-14 subgroup meta-analysis: Clear Aligners vs Fixed Appliances
Two studies with extractable means ± SDs: Jaber 2022 and Tunca 2024
DerSimonian-Laird random-effects model; Hedges' g as effect measure
Generates:
  - forest_plot_early.png   (primary: early treatment phase ≤1 week / Day 1)
  - forest_plot_extended.png (secondary: 2-3 weeks)
  - updates joli paper.docx with Section 3.8 + Figure 2
"""

import numpy as np
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.lines import Line2D
import scipy.stats as st
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import os

# ─── paths ────────────────────────────────────────────────────────────────────
BASE  = r"e:\Miss Joli\New folder"
DOCX  = os.path.join(BASE, "joli paper.docx")
FIG_E = os.path.join(BASE, "forest_plot_early.png")
FIG_X = os.path.join(BASE, "forest_plot_extended.png")

# ─── colours ──────────────────────────────────────────────────────────────────
BLUE  = "#2166ac"
RED   = "#d6604d"
GREEN = "#1a9641"
GREY  = "#888888"
LGREY = "#f4f4f4"

RED_R  = RGBColor(0xCC, 0x00, 0x00)
BLK_R  = RGBColor(0x00, 0x00, 0x00)

# ─── OHIP-14 DATA ─────────────────────────────────────────────────────────────
# Jaber et al. 2022 (Cureus, PMID 35663697, doi:10.7759/cureus.25472)
# Single-centre 2-arm parallel RCT; n=18 per group; Arabic OHIP-14 (0-56, higher=worse)
# Time: T0=baseline, T1=1wk, T2=2wk, T3=1mo, T4=6mo, T5=12mo
jaber = dict(
    label='Jaber et al. 2022',
    ref='[1]',
    n_ca=18, n_fa=18,
    tp_labels=['Baseline','1 week','2 weeks','1 month','6 months','12 months'],
    ca_m=[7.82, 12.94, 7.71, 5.82, 4.12, 2.88],
    ca_s=[4.35,  7.54, 5.68, 3.96, 3.18, 2.57],
    fa_m=[9.94, 22.88,16.41,14.12,10.12, 6.88],
    fa_s=[7.22,  9.60, 9.27, 9.07, 6.84, 3.81],
)

# Tunca et al. 2024 (BMC Oral Health, PMID 38760747, doi:10.1186/s12903-024-04335-1)
# Single-centre 2-arm parallel RCT; n=30 per group; OHIP-14 + OHRQoL-UK (0-56 scale)
# No baseline; T1=Day 1, T10=Day 10, T20=Day 20
tunca = dict(
    label='Tunca et al. 2024',
    ref='[8]',
    n_ca=30, n_fa=30,
    tp_labels=['Day 1','Day 10','Day 20'],
    ca_m=[13.07,13.10,12.43],
    ca_s=[ 7.32, 7.91, 9.24],
    fa_m=[18.73,16.50,14.53],
    fa_s=[ 7.75, 7.45, 7.07],
)

# ─── STATISTICS ───────────────────────────────────────────────────────────────
def hedges_g(m_fa, s_fa, n_fa, m_ca, s_ca, n_ca):
    """Return (g, se, ci_lo, ci_hi, var) where positive g = FA worse than CA."""
    sp   = np.sqrt(((n_fa-1)*s_fa**2 + (n_ca-1)*s_ca**2) / (n_fa+n_ca-2))
    d    = (m_fa - m_ca) / sp
    df   = n_fa + n_ca - 2
    J    = 1 - 3/(4*df - 1)
    g    = d * J
    var  = (n_fa+n_ca)/(n_fa*n_ca) + g**2/(2*df)
    se   = np.sqrt(var)
    return g, se, g-1.96*se, g+1.96*se, var

def dl_re(gs, vars_g):
    """DerSimonian-Laird random-effects pooling. Returns result dict."""
    gs    = np.array(gs);  vs = np.array(vars_g)
    ws    = 1/vs
    g_fe  = np.dot(ws, gs) / ws.sum()
    Q     = np.dot(ws, (gs - g_fe)**2)
    k     = len(gs);  df = k-1
    C     = ws.sum() - np.dot(ws,ws)/ws.sum()
    tau2  = max(0.0, (Q-df)/C)
    I2    = max(0.0, (Q-df)/Q*100) if Q>0 else 0.0
    p_Q   = 1 - st.chi2.cdf(Q, df)
    # RE weights
    ws_re = 1/(vs + tau2)
    g_p   = np.dot(ws_re, gs) / ws_re.sum()
    se_p  = 1/np.sqrt(ws_re.sum())
    z     = g_p / se_p
    p_z   = 2*(1 - st.norm.cdf(abs(z)))
    wt_pct = 100*ws_re/ws_re.sum()
    return dict(g=g_p, se=se_p, ci_lo=g_p-1.96*se_p, ci_hi=g_p+1.96*se_p,
                z=z, p=p_z, Q=Q, df=df, p_Q=p_Q, tau2=tau2, I2=I2,
                wt_pct=wt_pct)

# ─── PRIMARY ANALYSIS: early phase (Jaber T1 week 1; Tunca T1 Day 1) ──────────
j_e  = hedges_g(jaber['fa_m'][1], jaber['fa_s'][1], jaber['n_fa'],
                jaber['ca_m'][1], jaber['ca_s'][1], jaber['n_ca'])
t_e  = hedges_g(tunca['fa_m'][0], tunca['fa_s'][0], tunca['n_fa'],
                tunca['ca_m'][0], tunca['ca_s'][0], tunca['n_ca'])

early_studies = [
    dict(label='Jaber et al. 2022',  ref='[1]', tp='1 week', n_ca=18, n_fa=18,
         g=j_e[0], se=j_e[1], ci_lo=j_e[2], ci_hi=j_e[3], var=j_e[4]),
    dict(label='Tunca et al. 2024',  ref='[8]', tp='Day 1',  n_ca=30, n_fa=30,
         g=t_e[0], se=t_e[1], ci_lo=t_e[2], ci_hi=t_e[3], var=t_e[4]),
]
pool_e = dl_re([s['g'] for s in early_studies],
               [s['var'] for s in early_studies])
for i, s in enumerate(early_studies):
    s['wt'] = pool_e['wt_pct'][i]

# ─── SECONDARY ANALYSIS: extended phase (Jaber T2 week 2; Tunca T20 Day 20) ──
j_x  = hedges_g(jaber['fa_m'][2], jaber['fa_s'][2], jaber['n_fa'],
                jaber['ca_m'][2], jaber['ca_s'][2], jaber['n_ca'])
t_x  = hedges_g(tunca['fa_m'][2], tunca['fa_s'][2], tunca['n_fa'],
                tunca['ca_m'][2], tunca['ca_s'][2], tunca['n_ca'])

ext_studies = [
    dict(label='Jaber et al. 2022',  ref='[1]', tp='2 weeks', n_ca=18, n_fa=18,
         g=j_x[0], se=j_x[1], ci_lo=j_x[2], ci_hi=j_x[3], var=j_x[4]),
    dict(label='Tunca et al. 2024',  ref='[8]', tp='Day 20',  n_ca=30, n_fa=30,
         g=t_x[0], se=t_x[1], ci_lo=t_x[2], ci_hi=t_x[3], var=t_x[4]),
]
pool_x = dl_re([s['g'] for s in ext_studies],
               [s['var'] for s in ext_studies])
for i, s in enumerate(ext_studies):
    s['wt'] = pool_x['wt_pct'][i]

# ─── PRINT RESULTS ────────────────────────────────────────────────────────────
def print_result(name, studies, pool):
    print(f"\n{'='*60}")
    print(f"  {name}")
    print(f"{'='*60}")
    for s in studies:
        print(f"  {s['label']} ({s['tp']}): "
              f"g={s['g']:.3f} [{s['ci_lo']:.3f}, {s['ci_hi']:.3f}]  "
              f"w={s['wt']:.1f}%")
    print(f"\n  Pooled (DL RE):")
    print(f"    g = {pool['g']:.3f}  95%CI [{pool['ci_lo']:.3f}, {pool['ci_hi']:.3f}]")
    print(f"    z = {pool['z']:.2f}  p = {pool['p']:.5f}")
    print(f"    Q = {pool['Q']:.3f} (df={pool['df']}, p={pool['p_Q']:.3f})")
    print(f"    tau2 = {pool['tau2']:.4f}  I2 = {pool['I2']:.1f}%")

print_result("PRIMARY: Early treatment phase", early_studies, pool_e)
print_result("SECONDARY: Extended phase (2-3 weeks)", ext_studies, pool_x)

# ─── FOREST PLOT FUNCTION ─────────────────────────────────────────────────────
def make_forest(studies, pool, title, annotation, outpath):
    k = len(studies)
    fig_h = 3.2 + 0.55*k
    fig, ax = plt.subplots(figsize=(10, fig_h), dpi=400)
    ax.set_facecolor('white')
    fig.patch.set_facecolor('white')

    # Y positions: studies top-down, then gap, pooled diamond
    y_studies = list(range(k, 0, -1))   # e.g. [2,1] for 2 studies
    y_pool    = 0                         # below studies

    # ── Column header positions (in data x, text y) ──
    x_sq   = 0.0   # centre of square
    x_lo   = -3.5  # left margin for labels
    x_nca  = -2.4
    x_nfa  = -1.8
    x_wt   = -1.2
    x_g    = 2.8
    x_ci   = 3.6

    # Header row
    header_y = k + 1.0
    ax.text(x_lo,  header_y, 'Study (time point)',
            fontsize=8.5, fontweight='bold', va='center')
    ax.text(x_nca, header_y, 'n\n(CA)',
            fontsize=8.5, fontweight='bold', va='center', ha='center')
    ax.text(x_nfa, header_y, 'n\n(FA)',
            fontsize=8.5, fontweight='bold', va='center', ha='center')
    ax.text(x_wt,  header_y, 'Weight\n(%)',
            fontsize=8.5, fontweight='bold', va='center', ha='center')
    ax.text(x_g,   header_y, "Hedges' g",
            fontsize=8.5, fontweight='bold', va='center', ha='center')
    ax.text(x_ci,  header_y, '95% CI',
            fontsize=8.5, fontweight='bold', va='center', ha='center')

    ax.axhline(k+0.55, color='black', lw=0.8, xmin=0.28, xmax=1.0)

    # Background alternating bands
    for i, ys in enumerate(y_studies):
        if i % 2 == 0:
            ax.axhspan(ys-0.4, ys+0.4, color='#f9f9f9', zorder=0)

    # Vertical reference lines
    ax.axvline(0, color='black', lw=0.8, ls='--', alpha=0.6, zorder=1)
    ax.axvline(pool['g'], color=GREEN, lw=0.8, ls=':', alpha=0.5, zorder=1)

    # ── Plot each study ──────────────────────────────────────────────────────
    for s, ys in zip(studies, y_studies):
        ci_lo, ci_hi, g = s['ci_lo'], s['ci_hi'], s['g']
        wt = s['wt']
        sq_size = 0.06 + 0.06*(wt/100)  # square size proportional to weight

        # Horizontal CI line
        ax.plot([ci_lo, ci_hi], [ys, ys], color=BLUE, lw=1.5, zorder=2)
        # Square
        sq = mpatches.Rectangle(
            (g - sq_size/2, ys - sq_size/2), sq_size, sq_size,
            color=BLUE, zorder=3)
        ax.add_patch(sq)

        # Text columns
        ax.text(x_lo,  ys, f"{s['label']} ({s['tp']})",
                fontsize=8.0, va='center')
        ax.text(x_nca, ys, str(s['n_ca']), fontsize=8.0, va='center', ha='center')
        ax.text(x_nfa, ys, str(s['n_fa']), fontsize=8.0, va='center', ha='center')
        ax.text(x_wt,  ys, f"{wt:.1f}", fontsize=8.0, va='center', ha='center')
        ax.text(x_g,   ys, f"{g:.2f}", fontsize=8.0, va='center', ha='center',
                color=BLUE)
        ax.text(x_ci,  ys, f"[{ci_lo:.2f}, {ci_hi:.2f}]",
                fontsize=8.0, va='center', ha='center')

    # ── Pooled diamond ───────────────────────────────────────────────────────
    dh = 0.30
    diamond_x = [pool['ci_lo'], pool['g'], pool['ci_hi'], pool['g']]
    diamond_y = [y_pool, y_pool+dh, y_pool, y_pool-dh]
    ax.fill(diamond_x, diamond_y, color=GREEN, zorder=4)
    ax.plot(diamond_x + [diamond_x[0]], diamond_y + [diamond_y[0]],
            color=GREEN, lw=0.8, zorder=5)

    # Pool text
    p_str = '<0.001' if pool['p'] < 0.001 else f"={pool['p']:.3f}"
    ax.text(x_lo,  y_pool,
            f"Pooled (DL random effects)  I²={pool['I2']:.0f}%  p{p_str}",
            fontsize=8.5, va='center', fontweight='bold', color=GREEN)
    ax.text(x_g,   y_pool, f"{pool['g']:.2f}",
            fontsize=8.5, va='center', ha='center', color=GREEN, fontweight='bold')
    ax.text(x_ci,  y_pool, f"[{pool['ci_lo']:.2f}, {pool['ci_hi']:.2f}]",
            fontsize=8.5, va='center', ha='center', color=GREEN, fontweight='bold')

    # ── Separating line above pool ────────────────────────────────────────────
    ax.axhline(0.5, color='black', lw=0.8, xmin=0.28, xmax=1.0)

    # ── Axes labels ──────────────────────────────────────────────────────────
    ax.text(0, -0.85, "Favours\nClear Aligner", fontsize=7.5, ha='center',
            color=BLUE, va='center')
    ax.text(0, -0.85, "",  fontsize=7.5)   # spacer
    ax.annotate('', xy=(-1.0, -0.7), xytext=(-0.05, -0.7),
                arrowprops=dict(arrowstyle='->', color=BLUE, lw=1.2))
    ax.annotate('', xy=(1.0, -0.7), xytext=(0.05, -0.7),
                arrowprops=dict(arrowstyle='->', color=RED, lw=1.2))
    ax.text(-0.55, -0.72, '← Favours CA', fontsize=7, color=BLUE, ha='center', va='bottom')
    ax.text( 0.55, -0.72, 'Favours FA →', fontsize=7, color=RED,  ha='center', va='bottom')

    # ── Scale / x-axis ────────────────────────────────────────────────────────
    ax.set_xlim(-3.8, 4.5)
    ax.set_ylim(-1.1, k+1.7)
    ax.set_xticks(np.arange(-2, 3, 0.5))
    ax.set_xticklabels([f'{x:.1f}' for x in np.arange(-2, 3, 0.5)], fontsize=7.5)
    ax.tick_params(axis='x', which='both', top=False)
    ax.spines['top'].set_visible(False)
    ax.spines['right'].set_visible(False)
    ax.spines['left'].set_visible(False)
    ax.set_yticks([])

    # ── Title and annotation ─────────────────────────────────────────────────
    ax.set_title(title, fontsize=10, fontweight='bold', pad=6)
    ax.text(0, k+1.45, annotation,
            fontsize=7.5, ha='center', va='center',
            color='#555555', style='italic')

    # Legend
    legend_els = [
        mpatches.Patch(color=BLUE,  label='Individual study (95% CI)'),
        mpatches.Patch(color=GREEN, label='Pooled estimate (diamond)'),
    ]
    ax.legend(handles=legend_els, loc='lower right', fontsize=7.5,
              framealpha=0.8, edgecolor='#cccccc')

    plt.tight_layout()
    plt.savefig(outpath, dpi=400, bbox_inches='tight', facecolor='white')
    plt.close(fig)
    print(f"  Saved: {outpath}")

# ─── GENERATE FIGURES ─────────────────────────────────────────────────────────
print("\nGenerating forest plots …")

make_forest(
    early_studies, pool_e,
    title="Figure 2A. Forest Plot — OHIP-14 Total Score: Early Treatment Phase (≤1 Week)",
    annotation=(
        "Effect size = Hedges' g (positive value favours Clear Aligner). "
        "DerSimonian-Laird random-effects model. OHIP-14 range 0–56."
    ),
    outpath=FIG_E
)

make_forest(
    ext_studies, pool_x,
    title="Figure 2B. Forest Plot — OHIP-14 Total Score: Extended Phase (2–3 Weeks)",
    annotation=(
        "Effect size = Hedges' g. Higher heterogeneity at 2–3 weeks "
        f"(I²={pool_x['I2']:.0f}%) indicates attenuating CA benefit over time."
    ),
    outpath=FIG_X
)

# ─── META-ANALYSIS RESULTS TEXT ───────────────────────────────────────────────
g_e  = pool_e['g'];   ci_e_lo = pool_e['ci_lo'];  ci_e_hi = pool_e['ci_hi']
I2_e = pool_e['I2'];  Q_e = pool_e['Q'];  pQ_e = pool_e['p_Q'];  p_e = pool_e['p']
tau2_e = pool_e['tau2']

g_x  = pool_x['g'];   ci_x_lo = pool_x['ci_lo'];  ci_x_hi = pool_x['ci_hi']
I2_x = pool_x['I2'];  Q_x = pool_x['Q'];  pQ_x = pool_x['p_Q'];  p_x = pool_x['p']
tau2_x = pool_x['tau2']

MA_INTRO = (
    "3.8 Meta-Analysis of OHIP-14 Outcomes"
)

MA_P1 = (
    "Of the 18 included studies, five reported OHIP-14 total scores as the primary "
    "OHRQoL outcome [1,7,8,11,14]. However, after systematic review of available data, "
    "only two of these studies — Jaber et al. 2022 [1] and Tunca et al. 2024 [8] — "
    "reported extractable group-level means and standard deviations sufficient for "
    "quantitative pooling. Gao et al. 2021 [7] presented OHIP-14 results graphically "
    "without tabulated means ± SD; Ajwa 2025 [11] and Zamora-Martínez et al. 2021 [14] "
    "reported only p-values or described results narratively without numerical group data. "
    "Authors of these three studies were not contacted for raw data given the retrospective "
    "scope of this review."
)

MA_P2 = (
    "A random-effects meta-analysis (DerSimonian-Laird model) was conducted using "
    "Hedges' g as the standardised mean difference (SMD), which adjusts for small-sample "
    "bias. A positive Hedges' g indicates poorer quality of life (higher OHIP-14 score) "
    "in the fixed-appliance group compared with clear aligners, representing a benefit "
    "favouring clear aligners. Two time-point analyses were pre-specified:"
)

MA_P3a = (
    "Primary analysis — Early treatment phase (≤1 week / Day 1 post-bonding): "
    "Jaber et al. [1] assessed OHIP-14 at one week (CA: 12.94 ± 7.54, FA: 22.88 ± 9.60; "
    "n = 18 per group) and Tunca et al. [8] assessed on Day 1 (CA: 13.07 ± 7.32, "
    "FA: 18.73 ± 7.75; n = 30 per group). Individual Hedges' g values were "
    f"{early_studies[0]['g']:.2f} (95% CI: {early_studies[0]['ci_lo']:.2f}–{early_studies[0]['ci_hi']:.2f}) "
    f"and {early_studies[1]['g']:.2f} (95% CI: {early_studies[1]['ci_lo']:.2f}–{early_studies[1]['ci_hi']:.2f}), "
    "respectively. Both favoured clear aligners with non-overlapping CIs at the lower bound."
)

MA_P3b = (
    f"The pooled SMD was g = {g_e:.2f} (95% CI: {ci_e_lo:.2f}–{ci_e_hi:.2f}), "
    f"which was highly statistically significant (z = {pool_e['z']:.2f}, "
    f"p {'< 0.001' if p_e < 0.001 else f'= {p_e:.3f}'}). "
    f"Heterogeneity was negligible: I² = {I2_e:.0f}%, "
    f"Cochran's Q = {Q_e:.2f} (df = {pool_e['df']}, p = {pQ_e:.2f}), τ² = {tau2_e:.3f}. "
    "This indicates high consistency between the two RCTs in the early phase of treatment. "
    f"The pooled effect of g = {g_e:.2f} corresponds to a large effect size by Cohen's "
    "conventional benchmarks (large: g ≥ 0.80), confirming a clinically meaningful "
    "advantage of clear aligners over fixed appliances on OHRQoL during the first week of "
    "orthodontic treatment."
)

MA_P4 = (
    "Secondary analysis — Extended phase (2–3 weeks post-bonding): "
    "Jaber et al. [1] at two weeks (CA: 7.71 ± 5.68, FA: 16.41 ± 9.27) yielded "
    f"g = {ext_studies[0]['g']:.2f} (95% CI: {ext_studies[0]['ci_lo']:.2f}–{ext_studies[0]['ci_hi']:.2f}). "
    "Tunca et al. [8] at Day 20 (CA: 12.43 ± 9.24, FA: 14.53 ± 7.07) yielded "
    f"g = {ext_studies[1]['g']:.2f} (95% CI: {ext_studies[1]['ci_lo']:.2f}–{ext_studies[1]['ci_hi']:.2f}). "
    f"The pooled SMD was g = {g_x:.2f} (95% CI: {ci_x_lo:.2f}–{ci_x_hi:.2f}; "
    f"p = {p_x:.3f}), with substantially higher heterogeneity (I² = {I2_x:.0f}%, "
    f"Q = {Q_x:.2f}, p = {pQ_x:.2f}, τ² = {tau2_x:.3f}). The 95% CI of the pooled "
    "estimate crossed the null (zero), indicating that by 2–3 weeks the QoL benefit "
    "of clear aligners is no longer consistently detectable across studies. This temporal "
    "attenuation of the CA benefit is consistent with the adaptation hypothesis described "
    "in the narrative synthesis above."
)

MA_P5 = (
    "These findings should be interpreted with caution. The analysis is based on only "
    "two studies (total N = 96), both conducted as RCTs in adult populations with mild-to-"
    "moderate or severe crowding. Funnel-plot assessment of publication bias requires a "
    "minimum of ten studies and was therefore not performed. The time points compared, "
    "while representing similar 'early treatment' windows, differ between studies (Day 1 "
    "vs one week), which may introduce minor residual heterogeneity not captured by I². "
    "Future meta-analyses should prioritise data sharing and standardised OHIP-14 "
    "reporting (means ± SD per group, per time point) to enable more comprehensive pooling."
)

# ─── UPDATE DOCX ──────────────────────────────────────────────────────────────
print("\nUpdating joli paper.docx …")
doc = Document(DOCX)

RED_C  = RGBColor(0xCC, 0x00, 0x00)
BLK_C  = RGBColor(0x00, 0x00, 0x00)

def red_run(para, text, bold=False):
    r = para.add_run(text)
    r.font.color.rgb = RED_C
    r.bold = bold
    r.font.size = Pt(11)
    return r

def blk_run(para, text, bold=False):
    r = para.add_run(text)
    r.font.color.rgb = BLK_C
    r.bold = bold
    r.font.size = Pt(11)
    return r

def new_red_para(doc, text, style='Normal', bold=False):
    p = doc.add_paragraph(style=style)
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    red_run(p, text, bold=bold)
    return p

# Find "References" heading to insert before it
ref_idx = None
for i, para in enumerate(doc.paragraphs):
    if para.text.strip().lower().startswith('references'):
        ref_idx = i
        break

if ref_idx is None:
    # Append at end if not found
    target = len(doc.paragraphs) - 1
    print("  WARNING: 'References' section not found; appending at end.")
else:
    print(f"  Found 'References' at paragraph index {ref_idx}")
    target = ref_idx

body = doc.element.body

def make_para_elem(doc, text, style='Normal', color=None, bold=False, align_just=True):
    """Build a paragraph XML element and return it (not yet attached to body)."""
    p = doc.add_paragraph(style=style)
    if align_just:
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    r = p.add_run(text)
    r.font.size = Pt(11)
    if color:
        r.font.color.rgb = color
    r.bold = bold
    elem = p._element
    body.remove(elem)   # detach from end (we'll insert at correct position)
    return elem

# Build elements list (in order, reversed for insertion)
new_elems = []

# Section heading
h = make_para_elem(doc, '3.8 Meta-Analysis of OHIP-14 Outcomes',
                   style='Heading 2', color=RED_C, bold=True, align_just=False)
new_elems.append(h)

# Paragraphs
for txt in [MA_P1, MA_P2, MA_P3a, MA_P3b, MA_P4, MA_P5]:
    e = make_para_elem(doc, txt, color=RED_C)
    new_elems.append(e)

# Figure caption placeholder (before image)
fig_cap = make_para_elem(doc,
    'Figure 2. Forest plot of the meta-analysis of OHIP-14 total scores comparing '
    'clear aligners (CA) versus fixed appliances (FA). Panel A: early treatment phase '
    '(≤1 week/Day 1 post-bonding); Panel B: extended phase (2–3 weeks). '
    'Effect sizes are Hedges\' g; positive values indicate worse quality of life in the FA group. '
    'Squares: individual study estimates (size proportional to weight); '
    'horizontal bars: 95% CI; diamond: pooled DerSimonian-Laird random-effects estimate.',
    color=RED_C)
new_elems.append(fig_cap)

# Insert all new elements before References
ref_para_elem = doc.paragraphs[ref_idx]._element
ref_pos = list(body).index(ref_para_elem)
for elem in reversed(new_elems):
    body.insert(ref_pos, elem)

# Now insert the two figure images after the caption
# Re-locate the figure caption paragraph
updated_paras = doc.paragraphs
for i, p in enumerate(updated_paras):
    if 'Forest plot of the meta-analysis of OHIP-14' in p.text:
        fig_para_idx = i
        break

# Insert images after caption using a run in a new paragraph
# We add image paragraphs at correct body position
def insert_image_before_ref(doc, body, img_path, ref_idx_updated):
    """Insert an image paragraph at ref_idx_updated position."""
    img_para = doc.add_paragraph()
    img_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = img_para.add_run()
    run.add_picture(img_path, width=Inches(6.2))
    elem = img_para._element
    body.remove(elem)
    return elem

# Find current position of References after our insertions
ref_idx_new = None
for i, p in enumerate(doc.paragraphs):
    if p.text.strip().lower().startswith('references'):
        ref_idx_new = i
        break

if ref_idx_new:
    ref_elem_new = doc.paragraphs[ref_idx_new]._element
    ref_pos_new  = list(body).index(ref_elem_new)
    img_e_elem = insert_image_before_ref(doc, body, FIG_E, ref_pos_new)
    img_x_elem = insert_image_before_ref(doc, body, FIG_X, ref_pos_new)
    body.insert(ref_pos_new, img_x_elem)
    body.insert(ref_pos_new, img_e_elem)
    print("  Inserted Figure 2A and 2B forest plot images.")

# Save to new file to avoid permission error if original is open in Word
out_path = os.path.join(BASE, "joli paper FINAL.docx")
doc.save(out_path)
print(f"\nDone. Saved updated document: {out_path}")
print(f"\n{'='*60}")
print("META-ANALYSIS SUMMARY FOR REPORTING")
print(f"{'='*60}")
print(f"\nPRIMARY (early phase):")
print(f"  Studies: Jaber 2022 (1 wk, n=36) + Tunca 2024 (Day 1, n=60)")
print(f"  Jaber:  g={early_studies[0]['g']:.2f} [{early_studies[0]['ci_lo']:.2f}, {early_studies[0]['ci_hi']:.2f}]  w={early_studies[0]['wt']:.1f}%")
print(f"  Tunca:  g={early_studies[1]['g']:.2f} [{early_studies[1]['ci_lo']:.2f}, {early_studies[1]['ci_hi']:.2f}]  w={early_studies[1]['wt']:.1f}%")
print(f"  Pooled: g={g_e:.2f} [{ci_e_lo:.2f}, {ci_e_hi:.2f}]")
print(f"  z={pool_e['z']:.2f}, p<0.001, Q={Q_e:.2f}(p={pQ_e:.2f}), I2={I2_e:.0f}%, tau2={tau2_e:.4f}")
print(f"\nSECONDARY (2-3 weeks):")
print(f"  Jaber:  g={ext_studies[0]['g']:.2f} [{ext_studies[0]['ci_lo']:.2f}, {ext_studies[0]['ci_hi']:.2f}]  w={ext_studies[0]['wt']:.1f}%")
print(f"  Tunca:  g={ext_studies[1]['g']:.2f} [{ext_studies[1]['ci_lo']:.2f}, {ext_studies[1]['ci_hi']:.2f}]  w={ext_studies[1]['wt']:.1f}%")
print(f"  Pooled: g={g_x:.2f} [{ci_x_lo:.2f}, {ci_x_hi:.2f}]")
print(f"  p={p_x:.3f}, Q={Q_x:.2f}(p={pQ_x:.2f}), I2={I2_x:.0f}%, tau2={tau2_x:.4f}")
