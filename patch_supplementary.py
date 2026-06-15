"""
patch_supplementary.py
Inserts S4.3b (6-month / Zamora-Martinez analysis) and updates S4.4 leave-one-out
in the existing Supplementary_Material.docx.
"""

import os
from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from lxml import etree

BASE  = r"e:\Miss Joli\New folder"
SUPPL = os.path.join(BASE, "Supplementary_Material.docx")

RED = RGBColor(0xCC, 0x00, 0x00)
BLK = RGBColor(0x00, 0x00, 0x00)

def mkp(doc, text, color=BLK, bold=False, italic=False, size=10):
    p = doc.add_paragraph(style='Normal')
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    r = p.add_run(text)
    r.font.color.rgb = color
    r.bold = bold; r.italic = italic
    r.font.size = Pt(size)
    e = p._element
    doc.element.body.remove(e)
    return e

def mkh(doc, text, size=11):
    p = doc.add_paragraph(style='Normal')
    r = p.add_run(text)
    r.font.color.rgb = RED
    r.bold = True; r.font.size = Pt(size)
    e = p._element
    doc.element.body.remove(e)
    return e

sup = Document(SUPPL)
body = sup.element.body

# ── find anchor: paragraph that starts with 'S4.4' ──────────
anchor = None
for p in sup.paragraphs:
    if p.text.strip().startswith('S4.4'):
        anchor = p._element
        break

if anchor is None:
    # fallback: find 'Leave-one-out'
    for p in sup.paragraphs:
        if 'leave-one-out' in p.text.lower() or 'Leave-one-out' in p.text:
            anchor = p._element
            break

if anchor is None:
    print("ERROR: Could not find S4.4 anchor. Paragraphs in doc:")
    for p in sup.paragraphs:
        print(" |", repr(p.text[:80]))
    exit(1)

anchor_pos = list(body).index(anchor)
print(f"Found S4.4 anchor at body position {anchor_pos}")

# ── new content to insert (S4.3b) ────────────────────────────
new_elems = [
    mkh(sup, 'S4.3b Tertiary meta-analysis: medium-term phase (6 months)'),
    mkp(sup,
        'Studies: Jaber et al. 2022 (T4, 6 months) + Zamora-Martinez et al. 2021 (T1, 6 months)\n'
        'Data sources:\n'
        '  Jaber et al.: CA 4.12 +/- 3.18, FA 10.12 +/- 6.84 (n = 18/group; means +/- SD)\n'
        '  Zamora-Martinez: CA median 15.0 (IQR 10-21), FA median 24.0 (IQR 19-31)\n'
        '    (n = 30/group; SD imputed as IQR/1.35 per Wan et al. 2014)\n'
        '    => CA SD approx 8.15, FA SD approx 8.89\n'
        '\n'
        'Individual Hedges\' g:\n'
        '  Jaber 2022 (6 months): g = 1.100 [0.394, 1.806]\n'
        '  Zamora-Martinez 2021 (6 months)*: g = 1.042 [0.500, 1.583]\n'
        '\n'
        'Pooled DL random-effects: g = 1.063 (95% CI: 0.634-1.493)\n'
        'z = 4.85, p < 0.001\n'
        'Q = 0.016 (df=1, p = 0.898); I-squared = 0%; tau-squared = 0\n'
        'Weights: Jaber 46.3%, Zamora-Martinez 53.7%\n'
        '\n'
        '* SD from IQR/1.35 (Wan et al. 2014); median used as mean proxy.'),
    mkp(sup, ''),
]

# ── update S4.4 text ─────────────────────────────────────────
for p in sup.paragraphs:
    if p.text.strip().startswith('Given only 2 studies'):
        # Clear and rewrite
        for r in p.runs:
            r.text = ''
        new_text = (
            'Early phase: leave-one-out of Jaber/Tunca analysis:\n'
            '  Omitting Jaber 2022:  g = 0.741 [0.217, 1.265] (Tunca 2024 only)\n'
            '  Omitting Tunca 2024:  g = 1.126 [0.420, 1.832] (Jaber 2022 only)\n'
            'Both remain statistically significant confirming robustness of pooled finding.\n'
            '\n'
            '6-month phase: leave-one-out of Jaber/Zamora-Martinez analysis:\n'
            '  Omitting Jaber 2022:       g = 1.042 [0.500, 1.583] (Zamora-Martinez only)\n'
            '  Omitting Zamora-Martinez:  g = 1.100 [0.394, 1.806] (Jaber only)\n'
            'Both estimates remain significant and consistent with pooled result (g=1.063).'
        )
        p.runs[0].text = new_text if p.runs else None
        if not p.runs:
            r = p.add_run(new_text)
            r.font.size = Pt(10)
            r.font.color.rgb = BLK
        print("  Updated S4.4 leave-one-out text")
        break

# ── insert before S4.4 ───────────────────────────────────────
for e in reversed(new_elems):
    body.insert(anchor_pos, e)
print(f"  Inserted {len(new_elems)} S4.3b elements")

sup.save(SUPPL)
print(f"Saved: {SUPPL}")
print(f"Size: {os.path.getsize(SUPPL)//1024} KB")
