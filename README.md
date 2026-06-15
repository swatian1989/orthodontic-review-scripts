# Orthodontic Systematic Review — Analysis Scripts

**Paper:** *Comparison of the Impact of Clear Aligners and Conventional Fixed Appliances on Daily Living and Patient Satisfaction: A Systematic Review with Meta-Analysis*

---

## Scripts

| File | Language | Purpose |
|------|----------|---------|
| `final_paper_v2.py` | Python | Generates the complete submission-ready Word document (18 studies, 8 tables, PRISMA figure) |
| `add_grade_table.py` | Python | Inserts GRADE evidence table into the paper |
| `prisma_checklist.py` | Python | Generates PRISMA 2020 checklist as a separate submission file |
| `meta_analysis.R` | R | **Meta-analysis** — DerSimonian-Laird random-effects model (metafor v5.0.1); generates forest plot, funnel plot, and time-course figure |
| `meta_analysis.py` | Python | Python equivalent meta-analysis (verification/cross-check) |
| `update_paper_final.py` | Python | Inserts Section 3.8 (meta-analysis results + figures) into the paper, builds Supplementary Material and updated PRISMA checklist |

---

## Key Meta-Analysis Results (R / metafor)

**Primary outcome: OHIP-14 total score — Early treatment phase (≤1 week)**

| Study | n CA | n FA | Hedges' g | 95% CI |
|-------|------|------|-----------|--------|
| Jaber et al. 2022 | 18 | 18 | 1.13 | [0.42, 1.84] |
| Tunca et al. 2024 | 30 | 30 | 0.74 | [0.22, 1.27] |
| **Pooled (DL RE)** | **48** | **48** | **0.88** | **[0.46, 1.30]** |

z = 4.08, p < 0.001 · I² = 0% · Q = 0.73 (p = 0.39) · τ² = 0

> Positive Hedges' g = FA group has worse OHRQoL than CA group (favours clear aligners).

---

## Requirements

**Python** (≥3.10): `python-docx`, `matplotlib`, `numpy`, `scipy`
```
pip install python-docx matplotlib numpy scipy
```

**R** (≥4.4): `metafor`, `ggplot2`, `dplyr`, `gridExtra`, `scales`
```r
install.packages(c("metafor", "ggplot2", "dplyr", "gridExtra", "scales"))
```

---

## Usage

```bash
# 1. Generate the full paper
python final_paper_v2.py

# 2. Run R meta-analysis and save figures
Rscript meta_analysis.R

# 3. Update paper with meta-analysis + build supplementary + PRISMA checklist
python update_paper_final.py
```

---

## Citation

Based on articles retrieved from PubMed. Key included studies:
- Jaber ST et al. (2022). doi:[10.7759/cureus.25472](https://doi.org/10.7759/cureus.25472) (PMID 35663697)
- Tunca Y et al. (2024). doi:[10.1186/s12903-024-04335-1](https://doi.org/10.1186/s12903-024-04335-1) (PMID 38760747)
