# Orthodontic Systematic Review — Analysis Scripts

**Paper:** *Comparison of the Impact of Clear Aligners and Conventional Fixed Appliances on Daily Living and Patient Satisfaction: A Systematic Review with Meta-Analysis*

---

## Scripts

| File | Language | Purpose |
|------|----------|---------|
| `final_paper_v2.py` | Python | Generates the complete submission-ready Word document (18 studies, 8 tables, PRISMA figure) |
| `add_grade_table.py` | Python | Inserts GRADE evidence table into the paper |
| `prisma_checklist.py` | Python | Generates PRISMA 2020 checklist as a separate submission file |
| `meta_analysis.R` | R | **Meta-analysis** — DerSimonian-Laird random-effects (metafor v5.0.1); 3 time-window analyses; generates forest plot (3-panel), funnel plot, and time-course figure |
| `meta_analysis.py` | Python | Python equivalent meta-analysis (verification/cross-check) |
| `patch_meta.py` | Python | Inserts Section 3.8 (3-study meta-analysis results + 3-panel forest plot + figures) into the paper base document; produces `joli paper FINAL.docx` |
| `patch_supplementary.py` | Python | Adds S4.3b (6-month Zamora-Martinez subgroup) to Supplementary_Material.docx |
| `update_paper_final.py` | Python | Legacy paper builder (2-study early-phase only; superseded by `patch_meta.py`) |

---

## Meta-Analysis Results (R / metafor v5.0.1)

**Outcome: OHIP-14 total score; Hedges' g (DerSimonian-Laird RE model)**
Positive g = FA group has worse OHRQoL than CA group (favours clear aligners).

### Analysis A — Early treatment phase (≤1 week / Day 1)

| Study | n CA | n FA | Hedges' g | 95% CI |
|-------|------|------|-----------|--------|
| Jaber et al. 2022 | 18 | 18 | 1.126 | [0.417, 1.835] |
| Tunca et al. 2024 | 30 | 30 | 0.741 | [0.217, 1.265] |
| **Pooled (DL RE)** | **48** | **48** | **0.877** | **[0.456, 1.299]** |

z = 4.08, p < 0.001 · I² = 0% · Q = 0.73 (p = 0.39) · τ² = 0

### Analysis B — Extended phase (2–3 weeks)

| Study | n CA | n FA | Hedges' g | 95% CI |
|-------|------|------|-----------|--------|
| Jaber et al. 2022 | 18 | 18 | 1.107 | [0.400, 1.813] |
| Tunca et al. 2024 | 30 | 30 | 0.252 | [−0.256, 0.760] |
| **Pooled (DL RE)** | **48** | **48** | **0.642** | **[−0.192, 1.477]** |

z = 1.51, p = 0.131 · I² = 73% · Q = 3.70 (p = 0.054) · τ² = 0.27

### Analysis C — Medium-term phase (6 months)

| Study | n CA | n FA | Hedges' g | 95% CI | Note |
|-------|------|------|-----------|--------|------|
| Jaber et al. 2022 | 18 | 18 | 1.100 | [0.394, 1.806] | Means ± SD |
| Zamora-Martinez et al. 2021* | 30 | 30 | 1.042 | [0.500, 1.583] | IQR→SD |
| **Pooled (DL RE)** | **48** | **48** | **1.063** | **[0.634, 1.493]** | |

z = 4.85, p < 0.001 · I² = 0% · Q = 0.016 (p = 0.898) · τ² = 0

*Zamora-Martinez 2021: SD estimated as IQR/1.35 (Wan et al. 2014); median used as mean proxy.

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
# 1. Generate the full base paper
python final_paper_v2.py

# 2. Run R meta-analysis (saves forest_plot_R.png, funnel_plot_R.png, timecourse_R.png)
Rscript meta_analysis.R

# 3. Insert Section 3.8 + figures into paper => joli paper FINAL.docx
python patch_meta.py

# 4. Update Supplementary Material S4 with 6-month subgroup
python patch_supplementary.py
```

---

## Key References

- Jaber ST et al. (2022). doi:[10.7759/cureus.25472](https://doi.org/10.7759/cureus.25472) (PMID 35663697)
- Tunca Y et al. (2024). doi:[10.1186/s12903-024-04335-1](https://doi.org/10.1186/s12903-024-04335-1) (PMID 38760747)
- Zamora-Martinez C et al. (2021). doi:[10.3390/ijerph18115813](https://doi.org/10.3390/ijerph18115813) (PMC8304849)
- Wan X et al. (2014). Estimating the sample mean and standard deviation from the sample size, median, range and/or interquartile range. BMC Medical Research Methodology. doi:10.1186/1471-2288-14-135
