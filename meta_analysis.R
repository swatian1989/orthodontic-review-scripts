# ============================================================
# meta_analysis.R
# OHIP-14 Meta-Analysis: Clear Aligners vs Fixed Appliances
# Package: metafor (DerSimonian-Laird random effects)
# Output:  forest_plot_R.png, funnel_plot_R.png, timecourse_R.png
# ============================================================

# ── library path ─────────────────────────────────────────────
userLib <- file.path(Sys.getenv("USERPROFILE"), "R", "win-library", "4.5")
.libPaths(c(userLib, .libPaths()))

suppressPackageStartupMessages({
  library(metafor)
  library(ggplot2)
  library(dplyr)
  library(gridExtra)
  library(scales)
})

BASE <- "e:/Miss Joli/New folder"

# ============================================================
# 1. DATA
# ============================================================
# All OHIP-14 total scores (0-56, higher = worse OHRQoL)
# m1i / sd1i / n1i = Fixed Appliance (FA) group
# m2i / sd2i / n2i = Clear Aligner  (CA) group
# Positive SMD => FA worse than CA => favours CA

# ── Primary analysis: early phase (≤1 week / Day 1) ──────────
dat_early <- data.frame(
  study    = c("Jaber et al. 2022", "Tunca et al. 2024"),
  time_pt  = c("1 week (Day 7)",    "Day 1"),
  design   = c("RCT",               "RCT"),
  m1i      = c(22.88, 18.73),   # FA mean
  sd1i     = c( 9.60,  7.75),   # FA SD
  n1i      = c(    18,    30),   # FA n
  m2i      = c(12.94, 13.07),   # CA mean
  sd2i     = c( 7.54,  7.32),   # CA SD
  n2i      = c(    18,    30),   # CA n
  stringsAsFactors = FALSE
)

# ── Zamora-Martínez 2021 (Medicina, PMID 34356964, PMC8304849)
# Non-parametric data: medians (IQR) from PMC Table 2
# Groups: M=metal brackets, C=clear aligners, n=30 per group
# SD estimated from IQR using Wan et al. (2014): SD = IQR / 1.35
# Comparator: M (metal brackets) vs C (clear aligners)
# T0=baseline, T1=6 months, T2=end of treatment
zamora_med_fa_T0 <- 11.5; zamora_iqr_fa_T0 <- 17 - 7          # Metal at T0
zamora_med_ca_T0 <- 13.5; zamora_iqr_ca_T0 <- 25 - 10         # CA at T0
zamora_med_fa_T1 <- 24.0; zamora_iqr_fa_T1 <- 31 - 19         # Metal at T1 (6 mo)
zamora_med_ca_T1 <- 15.0; zamora_iqr_ca_T1 <- 21 - 10         # CA at T1 (6 mo)
zamora_med_fa_T2 <-  2.0; zamora_iqr_fa_T2 <-  5 - 0          # Metal at T2 (end)
zamora_med_ca_T2 <-  3.0; zamora_iqr_ca_T2 <-  6 - 1          # CA at T2 (end)

iqr2sd <- function(iqr) iqr / 1.35   # Wan et al. (2014) conversion

# ── Medium-term (6-month) analysis: Jaber T4 + Zamora T1 ─────
dat_6mo <- data.frame(
  study    = c("Jaber et al. 2022",           "Zamora-Martinez et al. 2021"),
  time_pt  = c("6 months",                     "6 months (T1)*"),
  design   = c("RCT",                           "Prospective cohort"),
  m1i      = c(10.12,                           zamora_med_fa_T1),   # FA mean/median
  sd1i     = c( 6.84,                           iqr2sd(zamora_iqr_fa_T1)),
  n1i      = c(    18,                          30),
  m2i      = c( 4.12,                           zamora_med_ca_T1),   # CA mean/median
  sd2i     = c( 3.18,                           iqr2sd(zamora_iqr_ca_T1)),
  n2i      = c(    18,                          30),
  stringsAsFactors = FALSE
)
cat("\nZamora imputed SDs (Wan 2014):\n")
cat(sprintf("  FA (metal brackets) at 6mo: median=%.1f, IQR=%.0f, SD_est=%.2f\n",
            zamora_med_fa_T1, zamora_iqr_fa_T1, iqr2sd(zamora_iqr_fa_T1)))
cat(sprintf("  CA at 6mo:                  median=%.1f, IQR=%.0f, SD_est=%.2f\n",
            zamora_med_ca_T1, zamora_iqr_ca_T1, iqr2sd(zamora_iqr_ca_T1)))

# ── Secondary analysis: extended phase (2-3 weeks) ───────────
dat_ext <- data.frame(
  study    = c("Jaber et al. 2022", "Tunca et al. 2024"),
  time_pt  = c("2 weeks (Day 14)",  "Day 20"),
  design   = c("RCT",               "RCT"),
  m1i      = c(16.41, 14.53),
  sd1i     = c( 9.27,  7.07),
  n1i      = c(    18,    30),
  m2i      = c( 7.71, 12.43),
  sd2i     = c( 5.68,  9.24),
  n2i      = c(    18,    30),
  stringsAsFactors = FALSE
)

# ── Jaber 2022 full time-course (for Figure 3) ───────────────
dat_jaber <- data.frame(
  time_label = c("Baseline","1 week","2 weeks","1 month","6 months","12 months"),
  time_day   = c(0, 7, 14, 30, 182, 365),
  ca_mean    = c(7.82, 12.94,  7.71, 5.82, 4.12, 2.88),
  ca_sd      = c(4.35,  7.54,  5.68, 3.96, 3.18, 2.57),
  fa_mean    = c(9.94, 22.88, 16.41,14.12,10.12, 6.88),
  fa_sd      = c(7.22,  9.60,  9.27, 9.07, 6.84, 3.81),
  n          = 18,
  stringsAsFactors = FALSE
)

# ── Tunca 2024 time-course ────────────────────────────────────
dat_tunca <- data.frame(
  time_label = c("Day 1", "Day 10", "Day 20"),
  time_day   = c(1, 10, 20),
  ca_mean    = c(13.07, 13.10, 12.43),
  ca_sd      = c( 7.32,  7.91,  9.24),
  fa_mean    = c(18.73, 16.50, 14.53),
  fa_sd      = c( 7.75,  7.45,  7.07),
  n          = 30,
  stringsAsFactors = FALSE
)

# ============================================================
# 2. COMPUTE EFFECT SIZES (Hedges' g via escalc)
# ============================================================
es_early <- escalc(measure = "SMD",
                   m1i = m1i, sd1i = sd1i, n1i = n1i,
                   m2i = m2i, sd2i = sd2i, n2i = n2i,
                   data = dat_early, append = TRUE,
                   vtype = "UB")   # unbiased = Hedges' g

es_ext   <- escalc(measure = "SMD",
                   m1i = m1i, sd1i = sd1i, n1i = n1i,
                   m2i = m2i, sd2i = sd2i, n2i = n2i,
                   data = dat_ext, append = TRUE,
                   vtype = "UB")

# ============================================================
# 3. META-ANALYSIS (DerSimonian-Laird)
# ============================================================
# With only 2 studies, REML and DL give the same tau^2 = 0 for early
ma_early <- rma(yi, vi, data = es_early, method = "DL",
                slab = paste0(study, " (", time_pt, ")"))

ma_ext   <- rma(yi, vi, data = es_ext,   method = "DL",
                slab = paste0(study, " (", time_pt, ")"))

# ── Effect sizes ─────────────────────────────────────────────
es_6mo   <- escalc(measure = "SMD",
                   m1i = m1i, sd1i = sd1i, n1i = n1i,
                   m2i = m2i, sd2i = sd2i, n2i = n2i,
                   data = dat_6mo, append = TRUE,
                   vtype = "UB")
ma_6mo   <- rma(yi, vi, data = es_6mo, method = "DL",
                slab = paste0(study, " (", time_pt, ")"))

cat("\n=== PRIMARY: Early treatment phase ===\n")
print(summary(ma_early))
cat(sprintf("\nHedges' g = %.3f [%.3f, %.3f]\n",
            ma_early$beta, ma_early$ci.lb, ma_early$ci.ub))
cat(sprintf("z = %.2f, p = %.5f\n", ma_early$zval, ma_early$pval))
cat(sprintf("Q = %.3f (df=%d, p=%.3f)\n", ma_early$QE, ma_early$k-1, ma_early$QEp))
cat(sprintf("tau2 = %.4f, I2 = %.1f%%\n", ma_early$tau2, ma_early$I2))

cat("\n=== SECONDARY: Extended phase (2-3 weeks) ===\n")
print(summary(ma_ext))
cat(sprintf("\nHedges' g = %.3f [%.3f, %.3f]\n",
            ma_ext$beta, ma_ext$ci.lb, ma_ext$ci.ub))
cat(sprintf("z = %.2f, p = %.4f\n", ma_ext$zval, ma_ext$pval))
cat(sprintf("Q = %.3f (df=%d, p=%.3f)\n", ma_ext$QE, ma_ext$k-1, ma_ext$QEp))
cat(sprintf("tau2 = %.4f, I2 = %.1f%%\n", ma_ext$tau2, ma_ext$I2))

# ============================================================
# 4. FIGURE 2: FOREST PLOT (Combined panel A + B)
# ============================================================
cat("\n=== TERTIARY: 6-month follow-up (Jaber T4 + Zamora T1*) ===\n")
print(summary(ma_6mo))
cat(sprintf("\nHedges' g = %.3f [%.3f, %.3f]\n",
            ma_6mo$beta, ma_6mo$ci.lb, ma_6mo$ci.ub))
cat(sprintf("z = %.2f, p = %.5f\n", ma_6mo$zval, ma_6mo$pval))
cat(sprintf("Q = %.3f (df=%d, p=%.3f)\n", ma_6mo$QE, ma_6mo$k-1, ma_6mo$QEp))
cat(sprintf("tau2 = %.4f, I2 = %.1f%%\n", ma_6mo$tau2, ma_6mo$I2))
cat("* Zamora: median used as mean proxy; SD estimated from IQR via Wan et al. (2014)\n")

cat("\nGenerating Figure 2: Forest plots ...\n")

png(file.path(BASE, "forest_plot_R.png"),
    width = 2800, height = 3300, res = 400, bg = "white")

# 3x1 layout
layout(matrix(c(1,2,3), nrow=3), heights=c(1,1,1))
par(mar = c(4, 0, 3.5, 1.5), cex = 0.82)

# ── Panel A: early phase ──────────────────────────────────────
forest(ma_early,
       xlim        = c(-4.5, 4.5),
       at          = seq(-2, 3, by = 0.5),
       xlab        = expression(paste("Hedges'  ", italic(g), "  (positive = favours clear aligner)")),
       mlab        = bquote(paste("Pooled (DL RE)  ", I^2, " = ",
                                  .(sprintf("%.0f%%", ma_early$I2)),
                                  "   Q = ", .(sprintf("%.2f", ma_early$QE)),
                                  "  p = ", .(sprintf("%.3f", ma_early$QEp)))),
       col         = "#2166ac",
       border      = "#2166ac",
       pch         = 18,
       cex.lab     = 0.9,
       refline     = 0,
       lty.refline = 2,
       addfit      = TRUE,
       col.fit     = "#1a9641",
       col.border  = "#1a9641",
       ilab        = cbind(dat_early$n2i, dat_early$n1i,
                           round(100 * (1/(es_early$vi)) /
                                   sum(1/(es_early$vi)), 1)),
       ilab.xpos   = c(-3.4, -2.9, -2.3),
       ilab.lab    = c("n CA", "n FA", "Wt %"),
       header      = c("Study  (assessment time)", "Hedges' g [95% CI]"),
       shade       = TRUE,
       digits      = 2)
title("Figure 2A. Early Treatment Phase (≤ 1 Week / Day 1)",
      adj = 0.5, font.main = 2, cex.main = 0.95, col.main = "#1a1a1a")
text(-4.5, -0.4, "Favours CA", col = "#2166ac", cex = 0.78, adj = 0)
text( 4.5, -0.4, "Favours FA", col = "#d6604d", cex = 0.78, adj = 1)

# ── Panel B: extended phase ───────────────────────────────────
forest(ma_ext,
       xlim        = c(-4.5, 4.5),
       at          = seq(-2, 3, by = 0.5),
       xlab        = expression(paste("Hedges'  ", italic(g))),
       mlab        = bquote(paste("Pooled (DL RE)  ", I^2, " = ",
                                  .(sprintf("%.0f%%", ma_ext$I2)),
                                  "   Q = ", .(sprintf("%.2f", ma_ext$QE)),
                                  "  p = ", .(sprintf("%.3f", ma_ext$QEp)))),
       col         = "#2166ac",
       border      = "#2166ac",
       pch         = 18,
       cex.lab     = 0.9,
       refline     = 0,
       lty.refline = 2,
       addfit      = TRUE,
       col.fit     = "#b35806",
       col.border  = "#b35806",
       ilab        = cbind(dat_ext$n2i, dat_ext$n1i,
                           round(100 * (1/(es_ext$vi)) /
                                   sum(1/(es_ext$vi)), 1)),
       ilab.xpos   = c(-3.4, -2.9, -2.3),
       ilab.lab    = c("n CA", "n FA", "Wt %"),
       header      = c("Study  (assessment time)", "Hedges' g [95% CI]"),
       shade       = TRUE,
       digits      = 2)
title("Figure 2B. Extended Phase (2–3 Weeks)  —  Higher Heterogeneity",
      adj = 0.5, font.main = 2, cex.main = 0.95, col.main = "#1a1a1a")
text(-4.5, -0.4, "Favours CA", col = "#2166ac", cex = 0.78, adj = 0)
text( 4.5, -0.4, "Favours FA", col = "#d6604d", cex = 0.78, adj = 1)

# ── Panel C: 6-month follow-up ────────────────────────────────
forest(ma_6mo,
       xlim        = c(-4.5, 4.5),
       at          = seq(-2, 3, by = 0.5),
       xlab        = expression(paste("Hedges'  ", italic(g))),
       mlab        = bquote(paste("Pooled (DL RE)  ", I^2, " = ",
                                  .(sprintf("%.0f%%", ma_6mo$I2)),
                                  "   Q = ", .(sprintf("%.2f", ma_6mo$QE)),
                                  "  p = ", .(sprintf("%.3f", ma_6mo$QEp)))),
       col         = "#2166ac",
       border      = "#2166ac",
       pch         = 18,
       cex.lab     = 0.9,
       refline     = 0,
       lty.refline = 2,
       addfit      = TRUE,
       col.fit     = "#542788",
       col.border  = "#542788",
       ilab        = cbind(dat_6mo$n2i, dat_6mo$n1i,
                           round(100 * (1/(es_6mo$vi)) /
                                   sum(1/(es_6mo$vi)), 1)),
       ilab.xpos   = c(-3.4, -2.9, -2.3),
       ilab.lab    = c("n CA", "n FA", "Wt %"),
       header      = c("Study  (assessment time)", "Hedges' g [95% CI]"),
       shade       = TRUE,
       digits      = 2)
title("Figure 2C. Medium-Term Phase (6 Months)  —  3 Studies, N = 96",
      adj = 0.5, font.main = 2, cex.main = 0.95, col.main = "#1a1a1a")
mtext("* Zamora-Martinez 2021: median used as mean proxy; SD estimated from IQR (Wan et al. 2014).",
      side = 1, line = 3.2, cex = 0.68, col = "#555555", font = 3)
text(-4.5, -0.55, "Favours CA", col = "#2166ac", cex = 0.78, adj = 0)
text( 4.5, -0.55, "Favours FA", col = "#d6604d", cex = 0.78, adj = 1)

dev.off()
cat("  Saved: forest_plot_R.png\n")

# ============================================================
# 5. FIGURE 3: FUNNEL PLOT (early phase, with caveat annotation)
# ============================================================
cat("Generating Figure 3: Funnel plot ...\n")

png(file.path(BASE, "funnel_plot_R.png"),
    width = 2000, height = 1800, res = 400, bg = "white")
par(mar = c(5, 5, 4, 2))

funnel(ma_early,
       xlab     = expression(paste("Hedges'  ", italic(g))),
       ylab     = "Standard Error",
       col      = "#2166ac",
       bg       = "#2166ac",
       pch      = 21,
       cex      = 1.4,
       refline  = ma_early$beta,
       lty      = 1,
       lwd      = 1.5,
       shade    = c("white", "#f0f0f0"),
       back     = "white")
title("Figure 3. Funnel Plot — OHIP-14 Early Treatment Phase",
      font.main = 2, cex.main = 1.0)
mtext("Caution: Formal publication bias assessment requires ≥ 10 studies.",
      side = 1, line = 3.8, cex = 0.75, col = "#555555", font = 3)

dev.off()
cat("  Saved: funnel_plot_R.png\n")

# ============================================================
# 6. FIGURE 4: TIME-COURSE OHIP-14 (Jaber 2022 + Tunca 2024)
# ============================================================
cat("Generating Figure 4: Time-course plot ...\n")

# SE bars
dat_jaber$ca_se <- dat_jaber$ca_sd / sqrt(dat_jaber$n)
dat_jaber$fa_se <- dat_jaber$fa_sd / sqrt(dat_jaber$n)
dat_tunca$ca_se <- dat_tunca$ca_sd / sqrt(dat_tunca$n)
dat_tunca$fa_se <- dat_tunca$fa_sd / sqrt(dat_tunca$n)

# Build long-format dataframe for ggplot
make_long <- function(df, study_label) {
  rbind(
    data.frame(study=study_label, day=df$time_day, label=df$time_label,
               group="Clear Aligner", mean=df$ca_mean, se=df$ca_se),
    data.frame(study=study_label, day=df$time_day, label=df$time_label,
               group="Fixed Appliance", mean=df$fa_mean, se=df$fa_se)
  )
}
tc <- rbind(make_long(dat_jaber, "Jaber et al. 2022 (RCT, n=18/group)"),
            make_long(dat_tunca,  "Tunca et al. 2024 (RCT, n=30/group)"))

p_tc <- ggplot(tc, aes(x=day, y=mean, colour=group, shape=group,
                        linetype=group)) +
  geom_line(linewidth=0.7) +
  geom_point(size=2.2) +
  geom_errorbar(aes(ymin=mean-1.96*se, ymax=mean+1.96*se),
                width=5, size=0.5, alpha=0.7) +
  facet_wrap(~study, scales="free_x", ncol=2) +
  scale_colour_manual(values=c("Clear Aligner"="#2166ac",
                               "Fixed Appliance"="#d6604d")) +
  scale_shape_manual(values=c("Clear Aligner"=16, "Fixed Appliance"=17)) +
  scale_linetype_manual(values=c("Clear Aligner"="solid",
                                 "Fixed Appliance"="dashed")) +
  scale_y_continuous(limits=c(0, 35),
                     breaks=seq(0,35,5),
                     name="OHIP-14 Total Score (mean ± 95% CI)") +
  scale_x_continuous(name="Days from Treatment Start") +
  labs(
    title = "Figure 4. OHIP-14 Total Score Over Time: Clear Aligner vs Fixed Appliance",
    subtitle = "Higher scores = worse oral health-related quality of life. Error bars = 95% CI.",
    colour = "Treatment Group", shape = "Treatment Group", linetype = "Treatment Group"
  ) +
  theme_bw(base_size=9) +
  theme(
    plot.title    = element_text(face="bold", size=9.5, hjust=0.5),
    plot.subtitle = element_text(size=7.5, colour="#555555", hjust=0.5, face="italic"),
    strip.text    = element_text(face="bold", size=8.5),
    strip.background = element_rect(fill="#eef3fa", colour="#aaaaaa"),
    legend.position = "bottom",
    legend.title    = element_text(face="bold", size=8),
    legend.text     = element_text(size=8),
    panel.grid.minor = element_blank(),
    axis.title    = element_text(size=8.5)
  )

ggsave(file.path(BASE, "timecourse_R.png"), plot=p_tc,
       width=7.5, height=4.2, dpi=400, bg="white")
cat("  Saved: timecourse_R.png\n")

# ============================================================
# 7. WRITE RESULTS TO TEXT FILE (for paper text integration)
# ============================================================
sink(file.path(BASE, "meta_analysis_results.txt"))
cat("=== R META-ANALYSIS OUTPUT ===\n")
cat("Generated:", format(Sys.time(), "%Y-%m-%d %H:%M"), "\n\n")
cat("SOFTWARE: R", paste(R.version$major, R.version$minor, sep="."), "| metafor", as.character(packageVersion("metafor")), "\n\n")

cat("--- PRIMARY: Early treatment phase ---\n")
cat(sprintf("  Jaber 2022 (1 wk): g = %.3f [%.3f, %.3f]\n",
            es_early$yi[1], es_early$yi[1]-1.96*sqrt(es_early$vi[1]),
            es_early$yi[1]+1.96*sqrt(es_early$vi[1])))
cat(sprintf("  Tunca 2024 (Day1): g = %.3f [%.3f, %.3f]\n",
            es_early$yi[2], es_early$yi[2]-1.96*sqrt(es_early$vi[2]),
            es_early$yi[2]+1.96*sqrt(es_early$vi[2])))
cat(sprintf("  Pooled (DL RE):    g = %.3f [%.3f, %.3f]\n",
            ma_early$beta, ma_early$ci.lb, ma_early$ci.ub))
cat(sprintf("  z = %.2f, p = %.5f\n", ma_early$zval, ma_early$pval))
cat(sprintf("  Q = %.3f (df=%d, p=%.3f)\n", ma_early$QE, ma_early$k-1, ma_early$QEp))
cat(sprintf("  tau^2 = %.4f, I^2 = %.1f%%\n\n", ma_early$tau2, ma_early$I2))

cat("--- TERTIARY: 6-month follow-up (Zamora median/IQR imputation) ---\n")
cat(sprintf("  Jaber 2022 (6 mo):  g = %.3f [%.3f, %.3f]\n",
            es_6mo$yi[1], es_6mo$yi[1]-1.96*sqrt(es_6mo$vi[1]),
            es_6mo$yi[1]+1.96*sqrt(es_6mo$vi[1])))
cat(sprintf("  Zamora 2021* (6mo): g = %.3f [%.3f, %.3f]\n",
            es_6mo$yi[2], es_6mo$yi[2]-1.96*sqrt(es_6mo$vi[2]),
            es_6mo$yi[2]+1.96*sqrt(es_6mo$vi[2])))
cat(sprintf("  Pooled (DL RE):     g = %.3f [%.3f, %.3f]\n",
            ma_6mo$beta, ma_6mo$ci.lb, ma_6mo$ci.ub))
cat(sprintf("  z = %.2f, p = %.5f\n", ma_6mo$zval, ma_6mo$pval))
cat(sprintf("  Q = %.3f (df=%d, p=%.3f)\n", ma_6mo$QE, ma_6mo$k-1, ma_6mo$QEp))
cat(sprintf("  tau^2 = %.4f, I^2 = %.1f%%\n", ma_6mo$tau2, ma_6mo$I2))
cat("  * Zamora: median as mean proxy, SD from IQR/1.35 (Wan et al. 2014)\n\n")
cat("--- SECONDARY: Extended phase ---\n")
cat(sprintf("  Jaber 2022 (2 wk): g = %.3f [%.3f, %.3f]\n",
            es_ext$yi[1], es_ext$yi[1]-1.96*sqrt(es_ext$vi[1]),
            es_ext$yi[1]+1.96*sqrt(es_ext$vi[1])))
cat(sprintf("  Tunca 2024 (D20):  g = %.3f [%.3f, %.3f]\n",
            es_ext$yi[2], es_ext$yi[2]-1.96*sqrt(es_ext$vi[2]),
            es_ext$yi[2]+1.96*sqrt(es_ext$vi[2])))
cat(sprintf("  Pooled (DL RE):    g = %.3f [%.3f, %.3f]\n",
            ma_ext$beta, ma_ext$ci.lb, ma_ext$ci.ub))
cat(sprintf("  z = %.2f, p = %.4f\n", ma_ext$zval, ma_ext$pval))
cat(sprintf("  Q = %.3f (df=%d, p=%.3f)\n", ma_ext$QE, ma_ext$k-1, ma_ext$QEp))
cat(sprintf("  tau^2 = %.4f, I^2 = %.1f%%\n", ma_ext$tau2, ma_ext$I2))
sink()
cat("  Saved: meta_analysis_results.txt\n")

cat("\nAll R outputs complete.\n")
