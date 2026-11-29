# Mann-Whitney Test

**Includes:** Exact p-values (n ≤ 50), Normal approximation (ties + continuity correction), Hodges–Lehmann estimate of shift + confidence interval at the selected level (optional).  
**Purpose:** Nonparametric alternative to the two-sample t-test for comparing **two independent groups**.

---

## Overview

The Mann–Whitney U test (also called the **Wilcoxon rank-sum test**) compares two independent samples by asking whether one group tends to produce **larger values** than the other.

- It works for **continuous** or **ordinal** outcomes.
- It does **not** assume normality.
- If the two distributions have a similar shape/spread, the result is often interpreted as a difference in **location** (median/shift).

BESHStatNG reports:

- **U statistics** (U₁ and U₂),
- a **two-sided p-value** based on a **normal approximation** (with ties + continuity correction),
- **exact p-values** when available (n ≤ 50),
- optional **Hodges–Lehmann shift estimate** with confidence interval at the selected level.

---

## Example dataset

In the screenshots, the **first two columns** from the dataset below are used as the two groups:

- Column 1: *Relaxation response and biofeedback*
- Column 2: *Relaxation response alone*

Download:

- [020kruskalwalliscsv.csv](../assets/data/020kruskalwallis/020kruskalwalliscsv.csv)

> Only the first two columns are used for this Mann–Whitney example. (The third column is ignored here.)

---

## Screenshots (BESHStatNG)

### Input tab
![Mann-Whitney – Input](../assets/images/018mannwhitney/018mannwhitney_input.png)

### Options tab
![Mann-Whitney – Options](../assets/images/018mannwhitney/018mannwhitney_options.png)

### Results

The image is a historical capture; it is not a fresh host validation of the corrected exact tails.

![Mann-Whitney – Results](../assets/images/018mannwhitney/018mannwhitney_result.png)

---

## When to use it

Use the Mann–Whitney test when:

- you have **two independent groups** (different subjects in each group),
- the outcome is **numeric** or at least **ordinal**,
- you want a robust comparison when normality is questionable and/or outliers are present.

Key requirements / considerations:

- **Independence:** observations are independent within and between groups.
- **Interpretation as “median difference”:** this is most defensible when group distributions have a similar shape/spread; otherwise the test is better described as a test of **stochastic dominance** (one group tends to yield larger values).

---

## Inputs in Excel

BESHStatNG uses the shared “**Group by Column / Group by ID**” dialog (also used for Unpaired t-test and ROC).

### Option A: Group by Column (two ranges)

- **Data: Group 1:** a single-column range for Group 1 values  
- **Data: Group 2:** a single-column range for Group 2 values

Example: two adjacent columns containing the two groups.

### Option B: Group by ID (two columns: group + values)

- **Group ID**: a column containing exactly two group labels (e.g., 1/2 or A/B)
- **Values**: a column containing the numeric measurement

BESHStatNG splits the values by the unique group IDs and runs the test.

### Output destination

- Output range (current sheet)
- New worksheet
- New workbook

---

## Options

On the **Options** tab you can add:

- **Full Descriptive Statistics** — summary statistics per group
- **Box and Whiskers Plot** — Tukey boxplot comparing the two groups
- **Hodges–Lehmann Estimate of Shift** — pseudo-median location shift and confidence interval at the selected level
- **Alpha** — two-sided significance level used for the Hodges–Lehmann confidence interval.  
  Default: **0.05** (95% confidence interval)

---

## Output and how to read it

### Main results table

BESHStatNG writes a “Mann-Whitney test” table containing:

- **n** (sample size per group)
- **Median, Q1, Q3** (quartiles used throughout BESHStatNG)
- **Test statistic U**: reports **U₁** (Group 1) and **U₂** (Group 2)
- **Two sided p-value**: normal approximation (ties + continuity corrected)
- **Exact p-values** (when available): two-sided, low-side (“Group 1 smaller”), upper-side (“Group 1 larger”)

**Historical screenshot example (numeric values are checked separately against the current development source):**

- U₁ = 9, U₂ = 27 (n₁ = n₂ = 6)
- Normal-approx two-sided p = 0.171979
- Exact two-sided p = 0.162338
- The direction suggests Group 1 tends to be **smaller**, but p > 0.05 means the evidence is not strong at the 5% level.

### Recomputed development-source example (Debug; 22 November 2026)

The downloadable first two columns produce U1=9, U2=27; the preserved normal
two-sided p=0.17197868192455812. Corrected exact lower=0.081168831168831168, upper=0.92748917748917747,
two-sided=0.16233766233766234. Both tails are inclusive. The optional shift is -14
with limits -38 to 19 at alpha=.05. These values were computed
through the actual compiled Core postimage in both cultures, without running Excel.

### Hodges–Lehmann shift table (optional)

When enabled, BESHStatNG adds a second table:

- **mean/median diff (CI at selected level)**

This is the Hodges–Lehmann estimate of the location shift (Group 1 − Group 2).  
In the example: −14 (−38 to 19), suggesting Group 1 is about 14 units lower, with a wide CI spanning 0.  
The screenshot uses the default `alpha = 0.05`, so the displayed interval is 95%.

---

## What it does (math and implementation details)

Let:

- Group 1 values: \(x_1,\dots,x_{n_1}\)
- Group 2 values: \(y_1,\dots,y_{n_2}\)
- \(n = n_1+n_2\)

### A) Rank-sum and U statistics

Combine all observations and assign ranks \(1,\dots,n\).  
**Ties are given the average rank** (midranks).

Let \(R_1\) be the sum of ranks for Group 1.

\[
U_1 = R_1 - \frac{n_1(n_1+1)}{2},
\qquad
U_2 = n_1n_2 - U_1
\]

BESHStatNG reports both \(U_1\) and \(U_2\). The preserved normal approximation uses:

\[
U_{\text{obs}} = \min(U_1, U_2)
\]

### Exact p-values (oriented group 1; inclusive, tie-conditioned)

In the development source approved on 22 November 2026, nonempty finite samples with
total \(n=n_1+n_2\le50\) use the conditional distribution over **all indexed pooled-label
allocations**. Tied observations retain their midranks; equal values at different
indices remain distinct allocations. Dynamic programming counts this same distribution.

For the observed group-1 statistic \(u_{1,\mathrm{obs}}\):

\[
p_{\mathrm{lower}}=P(U_1\le u_{1,\mathrm{obs}}),\qquad
p_{\mathrm{upper}}=P(U_1\ge u_{1,\mathrm{obs}}),\qquad
p_{\mathrm{two}}=\min\{1,2\min(p_{\mathrm{lower}},p_{\mathrm{upper}})\}.
\]

Both tails include the observed value. Lower corresponds to group 1 tending smaller,
upper to group 1 tending larger. Swapping the samples swaps these tails and preserves
the two-sided result. This is the twice-min convention, **not** probability-ordering.
SciPy's ordinary untied exact routine is not a tied-data oracle; use indexed-label
permutations when comparing tied data. For \(n\ge51\), the exact result remains unavailable
and the historical normal branch is unchanged. These local source changes have not
been published or released by updating this documentation.

### Normal approximation (standard; tie- and continuity-corrected)

The add-in uses the **standard asymptotic normal approximation** for the Mann–Whitney (Wilcoxon rank-sum) statistic, including the **usual tie correction** in the variance and the implemented **continuity correction** (the fixed +0.5 formula below; no separate switch in this procedure).
Minor differences versus other software can occur due to different defaults for the continuity correction and slightly different two-sided p-value conventions.

BESHStatNG always reports an asymptotic (normal) p-value using:

- Mean under \(H_0\): \(\mu_U = \frac{n_1n_2}{2}\)

- Tie correction factor:

\[
C = \frac{\sum_k (t_k^3-t_k)}{n^3-n}
\]

where \(t_k\) are the sizes of tied groups in the *combined* sample.

- Variance:

\[
\sigma_U^2 = \frac{n_1n_2(n+1)}{12}\,(1-C)
\]

- Continuity-corrected Z (preserved formula using \(U_{\text{obs}}\)):

\[
Z = \frac{U_{\text{obs}} - \mu_U + 0.5}{\sigma_U}
\]

Two-sided p-value:

\[
p = 2\,\Phi(-|Z|)
\]

### D) Hodges–Lehmann estimate of shift (optional)

Define all pairwise differences:

\[
d_{ij} = x_i - y_j,\qquad i=1,\dots,n_1,\; j=1,\dots,n_2
\]

The Hodges–Lehmann estimate (pseudo-median shift) is:

\[
\hat{\Delta} = \mathrm{median}\{d_{ij}\}
\]

#### Confidence interval at level \(1-\alpha\)

Let the sorted differences be:

\[
d_{(1)} \le d_{(2)} \le \dots \le d_{(n_1n_2)}
\]

For \(n_1 \le 20\) and \(n_2 \le 20\), BESHStatNG uses an **exact critical value** \(W^*\) from Conover (1999), Table A7 **only when \(\alpha = 0.05\)**, then converts it to:

\[
k = W^* - \frac{n_1(n_1+1)}{2}
\]

and reports:

\[
\text{CI}_{1-\alpha} = \big[d_{(k)},\; d_{(n_1n_2-k+1)}\big]
\]

For larger samples, or for other confidence levels, BESHStatNG uses a normal-approximation index based on \(z_{1-\alpha/2}\) and Excel-style percentiles for the bounds.

---

## R code (reference using standard R functions)

R’s `stats::wilcox.test()` provides a useful rank-test reference, with its own tie and approximation policies. In its two-sample interface the statistic labelled `W` is already the group-1 U statistic; it is not the unadjusted rank sum.
It can also return the **Hodges–Lehmann location shift** and a confidence interval via `conf.int = TRUE`.

```r
# Mann–Whitney / Wilcoxon rank-sum example (using stats::wilcox.test)
dat <- read.csv("020kruskalwalliscsv.csv")

# Group 1 = column 1, Group 2 = column 2
x <- dat[[1]]
y <- dat[[2]]

# Drop missing/non-finite values (BESHStatNG ignores invalid cells)
x <- x[is.finite(x)]
y <- y[is.finite(y)]

n1 <- length(x); n2 <- length(y)

# --- Descriptive stats (quartiles matching BESHStatNG: type = 5) ---
q1 <- quantile(x, probs = c(0.25, 0.5, 0.75), type = 5, names = FALSE)
q2 <- quantile(y, probs = c(0.25, 0.5, 0.75), type = 5, names = FALSE)

# --- Normal approximation p-value (ties + continuity correction) ---
# (forces asymptotic calculation, even when an exact p-value is available)
wt_norm <- wilcox.test(x, y,
                       alternative = "two.sided",
                       exact = FALSE,     # force normal approximation
                       correct = TRUE)    # continuity correction
p_norm_2s <- wt_norm$p.value

# --- Exact p-values (when R can compute them) ---
# Note: R only computes an *exact* p-value when there are no ties.
wt_2s  <- wilcox.test(x, y, alternative = "two.sided", exact = TRUE, correct = TRUE)
wt_low <- wilcox.test(x, y, alternative = "less",      exact = TRUE, correct = TRUE)    # Group 1 smaller
wt_up  <- wilcox.test(x, y, alternative = "greater",   exact = TRUE, correct = TRUE)    # Group 1 larger

p_exact_2s <- wt_2s$p.value
p_low      <- wt_low$p.value
p_up       <- wt_up$p.value

# --- Compute pooled raw rank sum R1 and derive group-1 U ---
R1 <- sum(rank(c(x,y), ties.method="average")[seq_along(x)])
U1 <- R1 - n1 * (n1 + 1) / 2
U2 <- n1 * n2 - U1

# --- Hodges–Lehmann shift estimate + CI (package method) ---
alpha <- 0.05   # current dialog default; use 0.10 for a 90% CI

wt_hl <- wilcox.test(x, y,
                     alternative = "two.sided",
                     exact = TRUE,
                     correct = TRUE,
                     conf.int = TRUE,
                     conf.level = 1 - alpha)
hl    <- unname(wt_hl$estimate)                 # HL (pseudo-median) shift (Group 1 - Group 2)
hl_ci <- unname(wt_hl$conf.int)                 # CI for HL shift
```

### Small independent conditional reference, including ties

This enumeration is for small examples only; enumerating all combinations at n=50 is impractical.

```r
pooled <- c(x,y)
ranks <- rank(pooled, ties.method="average")
stopifnot(choose(length(pooled), length(x)) <= 1e6)
u <- combn(seq_along(pooled), length(x),
           FUN=function(i) sum(ranks[i])-length(x)*(length(x)+1)/2)
u_obs <- sum(ranks[seq_along(x)])-length(x)*(length(x)+1)/2
p_lower <- mean(u <= u_obs)
p_upper <- mean(u >= u_obs)
p_two <- min(1,2*min(p_lower,p_upper))
```

### Why R results may be slightly different from BESHStatNG

- **Exact p-values with ties:** `wilcox.test(..., exact = TRUE)` computes an exact p-value only when there are **no ties** in the pooled data.  
  If ties are present, R will typically issue a warning and return an **asymptotic** p-value instead, while BESHStatNG may still report its own “exact” result for small \(n\) (based on its internal algorithm).

- **Continuity correction details:** both use a continuity correction, but implementations can differ subtly (e.g., whether the correction is applied to \(W\) vs \(U\), and how the sign is chosen for two-sided tests).  
  No universal numerical agreement is implied. The exact conditional tails and preserved normal approximation are separate routes.

- **Hodges–Lehmann CI method:** BESHStatNG’s small-sample CI uses Conover’s tabulated critical values (and an internal index conversion), whereas R inverts the Wilcoxon distribution as implemented in `wilcox.test()`.  
  The HL **point estimate** is typically the same, but the **CI bounds** can differ by one step in the ordered pairwise differences.

!!! tip "Quartiles in R"
    BESHStatNG uses the **CDF method (SAS Method 5)** for quartiles.  
    To match its \(Q_1\), Median and \(Q_3\) in R, use `quantile(..., type = 5)` (as shown above).

---

## Notes

- **All-equal samples:** corrected exact tails and two-sided p are 1. The unchanged zero-tie-variance normal branch can return p=0; that legacy approximation output is not valid evidence of a difference. No normal-branch repair is included here.

- **Invalid / missing cells:** empty cells, text, logical values, and Excel error values are ignored during data import (only numeric values are used).
- **Exact results availability:** BESHStatNG computes exact p-values when the total sample size \(n \le 50\). Otherwise it reports the normal approximation.
- **Effect size (optional reporting):** a simple “common language” effect size is \(U_1/(n_1n_2)\), interpretable as the estimated probability that a random Group 1 observation exceeds a random Group 2 observation (with midrank handling for ties).

---

## See also

- [Unpaired (two sample) T tests](unpaired-two-sample-t-tests.md)
- [Box and Whiskers](box-and-whiskers.md)
- [Descriptive Statistics](descriptive-statistics.md)



## Comparative pooled-rank histogram (04A.59)

Every successful eligible Windows Mann–Whitney GUI run automatically requests one **Comparative pooled-rank histogram (vertical)**. Select the two samples, set the remaining shift/descriptive/box options as desired, then Compute. There is no histogram checkbox or chart setting. It reuses the completed test's pooled ascending average ranks and the existing **Histogram – Categorical / Comparative histogram vertical** Excel renderer. It does not rerank or run another test. Existing screenshots above predate this automatic chart behavior.

Each distinct actual pooled midrank is one category, including half ranks. Every category contains both groups' counts, including zeros. Heights are **within-group percentages**, not density or raw-value bins: group 1 is above zero, group 2 below zero, with positive-looking percentage ticks. Negative display signs never change frequencies or inference. The horizontal axis is categorical pooled midrank, not a continuous measurement axis. There is no separate plot option, horizontal alternative or mode chooser here; the separate Group Histogram retains all its modes/defaults.

Worked input G1=[1,2,2,5], G2=[2,4,6]: categories [1,3,5,6,7]; counts G1=[1,2,0,1,0], G2=[0,1,1,0,1]; percentages G1=[25,50,0,25,0], G2=[0,100/3,100/3,0,100/3]. Rank sums are 13 and 15, U1=3 and U2=9. Ties receive the same pooled midrank. Download [long CSV](../assets/data/mann-whitney59/long.csv) or [wide CSV](../assets/data/mann-whitney59/wide.csv).

Use by-ID or by-column input. Full columns use the existing selected-column occupancy/physical-row importer, retaining headers, interior missing rows and independent sample counts; the existing 10,000-cell per-range/combined transport limit applies before reads. Source row identities are retained where supplied; chart ordinal IDs identify admitted groups, not invented worksheet rows. Duplicate/blank display labels are disambiguated with group IDs.

Chart-only limits: 200 distinct midranks and 240 UTF-16 units per identified group label, without control characters. No category is silently dropped. Unavailable plots retain numerical tables and a diagnostic. The automatic chart follows successful report/overwrite approval and any box plot, with a 24-point gap; failure cleans only its newly created object. Core/Common contracts and Windows managed producer/renderer are implemented. Native Excel, browser/WASM, Mac/Online and Release are NOT_RUN. Portable SVG illustrations are not native screenshots.

Independent reproduction: base R `rank(c(g1,g2), ties.method="average")`; Python sort distinct pooled values and use the average of their one-based occupied positions. For each group, sum rank × count and subtract n(n+1)/2 to obtain its existing U orientation. U1+U2=n1*n2.

![Portable comparative pooled-rank histogram, not a native screenshot](../assets/images/mann-whitney-rank59.svg)


Independent wide samples retain their separately selected worksheet/workbook contexts and independently bounded row spans; long/by-ID input retains a common physical-row span on one worksheet. Both rectangles are checked against the existing combined 10,000-cell budget before reads. Every GUI run captures an operation-owned source/destination guard before acquisition, validates source/selection continuity during progress events, and freezes completed input before owned output creation. The destination stays validated through consent, writing and drawing. There is no user Cancel button for this synchronous route: closing/disposal or stale state is detected at the next checkpoint; synchronous Excel calls are not interruptible. Reentrant Compute is rejected. A drawing failure after successful writing is reported as a chart-only failure and preserves tables; unavailable rank payloads retain an explicit diagnostic. For the small frequency-only worked illustration, leave the optional shift estimate unchecked; this batch preserves the existing shift calculation and its small-sample limitations.

The portable illustration labels the first sample A (G1) and the second B (G2); the numerical vectors and admitted group ordinals are the worked example above. The actual Windows legend uses the admitted input labels.


### Shared categorical data initialization correction v5 — 29 November 2026

Following the owner's unsuccessful v3 retest, the deferred redraw approach was reverted to reviewed C1–C5 v2 before this change. The shared ordinary/Mann–Whitney renderer now creates the final chart type, clears auto-created series on that newly owned chart, and retains each `NewSeries` return object. It assigns every series' numeric Values before assigning the complete common numeric XValues arrays. Names, fill/border settings and chart/axis formatting follow successful readback verification. Both series are checked again after formatting; ordinary inline Refresh remains. No deferred redraw is used.

Verification checks owned identity/order, series/point counts, type, primary axis group, and complete numeric category/value arrays, including zeros and half-integer midranks. Numeric SAFEARRAY lower bounds and row/column containers may differ; scalars, placeholders, missing/truncated/coerced data and formatting invalidation fail chart-only creation. Valid statistical tables remain. The existing comparative vertical appearance, opposite signs, absolute percent labels, symmetric scale, overlap 100, gap/defaults and 24-point placement remain.

Optional owner diagnostics: set process environment variable `BESHSTAT_CATEGORICAL_TRACE=1` before starting the owner's Excel session to record bounded binding stages through the existing diagnostic logger. Records contain only series order/count, getter data types/ranks/lengths, match/placeholder flags, chart type/axis group and phase/failure. They omit measurements, ranks, labels, formulas, workbook names and range addresses. Without that setting, only safe failure metadata is logged. Getter-shape failures are reported explicitly. Remove the setting after the retest.

Microsoft documents numeric constant arrays for [Values](https://learn.microsoft.com/en-us/office/vba/api/excel.series.values) and [XValues](https://learn.microsoft.com/en-us/office/vba/api/excel.series.xvalues), and the typed [Series properties](https://learn.microsoft.com/en-us/dotnet/api/microsoft.office.interop.excel.series?view=excel-pia). These APIs do not guarantee that assignment order cures native visibility. Managed ordering/readback tests are contract evidence, not painted pixels. Native visibility is NOT_VERIFIED; Excel/COM/UIA/RefEdit execution remains NOT_RUN by Codex, MayRunNative=False. The actual first-series Formula/XValues in the owner's workbook have not been read back by Codex.

Owner retest: rebuild/load the exact corrected commit's XLL; repeat Eggs/Milk and q/c with box off/on, then standalone Categorical Histogram comparative vertical. Bars and labels must appear immediately after Compute returns without opening Select Data. If still blank, retain safe stage diagnostics and Excel build/bitness; optionally compare first/second series Edit categories/values or selected-series formula bars before and after the triggering action. No workbook or raw values are needed. Valid readbacks with a blank chart mean native visibility remains unresolved.
