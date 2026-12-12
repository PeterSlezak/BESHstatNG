# Mann-Whitney Test

## Shared workflow under software-owner review

The production Office route is **Nonparametric → Mann-Whitney Test**, stable ID `nonparametric.mann-whitney`. Windows retains its existing `btm4_1MannWhiteny` callback and dialog. This adds shared preparation; historical screenshots below are not new native evidence.

Exactly two nonempty finite independent groups are required; singletons remain eligible for the rank test. Separate ranges may be nonadjacent and unequal in length. Blanks are excluded independently, never as paired deletion. Long/ID input aligns category and measurement by physical worksheet row before exclusions and retains the parser's group order. Required/Auto/None headers, source coordinates, duplicate and Unicode wide labels follow the existing typed input contract. Numeric text and cell errors are rejected by typed/Office admission; native importer compatibility is a distinct policy. Direct arrays acquire no workbook provenance.

Shift, full descriptives and box options default **on** independently. Alpha defaults to0.05 (or the existing host preference); it selects HL confidence level1−alpha, not the exact-test branch. Typed/Office alpha must be finite and strictly between0 and1; the native control retains .001–.999, three decimal places and clamped application default. English/Slovak controls respect ForceEnglish. No histogram checkbox, alternative-hypothesis or exact/normal selector is added.

For group1 A=(1,2,2,5), group2 B=(2,4,6), original-order midranks are (1,3,3,6;3,5,7). R1=13,R2=15, mean ranks3.25 and5; U1=3,U2=9. U1 counts group1 wins plus half ties. Across all35 indexed allocations, inclusive lower=7/35=.2, upper=31/35=.8857142857142857 and twice-min two-sided=14/35=.4. The preserved fixed+0.5 tie-corrected normal two-sided p is approximately .3590120537864295. Ranks are typed preparation fields; the historical report gains no extra rank rows. A two-sided probability alone does not establish a directional conclusion or unconditional median equality.

HL uses group1−group2 pair differences; the worked point is−1.5. At alpha=.05 this small design reaches the inherited Conover-table index0 refusal: the shared workflow retains the rank table and computed point, diagnoses the unavailable interval and adds no fabricated shift table. For A=(1,2,2,5,7),B=(2,4,6,8,10), HL=−3 with95% limits−8 to3 at alpha=.05; alpha=.10 uses the existing approximate index/exclusive-percentile method,90% limits−6 to approximately .8. The actual Conover gate is n1,n2≤20 and |alpha−.05|<1e−7. Other levels/sizes use the existing normal index; dense pair differences, small-sample index refusal, nonfinite bounds and existing large-pair branch remain limitations. There is no new inversion method or resource-cap increase.

Exact probabilities are available for **total** n≤50, conditional on indexed pooled midranks, with inclusive tails and min(1,2×min(tails)); n≥51 displays `NE`, without substituting a normal probability. The normal branch retains min(U1,U2) and fixed+0.5 continuity. For all-equal input its legacy raw normal value can be0 despite zero variance; this is **not valid evidence of a difference**. Shared preparation reports an unavailable-normal diagnostic and suppresses automatic significance annotation for that cell; exact p=1 remains separately available when eligible. Numerical legacy behavior is preserved.

The selected full descriptive table retains its existing Shapiro–Wilk behavior. Box-only preparation adds the historical box summary without hidden descriptive/SW calculation. Raw bits, original ordinals and physical gaps use the accepted shared prepared-box owner; optional transport quota refusal retains valid inference and full native prepared data. The old public Core mixed-zero constructor/refusal is unchanged. Quartiles use the empirical-CDF convention **SAS Method5 / R type2**, averaging adjacent order statistics at integer np.

The automatic comparative histogram uses **original measurements**, Comparative/Vertical/Freedman–Diaconis with existing PrettyBreaks behavior. For the4-versus3 worked data the common bins contain counts(3,1) and(2,1), percentages(75,25) and(66.6667,33.3333). Opaque sample suffixes distinguish duplicate names. Constant/zero-IQR FD refusal is chart-only; tables and elected boxes survive. Windows retains consent→create histogram→write tables→box→move the **same chart** below max(report,box)+24pt, restoring size only if changed and cleaning only its owned provisional chart on failure. No chart is requested after decline/stale consent.

Office supports current/existing and new worksheets through the guarded production writer; NewWorkbook and chart export remain unavailable. It shows prepared box data and a separately encoded histogram payload/diagnostic using the existing categorical codec. The document has a logical histogram reference; it does not pretend the closed plot-data schema can contain that family. **No Office chart renderer is implemented.** Preview and write consume one immutable preparation. Option, input, header, role, workbook and destination edits retire result, plan and consent; cancellation/partial-write uncertainty retain existing protections. Current native/Office/browser execution is NOT_RUN; Mac UNOBSERVED.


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

# --- Descriptive stats (quartiles matching BESHStatNG: type = 2) ---
q1 <- quantile(x, probs = c(0.25, 0.5, 0.75), type = 2, names = FALSE)
q2 <- quantile(y, probs = c(0.25, 0.5, 0.75), type = 2, names = FALSE)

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
    To match its \(Q_1\), Median and \(Q_3\) in R, use `quantile(..., type = 2)` (as shown above).

---

## Notes

- **All-equal samples:** corrected exact tails and two-sided p are 1. The unchanged zero-tie-variance normal branch can return p=0; that legacy approximation output is not valid evidence of a difference. No normal-branch repair is included here.

- **Invalid / missing cells:** Windows ignores empty cells, text, Booleans and Excel error values during import. In Office, [Non-numeric input cells](../global-settings.md#non-numeric-input-cells-in-office) applies independently to each sample.
- **Exact results availability:** BESHStatNG computes exact p-values when the total sample size \(n \le 50\). Otherwise it reports the normal approximation.
- **Effect size (optional reporting):** a simple “common language” effect size is \(U_1/(n_1n_2)\), interpretable as the estimated probability that a random Group 1 observation exceeds a random Group 2 observation (with midrank handling for ties).

---

## See also

- [Unpaired (two sample) T tests](unpaired-two-sample-t-tests.md)
- [Box and Whiskers](box-and-whiskers.md)
- [Descriptive Statistics](descriptive-statistics.md)



## Automatic comparative histogram (04A.59, owner v6)

Every successful Windows Mann–Whitney GUI calculation automatically requests the existing **Comparative histogram vertical**, with **Freedman–Diaconis** binning. There is no histogram checkbox or new chart mode. The chart uses the **original admitted measurements**, not pooled ranks, U statistics or one bar per observation. Its computation and native creation use the same `CategoricalHistogramCore.Compute` and `CategoricalHistogramExcel.AddChart` entry points as **Histogram – Categorical** with Comparative histogram vertical and Freedman–Diaconis selected.

Both groups share bins calculated from their pooled measurements using the ordinary engine's existing PrettyBreaks behavior. Each group's frequencies become **within-group percentages**. Group 1 extends up, group 2 down; axis tick labels show absolute percentages. The horizontal axis is **Original measurements**, with common bin midpoints. The standard palette, gap, legend, chart size, overlap 100 and symmetric percentage scale are unchanged. Original sample names remain in the legend, with distinct `[sample 1]` / `[sample 2]` suffixes so duplicate, empty, numeric-looking or suffix-colliding names cannot merge groups. Box/report names are unchanged.

The admitted observations are copied once, in group-1 then group-2 order, before statistical work can sort input. There is no worksheet reread, rank snapshot, rank-specific category/label limit, rebinning algorithm or second MW computation. Shift, descriptive statistics, box plot, U, ties, exact/asymptotic p-values and admission retain their existing behavior.

### Worked raw-observation example

Use G1=[1,2,2,5] and G2=[2,4,6]. Download the same observations as [long CSV](../assets/data/mann-whitney59/long.csv) or [wide CSV](../assets/data/mann-whitney59/wide.csv). The following table is generated from the genuine existing FD histogram result; it is not a native screenshot or a rank-histogram illustration.

| Common bin midpoint | G1 count | G2 count | G1 percent | G2 percent |
|---:|---:|---:|---:|---:|
| 2.5 | 3 | 2 | 75 | 66.6666666667 |
| 7.5 | 1 | 1 | 25 | 33.3333333333 |


Select by-ID or by-column input. Bounded and whole columns retain the existing physical-row importer, independent sample counts, workbook/worksheet context, missing-value policy and combined 10,000-cell transport budget. The existing source/destination guard starts before acquisition and remains live through consent, output and drawing. There is no user Cancel button for this synchronous route; reentry, close/disposal and stale context are handled by existing checkpoints.

For the owner-selected v8 test variant, after overwrite approval and a current-destination check, the ordinary chart is created **before report writing or the optional box plot**, at the initial output-cell anchor. The same returned chart is moved after the report and box complete: its left edge follows the output column after AutoFit, and its top is the greater report/box bottom plus the existing 24-point gap. No chart is recreated, rebound or explicitly refreshed by this movement. Its original width/height are restored only if worksheet formatting actually changed them. Final layout remains report, optional box, histogram. Declined, failed or stale output does not request a chart. A binning or normal creation failure still allows valid tables and optional box output; the chart-only notice is delayed until report writing succeeds. Write/box failure or stale context removes only the provisional histogram, without claiming that tables succeeded or rolling back cells. A positioning failure after valid output removes that histogram and produces one chart-only notice. The restored FD engine is authority: in this baseline the constant and zero-IQR verification fixtures throw during bin preparation, so their chart is unavailable; v6 does not substitute a rule or repair binning. Other existing small-sample/PrettyBreaks behavior remains unchanged.

### Availability and owner retest

The previous pooled-rank chart and redraw/data-first/readback/COM-identity experiments are retired. A later historical F5 test of that abandoned implementation failed in the real MW form with 46 expected categories and empty retained arrays; earlier green managed receipts were not native acceptance. That investigation is stopped.

The owner reports that the v6 ordinary histogram also remained blank/deferred with **195 observations in each group (390 total)**. That case does not need the small-sample exact-calculation progress path. V8 tests only chart creation before report/box writes, then movement of the same chart; causation and native success remain unproven. No further native investigation or alternative is selected.

For v8, native Excel/COM/UIA/RefEdit is **NOT_RUN by Codex**, **MayRunNative=False**. Owner retest is pending. Rebuild/load the exact new Debug add-in normally; repeat the failing 195+195 case with all three optional outputs off and New Worksheet. Bars **and category labels** must be visible immediately when Compute completes, without Select Data or chart interaction. Then repeat a smaller failing input with box enabled and check placement/tables. Optionally use the dedicated Histogram – Categorical form (Comparative histogram vertical, Freedman–Diaconis) with identical observations as a control. No private workbook values are needed. Report success or continued failure; if it fails, stop and await the owner’s next decision.

## Chart meaning and access

The automatic chart remains the ordinary raw-data Freedman–Diaconis comparative vertical histogram with shared bins and within-group percentages, including unequal sample sizes. Its overlap is descriptive and is not the Mann–Whitney decision. The chart is created before the report and the same owned object is positioned afterwards. See [chart descriptions and host limits](../implementation-notes.md#chart-descriptions-and-host-limits).
