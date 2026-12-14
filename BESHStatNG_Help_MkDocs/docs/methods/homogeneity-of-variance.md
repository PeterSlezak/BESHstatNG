# Homogeneity of Variance

**Includes:** Fligner–Killeen, Levene (Brown–Forsythe/median), Squared Ranks, Bartlett, and optional Cochran C variance-outlier tables and point plot.
**Purpose:** Test whether multiple groups have similar variances — a key assumption for many parametric comparisons (t‑tests, ANOVA).

---

## Overview

The **Homogeneity of Variance** dialog tests whether the spread (variance) is comparable across **two or more groups**.

Why this matters:

- If group variances differ strongly, **standard t‑tests/ANOVA can misbehave** (p-values and confidence intervals may be off).
- Some procedures have variance‑robust alternatives (e.g., **Welch** variants), but it’s still useful to diagnose variance differences.

This dialog can compute the **four legacy variance-homogeneity tests**, plus the separately selected Cochran C variance-outlier procedure, in one run (you can tick any subset):

- **Fligner–Killeen** (rank-based, robust to non-normality)
- **Levene** (Brown–Forsythe / median version; robust)
- **Squared Ranks** (nonparametric)
- **Bartlett** (powerful under normality, sensitive to non-normality)

---

## Office development editor

Open **Homogeneity of Variance** from Assumptions. All four variance tests, full descriptive statistics, and the box supplement start selected. Cochran C starts cleared. Reset restores those choices. Choose any subset, including Cochran C alone or supplements alone. A fully cleared selection has no writable report.

Use independent columns, or align separate group ID and response ranges by worksheet row. Automatic headers retain numeric first-row observations. Numeric and text IDs that display as the same value still form distinct groups. Blanks are omitted within each group. Ignore and Warn admit the same numeric data. Warn identifies unexpected physical cells, and Error refuses the input. A numeric Excel date serial is an observation. Literal date text follows the unexpected-cell policy.

**Validate → Run → Inspect → Write** stages a report for the current worksheet or a named new worksheet. Inspect creates no sheet or chart. A protected or stale target requires a new inspection, and occupied output requires consent. The box and variance geometries are available for inspection when supported. Office writes the report tables and leaves the source cells unchanged.

### Worked examples

- [H1 balanced columns](../assets/data/variance-symmetry/variance-balanced-wide.csv). Use A1:C7 with headers. The unbiased variances for A, B and C are 5.6, 19.866666666666667 and 3.5.
- [H2 unequal groups](../assets/data/variance-symmetry/variance-unequal-long.csv). Use the two columns as aligned ID and response selections with headings. Group sizes are 5, 7 and 4. The four ordinary tests are applicable. Cochran C reports unavailable because replication differs.
- [Independent reference script](../assets/data/variance-symmetry/reproduce.py). It calculates these examples and the symmetry examples from the supplied data.

| Test | H1 statistic | H1 p | H2 statistic | H2 p |
|---|---:|---:|---:|---:|
| Fligner–Killeen | 1.634586143613 | .441625486449 | 3.996532124678 | .135570149744 |
| Median Levene | 1.409883720930 | .274738297902 | 2.150749847747 | .155986645486 |
| Squared Ranks | 7.297550306621 | .026022983431 | 4.396867364992 | .110976847279 |
| Bartlett | 3.848085519638 | .146015461847 | 3.016114899404 | .221339523775 |

These are omnibus comparisons across the groups. Windows and Office list the selected tests in the same order, in consecutive three-row blocks. The last row of each block carries the p-value. Squared Ranks uses squared midranks of deviations from group **means**. Levene in both editors uses group **medians**. Bartlett requires positive within-group variance and independent, normally distributed observations. If Office cannot evaluate a test, its statistic and p-value cells are blank and the report gives a warning for that test. Other selected tests and valid supplements remain usable.

Cochran C uses the inherited global alpha when selected, from \(10^{-6}\) through 0.5. It requires equal replication \(n\geq2\), 2–200 independent groups, at most 10,000 observations, and representable sample variances and tail probabilities. The upper tail is exact on disjoint exceedances at \(C\geq 0.5\) or for two groups on support. At lower values it is an upper bound. Critical calibration is qualified separately. The report flags maxima by the stored strict \(C>C_{\rm crit}\) comparison. It retains ties and the original group identities. For the existing [GEAR example](../assets/data/cochran60/gear-wide.csv), batch 6 is flagged at .05 with \(C=.2771266540642722\) and \(C_{\rm crit}=.2438829521600298\), and remains unflagged at .01. The variance plot separates the overall sample variance and the critical raw variance. Flags in the Tukey box supplement describe individual observations.

## Windows example dataset

Download the sample CSV used below:

- [003homogeneityofvariances.csv](../assets/data/003homogeneity_of_variances/003homogeneityofvariances.csv)

The file contains two columns:

- **Value** (numeric)
- **Group** (text labels)

In Excel, paste/import the CSV into a sheet and use **Group by ID**:

- **Group ID** → the *Group* column
- **Data** → the *Value* column

---

## Windows dialog screenshots

### Input tab (Group by ID)
![Homogeneity of variance – Input tab](../assets/images/003homogeneity_of_variances/003homogeneity_of_variances_input.png)

### Options tab (choose tests + optional outputs)
![Homogeneity of variance – Options tab](../assets/images/003homogeneity_of_variances/003homogeneity_of_variances_options.png)

### Example output (tests + descriptives + boxplot)
![Homogeneity of variance – Output](../assets/images/003homogeneity_of_variances/003homogeneity_of_variances_results.png)

---

## Dialog: inputs and options

### Input tab

You can define datasets in two ways:

#### A) Group by Column (rectangular range)
- Select a **rectangular range** where **each column is one group** (numeric).
- Include a **text heading** in the first selected row to name each group. A numeric first-row value is retained as an observation; the importer does not automatically discard one numeric row as a header.
- Each column is imported and cleaned independently (missing / non-numeric cells removed per column).

#### B) Group by ID (grouping column + data column)
Use this when your data are stored in “long format”:

| Value | Group |
|---:|---|
| 62 | Relaxation response and biofeedback |
| 74 | Relaxation response and biofeedback |
| … | … |

- **Group ID:** the range containing group labels (text or numbers).
- **Data:** the numeric values.
- The four variance tests compare the groups jointly.

Output location:

- **Output Range** (write results where you specify)
- **New Worksheet** (recommended)
- **New Workbook**

---

### Options tab

Optional outputs:

- **Full Descriptive Statistics** — adds a descriptive table per group (n, mean, median, SD, IQR, etc.).
  See: [Descriptive Statistics](descriptive-statistics.md)
- **Box and Whiskers Plot** — generates a Tukey boxplot to visualize spread and outliers by group.
  See: [Box and Whiskers](box-and-whiskers.md)

Tests (tick any subset):

- **Fligner–Killeen**
- **Levene’s Test** *(median-centered / Brown–Forsythe style in BESHStatNG)*
- **Squared Ranks**
- **Bartlett’s Test**

---

## What it does

All tests evaluate the same null hypothesis:

> **H₀:** all groups have the same variance  
> **H₁:** at least one group differs in variance

The output table reports, for each selected test:

- a **test statistic**
- a **p-value**

Interpretation:

- **Small p-value** (e.g. < 0.05) → evidence that variances differ across groups.
- **Large p-value** → no strong evidence of unequal variances (does not prove equality).

## Fligner–Killeen (robust, rank-based)

A nonparametric test based on ranks of absolute deviations; often recommended when data are not perfectly normal.

**Implementation in BESHStatNG:** `FlignerKilleenTEST(arDataColumn)` in `src/StatTests/Assumptions.vb`.

For each group \(j=1,\dots,k\), compute the group median \(m_j\) and absolute deviations

\[
d_{ij} = \lvert x_{ij} - m_j \rvert .
\]

Pool all deviations across groups (\(N=\sum_j n_j\)) and compute their **midranks** \(r_{ij}\) (ties get the average rank; see code path that subtracts \(0.5\) on ties). Convert ranks to **half-normal scores** using the standard normal quantile:

\[
z_{ij} = \Phi^{-1}\!\left(0.5 + \frac{r_{ij}}{2(N+1)}\right).
\]

which is exactly what the code does via `NormSInv(0.5 + Poradie/(2*(n+1)))`.

Let \(\bar z_j\) be the mean score within group \(j\), \(\bar z\) the overall mean of all \(z_{ij}\), and let \(V^2\) be the variance of all scores (computed in code as `variance(Ranks)`). The test statistic is

\[
X^2 = \frac{\sum_{j=1}^k n_j(\bar z - \bar z_j)^2}{V^2}.
\]

BESHStatNG reports \(X^2\) and computes the p-value as a right-tail chi-square probability with \(k-1\) degrees of freedom:

\[
p = 1 - F_{\chi^2(k-1)}(X^2).
\]

**R comparison:** this is the same structure used by R’s `fligner.test` (median-centered absolute deviations, pooled ranks, normal-score transform, \(\chi^2\) approximation).

### Levene (Brown–Forsythe / median version)

Levene’s idea is to test whether group means of absolute deviations differ. Using **median-centered deviations** (Brown–Forsythe) improves robustness to non-normality and outliers.

**Implementation in BESHStatNG:** `LeveneTEST(arDataColumn, bW50:=True)` in `src/StatTests/Assumptions.vb`, called from `ComputeVarianceHomogeneity` in `src/UI/UibyID.vb` as `LeveneTEST(data.X, True)`.

For each group \(j\), compute the group median \(m_j\) and form absolute deviations

\[
Z_{ij} = \lvert x_{ij} - m_j \rvert .
\]

Then perform a one-way ANOVA on \(Z_{ij}\) across groups. Let \(\bar Z_j\) be the mean of \(Z_{ij}\) within group \(j\), and \(\bar Z\) the grand mean across all observations. The Brown–Forsythe (Levene) statistic reported by the add-in is

\[
W = \frac{(N-k)\sum_{j=1}^k n_j(\bar Z_j-\bar Z)^2}{(k-1)\sum_{j=1}^k\sum_{i=1}^{n_j}(Z_{ij}-\bar Z_j)^2}.
\]

BESHStatNG reports \(W\) and computes the p-value as a right-tail F probability:

\[
p = 1 - F_{F(k-1,\;N-k)}(W),
\]

using the internal `F_RT` function (right-tail).

**R comparison:** this matches the Brown–Forsythe version commonly used in R (e.g., median-centered Levene implementations in popular R packages).

### Squared Ranks (nonparametric; chi-square approximation)

Another robust alternative that works on transformed deviations and ranks; useful when normality is questionable.

**Implementation in BESHStatNG:** `SquaredRanksTestVARIANCE(arDataColumn)` in `src/StatTests/Assumptions.vb`.

For each group \(j\), compute the group mean \(\bar x_j\) and absolute deviations

\[
d_{ij} = \lvert x_{ij} - \bar x_j \rvert .
\]

Pool all \(d_{ij}\) values and compute **midranks** \(r_{ij}\) across the pooled deviations (BESHStatNG uses `ComputeAvgRanks`, i.e., average ranks for ties). Define squared ranks

\[
u_{ij} = r_{ij}^2.
\]

For each group, compute the group sum \(S_j=\sum_i u_{ij}\). Let

\[
\bar u = \frac{1}{N}\sum_{j=1}^k\sum_{i=1}^{n_j} u_{ij}.
\]

and

\[
d = \frac{1}{N-1}\left(\sum u_{ij}^2 - N\bar u^2\right),
\]

where \(u_{ij}^2 = r_{ij}^4\) (this corresponds exactly to the `sum2 += Ranks^4` term in the code).

The test statistic reported by the add-in is

\[
X^2 = \frac{\sum_{j=1}^k \frac{S_j^2}{n_j} - N\bar u^2}{d},
\]

and the p-value is computed using a right-tail chi-square approximation with \(k-1\) degrees of freedom:

\[
p = 1 - F_{\chi^2(k-1)}(X^2).
\]

**R comparison:** this is a standard nonparametric “rank-based scale” approach; exact naming/packaging varies in R, but the underlying idea (ranks of absolute deviations) matches rank-based variance-homogeneity tests.

### Bartlett (powerful under normality)

Very sensitive when data are normal, but **can produce small p-values just because the data are non-normal**. Use Bartlett mainly when normality is plausible (or after checking normality per group).

**Implementation in BESHStatNG:** `BartlettTEST(arDataColumn)` in `src/StatTests/Assumptions.vb`.

Let group \(j\) have sample variance \(s_j^2\) and size \(n_j\), and let \(N=\sum_j n_j\). BESHStatNG computes the pooled variance

\[
s_p^2 = \frac{\sum_{j=1}^k (n_j-1)s_j^2}{N-k}.
\]

The (corrected) Bartlett statistic reported by the add-in is

\[
X^2 =
\frac{(N-k)\ln(s_p^2) - \sum_{j=1}^k (n_j-1)\ln(s_j^2)}
{1 + \frac{1}{3(k-1)}\left(\sum_{j=1}^k\frac{1}{n_j-1} - \frac{1}{N-k}\right)}.
\]

BESHStatNG computes the p-value as a right-tail chi-square probability with \(k-1\) degrees of freedom:

\[
p = 1 - F_{\chi^2(k-1)}(X^2).
\]

**R comparison:** this matches the standard corrected Bartlett test used by R’s `bartlett.test` (same pooled variance and correction factor).

---

## Steps in the add-in

1. Excel ribbon: **BESH Stat NG → Analyse → Assumptions → Homogeneity of Variance**
2. On **Input**:
   - Choose **Group by Column** *or* **Group by ID**
   - Select ranges (use the range picker buttons)
   - Choose output destination (**New Worksheet** recommended)
3. On **Options**:
   - Tick the variance tests you want
   - (Optional) enable **Full Descriptive Statistics** and/or **Box and Whiskers Plot**
4. Click **Compute**

---

## Output

The output typically contains:

1) **Homogeneity test results** (one block listing each selected test with statistic + p-value)

2) (Optional) **Full Descriptive Statistics** table by group

3) (Optional) **Box and Whiskers plot** comparing group spreads visually

---

## Notes and practical guidance

- **Two groups vs many groups:** these tests work for 2+ groups; with 2 groups, unequal variances often suggest using Welch’s t-test.
- **Sensitivity to non-normality:** Bartlett is the most sensitive to departures from normality; prefer Fligner–Killeen or Levene (median) if normality is doubtful.
- **Unequal variances are common:** especially when means differ strongly or data are skewed. Consider transformations or robust methods where appropriate.

---

## References

- Bartlett M.S. (1937) Properties of sufficiency and statistical tests. Proc. R. Soc. A 160, 268-282.
- Brown M.B., Forsythe A.B. (1974) Robust tests for the equality of variances. Journal of the American Statistical Association 69:364-7.
- Conover W.J., and Iman R.L. (1978) Some Exact Tables for the Squared Ranks Test. Comm. Statist. B-Simulation Comput., 7,491-513.
- Conover W.J., Johnson M.E., and Johnson M.M. (1981) A Comparative Study of Tests for Homogeneity of Variances, with Applications to the Outer Continental Shelf Bidding Data. Technometrics, 23(4):351-361.
- Fligner M.A. and Killeen T.J. (1976) Distribution Free Two-Sample Tests for Scale. Journal of the American Statistical Association, 71:210-213.
- Levene H. Robust Tests for Equality of Variances in I. Olkin, ed., Contributions to Probability and Statistics: Essays in Honor of Harold Hotelling, Palo Alto, Calif.: Stanford University Press, 1960, 278 – 92.

## See also
- [Normality Tests](normality-tests.md)
- [Unpaired Two Sample T Tests](unpaired-two-sample-t-tests.md)
- [One-way ANOVA](one-way-anova.md)
- [Descriptive Statistics](descriptive-statistics.md)
- [Box and Whiskers](box-and-whiskers.md)
- [Home](../index.md)


## Cochran C variance-outlier test (04A.60)

This distinct, single-step **classical equal-replication upper-tail C** procedure tests the largest unbiased sample variance among independent normally distributed groups under the common-variance null. It is not Cochran Q (binary proportions), Cochran–Armitage, Hartley F-max, Bartlett/Levene, residual testing, an unequal-n G test or iterative deletion. There is no omnibus-F prerequisite or normality gate; normality is an assumption and nonnormal data can invalidate calibration. No observations are deleted. Non-rejection does not establish equal variances.

For k groups with the same n≥2, s²_i=SSE_i/(n−1), S=Σs²_i and C=max(s²_i)/S. Every exact maximum tie retains its identity. With a=(n−1)/2, b=(k−1)a:

```
p_bound = min(1, k * BetaSF(C; a,b))
Ccrit = BetaUpperQuantile(alpha/k; a,b)
F = (k-1)*C/(1-C), df1=n-1, df2=(k-1)*(n-1)
reject iff C > Ccrit (strict, unrounded; equality does not reject)
```

This is the conventional F-based Bonferroni/union-tail calibration described by [NIST](https://www.itl.nist.gov/div898/software/dataplot/refman1/auxillar/cochvari.htm). For C≥0.5 (and k=2 on its support), exceedances are disjoint and the reported tail is exact. Below 0.5 it is a **conservative upper bound**, not a general exact Dirichlet-maximum probability. Critical calibration is labelled separately: exact when Ccrit≥0.5 or k=2, conservative otherwise. The p column is explicitly an upper bound. Common variance is the null, not a claim the observed variances already agree. The NIST unequal-size G/lower/two-sided/sequential extensions are outside this implementation.

### NIST GEAR.DAT worked reference

Public [NIST GEAR.DAT](https://www.itl.nist.gov/div898/handbook/datasets/GEAR.DAT), ten ordered batches of ten diameter readings: [wide CSV](../assets/data/cochran60/gear-wide.csv), [long CSV](../assets/data/cochran60/gear-long.csv), [checked reference table](../assets/data/cochran60/gear-reference.tsv). Values are original diameter units, not multiplied integers.

| Batch | Unbiased sample variance |
|---|---:|
|1|0.00001888888888888889|
|2|0.00002721111111111111|
|3|0.00001582222222222222|
|4|0.00001484444444444444|
|5|0.00005743333333333333|
|6|0.00009773333333333333|
|7|0.00006205555555555556|
|8|0.00001315555555555556|
|9|0.00001712222222222222|
|10|0.0000284|

S=0.00035266666666666667; within-group SSE=0.003174; pooled within-group MSE=0.00003526666666666667. The full-sample variance of all 100 observations, divisor 99, is **0.00003942464646464646** and includes between-batch variation. These four quantities differ. NIST's printed “Sum of Variance” near 0.00317 is SSE, not S.

C=0.2771266540642722; upper-tail p bound=0.012103905445215026 (**conservative**, C<0.5). At alpha .05, Ccrit=0.24388295216002978 and critical variance Ccrit*S=0.00008600938779510383: reject, flag batch 6. At alpha .01, Ccrit=0.2813869215735419 and critical variance=0.00009923578767493577: do not reject; batch 6 remains the observed maximum, not flagged. Both critical calibrations are conservative. The worksheet picture headed Cochran Q is not this fixture or method.

### Reproduction, limits and diagnostics

Base R 4.5.1: `g <- read.csv("gear-wide.csv"); v <- sapply(g,var); C <- max(v)/sum(v); a <- (nrow(g)-1)/2; b <- (ncol(g)-1)*a; p <- min(1,ncol(g)*pbeta(C,a,b,lower.tail=FALSE)); critical <- qbeta(.05/ncol(g),a,b,lower.tail=FALSE)`. Use alpha .01 likewise. `var(unlist(g))` is the full-sample line. Cross-check with upper-tail `pf/qf` and the F transform above; upper-tail qbeta takes alpha/k, not 1−alpha/k. Python standard-library `Fraction` from the CSV decimal strings independently recovers means, sample variances, S and C exactly; optional SciPy is not required or installed on the verification host.

Analytic check: n=3, variances [1,4,9] yield C=9/14, p=75/196, Ccrit(.05)=1−sqrt(.05/3). For n=3 below .5, the exact uniform-Dirichlet maximum tail follows inclusion–exclusion Σ(-1)^(j+1) choose(k,j)(1−jC)^(k−1) over jC<1; it can be smaller than the reported union bound. Variances [1,1,100] reject at .05/.01. k=2 reduces to the exact two-sided F maximum-ratio test.

Supported engineering domain: 2–200 groups, equal n≥2, total admitted observations≤10,000, alpha 1e−6 through .5, subject to explicit finite numerical resolution. Unequal n, empty/singleton/nonfinite data, all-zero variance or unrepresentable positive variances/tails are unavailable. Some zero variances are allowed. Exactly one positive variance gives C=1, p=0; a positive complement that merely rounds C to 1 is evaluated from the scaled complementary sum, never fabricated zero. Underflowing positive tails remain unavailable (including the frozen k=2,n=5000 variance-ratio design); rounded-zero reference output does not certify accuracy. Shared beta/F solvers are unchanged. Cancellation propagates. A shifted/scaled local variance calculation avoids overflow without changing legacy arithmetic. A stored p/critical decision disagreement is disclosed as an unresolved numerical boundary, never adjusted with an epsilon or display rounding. Inference can remain available when raw-unit chart totals/reference/axes cannot be represented.


## Cochran C selection and variance point plot (04A.61)

In **Homogeneity of Variance**, the Designer checkbox **Cochran C / variance outlier** is **off by default**. It can be selected independently of the four legacy tests. Select equal-replication independent groups in wide/by-column or long/by-ID layout, optionally enable Cochran C, then Compute. The effective alpha is the existing global/default alpha and is reported numerically. In **independent one-way ANOVA**, the same option uses that analysis's captured alpha and admitted snapshot; it is independent of Dunnett's control and Hsu MCB direction. It is unavailable for repeated measures, Kruskal–Wallis and other methods. There is no separate plot checkbox, Ribbon route or UDF/export. Unequal n or undefined C produces an explicit Cochran diagnostic without erasing other valid homogeneity/ANOVA/MCP/descriptive output.

One typed result supplies the separate summary/group tables and the automatic **standard Excel variance point plot** after successful output/overwrite approval. Groups retain admitted order and identity, including duplicate/blank labels. Points are unbiased sample variances in **original squared units**, without connecting lines or bars. Ordinary circles show sample variances; a square and “max” label identify an observed maximum; a diamond and “FLAG” identify a maximum flagged by the stored strict Cochran decision. Every exact maximum tie is retained. A point exceeding the descriptive line alone is not flagged.

- **Overall sample variance (N−1; descriptive)** is a solid/subdued horizontal line. It uses all admitted raw observations concatenated, including between-group variation. This is the [NIST variance-plot](https://www.itl.nist.gov/div898/software/dataplot/refman1/ch2/variance.pdf) reference, not pooled within MSE or average group variance.
- **Cochran C critical variance (alpha=…; calibration)** is a distinct dashed line at **Ccrit × sum of unbiased group variances**. It is an additional inferential overlay to the NIST figure. It is not dimensionless Ccrit or Ccrit×within SSE. At equality the strict test does not reject. Coincident lines retain their exact position and separate legend roles; no jitter.

For GEAR.DAT the .05 plot flags batch 6, with solid line 0.00003942464646464646 and dashed line 0.00008600938779510383. At .01 the dashed line is 0.00009923578767493577, above the maximum point; no group is flagged. A group-location shift changes the descriptive line while leaving variances, C and the inferential line unchanged.

![Portable GEAR.DAT .05 illustration, not a native Excel screenshot](../assets/images/cochran-gear-05.svg)

![Portable GEAR.DAT .01 illustration, not a native Excel screenshot](../assets/images/cochran-gear-01.svg)

The axis includes zero, every point and both required lines. Charts support 2–200 groups, identity labels at most 240 UTF-16 units (valid Unicode, no control characters) and measured dimensions at most 6000×6000 points; labels wrap without splitting surrogate pairs or dropping identity text. An unrepresentable raw variance sum is explicitly diagnosed and retained as `VarianceScale × ScaledVarianceSum`; scaled arithmetic preserves representable pooled/critical variances. Unrepresentable required points, overall/critical reference values or axes produce **chart-only unavailability**, keeping valid inference and tables. All-zero variance has no Cochran inference or chart. The existing 10,000-cell transport budget, selected-column occupancy bound, header/missing-row policies and worksheet/workbook context remain in force for full and bounded columns; no million-row payload or arbitrary cutoff.

The chart is placed after actual output/preceding plot extents with a 24-point gap, using the destination worksheet/output origin. It is automatic only for enabled, available Cochran C and approved successful writes. Decline, cancellation, failed writes or unavailable scenes create no Cochran chart. A drawing fault deletes only that new incomplete chart, retaining numeric tables and user charts. Standard Excel chart resizing is used. Portable Core/Common and Windows GUI/report/managed-renderer implementations are present; **native Excel/COM/UIA/RefEdit, browser/WASM, Mac/Online and Release are NOT_RUN**. Existing screenshots predate these controls. Portable SVGs above are actual neutral-spec illustrations, not native screenshots. Independent [R reproduction](../assets/data/cochran60/reproduce.R) and [Python exact-arithmetic reproduction](../assets/data/cochran60/reproduce.py) operate on the downloadable wide CSV.


Cochran maximum identities are compared from exact sufficient statistics of the admitted binary64 observations, so row permutations and mathematically exact ties retain every maximum without a display tolerance. Distinct variances that round to the same stored maximum produce an explicit unavailable diagnostic. ANOVA and standalone reports each prepare Cochran once and reuse it for tables and points. The selected standalone chart route guards source before acquisition and keeps the destination valid through consent/write/draw. It has no user Cancel button; synchronous calls cannot be interrupted, while close/disposal/stale state is checked at boundaries. ANOVA retains its existing cancellation lifecycle.

## Chart meaning and access

The Cochran C chart plots unbiased group variances in squared measurement units. The overall sample variance (N−1, descriptive) and alpha-dependent critical raw variance are separate named lines. A square/max identifies an observed maximum; a diamond/FLAG identifies a stored statistical flag, including exact tied maxima. The portable SVG uses the same redundant labels and glyphs. Unavailable inference or an unrepresentable chart leaves valid report components available. See [chart descriptions and host limits](../implementation-notes.md#chart-descriptions-and-host-limits).
