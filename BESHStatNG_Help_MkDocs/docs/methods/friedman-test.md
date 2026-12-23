# Friedman Test

In Windows, the Output preview includes the retained report and checks space for requested drawings before creating a destination. The critical-difference diagram, mean-rank plot and box plot use the results from the admitted cohort. When a drawing cannot fit safely, the preview identifies the affected drawing group. See [Global Settings](../global-settings.md#cell-limits).

The Friedman test compares treatment ranks within complete subjects or blocks. The review candidate includes the Windows calculation and an Office workflow with separate steps to validate the input, run the analysis, inspect the result and consent to writing. See the [blocked-subject input contract](../implementation-notes.md#blockedsubject-preparation-boundary). Live Excel-DNA, Office or Excel Online in Edge, and browser WASM are NOT_RUN for this review. Mac is UNOBSERVED. The screenshots show earlier Windows output.

**Includes:** Friedman test (T1 chi-square, T2 Iman–Davenport F), Mean Rank and Sum Rank table, Conover and Dunn comparisons, separate classical Nemenyi critical difference and all-pairs table, optional CD diagram and mean-rank plot, Descriptive stats (optional), Box and Whiskers plot (optional).
**Purpose:** Nonparametric repeated-measures alternative to one-way repeated-measures ANOVA.

## Overview
The Friedman test compares **three or more related groups** (repeated measures / matched blocks) by converting the values
within each block (row) into ranks and testing whether the group rank sums differ more than expected under the null hypothesis
of equal distributions.

Typical use cases:
- Comparing 3+ treatments measured on the **same subjects**
- Multiple conditions measured on the **same experimental units**
- Repeated ratings of the same items

If some blocks have missing values, consider **Skillings–Mack** instead (it is designed for incomplete block designs).

## Example dataset
The screenshots use columns **A–D** from:

[`023skillingsmack.csv`](../assets/data/023skillingsmack/023skillingsmack.csv)

The dataset contains some missing values; the Friedman test uses **complete blocks only**, so only rows with all four values are analyzed.

## Screenshots

These native screenshots predate Sum Rank, Nemenyi and the two 04A.52 plot
options. The portable schematics below show the new geometry; they are not
native Excel screenshots.

### Input
![](../assets/images/021friedman/021friedman_input.png)

### Options
![](../assets/images/021friedman/021friedman_options.png)

### Output
![](../assets/images/021friedman/021friedman_results1.png)

### Post-hoc comparisons
![](../assets/images/021friedman/021friedman_results2.png)

### Descriptive statistics and plot (optional)
![](../assets/images/021friedman/021friedman_results3.png)

## When to use it
Use the Friedman test when:

- You have **k ≥ 3** related groups (columns), measured on the same blocks/subjects (rows).
- The pairing is by **row** (row *i* across all columns is one block).
- You want to test whether the distributions across groups are identical (often interpreted as equal medians for similarly shaped distributions).

Main requirements:

- Blocks (subjects) are independent of each other.
- Data are at least ordinal (rankable).
- Missing values: the Friedman test assumes a **complete block design**.

## Inputs in Excel
- **Data:** Select a rectangular range containing all related groups (each column is a group; each row is a block).

### Missing values
Rows with missing / non-numeric values in **any** group are excluded.  
The output reports the remaining **Number of blocks**.

Both **Mean Rank** and **Sum Rank** use these same admitted complete blocks, in
the selected treatment order. Do not use the original worksheet row count as the
denominator. Invalid native errors or nonfinite numbers can fail validation;
they are not an instruction to impute or retain a partial block.

### Worked complete-block example

Download the [shared CSV](../assets/data/blocked-measures/worked-blocks.csv), [Python/SciPy script](../assets/data/blocked-measures/reproduce.py), and [base R script](../assets/data/blocked-measures/reproduce.R) to one folder. Run the scripts with Python or Rscript. The scripts use alpha .05 for the Nemenyi critical difference and explicitly match the Conover, Dunn and Nemenyi methods.

On the **visits** example, select **Baseline**, **Week 4** and **Week 8** in that order. In the unchanged CSV these are C1:E9. Leave the scenario and subject ID columns outside the measurement selection. The admitted blocks are S01, S02, S04, S05, S07 and S08 in physical rows 2, 3, 5, 6, 8 and 9. These are the same six subjects as in the [repeated-measures ANOVA example](one-way-repeated-measures-anova.md#worked-complete-subject-example).

| Independent reference | Value |
|---|---:|
| Sum ranks, in selected visit order | 8.5, 12.5, 15 |
| Mean ranks, in selected visit order | 1.416667, 2.083333, 2.5 |
| Tie correction | .9583333 |
| T1 chi-square, df and upper-tail p | 3.739130, 2, .1541907 |
| T2 F, df and upper-tail p | 2.263158, (2, 10), .1546047 |
| Baseline − Week 8 Conover p | .06115743 |
| Baseline − Week 8 Dunn Bonferroni-adjusted p | .18180591 |
| Baseline − Week 8 Nemenyi adjusted p | .14553487 |
| Nemenyi critical difference at alpha .05 | 1.353136 |

The **friedman-f** example has three tie-containing blocks with rank sums 4.5, 6 and 7.5. Its T1 is 3 with p=.22313016. The Iman–Davenport calculation gives T2=2 and p=.25 with df (2, 4), matching the reviewed Debug calculation and worksheet functions. Earlier code gave a huge finite placeholder because T1 equaled the block count. The **concordant** example reaches the informative maximum. The reviewed Windows report displays **Limit: +Infinity** with a limiting F p-value of zero. In **all-tied**, the ranks remain defined and neither omnibus probability is defined. The scripts print these cases separately.

| Additional scenario | T1 | Chi-square p | Baseline − Week 8 Dunn adjusted p |
|---|---:|---:|---:|
| **friedman-tail**, 40 concordant blocks | 80 | 4.24835425529159×10⁻¹⁸ | 1.12322921526086×10⁻¹⁸ |
| **friedman-tail-swap**, one adjacent swap | 78.05 | 1.12630975022675×10⁻¹⁷ | 3.07171659448624×10⁻¹⁸ |

The first scenario has the informative F limit and p=0 for the F approximation. In the swapped scenario, F≈1561 and its probability is positive. **One-after-deletion** retains S02 and its rank summaries. One complete block cannot support omnibus or pairwise inference.

## Steps in the add-in
1. Open **Friedman Test**.
2. Select the **Data** range (all groups/columns).
3. Keep or clear **Full Descriptive Statistics** and **Box and Whiskers Plot**, both initially selected. Select **Critical-difference diagram** or **Mean-rank plot** if needed, both initially clear. Conover, Dunn and the separate Nemenyi report are part of the Windows report. The dialog uses the global alpha setting.
4. Choose an output location (new worksheet / workbook / range).
5. Click **Compute**.

The Windows dialog initially selects a new worksheet. The worksheet functions [BESH.NP.FRIEDMAN_P and BESH.NP.FRIEDMAN_STAT](../udf/nonparametric.md#beshnpfriedman_p) use positional worksheet data and require at least two complete blocks and two treatments.

In Office, select the worksheet rectangle and its header setting. Click **Run analysis** to validate the input and review the complete-block count and results. Choose a destination and click **Write results** to inspect the proposed output. If table cells are occupied, review the cells and confirm the replacement. Conover and Dunn are included when inference is available. The **Nemenyi** report, **Critical-difference diagram** and **Mean-rank plot** are separate choices and start clear. Descriptive statistics and boxes start selected. Changing only the destination keeps the current results. Changes to data, method, options or alpha require a new run.

## What it does (math and implementation details)

Let there be \(n\) blocks (rows) and \(k\) groups (columns). Let \(x_{ij}\) be the value for block \(i\) in group \(j\).

### Step 1: rank within each block
Within each block \(i\), rank the \(k\) values \(x_{i1},\dots,x_{ik}\) from smallest to largest.
Ties within a block receive the average rank.

Let \(r_{ij}\) be the rank of \(x_{ij}\) within block \(i\).

### Step 2: rank sums and mean ranks
For each group \(j\), compute the rank sum:

\[
R_j=\sum_{i=1}^{n} r_{ij}
\]

The output also shows the mean rank:

\[
\bar r_j = \frac{R_j}{n}
\]

The treatment table reports **Group | Mean Rank | Sum Rank**. Sum Rank is
\(R_j\), the sum of within-block average ranks, with full numeric precision.
It can be fractional when values tie. Thus \(R_j=n\bar r_j\) on unrounded
values, and \(\sum_j R_j=nk(k+1)/2\). Adding this column does not change the
existing mean ranks, tie correction, T1/T2, degrees of freedom, p-values,
Conover/Dunn comparisons or alpha behavior.

### Worked example: ties and an excluded block

Download [friedman-sum-ranks.csv](../assets/data/021friedman/friedman-sum-ranks.csv).
Import it and select the three treatment columns **A–C**, including their headers.
Each row is one block. Ranks are ascending: the smallest value receives rank 1; tied values share the
average of their occupied ranks.

| Block | A | B | C | Within-block ranks (A, B, C) |
|---|---:|---:|---:|---|
| 1 | 1 | 2 | 3 | 1, 2, 3 |
| 2 | 4 | 4 | 1 | 2.5, 2.5, 1 |
| 3 | 9 | 2 | 2 | 3, 1.5, 1.5 |
| 4 | 5 | 5 | 5 | 2, 2, 2 |

The output reports **Number of blocks = 4** and:

| Group | Mean Rank | Sum Rank |
|---|---:|---:|
| A | 2.125 | 8.5 |
| B | 2 | 8 |
| C | 1.875 | 7.5 |

The sum ranks total **24**, equal to \(4\times3\times4/2\). An all-tied
block contributes rank 2 to each treatment; it does not disappear.

In [friedman-sum-ranks-missing.csv](../assets/data/021friedman/friedman-sum-ranks-missing.csv),
block 2 has a blank B cell. The entire block is excluded. **Number of blocks = 3**;
the sums are **6, 5.5, 6.5**, and the means are **2, 1.8333333333333333,
2.1666666666666665**. The totals sum to **18**. A displayed rounded mean
multiplied by 3 may not reproduce the stored sum exactly; use the numeric cells.

If every treatment is identical in every block, the within-block ranks and their sums remain defined and omnibus inference is unavailable. Friedman inference requires at least two complete blocks. With one complete block, reports can retain the descriptive values and ranks while marking the inferential results unavailable. The worksheet functions keep their insufficient-data error convention.

### Test statistic T1 (chi-square approximation)
With average ranks for ties, compute the Friedman chi-square statistic using the tie correction \(C\):

\[
Q = \frac{\dfrac{12}{n\,k\,(k+1)}\sum_{j=1}^{k}R_j^2 - 3n(k+1)}{C},
\qquad C=1-\frac{\sum_{\text{blocks}}\sum_{\text{ties}}(t^3-t)}{n(k^3-k)} .
\]

Here \(t\) is the size of each tie group. Blocks where all treatments tie still contribute ranks and the tie correction. If all blocks tie, \(C=0\) and omnibus inference is unavailable. Under \(H_0\) (no differences between groups), \(Q\) is approximately \(\chi^2\) with \(k-1\) degrees of freedom.

This is reported as **Test statistics T1 (Chi-square)**. The p-value is the upper-tail probability, even in earlier output with a two-sided label.

### Test statistic T2 (Iman–Davenport F approximation)
BESHStatNG also reports the Iman–Davenport correction:

\[
F = \frac{(n-1)\,Q}{n(k-1)-Q}
\]

with upper-tail p from \(F_{k-1,\,(k-1)(n-1)}\). A positive denominator gives a finite F. The informative maximum \(Q=n(k-1)\) has a mathematical limit. Complete blocks without rank discrimination cannot support this approximation.

This is reported as **Test statistics T2 (F)** and its p-value.

T1 and T2 are distinct approximations. If subtracting the chi-square CDF loses a representable positive T1 probability, the Friedman calculation recovers it from the regularized upper gamma at \(((k-1)/2,Q/2)\). The ordinary positive results retain their existing calculation.

## Post-hoc multiple comparisons

When the omnibus Friedman test is significant, it is common to examine which pairs of groups differ.

Conover and Dunn report signed rank-sum differences in the selected treatment order. The classical Nemenyi report uses mean ranks and is separate from those comparisons.

### Dunn’s multiple comparison test (Z)
For each pair of groups \(a,b\), using rank sums \(R_a, R_b\):

\[
Z_{ab}=\frac{|R_a-R_b|}{\sqrt{\frac{n\,k\,(k+1)}{6}}}
\]

Two-sided p-values are computed from the standard normal distribution and then **Bonferroni-corrected**
for the number of pairwise comparisons \(m=\frac{k(k-1)}{2}\):

\[
p_{\text{adj}} = \min(1,\, m \cdot p)
\]

The report uses the fixed reference variance shown above for Dunn, including for blocks with ties. When subtraction loses a representable positive two-sided tail, the calculation evaluates \(2\Phi(-|Z_{ab}|)\) and applies the same Bonferroni factor and unit cap. Cochran Q keeps its previous calculation.

### Conover’s multiple comparison test (T)
Conover’s procedure uses the observed residual variation of the within-block ranks. For mean rank \(\bar r_{\cdot j}=R_j/n\), let \(SS_R\) be:

\[
SS_R=\sum_{i,j}(r_{ij}-\bar r_{\cdot j})^2 .
\]

and the test statistic:

\[
T_{ab}=\frac{|R_a-R_b|}{\sqrt{2n\,SS_R/((n-1)(k-1))}} .
\]

Two-sided p-values are computed using a t distribution with:

\[
df=(n-1)(k-1)
\]

**Note:** in BESHStatNG’s output, Conover p-values are shown **unadjusted** (pairwise). If you need multiplicity control,
apply a correction (Bonferroni/Holm/FDR) to the p-values.

### Classical Friedman–Nemenyi all-pairs inference

The **04A.51 development source (unreleased)** adds a separate summary and
pairwise table after Conover/Dunn, using the global alpha setting without a new
dialog option. It compares every unordered pair, retaining original treatment
order. Ordinals distinguish treatments with identical labels.

This asymptotic procedure assumes independent matched blocks, complete
unreplicated observations for all treatments, and ordinal/numeric responses.
It requires **at least 2 admitted complete blocks and 3 treatments**. An undersized input can retain descriptive values and rank summaries and has an unavailable Nemenyi diagnostic when the report is requested. Missing blocks are excluded as a whole before ranking. Invalid and nonfinite input follow the same capture validation as the omnibus test.

Let \(b\) be admitted blocks, \(k\) treatments, \(S_i\) the unrounded Sum Rank
and \(R_i=S_i/b\) the mean rank. The full studentized range \(Q(k,\infty)\)
is the range of \(k\) independent standard normals. The convention is:

\[
s=\sqrt{\frac{k(k+1)}{12b}},\qquad
SE_{difference}=\sqrt{2}s,\qquad
q_{critical}=Q^{-1}(1-\alpha;k,\infty),\qquad CD=q_{critical}s.
\]

For each \(i<j\), report the signed **mean-rank** contrast
\(D_{ij}=(S_i-S_j)/b\), \(q_{ij}=|D_{ij}|/s\), and the single-step all-pairs
adjusted p-value \(P(Q\ge q_{ij})\). No additional Bonferroni/Holm adjustment is
applied. Equivalently, the Demšar convention multiplies
\(q_{critical}/\sqrt2\) by \(SE_{difference}\); the factor is used once.
See [Demšar (2006)](https://www.jmlr.org/papers/v7/demsar06a.html),
[PMCMRplus's blocked Nemenyi convention](https://github.com/cran/PMCMRplus/blob/master/R/frdAllPairsNemenyiTest.R)
and [scikit-posthocs](https://scikit-posthocs.readthedocs.io/en/stable/generated/scikit_posthocs.posthoc_nemenyi_friedman.html).

The decision is strictly **\(|D_{ij}|>CD\)** on full stored values. Equality
is not rejected. Report rounding never determines significance. The CD decision
is authoritative; a p/CD classification differing within the range solver's
reported inverse precision is flagged, without adding a decision epsilon.
A disagreement outside that numerical bracket makes Nemenyi unavailable.

Average ranks handle ties, but the variance above remains the **classical
untied-null variance**, without another tie correction or rescaling by the
Friedman omnibus tie factor. Ties can make the approximation conservative/inexact.
Small block counts do not give exact or permutation inference. All-tied finite
blocks have equal ranks, zero differences, conventional p=1 and a defined CD;
the report flags **no within-block discrimination** and the unavailable legacy
chi-square omnibus. Equal aggregate ranks with variation within blocks are
valid zero contrasts and do not imply that diagnostic.

Nemenyi is typically interpreted after a significant omnibus Friedman test.
The separate table is calculated without requiring either legacy omnibus
approximation to reject. **A non-rejected pair is not evidence of equivalence.**
This is blocked Nemenyi inference, distinct from Conover/Dunn and their legacy
rank-sum-difference columns; the Nemenyi difference column uses mean-rank units.

#### Four-treatment worked example

Download [friedman-nemenyi-four.csv](../assets/data/021friedman/friedman-nemenyi-four.csv).
Select its four columns A–D with headers. Its 12 complete rows have ranks
\([1,2,3,4]\); sums are \([12,24,36,48]\) and means \([1,2,3,4]\).
Here \(s=0.37267799624996495\).

| Alpha | Full-range critical q | CD (mean-rank units) |
|---:|---:|---:|
| 0.05 | 3.633159574902633 | 1.3539986304310878 |
| 0.01 | 4.4028008614487195 | 1.6408270029323284 |

The independently integrated reference gives the following values; the actual
stored solver values can differ in their last digits within validated precision.
The all-pairs p-value does not change when alpha changes.

| Pair | Signed mean-rank difference | Full-range q | Adjusted p | Reject at 0.05 | Reject at 0.01 |
|---|---:|---:|---:|---|---|
| A–B | -1 | 2.6832815729997477 | 0.22910353693815685 | No | No |
| A–C | -2 | 5.366563145999495 | 0.0008510440561939051 | Yes | Yes |
| A–D | -3 | 8.049844718999243 | 7.517926919163645e-8 | Yes | Yes |
| B–C | -1 | 2.6832815729997477 | 0.22910353693815685 | No | No |
| B–D | -2 | 5.366563145999495 | 0.0008510440561939051 | Yes | Yes |
| C–D | -1 | 2.6832815729997477 | 0.22910353693815685 | No | No |

The [mixed-tie variant](../assets/data/021friedman/friedman-nemenyi-mixed.csv)
alternates \([1,1,3,4]\) and \([1,2,2,4]\) six times. Mean ranks are
\([1.25,2,2.75,4]\). The same classical CD applies: A–C has difference -1.5,
q=4.024922359499621 and adjusted p=0.022956481312534898, so it rejects at
0.05 and does not reject at 0.01. Download the
[full reference results](../assets/data/021friedman/friedman-nemenyi-reference.csv)
for both examples and the earlier three-treatment tied/missing examples. The
missing variant admits only blocks 1,3,4; Nemenyi uses b=3 and sums [6,5.5,6.5].

Reproduce the four-treatment example with installed base R, without packages:

```r
X <- as.matrix(read.csv("friedman-nemenyi-four.csv"))
r <- t(apply(X, 1, rank, ties.method="average"))
b <- nrow(r); k <- ncol(r); S <- colSums(r)
s <- sqrt(k*(k+1)/(12*b))
for (alpha in c(.05,.01)) {
  qc <- qtukey(1-alpha,k,Inf); CD <- qc*s
  print(c(alpha=alpha,qcritical=qc,CD=CD))
  for (i in 1:(k-1)) for (j in (i+1):k) {
    D <- (S[i]-S[j])/b; q <- abs(D)/s
    print(c(i=i,j=j,D=D,q=q,p=ptukey(q,k,Inf,lower.tail=FALSE),reject=abs(D)>CD))
  }
}
```

The supported bounded implementation has 3–200 treatments, b≥2, finite
0<alpha<1, and bounded per-call quadrature work. An unresolved quantile/tail or
a positive tail below normal Double representation produces a diagnostic
summary with no Nemenyi pairs or fabricated zero CD/p-value. The independent
checks cover k=3 through 200, b=2 through 120, ordinary/tiny tails and endpoint
alphas. Base R `qtukey`/`ptukey` can lose accuracy at extreme probabilities;
direct normal-range integrals were used to adjudicate those cases. This is
bounded software evidence, not a claim of exact inference or release validation.

## Output (what BESHStatNG writes)

### Friedman test table
- **Number of blocks** (\(n\))
- **Number of groups** (\(k\))
- **T1 (Chi-square)** and p-value
- **T2 (F)** and p-value
- **Mean Rank** per group
- **Sum Rank** immediately after Mean Rank, across the reported Number of blocks

### Post-hoc tables
- **Conover multiple comparisons:** difference in rank sums (shown as “Mean ran” in the sheet), \(T\), and two-sided p-value
- **Dunn’s multiple comparisons:** difference in rank sums, \(Z\), and two-sided p-value (Bonferroni adjusted)
- **Nemenyi summary:** method/convention, admitted counts, alpha, full-range critical q, CD, status and diagnostics.
- **Nemenyi all-pairs table:** ordinal-qualified treatments, signed/absolute mean-rank difference, full-range q, single-step adjusted p-value and strict CD decision. An unavailable result has a summary only.

### Descriptive statistics and plot (optional)
If enabled, the add-in outputs descriptive statistics per group and a box-and-whiskers plot.

### Critical-difference diagram and mean-rank plot (04A.52)

The post-acceptance **04A.52 visual follow-up** replaces the original appearance
with a publication-style figure: white background, left-aligned treatment labels,
filled dark points, lighter gridlines, clearer type sizes and a prominent
**Critical Difference** reference. It adds no theme selector or scientific method.
The SVG illustrations below are regenerated portable schematics, not native
Excel screenshots. Native rendering/navigation remain **NOT_RUN**.

The Friedman **Options** tab has two independent, initially unchecked controls, **Critical-difference diagram** and **Mean-rank plot**. Either or both can be selected independently of descriptive statistics and box plot. The Windows report includes the Nemenyi tables regardless of these display choices. Office has a separate Nemenyi report choice. Office writes optional plots as worksheet images and stacks them in one lane. Choose **Auto**, **Right** or **Below** under **Chart placement**.

Both plots use the same stored Nemenyi result as the tables, including alpha,
admitted blocks, unrounded mean ranks, CD and strict pair decisions. The numeric
rank axis ascends from 1 to k: smaller ranks mean smaller responses, not a
universal preference. Treatments are sorted by mean rank, then sum rank and
stable ordinal for ties. Labels include `Label [ordinal]`; duplicate/blank
labels remain distinct. Separate label rows retain exact equal or
near-equal coordinates without jitter.

The **CD ruler** spans the actual CD in mean-rank units, using the same
scale as the rank axis. When CD exceeds k−1 the plotting domain extends for the
ruler; rank ticks remain only 1..k. The ruler is a comparison guide, **not a
confidence interval**. Alpha and CD appear as numbers. The nominal familywise
level is 1−alpha for the classical asymptotic procedure, not exact confidence
coverage. The printed alpha/CD values are rounded for readability; placement
uses the full stored values. No per-treatment CI or rank SE is implied.

Each horizontal group bar is a **maximal set whose every pair is not rejected** by
the stored Nemenyi decision at alpha. Groups can overlap; non-rejection is not
transitive, an equivalence claim or a partition. Membership ordinals are shown
beside each bar in separate lanes. A coincident-rank group has a diamond at its
true zero-length span. An isolated treatment has a marker but no group bar.
Strict equality with CD is not rejected; neither rounded p-values nor plotted
distances reclassify the stored table decisions.

The separate mean-rank plot is a horizontal dot plot with one labelled row per
treatment and the same CD ruler, method and alpha annotation. Each row now has
a **visual CD span**, from `mean rank - CD/2` to `mean rank + CD/2`. Its total
width is CD, calibrated on the same numeric axis. It is a reference guide,
**not a confidence interval**, standard-error estimate or simultaneous CI.
Span overlap does not replace the stored pairwise decisions or maximal group
bars; non-rejection is not equivalence. Guides can extend beyond 1..k: these
extensions are not additional possible mean ranks. The display domain expands
to show the complete guides while rank ticks remain 1..k. The plot has no trend
line. Neither plot requires omnibus rejection.
Average ties, no extra tie-variance correction and small-block asymptotic
limitations remain those of Nemenyi. All-tied available data retain equal-rank
markers/group and an explicit no-within-block-discrimination warning; equal
aggregate ranks from varying blocks are distinguished by that diagnostic.

Unavailable inference or invalid geometry suppresses both new plots and adds
a concise diagnostic without blocking the old tables or optional box plot.
The portable spec supports up to 200 treatments without dropping labels or
groups. Bounded layouts exceeding 16000×12000 points are unavailable. The
managed Excel renderer additionally limits initial drawings to 60 treatments
and 6000 points per dimension; inference and portable geometry are retained
when that renderer limit is exceeded. Charts are stacked below all written
sections at the output origin, with a 24-point gap and the optional box plot
after them. Resizing retains minimum label space and reflows owned charts;
creation failure/cancellation removes only that run's new chart objects.

#### Worked diagram groups

Reuse the [four-treatment download](../assets/data/021friedman/friedman-nemenyi-four.csv)
and [mixed-tie download](../assets/data/021friedman/friedman-nemenyi-mixed.csv)
from the Nemenyi example. The four-treatment b=12 ranks [1,2,3,4] give **AB,
BC, CD** at both .05 (CD=1.3539986304310878) and .01
(CD=1.6408270029323284), never ABCD. A–C, A–D and B–D are rejected.
The mixed-tie example gives **AB, BC, CD** at .05 and **ABC, CD** at .01;
the A–C decision changes with alpha while its adjusted p remains
0.022956481312534898.

Those CD numbers are the independent reference values from 04A.51. The
current managed result stores 1.3539986302866507 and 1.6408270029318968
respectively; this small existing numerical difference is retained. Geometry
uses those exact stored table values, not the rounded/reference numbers here.

The [five-treatment, eight-block example](../assets/data/021friedman/friedman-cd-five.csv)
has ascending ranks [1,2,3,4,5] in each block. At .05 its CD is between 2 and
3: the overlapping maximal groups are **ABC, BCD, CDE**. Single-linkage merging
would incorrectly imply ABCDE.

![Portable schematic of overlapping maximal groups, not a native Excel screenshot](../assets/images/021friedman/friedman-cd-five.svg)

![Portable schematic of the separate four-treatment mean-rank plot, not a native Excel screenshot](../assets/images/021friedman/friedman-mean-four.svg)

## How to interpret (quick guide)
- **Small p-values** for T1/T2 suggest at least one group tends to have systematically higher/lower values than others.
- **Mean ranks** indicate ordering: larger mean rank means larger values on average within blocks.
- **Post-hoc tests** help identify which pairs differ. Use the adjusted p-values (e.g., Dunn with Bonferroni) if you want
to control family-wise error across pairwise tests.

## Relationship to R (how to reproduce)
Below is an R snippet that reproduces the Friedman test, mean ranks, and (optionally) Conover/Dunn post-hoc comparisons.

```r
dat <- read.csv("023skillingsmack.csv")

# Use columns A–D and keep complete blocks only (matches add-in behavior)
X <- as.matrix(dat[, c("A","B","C","D")])
X <- X[complete.cases(X), ]

n <- nrow(X)
k <- ncol(X)

# Friedman chi-square (T1)
ft <- friedman.test(X)
ft

# Iman–Davenport F (T2) computed from the Friedman chi-square statistic
Q <- as.numeric(ft$statistic)
Fstat <- ((n - 1) * Q) / (n * (k - 1) - Q)
pF <- pf(Fstat, df1 = k - 1, df2 = (k - 1) * (n - 1), lower.tail = FALSE)
Fstat; pF

# Ascending average ranks within each admitted block; preserve treatment order
ranks <- t(apply(X, 1, rank, ties.method = "average"))
data.frame(Group = colnames(X), MeanRank = colMeans(ranks), SumRank = colSums(ranks))

# Optional: Conover and Dunn post-hoc tests
# (PMCMRplus provides these; set p.adjust to match add-in output)
if (requireNamespace("PMCMRplus", quietly = TRUE)) {
  PMCMRplus::frdAllPairsConoverTest(X, p.adjust.method = "none")         # unadjusted
  PMCMRplus::frdAllPairsDunnTest(X, p.adjust.method = "bonferroni")      # Bonferroni
}
```

### Why R may differ slightly from BESHStatNG
- Different post-hoc functions can use different (valid) conventions (e.g., whether p-values are adjusted by default).
  In the code above, `p.adjust.method` is set to match the add-in.
- If you do not drop incomplete blocks, R’s `friedman.test()` will error or behave differently; the add-in uses **complete cases**.

## Notes and limitations
- **04A.51 development source:** Core's immutable `Friedman.Nemenyi(alpha)`
  consumes the last successfully computed rank snapshot. Common's explicit
  `CreateWithNemenyi` route supplies the managed Windows GUI's appended report.
  The legacy `Create` route, Conover/Dunn tables and all existing UDF exports/spills
  retain their contracts. 04A.51 added no worksheet function or dialog control;
  04A.52 adds only the two Friedman display controls described above.
- **04A.50 development source (unreleased):** portable Core (`netstandard2.0`)
  exposes copy-safe `Friedman.SumRanks`; shared Common reporting supplies the
  managed Windows (`net48`) output by default, without a new option.
  The existing Core `MeanRanks` storage is private; the Mean Rank report remains
  its public reporting surface. Direct Core callers must supply already-admitted
  complete finite blocks. SumRanks is unavailable before computation, after a
  failed computation, or for empty/nonfinite matrices.
- `BESH.NP.FRIEDMAN_STAT`, `BESH.NP.FRIEDMAN_P` and the Conover/Dunn-only
  `BESH.NP.FRIEDMAN_MCP` spills keep their existing contracts. No new export or
  worksheet export is added by the plot enhancement.
- Managed implementation and tests do not establish released Mac/Excel Online
  availability. Native Excel/COM/UIA/RefEdit, screenshots, manual Help navigation,
  browser/WASM and Release checks are **NOT_RUN** for this batch. The screenshots
  above predate Sum Rank, Nemenyi and plot controls; the worked tables and
  portable schematics document the additions. Portable Core/Common geometry
  and managed Windows rendering are implemented; native chart behavior and
  manual navigation remain untested, not Mac/Online availability claims.
- Friedman assumes a complete block design. If you have missing values within blocks, consider **Skillings–Mack**.
- Like all rank-based methods, the test is most interpretable when the group distributions have similar shapes.

## References

- Altman D.G. Practical Statistics for medical research. Chapman & Hall, 1991.
- Conover W.J. Practical Nonparametric Statistics (3rd ed.). Wiley 1999.
- Dunn O.J. Multiple Comparisons Using Rank Sums. Technometrics, Vol. 6, No. 3 (1964), 241-252.
- Friedman M. (1937). The use of ranks to avoid the assumption of normality implicit in the analysis of variance. Journal of the American Statistical Association, 32 (200): 675–701.
- Friedman M. (1939). A correction: The use of ranks to avoid the assumption of normality implicit in the analysis of variance. Journal of the American Statistical Association, 34 (205): 109.
- Iman R.L., Davenport J.M. Approximations to the critical region of the Friedman statistic. Communications in Statistics - Theory and Methods 1980; A9:571-595.

## See also
- [Skillings–Mack Test](skillings-mack-test.md)
- [Kruskal-Wallis Test](kruskal-wallis-test.md)
- [Wilcoxon Signed Rank Test](wilcoxon-signed-rank-test.md)
- [Box and Whiskers plot](box-and-whiskers.md)
- [Home](../index.md)
