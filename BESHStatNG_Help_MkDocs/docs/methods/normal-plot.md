# Normal Plot

For grouped tests and optional ECDF checks, see [Normality Tests](normality-tests.md). The Office Normality editor provides table output. The managed Q–Q preparation retains the admitted observations and source order for later rendering.

**Includes:** Rank methods: Blom, Rankit, Van der Waerden, Line fits: SPSS, OLS, R-style, Optional descriptive stats.  
**Purpose:** Create a normal probability plot to visually assess normality and identify deviations such as skewness or heavy tails.

---

## Overview

A **normal probability plot** (normal **Q–Q plot**) compares your **observed values** to the values expected under a normal distribution.  
If the data are approximately normal, the points fall close to a straight line. Common deviations:

- **S-shape**: heavy tails / light tails
- **Curvature**: skewness
- **Extreme points far from the line**: outliers

BESHStatNG draws the plot as:

- **X axis:** observed values \(x_{(i)}\) (sorted)
- **Y axis:** expected normal scores \(z_i\)

This orientation is the transpose of R’s default `qqnorm()` (which uses theoretical quantiles on the X axis). The same information is shown.

---

## Example dataset

Example used in the screenshots:

- [001Normality.csv](../assets/data/001normality/001Normality.csv)

---

## Screenshots

### Input tab
![Normal Plot input tab](../assets/images/010normalplot/010normalplot_input.png)

### Options tab
![Normal Plot options tab](../assets/images/010normalplot/010normalplot_options.png)

### Output
![Normal Plot output](../assets/images/010normalplot/010normalplot_results.png)

---

## Normal Plot in the Office task pane

Choose **Graphics → Normal Plot**. Load sample columns or aligned group ID and numeric value ranges. Use **Required** for a header row and **No headers** when the selection starts with observations.

Blom scores and the SPSS reference are the defaults. Choose Rankit or Van der Waerden scores and an OLS or R-style quartile reference as needed. **Normal Q-Q Plot** starts selected. **Detrended Normal Q-Q Plot** starts cleared and can be selected independently. With both charts cleared, **Full Descriptive Statistics** can still produce a report. At least one output must be selected.

Run the analysis and inspect the result. Both charts put observed values on X. The ordinary plot shows expected normal scores on Y. The detrended plot shows the signed vertical difference from the chosen reference, with a horizontal zero line. Tied observations retain their positions and share their expected normal score. A constant sample cannot supply the required reference geometry.

Use **Write results** for the current worksheet or a new worksheet. A compatible worksheet can receive editable numeric XY charts linked to prepared coordinates. If a drawing requires an image, the worksheet needs permission for a static picture. The SVG preview and available tables remain readable in the pane.

## When to use it

Use a normal plot when you want a quick visual check of normality for:

- parametric tests (t-tests, ANOVA, regression residuals),
- assumptions checking and outlier diagnostics.

For a formal hypothesis test, use **Normality Tests** (Shapiro–Wilk, D’Agostino–Pearson, …) in:

- `Analyse → Assumptions → Normality Tests` (see the separate help page).

---

## Inputs in Excel

### Group by Column
Select one or more numeric columns. Each column is plotted as a separate dataset. A text heading can name a column; a numeric first-row observation is retained by the existing import rules. Whole-column inputs use the selected workbook/sheet and bounded acquisition described in [Windows data selection](../data-selection.md#whole-columns-in-windows-dialogs).

### Group by ID
Use when your data are in long format: one column contains **group labels**, and another contains **values**.

### Output destination
- Output range (current sheet)
- New worksheet
- New workbook

---

## Options

### Normal Scores (expected normal scores)

BESHStatNG supports three standard plotting-position rules. Let \(r_i\) be the **midrank** (average rank for ties) for the \(i\)-th sorted value, and \(n\) the sample size.

For each point, BESHStatNG computes a plotting position \(p_i\) and then:

\[
z_i = \Phi^{-1}(p_i)
\]

where \(\Phi^{-1}\) is the standard normal quantile function.

**Blom**
\[
p_i = \frac{r_i - 3/8}{n + 1/4}
\]

**Rankit**
\[
p_i = \frac{r_i - 1/2}{n}
\]

**van der Waerden**
\[
p_i = \frac{r_i}{n + 1}
\]

### Reference Line

BESHStatNG can overlay one of three reference lines. In all cases the line is drawn in the \((x,z)\) plane:

\[
z = a + b x
\]

**Normal quantiles of scaled data (SPSS)**  
Uses the sample mean \(\bar x\) and sample standard deviation \(s\). It constructs two anchor points at the smallest and largest plotting positions, then fits a line through them.

Operationally, this corresponds to the familiar standardization relationship:

\[
z \approx \frac{x - \bar x}{s}
\]

**OLS Regression Line**  
Fits \(z\) on \(x\) by ordinary least squares using all points:

\[
b = \frac{\sum (x_i - \bar x)(z_i - \bar z)}{\sum (x_i - \bar x)^2},\qquad
a = \bar z - b\bar x
\]

**Line through 1st and 3rd quartile (R)**  
Matches the line to the sample quartiles \(Q_1\) and \(Q_3\) (computed by the add-in’s quartile routine), and their corresponding theoretical normal scores \(z_{0.25}, z_{0.75}\).

\[
b = \frac{z_{0.75} - z_{0.25}}{Q_3 - Q_1},\qquad
a = z_{0.25} - b Q_1
\]

For this **R-style** option, the stored implementation first computes \(h_p=p(n+1)\), then uses the centered rank \(r_p=(\lfloor h_p\rfloor+\lceil h_p\rceil)/2\), for \(p=0.25,0.75\). It applies the selected Blom/Rankit/van der Waerden rule to those ranks to obtain the two normal scores. Sample quartiles use the existing averaged empirical-CDF rule (R `quantile(..., type = 2)`). This is a quartile-matching reference, but it does not generally equal R’s default `qqline()` or `qnorm(c(.25,.75))`.

### Full Descriptive Statistics
Adds a descriptive statistics table for each dataset (mean, SD, quartiles, etc.).

---

## Chart outputs: Normal Q-Q and Detrended Q-Q

The Normal Plot **Options** tab has a **Charts** group with two independent checkboxes:

- **Normal Q-Q Plot** — checked by default (the existing ordinary plot, unchanged)
- **Detrended Normal Q-Q Plot** — unchecked by default

Select either chart, both, or neither. With **Full Descriptive Statistics** selected,
neither chart gives a descriptive-only report with no normal-score computation;
selecting no output at all is rejected before output creation.

**Ordinary-only (the default):** this retains the existing route. If descriptives are
selected, overwrite consent and the descriptive write occur before the ordinary charts
are added. It does not use the combined route’s chart-first layout.

**Detrended enabled (alone or with ordinary):** requested charts are prepared per
variable, ordinary then detrended when both are selected. After consent, provisional
owned charts are created before report/AutoFit writes, then those same objects are
stacked with24-point spacing beside the descriptive table, or at the selected origin
without a table. Creation dimensions must be finite and positive. Failed creation or
placement gives a notice while valid other output is retained; report failure triggers
cleanup of only this run’s provisional charts. If the final anchor cannot be read,
cleanup is attempted and any already written table is retained. These managed policies
do not certify native layout or successful cleanup under every host fault.

**Constant descriptive data:** the shared calculation retains defined summaries
and explicitly unavailable standardized moments/SW inference, including descriptive-only mode.
Constant chart geometry remains unavailable; see
[Descriptive Statistics](descriptive-statistics.md).

The **detrended** chart keeps observed value on X and replaces the ordinary normal-score Y coordinate with the **signed deviation from the selected reference line**:

\[
\delta_i = z_i - z_{ref}(x_i),\qquad
z_{ref}(x) = z_0 + (z_1 - z_0)\,\frac{x - x_0}{x_1 - x_0}
\]

using the same stored reference-line endpoints \((x_0,z_0)\), \((x_1,z_1)\) as the
ordinary plot (no new fit). \(\delta_i\) is the vertical difference in normal-score
units. The chart shows **unconnected marker points** of \((x_i, \delta_i)\) and a
**horizontal zero reference line** at \(Y = 0\) spanning min to max observed X. Its
title is “Detrended Normal Q-Q Plot” with the variable name and the selected
score/line methods; the Y axis reads “Deviation from normal (signed delta,
normal-score units)”. Points above zero lie above the reference line, points below it
lie below — the sign is the vertical residual, not a p-value or standardized residual.

**Worked example.** With sorted
\(x = 1, 2, 3\), reference endpoints \((1, 3)\) and \((3, 7)\), normal scores
\(z = 4, 4, 8\) → \(z_{ref} = 3, 5, 7\) → detrended points \((1,+1), (2,-1), (3,+1)\).

If the detrended values cannot be represented for a dataset (for example constant
input, non-finite values, a degenerate reference line, or axis bounds that cannot be
safely represented), that dataset’s detrended chart is skipped with an explicit notice
while valid other requested outputs are retained, subject to the separate descriptive limitation above. Chart axes enclose every
plotted point and the zero reference; the legacy axis scaler is used only when its result
already encloses them, otherwise the bounds are widened locally to the exact extrema.
The ordinary Normal Plot result, score methods, reference lines and descriptive output
are unchanged whether or not the detrended chart is selected.

**Availability.** Select this chart in Excel for Windows.

---

## Output

The output worksheet contains:

- (optional) a **Full Descriptive Statistics** table for each dataset
- when selected, one **Normal Plot** chart per dataset (scatter plot; selected by default)
- a named descriptive **Reference Line** overlaid on each ordinary plot
- (optional) one **Detrended Normal Q-Q Plot** chart per dataset: marker-only
  deviation points and a red horizontal **zero reference** line

![Normal Plot output](../assets/images/010normalplot/010normalplot_results.png)

Example shown in screenshots:

- **Normal Scores:** Blom’s
- **Reference Line:** Normal quantiles of scaled data (SPSS)
- **Full Descriptive Statistics:** enabled

Steps:

1. Ribbon: **BESH Stat NG → Graphics → Normal Plot**
2. Input tab:
   - **Group by Column**
   - select: `001Normality!$A:$B` (or `001Normality!$A$1:$B$19`)
   - Output: **New Worksheet**
3. Options tab:
   - **Blom’s**
   - **Normal quantiles of scaled data (SPSS)**
   - enable **Full Descriptive Statistics**
4. Click **Compute**

---

### Brief interpretation (using this output)

To assess normality, combine:

- the **shape of the normal plot**, and
- **normality tests** (e.g., Shapiro–Wilk), and
- descriptive indicators (mean vs median, skewness, kurtosis, outliers).

From the example output:

- **Age**
  - Shapiro–Wilk p-value is below 0.05 → evidence against normality.
  - Skewness is negative and the mean is below the median → consistent with **left-skew**.
  - The normal plot shows tail deviations from the reference line rather than a tight straight-line pattern.

- **%Fat**
  - Shapiro–Wilk p-value is also below 0.05 → evidence against normality.
  - Skewness is more negative and the plot shows stronger deviation at the lower tail.
  - In combination with the boxplot view (see *Box and Whiskers*), the lower tail behaves like outliers / tail-heaviness.

**Rule of thumb:** minor deviations are common in small samples; focus on systematic curvature and tail behavior, and confirm with tests and context.

---

Interpretation tips:

- Points close to the line across the full range → normality is plausible.
- Systematic curvature → skewness.
- Ends bending away from the line → heavy/light tails.
- A few isolated points far from the line → potential outliers.

---

## R code (analogous results)

BESHStatNG plots **Observed** on the X axis and **Expected normal scores** on the Y axis.  
This snippet reproduces the same orientation and plotting positions.

```r
# x: numeric vector
x <- sort(x)
n <- length(x)

# midranks (average ranks for ties)
r <- rank(x, ties.method = "average")

# choose one plotting-position rule:
# Blom
p <- (r - 0.375) / (n + 0.25)
# Rankit: p <- (r - 0.5) / n
# van der Waerden: p <- r / (n + 1)

z <- qnorm(p)

plot(x, z, xlab = "Observed", ylab = "Normal expected scores", main = "Normal Plot")

# Reference lines:
# SPSS-like (standardization line)
abline(a = -mean(x)/sd(x), b = 1/sd(x))

# OLS (regress z on x)
# abline(lm(z ~ x))

# Quartile line (R-style)
# Q <- quantile(x, c(0.25, 0.75), type = 2)
# h <- c(0.25, 0.75) * (n + 1)
# rq <- (floor(h) + ceiling(h)) / 2
# zQ <- qnorm((rq - 0.375) / (n + 0.25)) # selected Blom rule
# For Rankit use (rq - 0.5)/n; for van der Waerden use rq/(n+1).
# b <- diff(zQ) / diff(Q); a <- zQ[1] - b * Q[1]
# abline(a = a, b = b)
```

---

## How detrended values are computed

The detrended normal Q–Q plot uses the same scores and reference line as the ordinary plot. At each sorted value, it subtracts the reference-line ordinate from the observed normal score.

**Fixed convention.** The ordinary axes are kept: X = sorted observed value \(x\),
Y = normal score \(z\). For the two stored line endpoints \((x_0, z_0)\) and
\((x_1, z_1)\) (2×2 matrix, rows = endpoints, columns = X/Y):

\[
z_{ref}(x) = z_0 + (z_1 - z_0)\,\frac{x - x_0}{x_1 - x_0},
\qquad
\delta(x) = z - z_{ref}(x)
\]

\(\delta(x)\) is the **vertical difference in normal-score units** — not a new
inference, confidence interval, z-standardized regression residual, or a different
R Q–Q orientation. At the endpoints themselves the stored reference values are
reused exactly (\(x=x_0 \Rightarrow z_{ref}=z_0\), \(x=x_1 \Rightarrow z_{ref}=z_1\)).
Interpolation is only evaluated inside the line span; observations outside it, invalid
spans, non-finite or non-representable coordinates make the whole series
**unavailable with an explicit diagnostic** instead of extrapolating, clamping or
inventing values. One slot per observation is kept and the source-order permutation
(`SortedToSource`) is preserved unchanged; no physical worksheet row is inferred.

**Worked example** (also asserted by the portable tests): sorted
\(x = 1, 2, 3\), line endpoints \((1, 3)\) and \((3, 7)\), normal scores
\(z = 4, 4, 8\). Then \(z_{ref} = 3,\, 5,\, 7\) and the signed deltas are
\(\delta = +1, -1, +1\). For the detrended chart, the neutral spec exposes an
explicit zero-reference line from min to max X at \(Y = 0\).



---

## See also

- [Normality Tests](normality-tests.md)
- [Descriptive Statistics](descriptive-statistics.md)
- [Box and Whiskers](box-and-whiskers.md)
- [Symmetry](symmetry.md)

## Chart meaning and access

The ordinary chart names the selected score method (Blom, Rankit or Van der Waerden) and reference method (SPSS, OLS or R-style quartiles). The detrended chart uses the same prepared scores/reference and signed normal-score residual, with zero as a descriptive reference. These are descriptive plots with no fabricated confidence band or new diagnostic test. See [chart descriptions and host limits](../implementation-notes.md#chart-descriptions-and-host-limits).
