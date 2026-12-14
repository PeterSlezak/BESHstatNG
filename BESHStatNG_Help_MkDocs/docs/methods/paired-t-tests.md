# Paired T tests

**Includes:** Paired (matched-pairs) t-test.  
**Purpose:** Compare two paired measurements on the same subjects by testing the mean of differences.

## Overview
The paired t-test compares two measurements taken on the **same subjects** (or otherwise matched pairs).
Instead of treating the columns as independent groups, the add-in computes the **within-pair differences**
and performs a one-sample t-test on those differences.

Typical use cases:

- Before/after measurements (pre vs. post)
- Two instruments measured on the same sample
- Matched subjects (e.g., case matched to control)

## Example dataset
The screenshots use the first two columns (**A** and **B**) from:

[`023skillingsmack.csv`](../assets/data/023skillingsmack/023skillingsmack.csv)

Only the first two columns are used for the paired t-test example.

## Windows screenshots

### Input
![](../assets/images/013pairedttest/013pairedttest_input.png)

### Options
![](../assets/images/013pairedttest/013pairedttest_options.png)

### Output
![](../assets/images/013pairedttest/013pairedttest_results.png)

## When to use it
Use the paired t-test when:

- Each value in **Group 1** corresponds to one value in **Group 2** (paired rows).
- You want to test whether the average change/difference is 0.

Main assumptions:

- Pairs are independent of each other.
- The **differences** are approximately normally distributed (especially important for small *n*).
  The add-in reports a Shapiro–Wilk normality test for the differences when *Full Descriptive Statistics* is selected.

If the differences are clearly non-normal (or contain strong outliers), consider a nonparametric alternative such as the
Wilcoxon signed-rank test (if available in your add-in).

## Inputs in Excel
- **Data: Group 1:** first measurement (e.g., baseline).
- **Data: Group 2:** second measurement (e.g., follow-up).

**Important:** select two single columns from the same worksheet and workbook. Their physical rows are intersected even when the selections start or end at different rows. Unmatched and incomplete rows are excluded together. Selected-relative positions can differ for the two cells in a pair.

### Missing values
Rows with missing / non-numeric values in either group are excluded from the analysis (only complete pairs are used).
The output reports the **Number of valid data pairs**.

## Steps in the add-in
1. Open **Paired T-test**.
2. Select the range for **Data: Group 1** and **Data: Group 2**.
3. (Optional) Check **Full Descriptive Statistics**.
4. Choose an output location (new worksheet / workbook / range).
5. Click **Compute**.

## Office development editor

Open **Paired T-test** and capture **First measurement (A)** and **Second measurement (B)**. The result uses A − B. Set the header mode before validation. Required expects headers, None treats the selected rows as data, and Auto checks the two inputs under the paired header policy. The defaults are Required, Full Descriptive Statistics enabled, and the difference box disabled. Reset restores these independent defaults.

Use **Validate → Run → Inspect → Write**. Inspect the completed-pair report and any capture warnings. The unexpected-numeric preference applies to both measurement roles. Ignore and Warn use the same pairs. Error refuses the inputs when an unexpected observation is found. A blank cell excludes its whole pair. Numeric date-formatted values remain numbers. Text dates and Excel errors follow the numeric observation policy. Re-run after changing either source or an active option.

Choose a destination on the current worksheet or a named new worksheet and approve the proposed table write. Office displays the optional box as passive geometry. New workbooks and chart insertion remain Windows-only for this workflow. The Office report has the same two-sided zero-null test and has no confidence interval column. An undefined test receives an unavailable diagnostic.

For the A20 and K20 missing-pair example, M2 leaves room for both tables. J2 works when Full Descriptive Statistics is off. To write to a new worksheet, choose the sheet name and inspect the plan anchored at A1.

## What it does (math and implementation details)

### Paired differences
For each valid pair, the add-in computes the difference:

\[
d_i = x_i - y_i
\]

where:

- \(x_i\) is the Group 1 value (row \(i\))
- \(y_i\) is the Group 2 value (row \(i\))
- \(d_i\) is the paired difference (reported as **Difference: A − B** in the output)

Let \(n\) be the number of valid pairs.

### Test statistic
The sample mean and sample standard deviation of the differences are:

\[
\bar d = \frac{1}{n}\sum_{i=1}^{n} d_i
\qquad
s_d = \sqrt{\frac{1}{n-1}\sum_{i=1}^{n}(d_i-\bar d)^2}
\]

The standard error of the mean difference is:

\[
SE = \frac{s_d}{\sqrt{n}}
\]

The paired t-statistic is:

\[
t = \frac{\bar d}{SE}
\]

with degrees of freedom:

\[
df = n - 1
\]

### P-value
The two-sided p-value tests \(H_0: \mu_d = 0\):

\[
p = 2\,P\left(T_{df} \ge |t|\right)
\]

## Options (what each checkbox does)

### Full Descriptive Statistics
When enabled, the add-in outputs descriptive statistics for:

- Group 1 (A)
- Group 2 (B)
- Differences (A − B)

This includes common summaries (mean, median, SD, SEM, quartiles, etc.) and a **Shapiro–Wilk** normality test.

## Output (what BESHStatNG writes)

### Paired t-test table
- **Number of valid data pairs** (\(n\))
- **Mean of differences** (\(\bar d\))
- **Standard deviation** (\(s_d\))
- **Standard error** (\(SE\))
- **df** (\(n-1\))
- **t**
- **Two-sided p-value**

### Descriptive statistics table (optional)
A side-by-side table for A, B, and A − B. The most important normality check for the paired t-test is the
**Shapiro–Wilk p-value for the differences**.

## How to interpret (quick guide)
- **Mean of differences (A − B):** the estimated average change from Group 2 to Group 1 (sign depends on column order).
- **t and p-value:** evidence against \(H_0: \mu_d = 0\). Small p-values suggest a non-zero mean difference.
## Relationship to R (how to reproduce)
Below is an R snippet that reproduces the paired t-test and the key descriptive checks using the same example dataset.

```r
# Example: paired t-test using the first two columns of 023skillingsmack.csv
dat <- read.csv("023skillingsmack.csv")

x <- dat[[1]]  # Group 1 (column A)
y <- dat[[2]]  # Group 2 (column B)

# Keep complete pairs only (matches add-in behavior)
ok <- is.finite(x) & is.finite(y)
x <- x[ok]; y <- y[ok]

d <- x - y

# Paired t-test (equivalent to one-sample t-test on differences)
t.test(x, y, paired = TRUE)          # gives t, df, p-value, CI for mean(x-y)

# Descriptives + normality check on differences
mean(d); sd(d); sd(d)/sqrt(length(d))
shapiro.test(d)
```

## Notes and limitations
- The paired t-test assumes the **differences** are approximately normal; this is more important for small \(n\).
- The test is sensitive to strong outliers in the differences.
- The Windows and Office editors pair the same physical worksheet row. The worksheet function has its own positional pairing contract for its two supplied arrays.

## See also
- [Unpaired (two sample) T tests](unpaired-two-sample-t-tests.md)
- [Descriptive statistics](../methods/descriptive-statistics.md)
- [Normality Tests](normality-tests.md)
- [Home](../index.md)



## Box and Whiskers Plot of Differences

The independent **Box and Whiskers Plot of Differences** option starts **unchecked**. It is available only in the paired t-test form and works with Full Descriptive Statistics off or on. Leaving it off preserves the report-only default. The chart uses a defensive copy of the exact completed test vector **first input minus second input**, before optional descriptive calculations can sort it. It does not plot the two original groups or a difference of group means. Duplicate names retain first/second identity.

Download [the worked missing-pair CSV](../assets/data/paired-differences/missing-pairs.csv). With Before selected first and After second, complete data rows 1,4,5,6 produce differences **[3, -2, 5, 2]**, n=4, mean=2, sample SD=sqrt(26/3), t=1.358732440973515, df=3 and two-sided p approximately 0.2673. Missing rows are excluded as pairs. If the header is in worksheet row20, the admitted source rows are21,24,25,26. Swapping the inputs gives [-3,2,-5,-2], mean=-2 and the opposite t sign, with the same p-value. Moving/reversing rows preserves the actual admitted order and physical source identities, rather than matching values or duplicate labels.

Use the [SciPy reproducer](../assets/data/paired-differences/reproduce-paired.py) or [R reproducer](../assets/data/paired-differences/reproduce-paired.R) with the CSV in the same folder. The missing-pair example has p=0.2673671682073266. In the offset case, A20:A25 contains `[999,888,9,13,15,20]` and K22:K27 contains `[8,14,12,17,777,666]`. With no headers, only rows 22–25 are paired. The differences are `[1,-1,3,3]` and p=0.21516994256955002. In the whole-column example below, p=0.36079102545387204. For the outlier example, differences `[1,2,3,4,50]` give p=0.27571046905793534. The outlier marker describes the difference distribution.

The standard box uses the established SAS CDF quartile convention: integer n*p ranks average adjacent observations, otherwise use the next rank; median uses the ordinary middle value(s). For [3,-2,5,2], Q1=0, median=2.5, Q3=4; whiskers end at -2 and5. Tukey outliers lie strictly beyond Q1-1.5*IQR or Q3+1.5*IQR; whiskers end at the most extreme admitted values inside the fences. For [1,2,3,4,50], Q1=2, median=3, Q3=4, whiskers1 and4, and50 is an outlier. The mean marker follows the existing box style. Original measurement units and actual subtraction direction label the Y axis. Zero is enclosed and a subtle **No difference (0)** reference is a visual origin, not a confidence interval or rejection threshold.

Representability is checked locally. Nonfinite differences or unsafe box/axis geometry give a plot-only diagnostic; existing inference/error policies remain. A valid constant-difference box can have coincident quartiles/whiskers. Small samples retain the existing test policy; a chart never fabricates a valid inference after an analysis failure. A failure in the original optional descriptive report is reported as an analysis/output failure, not as successful table output.

In Windows, after output/overwrite consent, the chart is created first, then the original report and optional descriptive table are written. The same owned chart moves24 points below the actual report extent after AutoFit, at the selected output left coordinate. Allocation/init/placement failures clean only the owned provisional shape; cleanup failure is reported separately. Valid tables survive a plot-only fault. No helper cells or new UDF are added. Existing screenshots above predate this option. Live Excel-DNA, genuine Office or Excel Online in Edge, and browser WASM are `NOT_RUN`. Mac is `UNOBSERVED`.

## Windows column selection — Paired columns

With headers in A1:B1 and values `(10,8)`, `(blank,6)`, `(20,blank)`, `(30,21)` in rows 2–5, select A:A and B:B, or the equivalent A1:A5 and B1:B5. Only rows 2 and 5 form complete pairs; differences are 2 and 9 in first-minus-second order.

See [whole-column selection, headers, size limits and output anchors](../data-selection.md#whole-columns-in-windows-dialogs). Native Excel selection/placement remains an owner check.

## Chart meaning and access

The optional difference box uses the tested first-minus-second difference vector with physical paired-row alignment. Its quartiles and whiskers describe that vector; they are not a confidence interval for the mean difference. The captured output mode ignores disabled output fields for New Worksheet/New Workbook and validates an active explicit range once. See [chart descriptions and host limits](../implementation-notes.md#chart-descriptions-and-host-limits).
