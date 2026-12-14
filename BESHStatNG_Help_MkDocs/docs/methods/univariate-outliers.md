# Univariate Outliers

**Includes:** Grubbs’ test (single outlier), Rosner / generalized ESD (multiple outliers).  
**Purpose:** Detect unusually extreme observations in a single variable (per selected dataset/column), either as a **single outlier** (Grubbs) or **up to 10 outliers** (Rosner/ESD).

---

## Overview

The **Univariate Outliers** dialog runs an outlier test for each selected dataset (each **column** / **group**).  
For each dataset, the null hypothesis is:

**H₀:** there are no outliers in the data (under an approximately normal model).

Grubbs compares its statistic with a critical value using strict G > Gcrit. Rosner tests a sequence of provisional removals and uses the largest significant step to decide how many values to report. Both tests compare the sample with an approximate normal model for the observations that remain.

> Outlier ≠ mistake. Use the result as a signal to investigate (data entry, measurement error, rare but valid observation, mixture of populations, …).

## Office task pane

Open **Univariate Outliers** in the **Assumptions** category. The development editor opens with **Grubbs**, **Full Descriptive Statistics** and **Box plot** selected. Choose **Rosner** to assess up to ten outliers per group. Alpha follows the current global preference until you change it, and the active Office alpha must be between 0.001 and 0.999 inclusive. **Reset** restores the inherited alpha and initial options. **None** ignores alpha and runs the selected supplements without inferential outlier flags.

Use **Grouped columns** for one or more numeric columns or **Group by ID** for row-aligned category and response ranges. In Group by ID, numeric `1` and text `1` identify separate groups even though their displayed labels match. With offset ranges, only physical rows in the overlap can contribute observations. A blank is skipped. **Ignore** skips unexpected nonnumeric observations. **Warn** admits the same numeric values and lists the skipped cells. **Error** stops validation. A date formatted as a numeric Excel serial is numeric. A literal date string is text.

Choose **Validate**, **Run**, and **Inspect**. The **Outlier row annotations** table reports each group's decision and separate counts for reported rejections, confirmed rows and candidates. Candidate rows identify the group, one-based ordinal among admitted observations, raw value, available worksheet coordinates, and the stored step statistic and critical value. The ordinal starts at 1 for each group. The worksheet row and cell describe the physical response location, including gaps and offsets. For input without known cell coordinates, the ordinal identifies the observation within its group.

A significant tie can leave some candidate rows ambiguous. In Rosner, a provisional removal can be confirmed even when its own step falls below its critical value, provided a later significant step puts it in the final set. Unavailable inference, no rejection and no test have distinct statuses. The standard box supplement describes Tukey outliers separately.

Choose **Write** to send the prepared tables to the configured existing or new worksheet after destination checks and overwrite confirmation. The annotations are report rows. Original data cells receive no automatic formatting, comments, exclusions or value changes. Grubbs and box geometry are passive in the Office development host. Rosner produces a report and can use the separate box supplement.

### Worked examples

- **Gapped wide column.** Put the heading A in A8. Enter `100, 2, [blank], 2, 2, 3, 4` in A9:A15. With alpha 0.05, Grubbs gives G ≈ 2.0408284563 and critical G ≈ 1.8871451178. A9 is the one confirmed row at admitted ordinal 1. A12 remains the third admitted observation and retains its own physical row.
- **Offset long ranges.** Use ID range C7:C19 and response range K8:K19 with **Header None**. Put an overhang label in C7. In C8:C19 alternate numeric `1` with text `1`, starting with numeric. Fill even rows K8 through K18 with `100, 2, 3, 4, 5, 6`. Fill odd rows K9 through K19 with `1, 2, 3, 4, 5, 6`. The two groups share the displayed label but have separate result identities. Only K8 is confirmed by Grubbs at alpha 0.05. C8 is a category cell.

For these Rosner examples, use alpha 0.05. Each sample has 30 observations. After its first two values, enter four repeats of `[-3, -2, -1, 0, 1, 2, 3]` in the same order.

| Example | First two values in input order | \(R_1\) | \(R_2\) | Confirmed values in removal order |
|---|---:|---:|---:|---|
| Strong extremes | 50, −40 | 4.122795 | 5.020655 | 50, −40 |
| Masking | 8, −8.1 | 2.805098 | 3.100365 | −8.1, 8 |
| Step-2 threshold | 7.3, −8.3 | 2.909279 | 2.917200 | −8.3, 7.3 |

The critical values for steps 1 and 2 are about 2.908473 and 2.892705. Each example has ten evaluable steps and a final count of two. In the masking example the first comparison is nonsignificant, and both rows are confirmed because step 2 is significant. In the threshold example the step-2 statistic is above the corrected critical value and below the former critical value, about 2.996016.

- **Rosner in a gapped wide column.** Put a header in A8 and the masking values in A9 and A11. Leave A10 blank. Put the 28 remaining values in A12:A39. Select A8:A39 with **Grouped columns** and a header. The confirmed cells are A11 (ordinal 2, step 1) and A9 (ordinal 1, step 2). A separate short group has unavailable Rosner inference and can still supply descriptive statistics.
- **Rosner with offset long ranges.** Use ID range C7:C67 and response range K8:K67 with **Header None**. Place an overhang label in C7. Use numeric `1` in even rows and text `1` in odd rows. Put the threshold example in K8, K10 and every second row through K66. For the other group, enter responses only in K9, K11 and K13, leaving the other odd response cells blank. The confirmed cells are K10 (ordinal 2) and K8 (ordinal 1), both in the numeric-ID group. The raw category cells are in column C and the text-ID group has fewer than 15 observations.

---

## Dialog: inputs and options

### Input tab

![Outliers dialog – Input tab](../assets/images/002univariate_outliers/002univariate_outliers_input.png)

You can define datasets in two ways:

#### A) Group by Column (most common)

- Select a **rectangular range** where **each column is one variable** (group).
- Include a **text heading** in the first selected row to name each group. A numeric first-row value is retained as an observation; the importer does not automatically discard one numeric row as a header.
- Each column is imported and cleaned **independently**, so columns can end up with different sample sizes after removing missing/non-numeric cells.

#### B) Group by ID (grouping column + data column)

Use this when your data are stored like:

| GroupID | Value |
|---|---|
| A | 12.3 |
| A | 11.7 |
| B | 9.8 |
| ... | ... |

- **Group ID:** the range containing group labels (text or numbers).
- **Data:** the numeric values.
- Groups are formed from unique IDs and the test is run separately per group.

> Tip: in both modes, you can type a range (e.g. `Sheet1!A1:C50`) or use the range picker button.

---

### Options tab

![Outliers dialog – Options tab](../assets/images/002univariate_outliers/002univariate_outliers_options.png)

Options:

- **Alpha** — significance level initialized from **Global Settings → Default Alpha** (factory value **0.05**).
  Smaller alpha = more conservative outlier detection.
- **Outlier Test**
  - **Grubbs Test (single outlier)** — detects at most one outlier per dataset.
  - **Rosner Generalized ESD Test (≤ 10 outliers)** — detects multiple outliers (up to 10), using an iterative extreme-deviate procedure.
  - **None** — produces the selected supplements without an inferential outlier test.

Optional outputs:

- **Full Descriptive Statistics** — produces an additional descriptive table.  
  See: [Descriptive Statistics](descriptive-statistics.md)
- **Box and Whiskers Plot** — produces a boxplot output for the same groups/variables.  
  See: [Box and Whiskers](box-and-whiskers.md)

---

## What it does (math and implementation details)

BESHStatNG computes one of the following procedures per dataset, depending on the **Outlier Test** option.

### 1) Grubbs’ test (single outlier)

**Purpose:** detect whether the *most extreme* value (either the minimum or maximum) is an outlier under approximate normality.

Let:
- sample size `n`
- mean `x̄`
- standard deviation `s`

The Grubbs statistic is:

\(G = \max_i \frac{|x_i - \bar{x}|}{s}\)

The critical value is derived from Student’s t distribution:

- \(t = t_{\alpha/(2n),\, df=n-2}\) (two-sided adjustment)
- \(G_{\mathrm{crit}} = \frac{n-1}{\sqrt{n}}\sqrt{\frac{t^2}{n-2+t^2}}\)

**Decision rule**
- If \(G > G_{\mathrm{crit}}\), the dataset contains a single outlier (the add-in reports whether it is the **minimum** or **maximum** value).
- Otherwise: “No outlier present in the data.”

**Reference (background)**
- NIST/SEMATECH e-Handbook: Grubbs’ Test for Outliers  
  https://www.itl.nist.gov/div898/handbook/eda/section3/eda35h1.htm

---

### 2) Rosner / generalized ESD (multiple outliers, up to 10)

**Purpose:** detect multiple outliers by iteratively removing the currently most extreme observation and comparing an “extreme Studentized deviate” statistic to a sequence of critical values.

Windows, the worksheet function and the Office development editor use the same two-sided generalized ESD calculation. For each of up to ten steps \(i\), let \(m=n-i+1\) be the number of remaining observations. Compute their mean \(\bar{x}\) and sample standard deviation \(s\) with \(m-1\) degrees of freedom.

\[
 R_i = \max_j \frac{|x_j-\bar{x}|}{s}, \qquad
 t_i = t_{1-\alpha/(2m),\,m-2}, \qquad
 \lambda_i = \frac{(m-1)t_i}{\sqrt{m(m-2+t_i^2)}}.
\]

Temporarily remove an observation at the maximum absolute deviation. Continue through the evaluable steps, including after a nonsignificant comparison. Compare each unrounded \(R_i\) with its critical value using strict \(R_i>\lambda_i\). The largest significant step \(k\) determines the count, with \(k=0\) when no evaluated step is significant. The first \(k\) provisional removals give the reported values. No per-step p-values are calculated.

An eligible group has at least 15 finite observations. Interpret results for 15 to 24 observations with caution. The maximum is fixed at ten. If remaining variance is zero or the next statistic cannot be evaluated, the calculation terminates and preserves any earlier significant steps. A constant sample has unavailable inference. A sample with valid evaluations and no significant step has no rejection.

Ties retain original observation identities. The calculation chooses among equal maximum deviations in admitted order to continue the sequence. Two identical extreme values can both be confirmed when they both lie in the final set. A tie across the final cutoff leaves membership ambiguous. When equally extreme observations have different values, choosing an alternative affects the remaining sample, so the tied and subsequent final candidates are marked ambiguous. Uncertainty also carries across overlapping final-step ties. The Office report distinguishes the calculated rejection count from the confirmed-row count.

Earlier Windows and worksheet-function versions used the original \(n-1\) in the critical-value numerator and counted the initial consecutive significant steps. The corrected calculation can return different counts or values, particularly when one extreme masks another. The Windows report layout and the `BESH.ASM.ROSNER(data, alpha)` worksheet interface are preserved.

**Reference (paper)**
- Rosner, B. (1983). *Percentage Points for a Generalized ESD Many-Outlier Procedure*. **Technometrics**, 25(2), 165–172.  
  PDF: https://www.stat.cmu.edu/technometrics/80-89/VOL-25-02/v2502165.pdf
- [NIST/SEMATECH e-Handbook, Generalized ESD Test for Outliers](https://www.itl.nist.gov/div898/handbook/eda/section3/eda35h3.htm)

---

## Steps in the add-in

1. Excel ribbon: **BESH Stat NG → Analyse → Assumptions → Univariate Outliers**
2. Choose **Group by Column** (or **Group by ID**) on the **Input** tab.
3. Select your data using the range picker.
4. Choose the output destination:
   - **Output Range** (write into a specific area)
   - **New Worksheet** (recommended)
   - **New Workbook**
5. (Optional) In **Options**, check:
   - **Full Descriptive Statistics**
   - **Box and Whiskers Plot**
6. Choose **Grubbs** or **Rosner/ESD**, set **Alpha**, then click **Compute**.

---

## Output

![Univariate outliers output: results + optional descriptives + optional boxplot](../assets/images/002univariate_outliers/002univariate_outliers_output.png)

The screenshot is a historical Windows example.

### Grubbs output (single outlier)

For each dataset/group the table reports:

- **Alpha**
- **Critical Test Statistic** (`G_crit`)
- **Sample Test Statistic** (`G`)
- **Result**:  
  - “Maximum value (…) is an outlier.”, or  
  - “Minimum value (…) is an outlier.”, or  
  - “No outlier present in the data.”

### Rosner / ESD output (multiple outliers)

For each dataset/group the table reports:

- **Alpha**
- **Number of Outliers**
- A section “**List of Outliers:**” followed by the reported values in removal order (up to 10).

The Windows report and worksheet table keep their legacy zero-count display when the calculation returns no values. The Office annotations separately identify unavailable inference, no rejection and rows with ambiguous membership.

### How to interpret (mini-example)

In the example output shown above, the result line indicates that the **maximum value** of the Trt column group labeled `0` from the source dataset is flagged as an outlier at `α = 0.05`. The optional **descriptive statistics** table and **box plot** provide immediate context (quartiles/IQR, skewness/kurtosis, and a visual view of extreme points).

---

## Notes and practical guidance

- **Visual checks matter.** A boxplot is often the quickest sanity check:
  - [Box and Whiskers](box-and-whiskers.md)
- **Normality assumption matters.** Both procedures assume approximate normality of the non-outlier data. If the distribution is strongly non-normal, consider robust summaries, transformations, or nonparametric approaches.
- **Multiple testing.** If you run outlier tests across many variables/groups, expect some “significant” findings by chance.

Download the example dataset used here: [002univariate_outliers.csv](../assets/data/002univariate_outliers/002univariate_outliers.csv)

---

## References

- Grubbs F. (1969). Procedures for Detecting Outlying Observations in Samples. Technometrics, 11(1), 1-21.
- Rosner B. (1983) Percentage Points for a Generalized ESD Many-Outlier Procedure, Technometrics 25 165-172.

## See also

- [Normality Tests](normality-tests.md)
- [Descriptive Statistics](descriptive-statistics.md)
- [Box and Whiskers](box-and-whiskers.md)
- [Home](../index.md)


## Corrected first observation and automatic Grubbs plot (04A.65, development source)

The owner-authorized correction includes **every admitted observation**, including zero-based index0, in G=max(abs(x-mean)/sampleSD). Previously the initializer and scan began at index1, so the first observation never competed even though mean/SD used the full sample. G and a directly consequent conclusion can therefore change, including `BESH.ASM.GRUBBS`; formula signatures, table shape, sample SD, t-derived Gcrit, alpha and strict G>Gcrit remain unchanged. If index0 does not increase G, the previous G/Gcrit/conclusion are preserved exactly. No new p-value, iterative removal or Rosner change.

At alpha=.05, [10,12,11,13,50] and [50,10,12,11,13] now both give G≈1.785094858736063 and Gcrit≈1.715037312343364, rejecting the unique50 at its actual admitted position. Previously high-first gave G≈.533210152609473. [-50,10,12,11,13] changes from G≈.501337790625073 to≈1.787378210054608 and flags the unique minimum. [4,0,1,1,2] increases G to≈1.58251313614989 while still not rejecting. Download the [synthetic wide examples](../assets/data/outlier-plots/grubbs-wide.csv) or [long examples](../assets/data/outlier-plots/grubbs-long.csv). Existing screenshots predate this chart.

Selecting existing **Grubbs** automatically requests one eligible chart per admitted group, with no new checkbox. X is original measurement and Y is explicitly **admitted observation ordinal**, no jitter or connecting sample line. The unique rejected observation has a distinct symbol and label; mean and stored mean±Gcrit×SD are vertical **Grubbs critical thresholds**, not confidence intervals or ±2SD. Title includes actual alpha/G/Gcrit. All points/references are enclosed by validated local axes. A most-extreme point is never flagged just because it is extreme. Equal/duplicate maxima retain the legacy max-first report-text policy, but the plot names **every stored extreme candidate** separately from the other admitted observations. A candidate that is not uniquely flagged remains labelled **not flagged**, including a non-rejected candidate. The retained tie policy provides no unique physical row for a confirmed flag; it does not invent one. Candidate ordinals remain in the chart description even when direct labels are limited for readability.

The corrected statistic, original report, UDF and plot use the same stored result; no chart recomputation. Acquisition preserves original admitted order and missing-row identities before descriptive/box mutations. Where the same validated acquisition supplies a physical range, original row/column and captured workbook/sheet context are retained; otherwise the label explicitly uses admitted ordinal only. No extra worksheet read, deduplication or value-based row matching. Constant/nonfinite/unrepresentable geometry is chart-only unavailable while legacy numerical/error policy is retained. Constant descriptive supplements now retain defined summaries with unavailable standardized moments/SW inference, preserving other groups; this does not create constant Grubbs inference or geometry.

After destination preflight/overwrite consent/current-lease checks, owned charts are created **before** report/AutoFit/optional box, then those same identities are moved below actual extents with24-point spacing and original dimensions restored if changed. Decline creates/writes nothing. Chart-only partial faults preserve valid tables/other charts; report/box/retirement faults clean only provisional owned objects, with cleanup failure reported truthfully. Windows Rosner and None use their report-first output route. Native Excel/COM/UIA/RefEdit/F5 and browser/WASM/Mac/Online NOT_RUN by Codex, MayRunNative=False; managed records are not pixels. Owner manual retest pending.

## Chart meaning and access

The Grubbs plot uses the stored tested candidates, decision and admitted observation identities. A tested candidate is not automatically a confirmed outlier. Read the named status and source ordinal/row information, including tied candidates; the chart does not search for a different extreme or recalculate the test. See [chart descriptions and host limits](../implementation-notes.md#chart-descriptions-and-host-limits).
