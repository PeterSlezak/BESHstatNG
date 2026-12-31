# One-Way ANOVA

**Includes:** Classic one-way ANOVA, Welch ANOVA, Post-hoc: LSD, Bonferroni, Tukey--Kramer, Games--Howell, optional two-sided single-step Dunnett comparisons versus a prespecified control, and constrained Hsu MCB in either best direction.

**Purpose:** Compare means across independent groups and run the selected multiple-comparison procedures. Selecting a comparison does not require the omnibus ANOVA to reject first.

---

## Overview

The **one-way analysis of variance (ANOVA)** tests whether the means of **2 or more independent groups** are equal.

BESHStatNG provides:

-   **Classic one-way ANOVA** (assumes equal variances across groups).
-   **Welch ANOVA** (does *not* assume equal variances).
-   **Multiple comparisons** (post-hoc) tables and confidence-interval
    plots:
    -   Fisher's **LSD**
    -   **Bonferroni** adjusted pairwise tests
    -   **Tukey--Kramer**
    -   **Games--Howell**
    -   **Hsu MCB** (initially off): highest/lowest best direction, all-group constrained simultaneous bounds and an automatic standard MCP bound chart
    -   **Dunnett versus an explicit control** (initially off), with adjusted p-values and an automatic simultaneous CI chart on a successful available Windows run
-   Optional:
    -   **Homogeneity of variances** tests (Fligner--Killeen, Levene, squared-ranks, Bartlett)
    -   **Full descriptive statistics**
    -   **Box-and-whiskers plot**

---

## Example dataset

In the screenshots, the three columns from this file were used (each column is one group):

-   **Relaxation response and biofeedback**
-   **Relaxation response alone**
-   **Untreated**

Download:

-   [020kruskalwalliscsv.csv](../assets/data/020kruskalwallis/020kruskalwalliscsv.csv)

---

## Screenshots

### Input tab

![One-Way ANOVA -- Input tab](../assets/images/015onewayanova/015onewayanova_input.png)

### Options tab

![One-Way ANOVA -- Options tab](../assets/images/015onewayanova/015onewayanova_output.png)

### Results (ANOVA + multiple comparisons)

![One-Way ANOVA -- Results table 1](../assets/images/015onewayanova/015onewayanova_result1.png)

### Results (homogeneity tests)

![One-Way ANOVA -- Results table 2](../assets/images/015onewayanova/015onewayanova_result2.png)

### Results (descriptives + boxplot)

![One-Way ANOVA -- Results table 3](../assets/images/015onewayanova/015onewayanova_result3.png)

### Fisher's LSD confidence intervals

![One-Way ANOVA -- Fisher's LSD confidence-interval plot](../assets/images/015onewayanova/015onewayanova_result4.png)

### Bonferroni confidence intervals

![One-Way ANOVA -- Bonferroni confidence-interval plot](../assets/images/015onewayanova/015onewayanova_result5.png)

### Tukey--Kramer simultaneous confidence intervals

![One-Way ANOVA -- Tukey--Kramer confidence-interval plot](../assets/images/015onewayanova/015onewayanova_result6.png)

### Games--Howell simultaneous confidence intervals

![One-Way ANOVA -- Games--Howell confidence-interval plot](../assets/images/015onewayanova/015onewayanova_result7.png)

---

## When to use it

Use one-way ANOVA when:

-   You have a **continuous** outcome and **one categorical grouping variable** with at least two levels (groups).
-   Observations are **independent** between groups.

Common assumptions and checks:

-   **Classic ANOVA** assumes:
    -   approximate **normality** within each group, and
    -   **homogeneity of variances** across groups.
-   If variances are unequal, consider **Welch ANOVA** and/or **Games--Howell** post-hoc tests.

The classical ANOVA residual sum of squares adds the squared deviations from
each observation's own group mean. Dividing by the residual degrees of freedom
$N-k$ gives the pooled mean square error. Fisher's LSD, Bonferroni,
Tukey--Kramer, Dunnett and Hsu MCB all use this pooled error from the same
admitted observations and assume a common positive variance. Welch ANOVA and
Games--Howell use the individual group variances.

---

## Inputs in Excel

### Group by Column (as in the screenshots)

-   Select a **rectangular range** where **each column is one group**.
-   Column headers (first row) are used as group names in the output.

### Group by ID (long format)

-   Provide:
    -   **Group ID** range (categorical values),
    -   **Data** range (numeric values).

### Output

In Windows Excel-DNA, choose one:
- **Output Range** 
- **New Worksheet** 
- **New Workbook**

The production Office task pane supports an output cell on an existing worksheet
or a new worksheet. **New Workbook is unavailable in Office**; Chart Export
remains disabled. The Windows screenshots above do not establish Office chart
support.

---

## Options

-   **Box and Whiskers Plot**: adds a boxplot for the groups.
-   **Full Descriptive Statistics**: adds per-group summary statistics (N, mean, median, SD, SEM, etc.).
-   **Homogeneity of Variances**: adds variance equality tests:
    -   Fligner--Killeen (rank-based)
    -   Levene
    -   Squared ranks
    -   Bartlett (sensitive to non-normality)
-   **Perform Welch's Test**: adds Welch ANOVA columns to the ANOVA table.
-   **Multiple Comparisons**:
    -   Tukey--Kramer
    -   Games--Howell
    -   LSD
    -   Bonferroni
    -   Dunnett, against a selected control (off by default)

The Office interval previews preserve the group order and the direction in the result. Dunnett displays treatment minus the selected control with a zero reference. Hsu MCB displays each mean minus the best of the others, with the selected best direction and constrained bounds. A complete interval has two caps joined by a line. Coincident bounds share one cap that extends beyond the estimate marker. A single available limit has one cap and a label that identifies it as lower or upper. For example, [2, unavailable] and [unavailable, 2] both have a cap at 2. The first is labeled lower and the second upper. A missing limit and a stored unbounded limit have different labels. The row can show the estimate with unavailable limits, or the available limits with an unavailable estimate. The numerical tables retain the full result. In **Worksheet plot review**, inspect the destination before confirming the write. Select **Editable charts, with pictures when needed** to permit an eligible comparison picture. With **Editable charts only**, the review explains which comparison plots need a picture to preserve their appearance. If the destination cannot create pictures, the review explains that limitation. The numeric comparison tables remain available. Change the choice and inspect again using the retained results. A picture keeps the plotted limits and markers and does not create editable Excel series.

!!! note "Slovensky · hranice v náhľade Office"
    Úplný interval má dve koncové značky spojené úsečkou. Zhodné hranice majú jednu značku, ktorá presahuje značku odhadu. Pri jedinej dostupnej hranici popis uvádza, či je dolná alebo horná. Chýbajúca hranica a neobmedzená hranica majú odlišný popis. Odhad a hranice sa zobrazia podľa dostupnosti. Tabuľka uchováva číselné výsledky aj pri zakázanom vložení obrázka.

### Dunnett worked example

Use this synthetic wide-format data to compare two treatments with **Control**.
Open the [worked example CSV](../assets/data/015onewayanova/dunnett-control-example.csv)
in Excel, or copy the CSV into a file and import as comma-delimited data. The
headers belong in row 1 and empty cells are missing observations.

~~~csv
Control,Treatment A,Treatment B
8,10,12
9,11,13
10,11,14
11,12,14
12,,15
,,16
~~~

- **Windows Excel-DNA.** In **One-Way ANOVA**, choose **Group by Column** and
  select A1:C7. The first text cell in each column supplies its header. Set
  the global **Default alpha** to 0.05. On the options tab, enable **Dunnett
  (multiple comparisons vs control)**, click **Load control choices**, and
  select **Control [admitted group 1]**. Choose an output destination and run.
  An eligible run automatically adds the editable simultaneous interval chart
  after writing the tables.
- **Office task pane.** Open **One-Way ANOVA**, select A1:C7 with groups in
  columns, and set **Header mode** to **Required**. Enter 0.05 for
  **Significance level (alpha)** or use that global value. Turn on **Include
  Dunnett comparisons with an explicit control**, click **Validate input** to
  load the admitted groups, and select **Control [admitted group 1]** under
  **Dunnett control group**. Click **Run analysis** and inspect the Dunnett
  summary and comparisons. Office can preview the prepared interval figure
  and include it as a static worksheet image when eligible. Plot order, space
  and worksheet support can limit image placement. See
  [Office plot availability](#shared-supplementary-outputs-and-office-options).

Find **Dunnett multiple comparisons versus control** in the output. The
summary gives pooled df = **12**, pooled MSE ≈ **1.833333**, alpha = **0.05**,
and a common critical value of about **2.503636**. The comparison table gives
the following results, rounded here for reading.

| Contrast | Difference | SE | Signed t | Simultaneous 95% interval | Adjusted p | Stored decision |
|---|---:|---:|---:|---|---:|---|
| Treatment A − Control | 1 | 0.908295 | 1.100964 | [−1.274041, 3.274041] | 0.461975888 | Do not reject |
| Treatment B − Control | 4 | 0.819892 | 4.878694 | [1.947290, 6.052710] | 0.000720736 | Reject |

The admitted sizes are 5, 4 and 6, the means are 10, 11 and 14, and the
within-group sums of squares are 10, 2 and 10. Thus $N=15$, the pooled
residual divisor is $15-3=12$ and $\mathrm{MSE}=22/12=11/6$. For Treatment A,
$SE_A=\sqrt{(11/6)(1/4+1/5)}\approx0.908295$. The signed statistic
is $1/0.908295\approx1.100964$, and the simultaneous margin is
$2.503636\times0.908295\approx2.274041$. Its interval includes zero and
the stored decision is **Do not reject**. That does not establish equivalence.

Treatment B is detectably higher than control. Its estimate is positive and
its full simultaneous interval lies above zero. The two intervals belong to
one 95% simultaneous family. This control choice supplies no comparison
between Treatment A and Treatment B. See the [Dunnett model and derivation](#dunnett-model-and-simultaneous-inference).

---

## Shared supplementary outputs and Office options

The production Office **One-Way ANOVA** editor exposes Welch, the four legacy
multiple-comparison choices, descriptive summaries, box summary/plot data,
Fligner--Killeen, median-centered Levene, squared ranks, Bartlett, Dunnett, Hsu
MCB and Cochran C. Each supplementary choice is independent: selecting box data
does not enable descriptives or variance tests, and selecting Dunnett or Hsu
does not require an omnibus rejection.

**Office and Windows defaults.** Office starts and resets with Welch, Fisher LSD, Bonferroni,
Tukey--Kramer, Games--Howell, all four homogeneity tests, descriptives and box
checked. Dunnett, Hsu and Cochran C start off; Hsu's direction starts at highest
mean. These choices match the Windows dialog. Omitted typed options retain the
historical minimal request. Windows captures the global `DefaultAlpha`; Office inherits its global
default unless an explicit analysis alpha is entered. The typed fallback is
0.05. Alpha and options are captured once per run. Office labels support
English/Slovak, with Force English on by default.

For **Dunnett**, use **Validate input** to load the admitted groups, explicitly
select the control, then Run. A control is bound to the loaded observations,
group identity and physical sources. Changed input requires a fresh selection;
the editor rejects an absent or stale control rather than silently selecting
the first group. Hsu offers **Highest mean is best** and **Lowest mean is best**.
Cochran C uses the observations remaining after admission. In Office, unequal group
sizes or fewer than two observations per group make Cochran C unavailable. The editor
shows the reason, and valid ordinary and Welch inference can still proceed. Eligible
groups use the existing numerical rules and footnotes below. See
[Office numeric observation selection](../data-selection.md#numeric-observations-in-the-office-task-pane).

Both hosts consume shared supplementary preparation from the same admitted
groups used for the omnibus result. The box table contains Q1, median, Q3 and
small/large outlier counts; its stored geometry also contains means, whiskers,
outlier values and category order. **Box whiskers describe spread, not mean
confidence intervals.** Blanks and rejected cells are handled by the selected
host's existing admission policy before any of these outputs are prepared;
supplementary selections do not reshape the samples.

Office can preview prepared box, comparison and Cochran variance figures and write
up to three eligible plots as worksheet images in report order. Select **Chart
placement** to choose where they appear. The figures keep the stored comparison
labels, estimate markers and endpoints. An unavailable numerical family has its
own diagnostic. A chart-only limit preserves the inference and prepared figures.
The Windows dialog retains its native box, comparison and Cochran charts.

Large optional plot payloads can exceed the existing portable cell, metadata or
byte limits even when the analysis and native prepared data are valid. The
shared result retains all observations, comparison data and independent tables
in memory. Office then shows an explicit **plot transport unavailable**
diagnostic and omits that optional payload; it does not truncate observations
or claim a rendered chart. Geometry availability and transport availability are
separate. Existing table-output limits still apply. Windows keeps its established
table-first write order and native cleanup, with no change to the 6,000-point
chart-height guard.

Portable readers validate that available MCP geometry matches its stored
comparison identity, pair order, interval endpoints, estimate markers, labels
and decision roles. Box source mappings must identify an admitted group and an
observation within that group's count; honestly absent or partial provenance is
allowed. These are consistency checks on stored data, without recomputing
statistics or treating box spread as confidence intervals.

For selected supplementary outputs, undefined results keep their complete typed
error metadata in the prepared document and the explicit Office table wire v2.
Worksheet cells display quoted diagnostic **text**, such as `Undefined (NaN)`,
`Undefined (+Infinity)` or `Undefined (-Infinity)`; these are text diagnostics. Windows can use native Excel error cells. The descriptor retains the error
kind, code, original value/error, native code and safe detail. Existing default
wire v1 requests retain their original error refusal. Selected plot data use
the new versioned document contract; old default document bytes stay compatible.

### Small reproducible selection

Enter this wide input in A1:C4, with required headers:

| A | B | C |
|---:|---:|---:|
| 1 | 2 | 5 |
| 2 | 3 | 6 |
| 3 | 4 | 7 |

At alpha 0.05, classical F is **13** with df (2,6), and its exact reference
p-value is **0.006591796875**. Welch F is **78/7** with df (2,4).
To reproduce the accepted five-table layout at output C6, select only Welch
and all four legacy MCP choices, leaving all other supplements off. The table
envelope is **C6:K34**; Games--Howell occupies **C29:H34**, including its numerical
footnote. Then independently select descriptives and box data to append their
tables; the original omnibus and pairwise results stay unchanged. Group means
are 2, 3 and 6; each sample SD is 1. Q1/median/Q3 are (1,2,3), (2,3,4),
(5,6,7), with no outliers. When the box data are available, Office displays
**Plot data available; chart not rendered**. The Windows analysis can draw
an editable box chart.

## Statistical details

### Classic one-way ANOVA

Let there be **k groups**, with group sizes $n_i$, observations $y_{ij}$, group means $\bar{y}_i$, and overall mean $\bar{y}$. Let $N = \sum_i n_i$.

**Sum of squares (SS):**

$$
SS_{\text{between}} = \sum_{i=1}^{k} n_i(\bar y_i - \bar y)^2
$$

$$
SS_{\text{within}} = \sum_{i=1}^{k}\sum_{j=1}^{n_i}(y_{ij} - \bar y_i)^2
$$

$$
SS_{\text{total}} = SS_{\text{between}} + SS_{\text{within}}
$$

**Degrees of freedom (df):**

$$
df_{\text{between}} = k-1,\quad df_{\text{within}} = N-k
$$

**Mean squares (MS) and F-statistic:**

$$
MS_{\text{between}} = SS_{\text{between}}/df_{\text{between}},\quad
MS_{\text{within}} = SS_{\text{within}}/df_{\text{within}}
$$

$$
F = MS_{\text{between}}/MS_{\text{within}}
$$

The p-value is computed from the F distribution with $(df_{\text{between}}, df_{\text{within}})$.

### Welch ANOVA (heteroscedastic)

Welch's ANOVA relaxes the equal-variance assumption. In BESHStatNG it is implemented using group weights:

$$
w_i = \frac{n_i}{s_i^2}
$$

where $s_i^2$ is the sample variance in group $i$.

Weighted grand mean:

$$
\bar y_w = \frac{\sum_i w_i\bar y_i}{\sum_i w_i}
$$

Numerator:

$$
\text{Num} = \sum_i w_i(\bar y_i - \bar y_w)^2
$$

Define:

$$
b = \sum_i \frac{1}{n_i-1}\left(1 - \frac{w_i}{\sum_j w_j}\right)^2
$$

$$
df_1 = k-1
$$

$$
df_2 = \frac{k^2 - 1}{3b}
$$

$$
a = \frac{2(k-2)}{k^2-1}
$$

$$
F_W = \frac{\text{Num}/df_1}{1 + a b}
$$

The Welch p-value is computed from the F distribution with $(df_1, df_2)$.

### Multiple comparisons (post-hoc)

BESHStatNG reports pairwise comparisons in the natural pair-generation order (group 1 vs 2, group 1 vs 3, ...). For analyses run from the
graphical user interface, the post-hoc procedures use the saved **Default alpha** global setting. The corresponding confidence level is
$100(1-\alpha)\%$; for example, `alpha = 0.05` gives 95% confidence intervals and `alpha = 0.01` gives 99% confidence intervals.
The output tables include a footnote indicating the confidence-interval level used.

#### Report order, precision and chart availability

The main table contains the classical ANOVA. Selecting Welch adds columns to
that table. Selected pairwise tables follow in this order: LSD, Bonferroni,
Tukey--Kramer, Games--Howell. Dunnett and Hsu MCB remain separate, independently
selected procedures; choosing all four legacy pairwise methods does not enable
them. Pair labels retain the original group order and mean difference direction.

Games--Howell includes both the confidence-level footnote and a second footnote
describing its bounded numerical availability. That second footnote occupies a
report row. Subsequent output follows the complete table, including both
footnotes, with the usual intertable gap; it does not overwrite that row.

Stored numeric p-values determine significance before display rounding. The
simultaneous CI endpoints used by comparison plots come from the numerical
result, not from parsing the formatted CI text. LSD, Bonferroni and Tukey--Kramer
retain their existing shorter CI display; Games--Howell displays more digits.
Independent implementations can differ in their last digits without changing
the underlying method. Such a difference still requires a method-specific
accuracy check; equal rounded displays alone do not establish numerical parity.

For example, groups `(1,2,3)`, `(2,3,4)` and `(5,6,7)` give classical ANOVA
`SS between = 26`, `SS within = 6`, `F = 13`, df `(2,6)`, and upper-tail
`p = 0.006591796875`. Tukey--Kramer uses all three pairs and residual df6;
its adjusted p-values are approximately `0.4827272795`, `0.006493721154`
and `0.02422905341`, in A--B, A--C, B--C order. These are simultaneous
studentized-range probabilities, not three separate unadjusted t tests.

An available numerical family can still exceed the Windows chart's readable
6000-point height limit. In that case the output identifies the chart as
unavailable while retaining all statistical comparisons and stored plot data.
No comparison is dropped to make a chart fit. See the
[large comparison plot limits](#unequal-family-execution-and-large-comparison-plots).

Below are the main statistics used (notation: group means $\bar{y}_i$, $\bar{y}_j$).

#### Fisher's LSD (pairwise t-tests using pooled MSwithin)

For each pair $(i,j)$:

$$
\Delta_{ij} = \bar y_i - \bar y_j
$$

A pooled within-group variance estimate comes from the ANOVA:

$$
MS_{\text{within}}
$$

The add-in uses a pooled standard error based on $MS_{\text{within}}$ and group sizes:

$$
SE_{ij} = \sqrt{MS_{\text{within}}\left(\frac{1}{n_i}+\frac{1}{n_j}\right)}
$$

$$
t_{ij} = \frac{\Delta_{ij}}{SE_{ij}}
$$

with $df = df_{\text{within}}$. Two-sided p-values come from the t distribution.

Bonferroni uses $p_{\text{adj}} = \min(p \cdot C, 1)$, where $C=k(k-1)/2$ is the number of pairwise comparisons (and uses $\alpha/C$ for CI cutoffs).

#### Tukey--Kramer

For each pair, the reported **SE difference** is the conventional standard error of the difference between two means:

$$
SE_{ij} =
\sqrt{MS_{\text{within}}
\left(\frac{1}{n_i}+\frac{1}{n_j}\right)}
$$

Tukey--Kramer inference uses the studentized-range distribution. The corresponding statistic is:

$$
q_{ij} =
\frac{|\Delta_{ij}|}
{SE_{ij}/\sqrt{2}}
$$

The confidence interval for the mean difference uses the studentized-range critical value $q_{1-\alpha}$:

$$
\Delta_{ij} \pm \frac{q_{1-\alpha}}{\sqrt{2}} SE_{ij}
$$

Thus, the **SE difference** displayed in the table is the ordinary pairwise standard error. The $1/\sqrt{2}$ scaling is applied when forming the studentized-range statistic and confidence interval.


#### Games--Howell (heteroscedastic)

Let $v_i = s_i^2/n_i$. Unlike pooled-variance procedures, Games--Howell uses the separate variance estimates from the two groups. The reported **SE difference** is:

$$
SE_{ij} = \sqrt{v_i + v_j}
$$

The studentized-range statistic uses $SE_{ij}/\sqrt{2}$ as its denominator:

$$
q_{ij} =
\frac{|\Delta_{ij}|}{SE_{ij}/\sqrt{2}}
=
\frac{|\Delta_{ij}|}{\sqrt{0.5(v_i+v_j)}}
$$

with Satterthwaite-style degrees of freedom:

$$
df_{ij} = \frac{(v_i + v_j)^2}{\frac{v_i^2}{n_i-1} + \frac{v_j^2}{n_j-1}}
$$

p-values are computed from the studentized range distribution using
$df_{ij}$ and $k$.

The add-in also reports a confidence interval for the mean difference:

$$
\Delta_{ij} \pm \frac{q_{1-\alpha}}{\sqrt{2}} SE_{ij}
$$

which is equivalent to:

$$
\Delta_{ij} \pm q_{1-\alpha}\sqrt{0.5(v_i + v_j)}
$$


#### Bounded calculation and unavailable Games--Howell results

The calculation uses the direct studentized-range survival probability with all
admitted groups and each pair's unrounded Welch degrees of freedom. It does not
pool variances or require the omnibus ANOVA to reject. The critical value is
pair-specific at the selected alpha; no further Bonferroni adjustment is applied.

A complete family is returned together. If Games--Howell alone cannot complete
within its supported design, work or numerical-accuracy limits, the GUI retains
the independently valid ANOVA, other selected comparisons, homogeneity tests,
descriptives and boxplot. It reports an explicit Games--Howell unavailable status
and creates no Games--Howell comparison chart or partial pair grid. A failed or
cancelled retry cannot reuse an earlier Games--Howell table or chart. Invalid
whole inputs and cancellation keep their existing failure behavior.

Supported Games--Howell designs have 2--32 groups, 2--10,001 finite observations
per group, at most 100,000 observations, and pairwise fractional degrees of
freedom in [1,10,000]. Numerical availability is also bounded. The family work
allowance scales with the number of comparisons, with a fixed maximum; the
probability and critical-value accuracy requirements are unchanged. Larger or
difficult unequal families can remain unavailable. This is a completeness
correction, not a speed or native-host certification claim.

The worksheet function retains its established selectors and output shapes.
An expected numerical/work failure returns its existing Games--Howell status
table; `ALL`/`BOTH` keep that status shape rather than returning a partial stack
of other comparisons. Unsupported designs retain the worksheet's existing
rejection behavior. Worksheet functions create no charts.

For a six-group unequal worked calculation with counts 7,7,5,7,5,5, all 15
comparisons are required. A focal comparison with difference -0.1886, SE
difference 0.03836352434 and fractional df 7.644803859 has q=6.952455032 and
adjusted p about0.01119912. Its independent 95% interval is approximately
[-0.33043848,-0.04676152], and its 97% interval is
[-0.34591057,-0.03128943]. It rejects at both .05 and .03. Another comparison
has p about0.05056274 and remains nonrejecting at either alpha; do not turn a
rounded display into a boundary decision. These numbers illustrate the
studentized-range law; use the full supplied data and original tolerances for
reproduction, not counts alone.

---

## Output

### ANOVA summary table

-   **SS**, **df**, **MS**, **F**, **P-value**: classic one-way ANOVA.
-   If **Welch's test** is enabled, additional columns are shown:
    -   **Welch DF Error**, **Welch F**, **Welch P-value**.

### Multiple comparisons tables

If selected, the following tables are printed:

-   **Fisher's LSD multiple comparisons**
-   **Bonferroni adjusted multiple comparisons**
-   **Tukey--Kramer multiple comparisons**
-   **Games--Howell multiple comparisons**

Rows are reported in natural pair-generation order. For all four procedures, the output includes the **mean difference with its confidence interval** and the **SE difference**. Fisher's LSD and Bonferroni report a t statistic, while Tukey--Kramer and Games--Howell report the studentized-range q statistic. Games--Howell also includes the comparison-specific degrees of freedom. A footnote indicates the confidence-interval level implied by the alpha setting.

### Multiple-comparison confidence-interval plots

When One-Way ANOVA is run from the graphical user interface, BESHStatNG also creates a confidence-interval plot for each selected multiple-comparison procedure.

Each plot shows:

-   a **point** at the estimated pairwise mean difference;
-   a **horizontal line** representing its confidence interval;
-   the comparison name as a **data label above the point**; and
-   a dashed vertical reference line at **zero difference**.

For the four pairwise procedures in this section, a zero-excluding interval represents the corresponding difference at that procedure’s stated level. Non-rejection is not equivalence. Read Dunnett’s stored boundary status and Hsu MCB’s constrained-bound/candidate meaning in their separate sections; do not infer those statuses from a rounded endpoint.

For Fisher's LSD the intervals are unadjusted pairwise intervals. Bonferroni uses multiplicity-adjusted intervals, while Tukey--Kramer and
Games--Howell use studentized-range simultaneous intervals. The chart title displays the confidence level actually used, so changing the global **Default alpha** setting also changes the plotted interval level.

The confidence-interval plots are generated for GUI analyses; worksheet-function output remains tabular.

### Optional diagnostics and summaries

-   **Homogeneity of variances** test results.
-   **Descriptive statistics** per group.
-   **Box and Whiskers plot**.

---

## R reference (analogous outputs)

This snippet reproduces the *main* outputs: classic one-way ANOVA, Welch ANOVA, and the post-hoc comparisons.

``` r
# Example: One-Way ANOVA (BESHStatNG example dataset)
df <- read.csv("020kruskalwalliscsv.csv")

# Convert wide -> long
long <- stack(df)
names(long) <- c("y", "group")
long$group <- factor(long$group)

# --- Classic one-way ANOVA ---
fit <- aov(y ~ group, data = long)
summary(fit)

# --- Welch ANOVA (unequal variances) ---
oneway.test(y ~ group, data = long, var.equal = FALSE)

# --- Fisher LSD (no multiplicity adjustment) ---
pairwise.t.test(long$y, long$group,
                p.adjust.method = "none",
                pool.sd = TRUE)

# --- Bonferroni-adjusted pairwise tests ---
pairwise.t.test(long$y, long$group,
                p.adjust.method = "bonferroni",
                pool.sd = TRUE)

# --- Tukey–Kramer ---
TukeyHSD(fit)

# --- Games–Howell ---
# install.packages("rstatix")
library(rstatix)
games_howell_test(long, y ~ group)
```

---

## Notes

-   **Missing values**: non-numeric and blank cells are ignored.
-   For strong non-normality or extreme outliers, consider a nonparametric alternative (e.g., Kruskal--Wallis).

## Dunnett multiple comparisons versus a prespecified control

### Simultaneous CI plot

Selecting **Dunnett (multiple comparisons vs control)** in the Windows form
automatically requests both the report and the **Dunnett simultaneous CI plot**. There is no
separate plot option. After an explicit valid control and a successful report
write, one standard Excel MCP chart is created when its inference and Windows chart data are available. No chart
is created on cancelled/declined output, write failure or unavailable geometry.
The plot uses exactly the report's stored typed result and global alpha; it does
not run a second statistical calculation. For software integrations, the Dunnett options retain
their independent, optional plot flag (default false); automatic plotting is a
Windows GUI policy.

The Windows chart uses the same Excel XY scatter mechanism as Tukey–Kramer and
the other ANOVA MCP plots, with capped horizontal custom error bars, labels above
the estimates, hidden numeric Y labels and no legend. Its title identifies
**Two-sided single-step Dunnett simultaneous** confidence intervals and the actual
confidence level. The X axis is **Treatment minus control**, in original units;
the dashed grey **No difference** reference is exactly zero.

Non-rejected rows retain dark blue circular markers. The points also carry
non-color status: **square = reject**, **circle = do not reject**, and
**diamond = numerically unresolved**. Each row label states the
stored decision; the original report supplies its boundary diagnostic. Neither
the marker nor the decision is calculated from rounded interval endpoints.
Treatment order and disambiguated treatment/control identities are retained;
long labels wrap and chart height grows with the labels. Non-rejection is not
equivalence. These are two-sided single-step familywise intervals, not individual
t intervals or mean-rank CD spans.

All endpoints and zero are included in the scale. Neither estimates nor labels
are reordered or jittered. Portable and Windows layouts support up to
20 treatment contrasts, readable dimensions through 6000 by 6000 points, and
display labels (including identity suffix) through 240 UTF-16 units. Multiline
or control-character labels and nonrepresentable axis margins produce an
explicit chart-unavailable diagnostic while retaining inference and tables.
The initial chart is placed after the written report and the newly produced
comparison/box plots, with a 24-point gap, on the actual output worksheet.
Windows uses ordinary Excel chart resizing, series, error bars and data labels;
it does not draw a stack of vector shapes or attach the old vector resize hook.
Creation/drawing/cancellation faults clean up only that newly owned Dunnett
container; pre-existing user charts/shapes are not deleted.

![Portable rendering of Dunnett simultaneous 95% confidence intervals; C is the control](../assets/images/015onewayanova/dunnett-simultaneous-ci.svg)

The illustration shows a Dunnett interval plot for one control and three treatments. The Windows chart uses the standard multiple-comparison layout described above.

### Windows selection and report

**Dunnett (multiple comparisons vs control)** starts unchecked. Select the data
using the normal one-way ANOVA input, enable Dunnett, click **Load control
choices**, explicitly choose the control from the admitted groups, then **Run**.
The three controls are part of the Windows form's Designer layout. Loading
choices does not select a control, compute inference, draw charts or write cells,
and does not require an output destination. A load first clears all old choices.
Incomplete/invalid references, failed acquisition or fewer than two admitted
nonempty finite groups leave an empty, unselected chooser with a diagnostic;
correct the inputs and retry **Load control choices**. Dunnett remains selected.
With wide/by-column data, include the control
column once in the same selected family; the chooser's admitted ordinal follows
the importer's column order. With long/by-ID data, choose the admitted group
from the existing grouping column. The existing importer alone determines
group equality, label conversion, missing-value admission and ordering.

Display labels can duplicate or be blank according to that admission policy;
the `[admitted group n]` chooser suffix and `[admitted:n]` report identity
disambiguate them. No label such as "Control", sorting rule or extreme mean
selects the control. A choice is bound to its admitted data/source snapshot.
Changing ranges, layout, labels or values requires reloading and explicitly
selecting again; stale choices and absent/ambiguous text choices fail validation
before output. Disabling Dunnett or changing input references/layout clears the
chooser; re-enabling never restores a previous control. A stale snapshot detected
at Run also clears it. All admitted groups, including the control exactly once, provide
the same ANOVA pooled error.

The existing global alpha is used. Separate Dunnett summary and numeric
comparison tables follow the existing ANOVA/post-hoc tables and precede
supplementary homogeneity/descriptive tables. The summary gives control,
family size, alpha/confidence, df/MSE, critical value/bracket and availability.
Comparison rows give identities, counts, signed difference, SE/t, adjusted p,
simultaneous endpoints, stored decision and boundary diagnostic. P-value cells
use the existing writer's presentation policy. A valid request with unavailable
numerics retains the legacy ANOVA tables and adds a diagnostic summary only.
Off preserves the old report route and UDF/export shapes. The existing native
screenshots above predate these controls and are not Dunnett screenshots.

Whole-column inputs such as `'Sheet7'!$B:$B` (group IDs) and `'Sheet7'!$A:$A`
(values), or wide `$A:$C`, are supported for both ordinary ANOVA and Dunnett.
Columns beyond Z and quoted names with escaped apostrophes follow normal Excel
input syntax. This input support does not make a full column an output anchor.
Only selected columns are searched for their last occupied row; formulas returning
empty strings count as occupied for reading, formatting alone does not. Paired
ID/value selections use one common row span and pair by worksheet row, preserving
interior missing cells before the existing admission/header rules run. Wide
groups retain independent counts. Windows **Input** defaults to **Unlimited**.
An explicitly saved cell limit still applies, and the dialog asks before analyzing
a shortened selection. The Excel worksheet grid and the selected calculation’s
requirements still apply. See [Global settings](../global-settings.md#cell-limits).

For a synthetic regression tutorial, download the [long screenshot-equivalent
data](../assets/data/015onewayanova/whole-column-long.csv) or its [wide
version](../assets/data/015onewayanova/whole-column-wide.csv). In the long version,
Value is A and Group is B, rows 1–19 including headers. Select B:B and A:A,
first run ordinary ANOVA with Dunnett off and Tukey on, then enable Dunnett,
load choices and explicitly select **Untreated** (the third group). Run at .05.
Compare with B1:B19/A1:A19: group counts are 6 each, means are 212/3, 84 and -55,
pooled residual df is 15, SSE is 306238/3 and MSE is 306238/45. The wide version
uses A:C or A1:C7 and must agree numerically. The Windows chart should have the
standard multiple-comparison appearance described above.

### Dunnett model and simultaneous inference

The **two-sided, single-step Dunnett procedure** compares the mean of every
admitted treatment with one prespecified control. Write 0 for the selected
control and $1,\ldots,k$ for the treatments. The family has $k$ null
hypotheses $H_{0i}:\mu_i-\mu_0=0$ with two-sided alternatives
$H_{1i}:\mu_i-\mu_0\ne0$. All comparisons use **treatment minus control**.
Selecting a different control changes the hypotheses, the estimates and
potentially the common critical value. Pick the control for scientific reasons
before inspecting the group means. BESHStatNG evaluates this selected family
directly without requiring a significant omnibus F test.

For group $j$, let $n_j$ be its admitted sample size and $\bar y_j$ its
sample mean. The one-way model uses independent normal errors with common
positive variance $\sigma^2$. Within each group, subtracting its own fitted
mean leaves $n_j-1$ residual degrees of freedom. Pool the sum of squared
residuals across groups and divide by their total degrees of freedom.

$$
N=\sum_{j=0}^{k}n_j,\qquad \nu=N-(k+1),\qquad
s_p^2=\mathrm{MSE}=
\frac{\sum_{j=0}^{k}\sum_{r=1}^{n_j}(y_{jr}-\bar y_j)^2}{\nu}.
$$

Independence gives mean difference variance $\sigma^2(1/n_i+1/n_0)$.
Substituting the pooled variance estimate gives

$$
d_i=\bar y_i-\bar y_0,\qquad
SE_i=s_p\sqrt{1/n_i+1/n_0},\qquad t_i=d_i/SE_i.
$$

For distinct treatments $i$ and $j$, the differences share the same control
mean with coefficient $-1$ in each contrast. Their covariance is therefore
$\sigma^2/n_0$. Dividing by the two numerator standard deviations gives the
off-diagonal correlation in the unit-diagonal scale matrix $R$.

$$
\rho_{ij}=
\frac{1/n_0}{\sqrt{(1/n_i+1/n_0)(1/n_j+1/n_0)}}.
$$

Balanced sample sizes give $\rho_{ij}=1/2$. Unequal sizes can change both
the standard errors and correlations. The worked example gives
$\rho_{AB}\approx0.492366$. The standardized normal numerators also share
one independent residual scale $s_p/\sigma=\sqrt{U/\nu}$, where
$U\sim\chi^2_\nu$. Under the joint null, $(T_1,\ldots,T_k)$ follows a
central multivariate Student $t$ with scale $R$ and common finite $\nu$.
The scale remains defined at $\nu=1,2$ when the covariance of the $t$
variables is undefined. With one contrast, the procedure reduces to the
ordinary pooled two-sided Student $t$ test. Treating the comparisons as
independent would miscalibrate their joint probability.

One common critical value $c_{1-\alpha}$, labeled **Common critical d** in
the summary, governs the whole family.

$$
\Pr\!\left(\max_{1\le i\le k}|T_i|\le c_{1-\alpha}\right)=1-\alpha,
\qquad d_i\ \pm\ c_{1-\alpha} SE_i.
$$

The procedure controls the probability of one or more false rejections in
the prespecified family at $\alpha$ under the model. The intervals cover all
the corresponding true differences together with probability $1-\alpha$.
An interval wholly above zero indicates a higher treatment mean, and one
wholly below zero indicates a lower treatment mean. The comparison table
prints the adjusted tail probability
$\Pr(\max_j |T_j|\ge |t_i|)$ as **Adjusted p (single-step)**.
The correlation matrix and confidence margins are derived quantities used
here to explain the calculation. The report prints the critical value and
its bracket, signed statistics, interval endpoints, decisions, estimated
p-value error and any boundary diagnostic.

Welch ANOVA uses separate group variances in its omnibus test. Selecting
Welch leaves Dunnett's pooled MSE and common-variance model in effect. Use
Tukey–Kramer for all pairs with a common variance and Games–Howell for
all-pairs comparisons with unequal variances. Hsu MCB addresses which groups
could be best in a selected direction. Dunnett T3 is a distinct unequal-variance
pairwise procedure. [Dunnett (1980), *Pairwise Multiple Comparisons in the Unequal Variance Case*](https://doi.org/10.1080/01621459.1980.10477552).

#### Numerical calculation and diagnostics

BESHStatNG uses the pooled MSE of the ordinary ANOVA for the same admitted
groups, checking that it agrees with their within-group sums of squares to
floating-point tolerance. With multiple contrasts, it conditions on the shared
normal control contribution and the residual scale. The treatment terms are
independent inside that conditional calculation. It accumulates the probability
that at least one absolute statistic exceeds the threshold, then integrates
over the control term and standardized log residual scale with deterministic
adaptive Gauss–Kronrod quadrature. Its reported error estimate includes an
allowance for omitted tail mass. See the underlying quadrature rule in
[QUADPACK's QK15 documentation](https://www.netlib.org/quadpack/dqk15.f).

For multiple contrasts the solver brackets the critical value between the
ordinary two-sided $t$ cutoff at $\alpha$ and the Bonferroni cutoff at
$\alpha/k$. It bisects the bracket and updates a side only when the estimated
tail and its error indicate that the target lies on the other side. The
calculation stops when the bracket is sufficiently narrow or the probability
estimate cannot safely refine it. A sufficiently narrow bracket gives its
midpoint as the stored critical value. An unresolved broad bracket or work
limit makes the numerical family unavailable.

An unrounded, strict $|t_i|>c_{1-\alpha}$ governs the stored decision.
Equality does not reject. A row is flagged when the statistic lies within
the critical bracket, when the p-value error covers alpha, or when the
p-value or interval test disagrees with that stored decision. Read the
boundary diagnostic whenever present. A rounded endpoint can appear to
touch zero even when the unrounded interval excludes it.

The bounded numerical domain is 1--20 treatment contrasts, residual df
1--1,000,000, positive integer counts with treatment/control ratios between
1/10,000 and 10,000, and alpha 0.000001--0.5. These software limits describe
the accepted inputs to the numerical routine. Zero pooled variance,
insufficient residual df and nonfinite quantities preclude Dunnett inference.
Core accepts a singleton with zero within-group SSE if the admitted family
has positive residual df and MSE. The Office grouped ANOVA parser requires
at least two admitted observations in each group. Blank observations are
removed under the host's ordinary admission rules, and the final counts
enter both the pooled error and the contrast standard errors. An absent
or stale control stops validation before output.

For a very small probability, the calculation can narrow the range
of possible values using the joint probabilities of contrasts that share the
control. The report then gives a value inside that range and its numerical
uncertainty. If a valid result cannot be obtained for the whole family, the
critical value and its bracket are blank and the chart is omitted. The ordinary
ANOVA results remain available. Check the control choice, group sizes and pooled
error variance if the comparisons are unavailable.

The method follows [Dunnett (1955), *A Multiple Comparison Procedure for Comparing Several Treatments with a Control*](https://doi.org/10.1080/01621459.1955.10501294).

### Reproducible unequal-n example

Use groups A=[11,12,13,14], **C=[8,9,10,11,12]** (control),
B=[7,8,9,10,11,12], D=[13,14,15,16,17,18,19].
The admitted order is A,C,B,D; the control is deliberately not first.
Residual df=18, SSE=60.5 and MSE=3.36111111111111.
Executed independent base-R direct-radius quadrature gives d=2.55726956849
at alpha=.05:

| Treatment | Difference | SE | Adjusted p | Simultaneous lower | Simultaneous upper | Decision |
|---|---:|---:|---:|---:|---:|---|
| A | 2.5 | 1.22983738762 | .136056477208 | -.64502572556 | 5.64502572556 | Do not reject |
| B | -.5 | 1.11013846317 | .940489978730 | -3.33892330867 | 2.33892330867 | Do not reject |
| D | 6 | 1.07349008024 | .0000747700748703 | 3.25479648572 | 8.74520351428 | Reject |

At alpha=.01 the common d is 3.32657010776 (see the reproducible reference
outputs for full precision). Non-rejection does not establish equivalence.
The independent standard-library Python reference uses fixed-order
Gauss-Legendre radius quadrature with order refinement; production uses adaptive
Gauss-Kronrod quadrature in standardized log radius.

Downloads:

- [Wide/by-column CSV, including control once](../assets/data/015onewayanova/dunnett-wide.csv)
- [Long/by-ID CSV](../assets/data/015onewayanova/dunnett-long.csv)
- [Executed base-R reference table at .05 and .01](../assets/data/015onewayanova/dunnett-reference.csv)
- [Base-R reference script](../assets/data/015onewayanova/dunnett-reference.R)
- [Python standard-library reference script](../assets/data/015onewayanova/dunnett-reference.py)
- [Frozen reference inputs and budgets](../assets/data/015onewayanova/dunnett-prespecified.json)

For the Windows tutorial, open either dataset, select the normal wide columns
or long grouping/value columns, enable Dunnett, load choices and select **C
[admitted group 2]** explicitly. Choose the output destination and Run at global
alpha .05 (repeat at .01). The report and available simultaneous CI chart are
requested together; no separate plot checkbox is present. Check the signed
estimates and intervals against the table above and the .01 reference download.

To reproduce from the repository with existing installed tools, first set
process `TEMP`, `TMP` and `TMPDIR` to an existing repository-local scratch
directory. Run `Rscript --vanilla <downloaded R script> <repo-local output.csv>`
and `python -B <downloaded Python script> --output-directory <repo-local output>`.
Keep the JSON beside the Python script. No optional package is needed. The R
script independently fits `aov`, constructs raw group summaries, and integrates
direct tails with reported outer quadrature error and inner tolerance. Python
independently constructs raw summaries and compares fixed orders 24 and 48.
Refinement evidence and estimated error are separated from candidate discrepancy;
neither a rounded zero nor stochastic-package variation is an exact reference.

Reference specifications: [Dunnett (1955)](https://doi.org/10.1080/01621459.1955.10501294),
[SciPy Dunnett](https://docs.scipy.org/doc/scipy/reference/generated/scipy.stats.dunnett.html),
[R multcomp](https://cran.r-project.org/web/packages/multcomp/refman/multcomp.html),
[R mvtnorm](https://cran.r-project.org/web/packages/mvtnorm/refman/mvtnorm.html).
Optional reference packages are test tools only, never runtime dependencies.

## Hsu multiple comparisons with the best (MCB)

Hsu MCB uses independent normal one-way groups with one common positive
within-group variance. It uses every admitted group's residual SSE and the same
ANOVA pooled MSE and finite residual df. It requires no omnibus rejection.
Choose **Highest mean is best** or **Lowest mean is best** before analysis.
This is single-step **constrained** MCB, with candidate-specific one-sided
calibration and an explicit unequal-n partition projection. It is not Dunnett
with the observed winner chosen as control, Tukey, Welch, a stepwise method or
unconstrained MCB. Paired/repeated, nested, ANCOVA and unequal-variance models
are outside this method. No adjusted p-value, nonlinear-estimand SE or ordinary
interval-excludes-zero rejection is reported.

There is one row for **every** group, including each observed best. Its signed
estimate is its mean minus the best mean among the **other** groups. Highest
positive / lowest negative is favorable. Exact tied references retain all their
stable identities; duplicate or blank display labels do not merge groups.
Near ties use unrounded values without an epsilon tie rule.

For each possible population best b, calibrate d_b from the **one-sided**
maximum of its finite-df, common-denominator Student t contrasts at alpha.
The off-diagonal t scale-matrix entry for competitors i,j is
`(1/n_b)/sqrt((1/n_i+1/n_b)*(1/n_j+1/n_b))`. At df 1 or 2 this scale entry does not assert that Pearson covariance exists.
Balanced counts give .5 and
identical criticals; unequal counts use a separate count-signature calibration.
For two groups this is `t(1-alpha,df)`, including zero at alpha=.5.
The numerical implementation encloses that Student target using direct upper
tails and a 5e-9 relative computational allowance, then uses its resolved upper
critical endpoint. This small numerical conservatism is not an extra family
correction. It covers the observed high-df special-function rounding in the
independent checks; neither it nor the other estimated errors is a formal
integration certificate. Alpha=.5 remains exactly zero for two groups. Any
unresolved Student bracket is explicitly unavailable, with no zero/normal
fallback. [Direct upper-tail R qt/pt script](../assets/data/015onewayanova/hsu-mcb/student-reference.R)
and [seven fixed reference cases](../assets/data/015onewayanova/hsu-mcb/student-reference.csv)
include df 1,2,4,1,000,000 and the supported endpoint alpha.


With y_i=s*mean_i (s=1 highest, s=-1 lowest), define
`H_bj=y_b-y_j+d_b*sqrt(MSE*(1/n_b+1/n_j))`, `m_b=min(H_bj)` over j!=b.
Retain partition b when m_b>=0. In each retained partition the oriented true
gaps independently range from zero to H_bj. Project their union: internal
`L_i=min({0} union {-H_bi: retained b!=i})`,
`U_i=m_i` if i is retained, otherwise zero. Lowest-is-best reflects this as
`[-U_i,-L_i]` in original units. Unequal-size bounds may be asymmetric and a
partition other than the observed best may drive a bound. Audit fields retain
candidate critical brackets and the identities driving each endpoint.

For a fixed true best b, the pivotal event `T_j<=d_b` implies
`0<=true_gap_j<=H_bj`. Its probability is 1-alpha; that one partition contains
the true mean vector, so projecting the union covers all row targets
simultaneously at least 1-alpha. There is no extra Bonferroni factor across
candidate partitions. For nonnegative population gaps the rejection statistic
is coordinatewise no greater than its all-equal-gap value: this is the
least-favorable configuration. In balanced samples the projection reduces to
`[min(0,e-d*sqrt(2*MSE/n)), max(0,e+d*sqrt(2*MSE/n))]` internally.

**Every constrained interval contains zero.** Zero is an informative weak
directional endpoint, not evidence of equivalence, strict superiority or an
ordinary nonsignificant two-sided CI. Candidate membership uses the stored
unrounded partition margin. Exact zero remains retained. A critical-bracket
sign ambiguity is marked as a conservatively retained numerical boundary.
An only-retained candidate is not proof of a strictly unique population best
or a positive minimum advantage. With tied true bests the guarantee covers the
mean vector and retention of a designated true best; it does not promise
simultaneous retention of every tied best.

### Windows selection and report workflow

Select the normal long/by-ID or wide/by-column data ranges. Bounded and
whole-column references preserve worksheet row identities and use the same header
and missing-value rules. Windows uses the [Input limit](../global-settings.md#cell-limits)
saved in Options. The default is **Unlimited**.
MCB has **no control loader**. On Options enable **Hsu MCB** (initially off),
then explicitly use the visible **Highest mean is best** default or change to
**Lowest mean is best**. Direction is disabled when MCB is off. No computation
occurs when toggling or changing direction. The global analysis alpha is captured
once at Run. Dunnett's independent explicit control chooser remains required
only when Dunnett is enabled. Neither, either or both methods can be requested.

One admitted snapshot and one ANOVA calculation supply the optional methods.
Separate MCB summary, bound and calibration-audit tables follow any Dunnett tables
and precede descriptive/homogeneity/box supplements. Every group has an
identity-qualified row, count/mean, all tied best-other references, original-unit
estimate and bounds, candidate status and observed-best indication. Observed
best and best-other ties use the means of the stored observations. Equal
displayed means can still have a nonzero contrast. Candidate status uses the
unrounded partition margin. Critical brackets and bound-driving IDs appear in
the audit table. There is no
new UDF or changed UDF spill. Invalid enabled direction/alpha is validated before
output; numerical unavailability retains valid legacy and Dunnett sections.
The existing cancellable worker/lifecycle path applies even when MCB alone is
enabled; a changed document or cancellation prevents stale output.

### Automatic standard MCP bound chart

Enabling Hsu MCB requests its chart automatically on a successful available
Windows Run. There is **no separate plot checkbox**. It uses the same standard
Excel XY scatter/error-bar mechanism as Tukey and Dunnett: dark-blue circular
estimates, capped horizontal custom errors, labels above estimates, hidden
numeric Y labels, dashed grey vertical zero reference and no legend clutter.
The title states Hsu MCB, actual simultaneous confidence and highest/lowest
direction; the horizontal axis is **Mean minus best of other means**, in the
original units. Every admitted group is plotted, including observed best/ties.
Labels include stable identities, `vs best of others` and candidate status;
the report lists every tied reference explicitly.

The asymmetric errors are exactly `upper-estimate` and `estimate-lower` from
the same stored result used by the table. Zero-length intervals and zero error
amounts are intentional. The zero line and all endpoints are in the axis domain.
There is no symmetric substitute, value jitter, selected-best t interval,
zero-exclusion significance marker or inference from rounded text. Highest
positive / lowest negative is favorable; a weak zero endpoint does not prove
strict superiority, uniqueness or equivalence.

The report writer and overwrite decision complete before chart creation.
The bound chart follows existing comparison charts, Dunnett and box extents
with a 24-point gap, on the actual output worksheet and origin. Cancellation
or a drawing fault removes only the newly owned incomplete chart. Declined or
failed output creates no chart. Existing charts remain. Standard Excel chart
resizing applies; no vector redraw surface is active for MCB.

The portable spec and Windows adapter support up to 20 rows, labels/identities
of 240 UTF-16 units (valid Unicode, no control characters) and dimensions at
most 6000 points. Unrepresentable numeric axes/errors or labels produce an
explicit chart-only diagnostic while retaining available tables. Portable spec
availability means it can be rendered; it does not claim a native chart was
drawn. Common programmatic `SimultaneousBoundPlot` defaults false and remains
independently selectable. Windows GUI policy requests it automatically.

![Portable highest-is-best MCB bound illustration](../assets/images/015onewayanova/hsu-mcb-high.svg)

The illustration shows how the bound chart reads for the selected direction. See the [lowest-is-best illustration](../assets/images/015onewayanova/hsu-mcb-low.svg) for the other direction. The standard editable chart is a Windows option.

### Numerical limits and reproducible MCB examples

The initial engineering domain is 2--20 admitted groups, df 1--1,000,000,
count ratios through 1:10,000 and alpha 0.000001--.5. Singletons have zero
within SSE when admitted; legacy admission is unchanged. Zero pooled variance,
invalid identities/summaries, overflow, unresolved integration/brackets or
exhausted work/time return an explicit unavailable whole family, preserving
other ANOVA results. Cancellation propagates. Defaults cap each distinct
calibration at 64 million checked evaluations, the family at 256 million and
elapsed time at 300 seconds. Identical candidate-count signatures share work
only within that invocation. These are bounded software checks, not universal
multivariate-t certification. The conservative resolved upper critical bracket
constructs bounds; integration error estimates are computational diagnostics,
not formal integration confidence bounds. The two-sided Dunnett solver is
unchanged; MCB uses a separate one-sided specialization.

Balanced example A=[1,2,3], B=[2,3,4], C=[6,7,8],
D=[6.25,7.25,8.25] has means 2,3,7,7.25; SSE=8, df=8, MSE=1.
At alpha=.05 its common one-sided critical is 2.41645520692145; at .01 it
is 3.50927427070044 (independent base-R reference). C/D are near best.
The exact-tie example replaces D by [6,7,8].

Unequal example A=[11,12,13,14], B=[7,8,9,10,11,12],
C=[8,9,10,11,12], D=[13,14,15,16,17,18,19] has df=18,
SSE=60.5 and MSE=60.5/18. There are four rows and **no control**.
Reference IDs g0–g3 correspond to A–D in the downloadable worksheets.
The downloadable reference contains both directions and alpha .05/.01,
including every bound, retained status, tied reference and endpoint driver.
Criticals and endpoints are derived independently from raw input, not from the
production result. The explicitly elected unequal-size construction need not
match proprietary variants.


Independent unequal-size reference at alpha .05 (original units):

| Direction | Group | Estimate | Lower | Upper | Candidate |
|---|---|---:|---:|---:|---|
| Highest | A | -3.5 | -6.06231453 | 0 | Excluded |
| Highest | B | -6.5 | -8.77437537 | 0 | Excluded |
| Highest | C | -6 | -8.39371099 | 0 | Excluded |
| Highest | D | 3.5 | 0 | 6.06231453 | Retained |
| Lowest | A | 3 | 0 | 5.62444479 | Excluded |
| Lowest | B | -0.5 | -2.96194744 | 1.94323814 | Retained |
| Lowest | C | 0.5 | -1.94323814 | 2.96194744 | Retained |
| Lowest | D | 6.5 | 0 | 8.76198693 | Excluded |

The full-precision .01 rows and calibration/driver audit are in the downloads.

Downloads (portable data/reference evidence):

- [Balanced long CSV](../assets/data/015onewayanova/hsu-mcb/balanced-long.csv), [wide CSV](../assets/data/015onewayanova/hsu-mcb/balanced-wide.csv)
- [Unequal long CSV](../assets/data/015onewayanova/hsu-mcb/unequal-long.csv), [wide CSV](../assets/data/015onewayanova/hsu-mcb/unequal-wide.csv)
- [Independent .05/.01 reference rows](../assets/data/015onewayanova/hsu-mcb/r-rows.csv), [candidate calibrations](../assets/data/015onewayanova/hsu-mcb/r-calibrations.csv)
- [Base-R reference](../assets/data/015onewayanova/hsu-mcb/reference.R), [Python stdlib reference](../assets/data/015onewayanova/hsu-mcb/reference.py)
- [Raw reference inputs](../assets/data/015onewayanova/hsu-mcb/raw-inputs.csv), [probability inputs](../assets/data/015onewayanova/hsu-mcb/probability-inputs.csv), [frozen budgets](../assets/data/015onewayanova/hsu-mcb/prespecified.json)

To reproduce, create a repository-local output directory with a `verification`
subdirectory and put raw-inputs.csv/probability-inputs.csv there. Put the frozen
prespecified.json in its verification subdirectory. Set TEMP/TMP/TMPDIR to a local
scratch directory. Run `Rscript --vanilla reference.R <output-directory>` and
`python -B reference.py <output-directory>`. Both scripts write only below that
directory. R independently fits lm and uses adaptive linear-radius integration;
Python uses fixed Gauss-Legendre refinement and an independent inverse. Production
uses adaptive standardized log-radius quadrature. Reference uncertainty remains
separate from candidate discrepancy. Optional packages are never installed or
runtime dependencies.

References: [Hsu (1984), constrained simultaneous intervals](https://doi.org/10.1214/aos/1176346732),
[Hsu (1996), Multiple Comparisons, Chapter 4, constrained MCB §4.1](https://api.pageplace.de/preview/DT0400.9781482221275_A38306808/preview-9781482221275_A38306808.pdf),
[Hsu handbook §§1.2.2--1.2.4 and balanced equation (1.7)](https://www.asc.ohio-state.edu/hsu.1/PartitioningChapter_September2020_Handbook_Multiple_Comparisons.pdf),
[Minitab balanced MCB formulas](https://support.minitab.com/en-us/minitab/help-and-how-to/statistical-modeling/anova/how-to/one-way-anova/methods-and-formulas/multiple-comparisons/).
The handbook supports the partitioning semantics; the unequal-size gap-box
projection above specifies this implementation precisely.

## Numerical performance and repeated analyses

Dunnett and Hsu MCB retain their finite-df definitions, accuracy budgets and
supported domains. Dunnett admits 2--21 groups, Hsu 2--20; both require positive
finite pooled variance, residual df 1--1,000,000 and alpha 0.000001--0.5. Counts
remain subject to the existing ratio limit of 10,000 (treatment/control for
Dunnett, largest/smallest for Hsu). Singleton groups require zero within-group
SSE. Unsupported or unresolved families remain unavailable as a whole.

Numerical execution reuses constant coefficient storage and a bounded,
process-local cache of completed critical calibrations. Repeated analyses with
the exact same counts, df and alpha can reuse a bracket while changed means and
variance still produce fresh contrasts, adjusted p-values, candidate partitions
and bounds. Hsu's direction affects projection, so highest/lowest analyses can
share calibration without choosing an observed winner. Control selection and
original group identities remain explicit. Cache entries contain no data,
labels or workbook identity, and nondefault numerical budgets bypass reuse.

Reported work/reuse/elapsed values describe the current execution and may
decrease on repeated designs; statistical values and decisions retain their
meaning. Warm runs may finish promptly. Active numerical work retains existing
cooperative cancellation and all-or-unavailable behavior. Cold unequal designs
can remain expensive, and Dunnett still evaluates distinct observed statistics.
Allow extra calculation time for large unequal groups. Read the availability message and any completed report tables before interpreting a comparison.

## References

-   Welch B.L. (1951) On the Comparison of Several Mean Values: An Alternative Approach. Biometrika 38(3/4), 330-336.

## See also

-   [Kruskal--Wallis](kruskal-wallis-test.md)
-   [Unpaired t-test](unpaired-two-sample-t-tests.md)
-   [Home](../index.md)


## Optional Cochran C variance-outlier report and point plot

The shared **Homogeneity of Variances** group adds **Cochran C / variance outlier**, initially unchecked, only for independent one-way ANOVA and standalone Homogeneity of Variance. It requires equal admitted n≥2 and independent normal groups under the common-variance null. ANOVA, Welch, all existing posthocs, Dunnett and Hsu MCB keep their existing choices/results. One admitted snapshot yields one Cochran result; its separate summary/group tables and automatic marker-only variance plot use the same exact stored values. No control is selected for Cochran C. The existing global captured alpha is shown in its report and threshold legend. Unequal n/all-zero/unresolved data show an unavailable Cochran summary and no Cochran chart, retaining valid other sections. There is no separate plot checkbox or new UDF.

See [Cochran C assumptions and GEAR.DAT worked example](homogeneity-of-variance.md#cochran-c-variance-outlier-test) and [point-plot interpretation](homogeneity-of-variance.md#cochran-c-selection-and-variance-point-plot). The solid overall full-sample variance line is descriptive and differs from pooled MSE; the dashed Ccrit×sum(group variances) line is inferential. The p value is a conservative upper bound below C=.5; exact/disjoint and critical calibration are labelled separately. Stored strict C>Ccrit governs maximum flags, never display rounding or crossing the descriptive line. No deletion or non-rejection-as-homogeneity claim. The chart follows report/other MCP/box extents with a 24-point gap and ordinary Excel resizing.

## Chart meaning and access

Dunnett charts use treatment minus the selected control, two-sided single-step simultaneous intervals and the captured alpha. Square, circle and diamond markers identify the stored reject, do-not-reject and numerically unresolved statuses; the row text gives the decision too. Zero is the no-difference reference. Hsu MCB uses the selected highest/lowest direction and mean minus the best of the other means; its simultaneous constrained zero endpoints are weak bounds, not equivalence or ordinary zero-exclusion significance. Neither chart recomputes a decision from rounded endpoints. Duplicate legacy post-hoc display names retain their original group identities. See [chart descriptions and host limits](../implementation-notes.md#chart-descriptions-and-host-limits).

### Unequal-family execution and large comparison plots

The GH default now evaluates an equivalent positive normal-range-density /
chi-square defining integral. It retains all groups, each unrounded fractional
Welch df, direct adjusted survival probabilities, pair-specific criticals and
signed confidence intervals. Request-local reuse saves repeated density work;
it never reuses prior means, probabilities or decisions between analyses.
Changing data always produces a fresh family. Small ranges, extreme tails and
unresolved numerical boundaries retain the original integration. The supported
domain,500k individual limit,32m maximum family allowance and numerical-accuracy
requirements are unchanged. Some extreme designs can still be unavailable.

The worked unequal-family examples cover 15, 20 and 32 groups. For very large families, allow extra time and read the complete comparisons table if its chart is unavailable.

The existing native chart height limit is6000points:105pairs fit, whereas190
and496pair automatic charts are declined with an explicit chart warning. Full
statistical tables and stored plot data remain available; no comparisons are
dropped. Other valid requested charts retain their existing lifecycle. Distinguish
this chart-only warning from a genuinely unavailable GH numerical family.
