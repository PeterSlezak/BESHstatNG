# Kaplan-Meier Plot

**Includes:** Kaplan–Meier survival estimate, optional pointwise confidence limits at a user-selected level (default 95%), optional detailed tabular curve output, weighted log-rank tests, hazard ratio (2 groups), Brookmeyer–Crowley median CI and median-equality test, fixed-time comparisons.
**Purpose:** Plot survival over time and summarize survival probabilities (with censoring) for one or multiple groups.

## Office add-in availability

The Office development add-in opens **Kaplan–Meier** from **Analyse → Survival**.
Choose time and status columns from the same worksheet and optionally add a group
column. Use **1 = event, 0 = censored** and finite, nonnegative time, including zero.
Select whether the ranges include headers. Columns align by physical worksheet row,
and the report identifies omitted rows. The Office editor uses exact status codes.

Select **Run** to inspect the shared survival tables and curve. The curve displays
steps at the recorded times and marks censors at the post-event probability when
events and censors coincide. Select **Write results**, inspect the indicated cells
and drawing placement, then confirm. You can change the worksheet or anchor after
the calculation. In supported destinations Excel creates an editable XY chart
using the prepared step vertices. Censor marks and confidence limits share their
group's color. Each group has one legend entry when the legend is enabled.
The title can be hidden independently.

Keep the chart data cells to preserve the series links. Headings and padding
count against the Output limit. If a chart is unavailable, you can allow a
static worksheet image or write the tables alone. The Office pane preview
uses SVG and the optional worksheet image uses PNG. Both use the same
prepared steps, censor positions and separate confidence runs. A gap in a
confidence limit stays open. Long legend entries can wrap. Increase the Output limit
or change the destination, then write again to reuse the result. Inspect the
status for each chart if the report contains more than one.

For a short check, use time, status and group columns. Enter (0, 0), (0, 1),
(0, 1), (4, 0), (5, 0) and (6, 1) for group Ž. Enter (0, 0), (1, 1),
(4, 1), (5, 0) and (6, 1) for group A. Enable censor marks and the legend.
The Ž curve drops to 2/3 at zero and the time-zero censor sits at that
post-event value. Hiding the title keeps both group legend entries visible.

### Worked single-group curve

Paste these two columns, select headers and assign the **Time** and **Status**
roles. Leave group empty. The detailed table is optional.

```text
Time	Status
1	1
1	0
3	1
3	1
5	0
```

Just before time 1 all five participants are at risk. The event reduces survival
to 4/5 and the censor mark appears at `(1, 4/5)`. Three participants are at risk
immediately before time 3. Two fail at that time, taking survival to
`(4/5) × (1 − 2/3) = 4/15`. The curve stays at 4/15 until time 5, where the
last participant is censored at `(5, 4/15)`. The points of each drop have the
same time coordinate. With **Plot confidence intervals** enabled, the available
pointwise log-log limits follow Greenwood uncertainty and the selected alpha.
Where the transformation is undefined, including survival 0 or 1, the affected
limit is absent and the survival curve remains visible.

See [worksheet chart availability and recovery](../implementation-status.md#interrupted-worksheet-writes)
for interrupted writes. The screenshots below show the Windows Excel-DNA dialog.

Office reports the native first-crossing median when the crossing is determinate.
A blank estimate can indicate an unreached median or rounding ambiguity near 0.5.
Available confidence limits are reported independently. The explanatory notes
identify withheld comparisons and limits.

### Zápis grafu v Office

Po výpočte vyberte **Zapísať výsledky**. Upraviteľný graf zachováva skoky kriviek,
značky cenzorovania a hranice spoľahlivosti. Pomocné bunky patria do limitu
výstupu a obsahujú hodnoty prepojené s grafom. Keď upraviteľný graf nie je
dostupný, môžete povoliť statický obrázok alebo zapísať tabuľky. Ak sa zápis
preruší, skontrolujte hárok a zachovajte údaje prepojené so zostávajúcimi grafmi.

## Input and output compatibility notes

Use **0 = censored, 1 = event** with finite, nonnegative times. Omitting Group ID
creates one curve labelled `0`. Group labels retain their first-seen order and case;
strata are selected through the [Logrank Test](logrank-test.md) dialog. The existing
multi-area importer aligns selected columns by physical worksheet row and excludes
incomplete rows. Raw worksheet-function arrays do not establish physical coordinates.

Median survival and its Brookmeyer-Crowley interval are always requested by the
Windows dialog. Detailed tables, equality of medians and fixed-time comparisons are
separate options. Equality of medians requires multiple groups; fixed-time comparison
requires exactly two. The two-group wrapper retains a heading-only fixed-time table
when that calculation is unchecked. The completed output places tables above the Excel plot.
Plot CI and legend default on, title display off, and X-axis units to days. Alpha
starts from the application preference (otherwise .05).

Enter binary status explicitly: the existing GUI integer conversion can round
fractional values, while worksheet helpers can truncate them. These permissive legacy
conversions are not supported event coding. Portable diagnostics identify such values
without introducing a new Windows refusal. Undefined medians/limits remain undefined.
A group with no censored observations has no censor marks. Check the event and censor counts in the output if you expected marks on the curve.

Survival curves start at the synthetic origin `(0,1)` and retain each pre/post-event
step at its actual time, including time zero and repeated times. Confidence-limit
coordinates align with their survival-time slots; an extra input-time entry does
not create an unmatched trailing zero vertex. A censor tied with one or more events
is marked at that group's **post-event** survival probability. For example, times
`[0.5,1,1,2]` with status `[1,1,0,0]` give censor marks `(1,0.5)` and `(2,0.5)`.
No observation or physical worksheet-row identity is inferred from a chart slot.

After destination checks and overwrite consent, the dialog creates its provisional
chart before writing tables, then moves that same chart below the completed report
with 24-point spacing and its original dimensions. Decline creates no chart.
Cancellation or a report failure removes only the owned provisional chart; any
already written report cells are not described as an atomic rollback. A chart-only
failure retains valid tables and reports that the chart was unavailable. Existing
charts are preserved. A source change while calculation/output preparation is in
progress requires a fresh run. New Worksheet uses the selected data workbook;
New Workbook does not consult the disabled output reference. An explicit range
retains its selected workbook and sheet, even when another workbook becomes active.


---

## Overview

BESHStatNG implements Kaplan–Meier (KM) survival curves for one or multiple groups and can additionally compute:

- **Pointwise confidence limits at a user-selected level** using a transformation method (default 95%),
- **Log-rank / weighted log-rank tests** (logrank, Gehan–Breslow, Tarone–Ware, Peto–Peto, Modified Peto–Peto),
- **Median survival time** with a Brookmeyer–Crowley style confidence interval,
- **Test for equality of medians** (Brookmeyer–Crowley median test as implemented),
- **Comparison of curves at fixed time points** via a log(−log) transform test at each event time,
- **Tabular KM output** (time, at risk, S(t), SE, confidence limits) suitable for reporting.

---

## Example dataset

In the screenshots, the first 3 columns from this file were used:

- **TIME** (survival time)
- **Censorship** (1 = event, 0 = censored)
- **SEX** (group indicator)

Download:

- [033cox.csv](../assets/data/033cox/033cox.csv)

---

## Screenshots


### Input tab
![KM – Input tab](../assets/images/009kmplot/009kmplot_inputs.png)

### Options tab (KM + outputs)
![KM – Options (KM + outputs)](../assets/images/009kmplot/009kmplot_kmoptions.png)

### Options tab (log-rank weights)
![KM – Options (log-rank weights)](../assets/images/009kmplot/009kmplot_logrankoptions.png)

### Results (summary tables + plot)
![KM – Results summary + plot](../assets/images/009kmplot/009kmplot_results1.png)

### Results (detailed KM table)
![KM – Detailed survival table](../assets/images/009kmplot/009kmplot_results2.png)

---

## When to use it

Use Kaplan–Meier when you have **time-to-event** data with possible **right censoring**, e.g.:

- time to death, relapse, failure, discharge,
- subjects that have not yet experienced the event by the end of follow-up.

Requirements:

- time values must be numeric and non-negative,
- censorship indicator must be **0/1** (BESHStatNG expects **1 = event**, **0 = censored**),
- group variable is optional, but required for curve comparisons.

---

## Inputs in Excel

### Survival times
A single column range with survival times:

- Example: `'033cox'!$A:$A`

### Censorship indicator
A single column range with 0/1:

- 1 = event occurred
- 0 = censored

Example: `'033cox'!$B:$B`

### Group ID (optional)
A single column range identifying groups (e.g., SEX = 1/2):

Example: `'033cox'!$C:$C`

If Group ID is omitted, BESHStatNG fits **one KM curve**.

### Output destination
- Output range (current sheet)
- New worksheet
- New workbook

---

## Steps in the add-in

1. Ribbon: **BESH Stat NG → Analyse → Graphics → Kaplan-Meier Plot**
2. In **Input**:
   - Select **Survival Times**
   - Select **Censorship indicator**
   - Optionally select **Group ID**
3. In **Options**:
   - Choose which outputs to compute
   - Set plot options (title, pointwise confidence limits, legend)
   - Set **Alpha** for confidence intervals and the 2-group hazard-ratio interval
4. In **Options (Log-Rank Weights)**:
   - Choose weighting scheme for the log-rank test
5. Click **Compute**

---

## What it does (math and implementation details)

### A) Kaplan–Meier estimator

Let event times be ordered: \( t_1 < t_2 < \dots \).  
At each event time \(t_j\):

- \(n_j\) = number **at risk just before** \(t_j\)
- \(d_j\) = number of **events** at \(t_j\)

Kaplan–Meier survival estimate:

$$
\hat{S}(t) = \prod_{t_j \le t}\left(1 - \frac{d_j}{n_j}\right)
$$

**Ties:** internally records are sorted by time; at tied times, **events are processed before censoring**.

---

### B) Greenwood standard error

Greenwood variance estimate:

$$
\mathrm{Var}\left[\hat{S}(t)\right]
=
\hat{S}(t)^2
\sum_{t_j \le t}
\frac{d_j}{n_j\,(n_j-d_j)}
$$

Standard error:

$$
\mathrm{SE}\left[\hat{S}(t)\right]
=
\sqrt{\mathrm{Var}\left[\hat{S}(t)\right]}
$$

BESHStatNG reports **SE(S)** and also uses it in multiple downstream computations.

---

### C) Pointwise confidence limits at level \(1-\alpha\)

BESHStatNG uses a **transformation method** based on a “log-SE” quantity computed cumulatively:

$$
\mathrm{logSE}(t)
=
\frac{
\sqrt{\sum_{t_j \le t}\frac{d_j}{n_j(n_j-d_j)}}
}{
-\sum_{t_j \le t}\log\!\left(\frac{n_j-d_j}{n_j}\right)
}
$$

Then the confidence limits are computed as:

$$
\mathrm{LCL}(t) = \hat{S}(t)^{\exp\left(z_{1-\alpha/2}\,\mathrm{logSE}(t)\right)}
$$

$$
\mathrm{UCL}(t) = \hat{S}(t)^{\exp\left(-z_{1-\alpha/2}\,\mathrm{logSE}(t)\right)}
$$

where \(z_{1-\alpha/2}\) is the two-sided standard normal critical value.

In the current dialog, **Alpha** is user-selectable and starts from the saved **Default alpha** preference (otherwise 0.05). At \(\alpha=0.05\), the limits are 95% pointwise limits at each time, not a simultaneous 95% band over the whole curve.

This matches the confidence-limit curves shown as dashed lines in the chart output.

---

### D) Median survival time and confidence interval

**Median survival time** is taken as the **first time** where:

$$
\hat{S}(t) \le 0.5
$$

BESHStatNG then uses the standardized quantity at event times:

$$
Z(t) = \frac{\hat{S}(t) - 0.5}{\mathrm{SE}(\hat{S}(t))}
$$

and uses threshold crossings at \(\pm z_{1-\alpha/2}\) to determine confidence-limit bounds.

The same selected **Alpha** supplies the median interval. It starts from the saved Default alpha preference (otherwise 0.05); at 0.05 the stated median confidence level is 95%.

If the curve never drops below 0.5, BESHStatNG reports **#N/A** (median not reached).

**Step-function reporting note:** KM curves are step functions. For the upper confidence limit, the “right-edge plateau” is used, so the reported CI time corresponds to the **largest time on the plateau** (same survival level). For the lower confidence limit, the left edge of the step is reported.

---

### E) Test for equality of medians (optional)

When enabled, BESHStatNG computes a multi-group test based on Brookmeyer–Crowley methodology using the pooled KM median and group-wise pseudo-count construction, returning a chi-square statistic and p-value.

(If you only need curve comparison, use the log-rank test: [Logrank Test](logrank-test.md).)

---

### F) Hazard ratio (2-group case)

When there are exactly **two groups**, BESHStatNG reports an **O/E log-rank style hazard ratio**, consistent with software that reports O/E-based HR.

See details and formulas here: **[Logrank Test](logrank-test.md)**

---

### G) Comparison of curves at fixed time points (2 groups)

BESHStatNG compares the two curves at each distinct event time \(t\) using a **log(−log)** transform:

Define:

$$
g(S) = \log\!\big(-\log(S)\big)
$$

Using Greenwood SE, define the relative variance term:

$$
R(S) = \left(\frac{\mathrm{SE}(S)}{S}\right)^2
$$

Delta-method variance for \(g(S)\) used in BESHStatNG:

$$
\mathrm{Var}\big(g(S)\big) \approx \frac{R(S)}{\left(\log(S)\right)^2}
$$

Then at each valid time \(t\) (where both groups have defined \(S(t)\) and SE):

$$
\chi^2(t) =
\frac{\left[g(S_1(t)) - g(S_2(t))\right]^2}
{
\mathrm{Var}(g(S_1(t))) + \mathrm{Var}(g(S_2(t)))
}
$$

with p-value from \(\chi^2\) distribution with 1 df:

$$
p(t) = 1 - F_{\chi^2(1)}(\chi^2(t))
$$

The output table also reports the raw difference:

$$
S_1(t) - S_2(t)
$$

**Note:** No multiple-testing correction is applied across time points (exploratory output).

---

## Options (what each checkbox does)

### KM Options
- **Detailed Survival Curve Output**  
  Writes a long table for each group containing time, at risk, \(S(t)\), SE, and confidence limits at the selected level.

- **Compare of Survival Curves at a Fixed Time Point (No Groups = 2)**  
  Produces the fixed-time comparison table described above.

- **Test for Equality of Medians**  
  Runs the Brookmeyer–Crowley median test and outputs Chi2/df/p-value.

- **Alpha**  
  Controls the two-sided confidence level used for Kaplan–Meier pointwise confidence limits, Brookmeyer–Crowley median intervals, and the 2-group hazard-ratio interval.
  Default: **0.05** (95% confidence interval).

### Chart Options
- **X-axis Unit**  
  Only affects axis label (e.g., days).

- **Show Legend if More Than One Group**  
  Adds legend labels (group IDs).

- **Display Title** + title text  
  Adds chart title.

- **Plot Confidence Intervals**  
  Adds dashed confidence-limit curves computed from the transformation method at the selected alpha level.

### Log-Rank Weights
Select the weighting scheme used for the log-rank test output.

---

## Output (what BESHStatNG writes)

Depending on selected options, BESHStatNG can output:

### 1) Summary tables + plot (typical)
This includes:

- Median survival time (with confidence interval at the selected level)
- Test for equality of medians (Chi2, df, p)
- Log-rank test results (weight type, Chi-square, p)
- Hazard ratio (2 groups only) with approximate confidence interval at the selected level
- Fixed-time comparison table (if enabled)
- KM plot with optional pointwise confidence limits and censor markers

See:

![KM – Results summary + plot](../assets/images/009kmplot/009kmplot_results1.png)

### 2) Detailed KM curve table (optional)
For each group and each distinct time point retained:

- **Time**
- **Group**
- **AtRisk**
- **S** Survivor Function
- **SE(S)**
- **LCL / UCL at the selected level**  
  For example, **95% LCL / 95% UCL** when \(\alpha=0.05\), or **90% LCL / 90% UCL** when \(\alpha=0.10\).

See:

![KM – Detailed survival table](../assets/images/009kmplot/009kmplot_results2.png)

---

## How to interpret (quick guide)

- A **higher** curve means **better survival** (higher probability of not having the event yet).
- Big steps down occur where events happen.
- Censor markers indicate subjects that left follow-up before the event.
- Overlap or separation of two groups’ pointwise limits is not a test of the difference between their survival curves. Use the selected log-rank procedure for that comparison, subject to its assumptions.
- Use different log-rank weights if you expect differences early vs late in follow-up:
  - Gehan–Breslow / Tarone–Ware emphasize earlier times (larger risk sets)
  - Peto-type weights emphasize earlier differences through survival-based weighting

---

## Relationship to R (how to reproduce)

### Kaplan–Meier curve and CI
In R (package `survival`):

```r
library(survival)

dat <- read.csv("033cox.csv")
# BESHStatNG uses: 1=event, 0=censored
fit <- survfit(Surv(TIME, Censorship) ~ factor(SEX), data = dat)

plot(fit, conf.int = TRUE, xlab = "Time (days)", ylab = "Survival probability")
summary(fit)$table   # includes median and CI (when median is reached)
```

R uses Greenwood variance for standard errors, and offers multiple CI types via `conf.type`
(e.g., `"plain"`, `"log"`, `"log-log"`). BESHStatNG’s CI curves use a transformation method based on a `“logSE”` quantity (see the CI formulas earlier on this page).

###Log-rank test

Classic log-rank in R:

```r
survdiff(Surv(TIME, Censorship) ~ factor(SEX), data = dat, rho = 0)
```

For Peto–Peto–style weighting, `survdiff` can be used with `rho = 1` (note: exact weighting conventions can differ by implementation):

```r
survdiff(Surv(TIME, Censorship) ~ factor(SEX), data = dat, rho = 1)
```

Other weighted log-rank variants (Gehan–Breslow, Tarone–Ware, modified Peto) are available in R through additional packages (e.g., `survMisc`, `coin`, or related survival testing utilities). BESHStatNG provides these weights directly in the UI.
For implementation details (weights, variance, HR), see:
- **[Logrank Test](logrank-test.md)**

###Fixed-time comparisons

R can extract survival probabilities at specified times using `summary(fit, times=...)`:

```r
# Example: survival estimates at chosen time points
summary(fit, times = c(100, 250, 500))
```

BESHStatNG additionally computes a per-time chi-square test on a log(−log) scale (exploratory; no multiplicity correction).

## Notes and limitations

- **If a group contains only censored observations (no events)**, the log-rank test is skipped (expected events are zero and variance becomes singular).
- Median survival time may be undefined if the KM curve never drops below 0.5 (BESHStatNG outputs `#N/A`).
- Fixed-time p-values are exploratory and not corrected for multiple testing across times.
- Interpretation depends on correct coding of censorship: **1 = event**, **0 = censored**.

---

## References

- Brookmeyer R., Crowley J. A confidence interval for the median survival time. Biometrics 1982;38:29-41.
- Brookmeyer R., Crowley J. A k-Sample Median Test for Censored Data. Journal of the American Statistical Association, Vol. 77, No. 378 (1982), 433-440.
- Greenwood M. The natural duration of cancer. Reports on Public Health and Medical Subjects. London: Her Majesty's Stationery Office 1926;33:1-26.
- Kalbfleisch J.D., Prentice R.L. Statistical Analysis of Failure Time Data. New York: Wiley 1980.
- Kaplan E.L., Meier P. Nonparametric estimation from incomplete observations. Journal of the American Statistical Association 1958;53:457-481.
- Klein J.P., Logan B., Harhoff M. and Andersen P.K. Analyzing survival curves at a fixed point in time. Statist. Med. 2007; 26:4505–4519.

## See also

- [Cox Proportional Hazards Model](cox-regression.md)
- [Logrank Test](logrank-test.md)
- [Home](../index.md)

## Windows column selection — Time, status and optional IDs

With time/status headers in A1:B1 and data through row 7, select A:A and B:B, or A1:A7 and B1:B7. Optional group/stratum IDs must refer to the same workbook and worksheet. Missing required roles exclude their original row; other observations do not move into that row.

See [whole-column selection, headers, size limits and output anchors](../data-selection.md#whole-columns-in-windows-dialogs).

## Chart meaning and access

When confidence limits are enabled, the visible semantic caption identifies pointwise log-log limits based on Greenwood uncertainty at the captured alpha. When disabled, it states that confidence limits are off. The caption also identifies + censor marks. These are not simultaneous confidence bands. Primary group line patterns repeat after seven groups; the description names the group/pattern association. The semantic caption remains visible even when the optional legend or user title text is empty. See [chart descriptions and host limits](../implementation-notes.md#chart-descriptions-and-host-limits).

<a id="scientific-reconciliation-and-fit-lifecycle"></a>

## Risk sets, confidence limits and the final step

The risk set immediately before each distinct event time includes anyone censored at that time. The curve steps down for events, and censor marks at a tied time appear at the probability after the step. The nonterminal confidence limits use transformed Greenwood uncertainty. Median intervals use Brookmeyer–Crowley inversion and can be unavailable if the curve or confidence limits do not reach the required level.
At an all-events terminal step, the reported survival, standard error and interval limits are zero under the report convention. The raw Greenwood and log–log expressions are undefined there. A missing limit elsewhere is unavailable. Use the available follow-up when interpreting the curve.
