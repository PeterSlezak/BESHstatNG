# Normality Tests

The report runs its normality stages on a private input copy. D’Agostino remains defined for the admitted4999-row case; an extremely small mathematical tail can underflow to numeric zero. This does not change the separate Shapiro–Wilk tiny-positive-tail, fitted-normal AD eligibility or constant-data unavailable policies.

**Includes:** Shapiro–Wilk (W), D’Agostino–Pearson (K²), fitted-normal Anderson–Darling (adjusted AD statistic), and optional fixed-normal or refitted-normal Monte Carlo KS.
**Purpose:** Check whether a sample distribution is consistent with normality—often used before parametric tests (t-tests, ANOVA, linear regression).

---

## Overview

The legacy Normality options retain their three tests, with a separately selected default-off KS block for each dataset (each **column** / **group**).
For each dataset, the null hypothesis is:

**H₀:** the data come from a normal distribution.

Small p-values (commonly < 0.05) indicate evidence *against* normality. Large p-values mean the sample is *consistent* with normality (not proof).

---

## Normality Tests in the Office task pane

Choose **Normality Tests** under **Assumptions**. Choose groups in columns or aligned
group ID and numeric value ranges. The automatic header mode retains a numeric
first observation. One nonempty group is sufficient. Each test applies its own
sample-size requirements to the observations admitted for that group.

The three primary tests always appear. Full descriptive statistics and box plot
data start selected, and Kolmogorov–Smirnov (KS) starts cleared. Enabling KS
selects a refitted normal Monte Carlo reference and 9,999 replicates by default
(1,999 is selectable). Fixed normal uses the supplied mean and positive standard
deviation, initially 0 and 1. Alpha follows the effective global setting until
overridden. Reset restores these choices and the inherited alpha.

Select **Run analysis** to validate the input and calculate the selected tests.
With KS enabled, Office runs the combined analysis in a background worker.
**Cancel operation** stops that run and keeps the inputs available for retry.
For slow simulations, use 1,999 replicates or select fewer observations.

Excel blanks remain missing. Office uses the global [numeric observation
preference](../global-settings.md#non-numeric-input-cells-in-office) for text,
Boolean values and Excel errors in observation cells. A genuine number with a
date format remains numeric. Text that resembles a date or number remains text.
Invalid categories and structurally empty groups require correction. The report
keeps each admitted observation tied to its group, order and original value cell.
In an aligned ID/value selection, the value cell supplies the reported location.
A skipped response leaves its worksheet row absent from the source map. Numeric
and text IDs can have the same displayed label while forming separate groups.
Direct numerical inputs may have unknown or partial worksheet locations.

Review the output and use **Write results** for the current worksheet or a new
worksheet. Office can add up to three supplementary plots to the worksheet.
The KS chart uses an editable XY scatter with straight lines on compatible hosts.
The empirical steps and stored reference and separation lines use the original
numeric X coordinates. Box plots and KS image fallback use the prepared geometry.
Normal Q–Q and detrended Q–Q use observed values on X and normal scores or score deviations on Y.
See [Normal Plot](normal-plot.md) for interpreting these checks. A saved KS
plot map can contain only members of that plot's stored original sample.
A plot with no stored sample has no worksheet locations in its portable map.
The admitted input and available report tables remain available.

The Windows dialog writes tables before adding a box plot when KS is cleared.
With KS selected, it obtains consent and prepares owned KS charts before table
writes, then positions completed charts relative to the report and any box
plot. Managed recording exercises both sequences. Placement and visibility in
a live Excel workbook remain for manual verification.

## Dialog: inputs and options

### Input tab

![Normality dialog – Input tab (group by column)](../assets/images/001normality/001Normality_Inputtab_bycolumn.png)

You can define datasets in two ways:

#### A) Group by Column (most common)
- Select a **rectangular range** where **each column is one variable** (group).
- Include a **text heading** in the first selected row to name each group. A numeric first-row value is retained as an observation; the importer does not automatically discard one numeric row as a header.
- Each column is imported and cleaned **independently**, so columns can end up with different sample sizes after removing missing/non-numeric cells.

This mode corresponds to how the form is used in the screenshot.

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

![Normality dialog – Options tab](../assets/images/001normality/001Normality_optionstab.png)

Optional outputs:

- **Full Descriptive Statistics** — produces an additional descriptive table.  
  See: [Descriptive Statistics](descriptive-statistics.md)
- **Box and Whiskers Plot** — produces a boxplot output for the same groups/variables.  
  See: [Box and Whiskers](box-and-whiskers.md)

For a visual normality check, also consider:

- [Normal Plot (Q–Q plot)](normal-plot.md)

---

## What it does (math and implementation details)

BESHStatNG computes the following tests per dataset. The output reports the **test statistic** and a **p-value**.

### 1) Shapiro–Wilk test (W)

**Computed in this dialog when:** `n > 3` and `n < 5000` (so effectively n ≥ 4, and 4999 max in the current UI logic).  
(Internally the Shapiro–Wilk routine supports n ≥ 3 and n ≤ 5000, but the dialog currently applies the stricter check above.)

Let the ordered sample be:

\(x_{(1)} \le x_{(2)} \le \dots \le x_{(n)}\) and mean \(\bar x\).

The Shapiro–Wilk statistic is:

\[
W = \frac{\left(\sum_{i=1}^{n} a_i\,x_{(i)}\right)^2}{\sum_{i=1}^{n}\left(x_i-\bar x\right)^2}
\]

where the coefficients `a_i` depend on `n` and approximate expected normal order statistics.

**How BESHStatNG computes it**

- Uses Algorithm **AS R94** (*Applied Statistics*, 1995).
- Builds coefficients `a_i` via inverse normal (`NormSInv`) and polynomial corrections.
- Computes W in a numerically stable form using \(w_1 = 1 - W\).

**P-value**

- For n = 3 an exact transformation is available in the routine.
- For n ≤ 11: uses the AS R94 small-sample transformation.
- For n > 11: uses the AS R94 large-sample approximation with parameters that depend on `log(n)`.
- The final p-value is computed via the normal CDF (`PNorm`).

The final normal upper tail is evaluated directly by symmetry through `PNorm(-z)`, avoiding subtraction from one. The retained 4,999-observation example now preserves a positive probability near `9.6406770638211072e-37`, independently checked with R on the identical admitted binary64 values. W, AS R94 coefficients and sample-size branches are unchanged. Display thresholds do not replace the stored numeric probability; the existing worksheet UDF display policy is retained. Actual binary64 underflow remains distinct from cancellation.

**Interpretation**

- W is in (0, 1]; values closer to 1 indicate closer agreement with normality.
- Small p-values suggest non-normality.

---

### 2) D’Agostino–Pearson omnibus normality test (K²)

**Computed in this dialog when:** `n ≥ 9`.  

This is an omnibus test combining **skewness** and **kurtosis**.

Compute:

- skewness `Skew = Skewness(x)`
- kurtosis `Kurt = Kurtosis(x)`

Then the code applies D’Agostino–Pearson transformations to obtain two approximately standard normal z-scores:

- `Z_skewness` (from skewness)
- `Z_kurtosis` (from kurtosis)

The omnibus statistic is:

\[
K^2 = Z_{\mathrm{skewness}}^2 + Z_{\mathrm{kurtosis}}^2
\]

Under H₀, \(K^2 \sim \chi^2_{2}\) approximately, and the p-value is:

\[
p = 1 - F_{\chi^2_{2}}\!\left(K^2\right)
\]

**Interpretation**

- Sensitive to asymmetry (skewness) and tail weight (kurtosis).
- Useful as a general “normal vs not normal” check for moderate/large n.

---

### 3) Anderson-Darling fitted-normal test (adjusted statistic)

**Available sample size:** `8 <= n <= 8192`, using finite, nonconstant admitted observations. Both normal parameters are estimated from the sample (Stephens Case 3). The standard deviation uses sample variance with divisor `n - 1`.

For a sorted **copy** of the sample, let \(u_i=\Phi((x_{(i)}-\bar x)/s)\). The raw statistic and the reported modified statistic are:

\[
A^2=-n-\frac1n\sum_{i=1}^{n}(2i-1)
       [\log u_i+\log(1-u_{n+1-i})],\qquad
z=A^2(1+0.75/n+2.25/n^2).
\]

The report's **Adjusted AD statistic** is \(z\), not raw \(A^2\) and not \(z^2\). The implementation evaluates the two log tails directly and does not subtract a rounded CDF from one. Input order and source rows are preserved.

**Approximate upper-tail p-value.** Stephens Chapter 4, Table 4.9 supplies the following fitted-normal approximation; \(q=1-p\) and all logs are natural:

| Modified statistic | Published expression |
|---|---|
| \(0\le z<0.200\) | \(\log q=-13.436+101.14z-223.73z^2\) |
| \(0.200\le z<0.340\) | \(\log q=-8.318+42.796z-59.938z^2\) |
| \(0.340\le z<0.600\) | \(\log p=0.9177-4.279z-1.38z^2\) |
| \(0.600\le z\le1.159\) | \(\log p=1.2937-5.709z+0.0186z^2\) |

The equality conventions retain the original BESHStat implementation. The log-q branches use an accurate complement. These are an approximate upper-tail normality test, not an exact probability or a two-sided tail calculation.

BESHStatNG supports calibration only for **`0 <= z <= 1.159`**. The upper endpoint is the largest Case 3 upper-tail critical point in Table 4.7 (nominal probability 0.005); the approximation there gives about **0.00500136**. This conservative software domain is not a cutoff printed in Table 4.9 or a bound on a probability beyond it. For a finite certified returned statistic strictly greater than 1.159, the visible status begins **“Beyond the approximate 0.005 critical value”**. The statistic remains numeric and approximate p-value calibration remains unavailable: this is an informational comparison with a rounded tabulated point, **not** a rigorous claim that p < 0.005, a computed p of 0.005, or a significance decision. Exactly 1.159 remains inside the numeric calibration domain. Classification uses the returned statistic before display rounding; missing or invalid statistics never receive this status. No p floor, extrapolation or smoothing is applied. Display rounding near one does not imply a mathematical probability of exactly one.

The four fits have small discontinuities at their joins. In particular, as \(z\) approaches 0.600 from below, p approaches about 0.11689257; the branch used at 0.600 gives about 0.11943249. Interpret borderline decisions with this published approximation limitation in mind. The last quadratic must not be extrapolated to extreme statistics: it eventually turns upward.

**Ties and rounding.** Nonconstant repeated values retain all observations and, within the calibration domain, a numeric p with a visible continuous-reference warning in the group heading (and in the UDF p label). Beyond the domain, the unavailable-p message also carries the continuous fitted-normal reference and rounding/discreteness qualification. This is a nominal continuous-normal interpretation, not a calibration for discrete or rounded observations. Values are not jittered or deduplicated. Constant or nonfinite Core input has no fitted-normal inference. A numerical/statistic failure and a calibration-only unavailability are reported separately for each group. In the typed Core result, an unavailable AD p remains `NaN`; the report renders explanatory text and does not infer a decision from it.

**Worked sample.** For these 20 synthetic values:

```text
-1.2, -0.7, -0.3, 0, 0.15, 0.32, 0.5, 0.9, 1.1, 1.3,
-0.1, 0.22, 0.45, -0.55, 0.78, 1.05, -0.95, 0.6, -0.4, 0.12
```

raw \(A^2\) is approximately 0.127017747738285, adjusted \(z\) is 0.132495388109499 and p is **0.980994043178381**. This does not reject normality at alpha 0.05; it does not prove normality. Use a [Q-Q plot](normal-plot.md) for practical assessment, especially in the tails.

Paste the 20 values into one column. The sample mean is 0.1645 and the sample
standard deviation is approximately 0.6986790167. The managed Common and Windows
reports store the following values for these inputs.

| Test | Statistic | p-value |
| --- | ---: | ---: |
| Shapiro–Wilk | 0.979484465591485 | 0.927270910891278 |
| D’Agostino–Pearson | 0.672831580797775 | 0.714326034153888 |
| Fitted-normal Anderson–Darling (adjusted) | 0.132495388109499 | 0.980994043178381 |
| Fixed-normal KS, mean 0 and SD 1 | 0.160172162722971 | 0.627212710987668 |

For the fixed-null KS result, D+ is 0.0968004845856104 and D− is 0.160172162722971.
Refitted-normal KS uses its own Monte Carlo calibration for the same observations.

Stephens Example E4.8.2 is a separate hypothetical summary: n=20, raw \(A^2\approx0.435\), modified \(z\approx0.454\), p approximately 0.270. It supplies no 20-observation dataset; the synthetic example above is not that book sample.

**Worksheet function.** `=BESH.ASM.ANDERSON_DARLING(A2:A21)` returns the existing 3-row by 2-column table: title, adjusted statistic, approximate p. With the formula in G2, the numeric statistic is H3 and the numeric p is H4. An in-domain tied sample qualifies the p label without changing its numeric type or the spill shape. A calibration-only failure retains the statistic and writes intelligible unavailability text in the p cell. A valid statistic above 1.159 displays **“Beyond the approximate 0.005 critical value”** there, with the ties qualification when applicable; H4 contains text, not a numeric p or decision. A wrong input shape gives `#VALUE!`; an invalid statistic, constant data or fewer than eight admitted observations gives `#NUM!`. The shared single-column importer has an initial two-observation gate, which is not the AD minimum. Existing header/nonnumeric ingestion rules are unchanged; Core itself does not discard nonfinite values.

Whole-column dialog inputs use the selected workbook/sheet and existing bounded acquisition and admission rules. For a header in A1 and these values in A2:A21, `A:A` and `A1:A21` give the same analysis. Independent columns retain their own admitted sample sizes. See [Windows data selection](../data-selection.md#whole-columns-in-windows-dialogs). No Office.js or native-host availability is added by this correction.

---

## Steps in the add-in

1. Excel ribbon: **BESH Stat NG → Analyse → Assumptions → Normality Tests**
2. Choose **Group by Column** (or **Group by ID**) on the **Input** tab.
3. Select your data using the range picker.
4. Choose the output destination:
   - **Output Range** (write into a specific area)
   - **New Worksheet** (recommended)
   - **New Workbook**
5. (Optional) In **Options**, check:
   - **Full Descriptive Statistics**
   - **Box and Whiskers Plot**
6. Click **Compute**.

With **Include KS** selected, all three destinations use the same selected input and existing statistical options. **New Worksheet** creates the result sheet in the workbook captured by the data field, even if another workbook is active later. **New Workbook** creates its destination only during the guarded output stage. In both modes the disabled Output Range field is ignored, including blank text, a previous `J:J` entry or a stale former output owner. The captured input workbook must still be valid. **Output Range** instead validates its selected workbook, worksheet and bounded address: `J2` or an existing supported bounded rectangle is valid, while `J:J`, invalid text or a closed/stale owner is rejected before output. Changing destination mode starts a fresh target capture; it does not reuse a previous destination. These same destination rules apply to the shared automatic Mann–Whitney, selected homogeneity Cochran C and Grubbs chart paths. Their statistical and chart behavior is unchanged.

---

## Output

![Normality output table](../assets/images/001normality/001Normality_output.png)

This existing screenshot illustrates the layout and predates the restored AD labels and visible qualifications described below; it is not a new native verification capture.

The output table is structured as:
- A header row: **Normality Tests** plus one column per selected variable/group (e.g., `Age`, `%Fat`)
- For each test:
  - **Test statistics**
  - **Two-sided P-value** for Shapiro-Wilk and D’Agostino-Pearson; **Adjusted AD statistic** and **Approximate upper-tail p-value** for Anderson-Darling

### How to interpret (mini-example)

In the example output shown above, **Age** has Shapiro–Wilk *p* ≈ 0.0109 and Anderson–Darling *p* ≈ 0.0105, which suggests **evidence against normality at the 0.05 level** (even though D’Agostino–Pearson K² gives *p* ≈ 0.221, which can happen because K² often has lower power at smaller sample sizes). For **%Fat**, Shapiro–Wilk *p* ≈ 0.043 and Anderson–Darling *p* ≈ 0.031 also suggest **non-normality**, while K² is borderline (*p* ≈ 0.076). Practically: confirm with a **Q–Q plot**, and if normality is important for your next step, consider a transformation (e.g., log), robust methods, or a nonparametric alternative.


### “NA …” results
If a dataset is too small for a test, BESHStatNG writes “NA …” in the corresponding cells. In the current UI logic:

- Shapiro–Wilk: NA if `n < 4` or `n ≥ 5000`
- D’Agostino–Pearson: NA if `n < 9`
- Anderson-Darling: unavailable if `n < 8` or `n > 8192`; a valid statistic outside `0 <= z <= 1.159` retains a separate calibration-unavailable p cell. Tied nonconstant samples carry the continuous-reference warning.

---

## Notes and practical guidance

- **Visual checks matter.** A p-value can be influenced by sample size; always consider a plot:

  - [Normal Plot (Q–Q plot)](normal-plot.md)
  - [Box and Whiskers](box-and-whiskers.md)

- **Missing/non-numeric values.**

  - In **Group by Column** mode, each column is cleaned independently.
  - Rows containing missing/error/text values are dropped from that column’s analysis.

- **Multiple testing.** If you test many variables/groups, expect some small p-values by chance. Consider adjusting your interpretation accordingly.

Download the example dataset used here: [001Normality.csv](../assets/data/001normality/001Normality.csv)

---

## References

- Stephens M.A. (1986). Tests Based on EDF Statistics. In D'Agostino R.B. and Stephens M.A. (eds.), *Goodness-of-Fit Techniques*, Marcel Dekker, ISBN 0-8247-8705-6: Eq. (4.2), p. 101; Case 3 and Table 4.7, pp. 122-124; Section 4.8.2, Tables 4.8/4.9 and Example E4.8.2, pp. 126-128.
- Anderson T.W., Darling D.A. (1952). Asymptotic theory of certain "goodness-of-fit" criteria based on stochastic processes. Annals of Mathematical Statistics 23: 193–212.
- D'Agostino R.B. and Pearson E.S. (1973). Tests of departure from normality. Empirical results for the distribution of b2 and √b1. Biometrika, 60, 613-622.
- D'Agostino R.B., Belanger A. and D'Agostino Jr. R.B. (1990).  A suggestion for using powerful and informative tests of normality. American Statistician, 44, 316-321.
- D'Agostino R.B. (1986). Tests for the Normal Distribution. In D'Agostino R.B. and Stephens M.A.. Goodness-of-Fit Techniques. New York: Marcel Dekker.
- Royston P. (1982). Algorithm AS 181: The W Test for Normality. Journal of the Royal Statistical Society. Series C (Applied Statistics), 31(2), 176-180.
- Royston P. (1995). AS R94: A remark on AS 181: The W-test for normality. Applied Statistics 44:547-551.
- Shapiro S.S., Wilk M. B. (1965). An analysis of variance test for normality (complete samples). Biometrika 52:591–611.
- Yap B.W. and Sim C.H. Comparisons of various types of normality tests. Journal of Statistical Computation and Simulation, 81:12, 2011, 2141-2155.

## See also
- [Descriptive Statistics](descriptive-statistics.md)
- [Box and Whiskers](box-and-whiskers.md)
- [Normal Plot (Q–Q plot)](normal-plot.md)
- [Home](../index.md)


## Fully specified one-sample Kolmogorov–Smirnov (04A.62)

The portable Core/Common fixed-null API compares an empirical CDF with a fully specified **continuous** CDF, independently of sample fitting. Fixed normal parameters and fixed continuous-uniform bounds are supported; a general evaluator must attest immutable continuous-null identity/provenance. Finite monotone evaluations at observation points do not certify an arbitrary function as a distribution. No Windows executable formulas, new UDF or two-sample/discrete KS are added. Normality GUI integration is the separate 04A.63 milestone.

For sorted observations, D+ is max(i/N − F0(xi)), D− is max(F0(xi) − (i−1)/N), and D=max(D+,D−). D− is a nonnegative magnitude; **N is sample size, not degrees of freedom**. Exact ties retain the genuine statistic/witness geometry and now request an explicitly qualified approximate continuous-reference p and nominal decision under the owner-elected tie policy below. First/last ranks of tied blocks supply left/right ECDF limits. Ordinals refer to admitted observations, never invented worksheet rows. Parameters supplied from a sample fit must not be passed to this calibration.

Untied N=1..99 uses the published Durbin/Marsaglia–Tsang–Wang finite-sample two-sided law, with compensated matrix arithmetic and direct disjoint-event tails where D>=0.5. N>=100 uses the limiting law at sqrt(N)D, labelled asymptotic. Underflow/unresolved numerical domains are unavailable, not invented zero probabilities. Stored unrounded p<=alpha rejects; non-rejection does not prove a null. Statistical “exact” does not certify floating-point arithmetic.

Synthetic fixed-uniform examples: [0.1,0.3,0.8] gives D+=11/30, D−=2/15, exact p≈0.6871111111111111; [0.2,0.6] gives D=.4,p=.82; [.25,.75] gives D=.25,p=1. For [.1,.1,.8], D+=17/30, D−=2/15 and the limiting-law approximate p≈.29036608835762256. Fixed normal constants are not failed fits: [7,7,7] against independently specified normal(7,2) has D=.5 and limiting approximate p≈.44130555778619707. These small-N approximations are not exact tied-sample inference.

References: [base R ks.test](https://stat.ethz.ch/R-manual/R-patched/library/stats/html/ks.test.html), [Marsaglia, Tsang & Wang (2003)](https://doi.org/10.18637/jss.v008.i18). Numerical evidence is managed/reference execution only. Native Excel/Mac/Online/WASM execution NOT_RUN; MayRunNative=False. Existing legacy normality scientific diagnostics remain unchanged.


## Optional KS normality / fixed normal goodness-of-fit (04A.63)

The Designer-defined **Include KS test** option is **off by default**, only on Normality Tests. With KS off, the original options, tables, types, styles and failure policy are unchanged. Existing screenshots above predate this additional options group.

When selected, choose one distinct null:

- **Normality: mean and SD estimated; Monte Carlo** (default): estimates mean and the unbiased sample SD (N−1 divisor), computes D from that stored fit, then refits both parameters in **every** simulated sample. It never feeds estimated parameters to ordinary KS exact/asymptotic calibration.
- **Goodness-of-fit: fixed normal mean and SD**: supply a finite mean and positive finite SD, independently of the observations. Text parsing follows the current Windows culture. The fixed fields are enabled only in this mode. Invalid parameters produce a KS-unavailable diagnostic while valid legacy reports remain; they never trigger a fitted substitution.

Both modes use the displayed **effective global/default alpha**. The report gives numeric **N**, mean/SD, D+, D− magnitude, D, both maximizing locations/endpoints, p/status, alpha and stored p<=alpha decision. N is not df. Unavailable fields are explicit strings, not invented zero statistics/p-values. Each admitted group remains independent, in original display order. Real input provenance is retained where supplied; no row IDs are invented and worksheets are not reread.

### Reproducible refitted-normal Monte Carlo

Fitted calibration requires **5<=N<=10000**, finite observations and a resolvable positive spread. Constants/insufficient samples have explicit diagnostics. Exact repeated observations with nonzero spread retain genuine fitted D/geometry and use the unchanged refitted Monte Carlo distribution, explicitly labelled approximate continuous-reference inference for ties. No rounding model is fitted. KS option/calibration failure in one group does not remove valid legacy reports or other groups. Only opted-in KS requests isolate a legacy group computation exception into an unavailable diagnostic; this does not repair Shapiro/D’Agostino/AD or alter KS-off behavior.

**Constant data:** unavailable Shapiro–Wilk inference is reported explicitly with `NORMALITY_SW_UNAVAILABLE`; no W, p-value or decision is invented. D’Agostino and fitted-normal AD also retain unavailable inference. This applies with KS off, fixed KS and fitted-normal KS, including **Full Descriptive Statistics**. Defined constant summaries and valid other-group results remain. Fixed-null KS against an independently specified valid distribution can remain valid; fitted-normal KS remains unavailable because the fitted SD is zero. Constant normal-plot or Grubbs geometry is not fabricated. Native forms/output retesting remains owner pending.

The default is **B=9999**, with an explicit **B=1999 faster preset**. The versioned generator is `KS63-Xorshift32-13-17-5-BoxMuller-1`, default seed **2731263**. No global random state or data-dependent seed selection is used. Count b=#{D_sim>=D_obs}; report **p=(b+1)/(B+1)**, B, b, seed/version and resolution 1/(B+1). No-exceedance p is positive. This is finite Monte Carlo calibration, **not** classical exact KS, a certified Lilliefors approximation, or a claim of SPSS/nortest p equality/capped formatting.

The named **Wilson 95% binomial interval** describes uncertainty in the simulated exceedance probability. A warning appears when it straddles alpha; the stored p decision is not claimed stable within Monte Carlo uncertainty. For tied observations this interval measures simulation error only, not the potentially much larger model error from rounding or discreteness. Non-rejection is not proof of normality.

One request may consume at most **20,000,000 replicate entries (sum N×B across distinct N/B/seed/version calibrations)**. Identical keys reuse a completed local simulation distribution across groups; there is no global/persistent cache or B×N matrix. The generator may hold one unused Box–Muller spare; the work unit is consumed replicate entries. Memory is bounded by one N-vector and B statistics per completed key (a conservative 32 MB cache bound under the work cap). Unfinished/cancelled calibration is never cached. If a key exceeds the remaining budget, D/fit remain but calibration is unavailable; no faster preset is silently selected. Newly eligible tied groups consume this same budget in admitted order. A tied group may therefore make a later different-size group unavailable where it was previously skipped; same-key tied and untied groups reuse one completed distribution but compare their own D. Priorities and the cap are unchanged.

Managed CLR4.8 timing on the review machine, one serial request: N20/B9999≈0.17s, N195/B9999≈1.33s, N1000/B9999≈7.10s, N4000/B1999≈6.10s. These are measured Core timings, not native/UI latency promises. The GUI remains synchronous, has **no Cancel button**, and adds no DoEvents/background COM. Portable callers can cancel between replicates with the existing token/progress seam.

Download [synthetic long data](../assets/data/kolmogorov-smirnov/normality-long.csv) or [fixed-uniform data](../assets/data/kolmogorov-smirnov/fixed-uniform.csv). In the contaminated five-value example [-.3,-.2,-.1,0,4], the explicit B1999/seed2731263 run gives D≈.442716292712018, b=1, p=.001; independent R refitting matches the count. Parameters and chart consume the same stored fit, not a second estimate.

References: [R nortest lillie.test](https://search.r-project.org/CRAN/refmans/nortest/html/lillie.test.html) explains why estimated parameters require a distinct calibration; [SciPy goodness_of_fit](https://docs.scipy.org/doc/scipy/reference/generated/scipy.stats.goodness_of_fit.html) describes refitting/plus-one Monte Carlo. Packages were not installed; actual base R/Python independent evidence is in the private review. Selected KS results now automatically request the 04A.64 ECDF/reference-CDF charts described below (no additional chart checkbox). Native Excel/Mac/Online/WASM NOT_RUN; MayRunNative=False, owner manual retest pending.


### Exact repeats: qualified continuous-reference approximation (owner correction, 29 November 2026)

An ideal continuous null assigns probability zero to exact repeats. Measured values are often rounded, but BESHStatNG does not infer their measurement grid or fit a rounding/discrete model. The elected approximation keeps **every observation**, exact tie-block endpoints and source identities. It neither deduplicates, jitters nor adjusts N, parameters or D.

- **Fixed null with ties, every supported N:** evaluate the existing continuous Kolmogorov limiting survival at sqrt(N)D. Do not use the finite-N exact law, including for N<100. The worksheet labels this **Approximate two-sided KS (continuous Kolmogorov limit; ties)**. Small N, all-equal samples, coarse rounding and genuinely discrete observations can make the result materially inaccurate. It is not guaranteed conservative.
- **Fitted normal with ties and positive resolved spread:** use the same standard-normal simulation, refitting mean/unbiased SD in every replicate, inclusive b and p=(b+1)/(B+1), labelled **Approximate refitted-normal Monte Carlo (continuous reference; ties)**. Replicates are not rounded or conditioned on the observed ties. All-equal fitted samples still have undefined fitted spread and remain unavailable.

The p-value and **nominal** p<=alpha decision refer to an **unrounded continuous reference**, not a validated discrete or rounding correction. The table diagnostic/footnote and chart probability label expose this limitation. MC resolution/Wilson bounds quantify simulation precision, not model validity; near-alpha and tie warnings appear together. Invalid parameters/CDFs, normal-CDF saturation, unresolved tails, work limits and cancellation retain their existing safeguards. Untied numerical results and calibration choices are unchanged.

Download the explicitly [synthetic rounded N=36 example](../assets/data/kolmogorov-smirnov/synthetic-rounded36.csv), unrelated to any owner workbook. Its mean≈.1938888888888889, unbiased SD≈.10382066344774608, D+≈.14319760551916916, D−≈.0828830853902899 and D≈.14319760551916916. Default B=9999/seed2731263 gives **b=557, p=.0558**, resolution .0001 and Wilson95% [.05137837522248087,.06037401667761873]. At alpha=.05 the nominal decision is non-reject; at alpha=.0558 the equality convention rejects and the MC interval straddles alpha. Independent Python regenerated/refit all9999 replicates; base R separately checked observed fits/D and limiting laws. Numerical agreement checks the selected reference computation, not type-I control under rounding. Tied [1,1,2,3,4], B1999 gives b=1194,p=.5975.

![Synthetic rounded36 KS spec with qualified probability; portable SVG, not native screenshot](../assets/images/kolmogorov-smirnov/synthetic-rounded36.svg)

The owner reports that the integrated KS chart looks correct. Codex has not executed native Excel; the corrected probability/warning workflow still awaits owner manual retest. No new native, Mac/Online or Office availability is implied.

## Automatic ECDF/reference-CDF and D plot (04A.64)

With KS selected, one chart is automatically requested per group with valid statistic/geometry, in admitted display order. X is the **original measurement**, Y is **probability 0..1**. The right-continuous empirical step retains both endpoints at each distinct observation, with 0 below the first and 1 above the last. The reference line uses the exact stored fixed parameters or observed fitted snapshot, never a second fit. Straight sampled segments (including normal-scale knots and every observation/witness x) avoid spline overshoot; they are a curve illustration, not an additional numerical KS calculation.

Blue solid empirical and orange dashed reference lines are distinguished by text/style as well as color. The vertical **D+** segment compares ECDF right limit to the reference; the **D− magnitude** segment compares the reference to ECDF left limit. Green solid/purple dashed labels identify directions, and the global D segment is emphasized. Exact equal maxima retain both directions without jitter or an invented extra distance. Titles identify group label/identity, fixed vs fitted null, N, D and p availability. There is no histogram/PDF comparison or confidence/critical line. Available tied probabilities are titled `p (approx.; ties)=...` and carry the same stored calibration and warning; this is not exact/discrete calibration.

There is a chart-only limit of **20 statistic-available groups per request** and **50,000 points per chart**. All observations/witnesses are retained or the chart is unavailable; groups/points are not silently dropped. Impossible finite axes or absent fitted spread are chart-only unavailability. A separate **KS chart-status** table explains prepared geometry, quota and unavailable groups. Geometry availability is not confirmation that Excel displayed pixels. Tied cases with unresolved numerical probability or budget failure retain **p unavailable** and the actual reason plus tie warning. Valid tied approximations do not change any ECDF/CDF/witness coordinates, appearance or placement.

The native route follows the working chart-first pattern: after destination preflight/overwrite consent and lease checks, create provisional owned charts on the actual target sheet **before report writes/AutoFit/box creation**. Move those same charts after the report and optional box, at the actual post-AutoFit output-column left and 24-point spacing below actual extents. Restore dimensions only when worksheet formatting changed them. There is no recreation, data rebinding, extra refresh, forced selection, deferred callback or message-pumping experiment. Decline creates/writes nothing. Report/box/retirement faults remove only provisional owned KS charts; cells are not rolled back. Chart-only failures keep valid tables and produce a distinct notice. Existing charts, working MW/Cochran order, ordinary CDF/ECDF and Normal Plot remain unchanged.

### Tested portable illustrations

These SVGs are generated from actual immutable specs, **not native Excel screenshots**. The fixed-uniform illustration is a Core/API validation example; Windows Normality's fixed mode supports normal mean/SD only.

![Fixed-uniform KS ECDF/reference and exact D segments, portable illustration](../assets/images/kolmogorov-smirnov/fixed-uniform.svg)

![Fitted-normal KS with refitted Monte Carlo p, portable illustration](../assets/images/kolmogorov-smirnov/fitted-normal.svg)

### Owner manual test (not run by Codex)

Load the exact Debug build; compare KS off/on, fixed normal specified vs fitted normal on the same samples, N/D+/D−/D/p/status/parameters, normal/non-normal/ties/constant/insufficient groups, both layouts, whole/bounded input, all three destinations and box/descriptive off/on. For New Worksheet and New Workbook, test a disabled blank output field and a retained invalid/stale entry; neither may trigger output-range validation. New Worksheet must use the captured data workbook rather than a later active sentinel workbook. Active Output Range must still reject `J:J` and accept `J2` or the supported bounded rectangle. Confirm actual ECDF/CDF lines and D labels (bars are not applicable) appear immediately after Compute without clicking the chart. Confirm final placement and legacy tables, and ordinary CDF/ECDF/Normal Plot. The separate owner correction checklist includes the fitted-9999/descriptive/box reproduction and shared-path retries. Native Excel/COM/UIA/RefEdit/browser/WASM/Mac/Online NOT_RUN by Codex, MayRunNative=False; software evidence is not native acceptance.

## Chart meaning and access

KS charts retain the exact ECDF steps and stored D+/D− witness positions. The caption and description identify the effective alpha, fixed or fitted reference and nominal decision availability. Ties qualify continuous-reference calibration. In fitted-normal Monte Carlo, the Wilson interval concerns simulation uncertainty of the exceedance probability; it is not a CDF confidence band. An unavailable calibration is not a zero p-value or a rejection decision. See [chart descriptions and host limits](../implementation-notes.md#chart-descriptions-and-host-limits).
