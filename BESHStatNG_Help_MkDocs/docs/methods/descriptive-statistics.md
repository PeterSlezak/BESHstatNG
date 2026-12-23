# Descriptive Statistics

Summarize one variable or several independent variables with the existing Core descriptive engine. Selected rows report sample size, location, spread and shape; optional Shapiro–Wilk rows and box data are independent choices.

## Input and defaults

The Windows **Descriptive Statistics** dialog starts in **Group by ID** mode. Choose one group-label range and one value range on the same worksheet in the selected workbook, or switch to **Group by Column** and select one or more numeric columns. Nonadjacent selected columns remain separate variables. Windows recognizes text headings through its existing importer; a numeric first cell remains data. Each wide column has its own admitted observations, so an interior missing value does not remove another column's value. Long input pairs group and value by their physical worksheet row, retaining first-appearance group order.

The production Office task pane adds a registered **Descriptive Statistics** editor. Use the existing grouped selectors for columns, rows, or long/by-ID data, with explicit **Required**, **None**, or **Auto** header policy. The direct shared range overload defaults to groups in columns with a required header. One nonempty group with one numeric observation is allowed; this method does not impose ANOVA's two-group minimum. Typed/Office empty groups fail validation. Windows' existing column selector omits wholly empty imported columns and rejects an all-empty selection. Neither route turns an empty group into zero or another variable's values.

A worksheet limit can reduce the data independently for each group. Check the admitted counts when an input warning appears. Switching from columns to rows changes which worksheet positions belong to each group. A shorter Output extract can omit box-summary cells while preserving the admitted observations. See [Cell limits](../global-settings.md#cell-limits) for reacquisition and publication examples.

All fifteen ordinary statistic checkboxes, **Shapiro–Wilk**, and **Box and Whiskers Plot** start selected in the standalone Windows, typed and Office descriptive routes. Ordinary rows appear in this order:

| Selection | Output row label | Stored value and interpretation |
|---|---|---|
| n | Valid Data | Integer admitted count |
| Mean | Mean | Arithmetic mean |
| Median | Median | Middle order statistic, or midpoint of the two middle values |
| CV | Coefficient of Variation | Sample SD divided by signed mean, a proportion |
| Variance | Variance | Sample variance, denominator n−1 |
| SD | SD | Square root of sample variance |
| SEM | SEM | SD / √n |
| Skewness | Skewness | Uncorrected standardized third central moment |
| Kurtosis | Kurtosis | Uncorrected Pearson fourth central moment; normal reference 3 |
| Q1 | Q1 | Lower quartile using the rule below |
| Q3 | Q3 | Upper quartile using the rule below |
| IQR | IQR | Q3 − Q1 |
| Minimum | Minimum | Smallest admitted value |
| Maximum | Maximum | Largest admitted value |
| Range | Range | Maximum − Minimum |
| Shapiro–Wilk | Shapiro-Wilk W; Two-sided p-value | One checkbox produces the W/p pair |

The shared selection is an immutable list of statistic identities. Omitted options use these defaults. An explicitly empty selection stays empty: with a box request it returns only box data, without an invented statistical table; with no box it reports `DESCRIPTIVE_NO_OUTPUT`. The legacy Windows wrapper preserves its existing empty-selection table/box behavior. The full descriptive supplements in ANOVA/Kruskal–Wallis retain their old row order and opt-in Office defaults; selecting the new standalone method does not run either omnibus model.

### Missing and invalid values

Windows retains its existing importer policy. The direct typed range skips blank observations independently and refuses unexpected text, Excel errors and nonfinite numbers. The Office [numeric input preference](../global-settings.md#non-numeric-input-cells-in-office) controls unexpected observation cells. A finite date-formatted serial is numeric, while date-looking text follows the selected mode. Long rows without a category retain the existing grouped parser diagnostics. Compare hosts using the same admitted values and options.

Original labels, observation order and available worksheet coordinates are captured before sorting. When summaries and box data are both selected, Core box preparation reuses those summaries and the scratch captured before the optional SW sort; it does not refit or sort a second descriptive sample. Exact signed-zero bits remain associated with their original observations. Existing supplementary reports retain a narrow compatibility fallback when an earlier homogeneity stage has reordered mixed signed-zero ties; their accepted box values/coordinates remain unchanged. Duplicate/Unicode labels do not imply that different variables are the same group. Direct grouped arrays without source metadata do not acquire fabricated worksheet identities. Whole-column selections use existing used-range bounds; the ordinary host acquisition budget remains **10,000 selected cells**, including selected role ranges. No transport or input cap is increased.

![Descriptive Statistics input tab](../assets/images/005descriptive_statistics/005descriptive_statistics_input.png)

## Definitions and unavailable results

For admitted values x₁…xₙ, the mean is Σx/n and sample variance is Σ(x−mean)²/(n−1). SD = √variance and SEM = SD/√n. CV = SD/mean retains the sign of a negative mean and is not multiplied by 100. Near-zero means make CV unstable. For nonconstant zero-mean data, the inherited engine leaves CV at its initialized numeric zero; this is a known convention limitation, not evidence of zero relative variability. **The owner explicitly deferred a numerical CV change; retaining this zero is not scientific endorsement.** No CV formula, estimator or numerical policy is changed by the bounded correction.

Quartiles use the empirical CDF rule (**SAS PCTLDEF=5**, **R `quantile(..., type=2)`**). After sorting, put r = pn for p=¼ or ¾. At an integer r, use the midpoint of order statistics r and r+1; otherwise use order statistic ceil(r). Median uses the usual middle-value/midpoint rule. This is different from R's default type 7 and from Excel's interpolated default quartiles.

Let mₖ = Σ(x−mean)ᵏ/n. Skewness = m₃/m₂^(3/2), and **Pearson kurtosis** = m₄/m₂². These are moment estimates without small-sample bias corrections; kurtosis is not excess kurtosis. Original measurement units apply to location, SD, SEM, extrema and range; variance has squared units, while CV, skewness and kurtosis are dimensionless.

### Constant data and unavailable quantities

A finite constant sample retains its count and location. Quartiles/extrema equal the constant, and IQR/range are zero. With n≥2, variance, SD and SEM are zero and CV is zero for a nonzero constant mean. Singleton sample variance, SD and SEM are unavailable; singleton CV is also unavailable. Constant skewness, kurtosis and Shapiro–Wilk inference are unavailable. Existing NaN/nonfinite results remain typed unavailable/nonfinite fields with diagnostics; neither the table nor transport turns them into finite zeros. Large finite inputs can still overflow existing intermediate arithmetic; finite input alone does not certify every summary.

## Optional Shapiro–Wilk rows

The descriptive route computes W and p only for **4 ≤ n < 5000**. Outside this range both remain NaN/unavailable; the standalone typed route also reports `DESCRIPTIVE_SW_UNAVAILABLE`. Constant samples have no normality inference. If Shapiro–Wilk is deselected, preparation uses the existing selection-aware Core call to avoid calculating it; the ordinary descriptive engine still computes its established bundle of summaries.

The engine retains the **AS R94** calculation and compatibility labels, including **Two-sided p-value**. The stored p is the normality-test probability, not a significance decision, confidence interval or adjusted p-value. No extra reject/accept row is added. Global `DefaultAlpha` and p-value display preferences control existing presentation/emphasis; they do not change W or raw p. Small-value display thresholds must not replace the numeric cell.

Direct normal-tail evaluation preserves representable tiny probabilities. The retained 4,999-observation fixture has independently computed R p≈`9.6406770638211072e-37`; the stored probability remains positive even if displayed as a threshold or scientific notation. Actual binary64 underflow remains a separate limitation. Core's general Shapiro function supports a wider endpoint domain (3 through 5000); that does not change this dialog's eligibility. Broader standalone normality choices are not activated by this workflow. See [Normality Tests](normality-tests.md#1-shapirowilk-test-w).

## Output tables and box data

The descriptive table has a title, one variable heading per group, labels down the left and selected statistics down the rows. Counts stay integers and numeric results stay binary64 values. Only the p row carries p-value semantic flags and the existing p-value number format; descriptive rows are not significance decisions. Undefined/nonfinite values and quoted diagnostics use the existing typed table wire contract. Preview, output planning and writing consume one prepared result rather than recalculating statistics in the UI or JavaScript.

With ordinary statistics and the box option, the accepted Windows route also emits its existing box summary (Groups, Q1, Median, Q3, Outliers s, Outliers big), writes tables first and then draws its native boxplot. Office retains that summary and the same portable box data. With an explicitly empty typed statistic selection, box-only returns box data without a fabricated summary table. Windows' compatibility wrapper retains its prior behavior.

The owner-authorized box-only correction uses the same prepared Core summary/box path as the selected-statistic route, with Shapiro–Wilk disabled. Forty alternating negative/positive zero observations now retain their admitted bits in one serializable box artifact with **zero statistical tables and no table-write action**. Transport and the existing geometry availability/status are preserved, including the finite legacy zero-range axis fallback and flat constant boxes. An axis viewing range does not imply nonzero data spread. This is a managed/passive transport case, not evidence that real Excel preserves signed-zero bits or renders a chart. The old direct public Core constructor's mixed-zero wire refusal and the Windows legacy empty-table/box-summary behavior remain unchanged.

Box quartiles use the same CDF rule. Whiskers end at the most extreme admitted observations inside the fences Q1−1.5×IQR and Q3+1.5×IQR. **Outliers s** counts observations below the lower fence; **Outliers big** counts those above the upper fence. Original observation indices and available source coordinates identify outliers; rows are not relabeled after sorting. These are descriptive spread summaries, **not confidence intervals**.

Office currently has **no general chart renderer**: it writes supported tables and reports whether plot data/geometry are available, without claiming a rendered chart. Complete owning box data remain in memory. If the existing lossless serialization cap prevents an optional plot projection, that artifact reports an explicit transport-unavailable reason while independent tables remain available. No truncation, refit or larger cap is used. New Workbook and Chart Export remain unavailable in Office. Native Windows, Excel Online/Edge and Mac execution of this change is **NOT_RUN / UNOBSERVED** until separately retested by the owner; managed tests do not certify those hosts.

## Worked example

In a disposable worksheet enter two columns, including headings:

| A | B |
|---:|---:|
| 1 | 2 |
| 2 | 2 |
| 3 | 5 |
| 4 | 9 |
| 5 | *(blank)* |

Choose groups in columns and the required-header mode in Office, or **Group by Column** in Windows. Select the ordinary statistics; optionally select Shapiro–Wilk and box data. The blank in B is omitted independently, so A has five observations and B has four.

| Output row | A | B |
|---|---:|---:|
| Valid Data | 5 | 4 |
| Mean | 3 | 4.5 |
| Median | 3 | 3.5 |
| Coefficient of Variation | 0.5270462766947299 | 0.7370277311900888 |
| Variance | 2.5 | 11 |
| SD | 1.5811388300841898 | 3.3166247903554 |
| SEM | 0.7071067811865476 | 1.6583123951777 |
| Skewness | 0 | 0.6330096580207194 |
| Kurtosis | 1.7 | 1.7933884297520661 |
| Q1 | 2 | 2 |
| Q3 | 4 | 7 |
| IQR | 2 | 5 |
| Minimum | 1 | 2 |
| Maximum | 5 | 9 |
| Range | 4 | 7 |

These ordinary references follow exact rational formulas and the stated quartile convention. Independent R 4.5.1 Shapiro references are W≈0.9867621554477194, p≈0.9671739359680398 for A, and W≈0.8543819714865815, p≈0.2406699130282542 for B. Product arithmetic may differ in the last few binary64 digits within the field-specific verification budgets. The table stores numeric probabilities; presentation may show fewer digits. Both box summaries have zero lower and upper outliers. This example does not change the existing ANOVA/Kruskal–Wallis supplementary examples or their results.

For guarded output, select an empty existing-sheet anchor or a new worksheet. A fresh occupied-cell inspection requests overwrite consent. Changing input, options or destination retires old results/consent. Declining writes nothing; a partial/uncertain write requires manual inspection and must not be automatically retried.

### Large numeric worksheet selections in Office

For a reproducible check, fill B1:B250025 with each worksheet row number modulo 29. Select the rectangle using a required header. Set **Input** to 250,025 in [Global Settings](../global-settings.md#cell-limits) and run Descriptive Statistics. The report uses 250,024 observations and gives a mean of about 13.99970003. The default 100,000-cell limit reads through B100000, uses 99,999 observations and gives a mean of about 13.99936999. Each number describes the observations admitted at that limit.

Changing only **Output** changes how much of the report the worksheet receives. The same fitted summary can be written again at a new destination or after fresh overwrite consent. When Windows produces a box plot alongside a limited report, the plot uses the admitted observations. The plot is omitted with a warning if the destination cannot hold it safely.

## See also

- [Box and Whiskers](box-and-whiskers.md)
- [Normality Tests](normality-tests.md)
- [Symmetry](symmetry.md)
- [Implementation status](../implementation-status.md)
