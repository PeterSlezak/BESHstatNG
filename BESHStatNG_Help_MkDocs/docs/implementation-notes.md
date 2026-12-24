# Reading reports and charts

Start with the method guide for the selected analysis. Check the rows used, the definition of the reported statistic and the meaning of any uncertainty limits. When you compare two reports, match the data, grouping, method choices, confidence level and rounding.

## Statistical reports

- **Dunnett** compares each treatment with one specified control and gives simultaneous confidence intervals. **Hsu MCB** compares each group with the best of its other groups under the chosen direction. See [multiple comparisons in one-way ANOVA](methods/one-way-anova.md).
- **Friedman–Nemenyi** ranks treatments within complete blocks. The rank diagram and mean-rank plot are initially unchecked. Read the critical-difference scale and all-pairs table together. See [critical-difference diagram and mean-rank plot](methods/friedman-test.md#critical-difference-diagram-and-mean-rank-plot).
- **Paired tests** use whole pairs from the same observation. Check which column is first before interpreting the sign of a difference. See [paired t-tests](methods/paired-t-tests.md).
- **Agreement** requires aligned paired measurements or a subject-by-rater layout, depending on the analysis. See [selecting agreement measurements](data-selection.md#selecting-agreement-measurements).

## Chart descriptions and host limits

In Excel for Windows, use the chart title, legend, axis labels and any description in the chart’s alternative text. Summary markers, reference lines and bands have meanings specific to the plot. For instance, Ratio = 1 is the null reference for a log-ratio interval plot and Coefficient = 0 is the null reference for an ordinal coefficient plot. A chart color works best alongside a label or marker shape.

When exporting a chart as an image, supply its method, axes and important results in the surrounding text or in image alt text. An exported image has no interactive Excel chart description. See [Chart Exporting](export-chart.md) and [Feature availability and limits](implementation-status.md).

<a id="blockedsubject-preparation-boundary"></a>
<a id="blocked-subject-preparation-boundary"></a>

## Complete-block layout

For repeated-measures ANOVA, put the conditions in columns with one row per subject. Use the same subjects and condition order in every measurement column. Check how missing visits affect retention before comparing conditions.

<a id="agreement-input-and-result-foundation"></a>

## Paired measurements and ratings

Choose a consistent X/Y orientation and check the number of admitted pairs. For ICC, check the rater columns and the selected ICC model. See [agreement data selection](data-selection.md#selecting-agreement-measurements).

<a id="range-free-sample-size-planning"></a>

## Sample size and power

Enter design parameters directly in the sample-size calculator. Check whether the solution is per group, per subject or per event. Record the alpha, target power and effect or precision assumptions with the result.

<a id="gee-fit-state-and-reference-scope"></a>

## Comparing GEE results

Use the same model, observations, weights and covariance conventions when comparing results across packages. If an analysis refuses the fit, review convergence, rank and availability before requesting fitted-model queries.
