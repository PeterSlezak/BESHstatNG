# Theil-Sen Simple Regression

Theil–Sen estimates a straight-line relationship between a predictor \(X\) and a response \(Y\) using the median of pairwise slopes. The slope is in response units per predictor unit.

## Select the data

In Windows Excel-DNA, open **Analyse → Nonparametric → Theil-Sen Simple Regression**. Select the response Y as **Group 1** and the predictor X as **Group 2**. The first intersecting cells supply native labels and also remain candidates for numeric data.

In the Office task pane, select **Predictor X** first and **Response Y** second. Choose whether the first cells are headers. Select **Validate**, **Run analysis**, and **Inspect**. Review the destination and choose **Write** to place the tables and the plot. Windows and Office both draw the fitted line from the smallest to the largest observed X.

Both workflows take complete pairs from the physical row overlap on one worksheet. A blank or error drops the whole pair. Numeric text follows the acquisition culture. Office applies the selected unexpected-cell policy to other nonnumeric observations. Zeros and eligible repeated rows remain in the fit. Two complete observations with distinct X can give one slope. No fit is defined when all X values agree. Office accepts at most 2,000 complete pairs after admission. The Windows calculation counts usable slopes before allocating and accepts up to 50,000 complete rows and 4,000,000 distinct-X slopes. A sparse design can use many rows with little slope storage.

## Point model and slope uncertainty

For every unordered row pair with distinct predictor values, compute \((y_j-y_i)/(x_j-x_i)\). Equal-X pairs are counted and skipped. Horizontal slopes and duplicate slopes remain. The fitted slope \(b\) is the middle ordered slope, or the average of the two middle ordered slopes for an even count.

The intercept is \(a=\operatorname{median}(Y)-b\operatorname{median}(X)\). This separate-medians convention can give a different value from the median of \(y_i-bx_i\).

Windows and Office show the point model and an approximate confidence interval for the slope. Office writes coefficients and limits as numeric cells. Descriptive statistics are initially enabled. Alpha follows the global preference with factory value 0.05. There is no worksheet Theil–Sen function.

Sen’s large-sample method locates endpoints among the sorted slopes. Use \(M\) valid slopes and \(d=z_{1-\alpha/2}\sqrt{V}\), where \(V=[n(n-1)(2n+5)-A_X-A_Y]/18\) and each \(A\) sums \(t(t-1)(2t+5)\) over axis tie groups. The one-based ranks are round-to-even of \((M-d)/2\) and one plus round-to-even of \((M+d)/2\), clipped to \([1,M]\). When rounding is sensitive at a half-rank, the calculation compares alpha directly to the cutoff tail at higher precision. A zero or negative \(V\) leaves the limits blank. Clipping can select the extreme slopes for a small sample. The interval remains approximate. See [SciPy’s separate-medians Theil–Sen estimator](https://docs.scipy.org/doc/scipy/reference/generated/scipy.stats.theilslopes.html).

The previous calculation omitted the tie terms and the upper-rank increment. These corrections can change the interval while preserving the estimator. Pairwise slopes and medians use the original admitted numeric values. When a nonzero result falls outside the representable range, its field is unavailable. Related output can ask for a change of measurement units.

## Plot

The chart has the observed points and one fitted **Nonparametric Fit** segment. The segment spans the observed predictor range. Its endpoint values and the numeric coefficients come from the same completed fit. The endpoint calculation retains unrounded intermediates, which matter for extreme magnitudes and subnormal values. Office adapts axis-label precision for narrow ranges. In Office the plot is placed below the tables. The point locations and original worksheet rows are retained even when two points occupy the same position.

## Worked data

```csv
Predictor,Response
1,1
1,2
2,2
3,4
3,4
4,3
```

There are 15 unordered pairs, two equal-X pairs and 13 valid slopes. The slope is 1 and the separate-medians intercept is 0. The median of residuals at that slope is 0.5. The fitted endpoints are (1, 1) and (4, 4). The approximate 95% slope limits are [−1, 2].

For X = (1, 1, 2, 3, 5, 8) and Y = (2, 4, 4, 7, 9, 16), the 14 valid slopes have central values 7/4 and 9/5. The slope is 71/40 and the intercept is 17/16. The corrected 95% limits are [1, 5/2].

For X = (1, 2, 3, 4, 5, 6, 7, 8, 9, 10) and Y = (2, 5, 4, 11, 7, 13, 16, 14, 22, 18), the 45 slopes give slope 2 and intercept 1. The endpoints are (1, 3) and (10, 21). At alpha 0.05 ranks 12 and 34 give limits [5/4, 3].

Download the [R reproduction](../assets/data/theil-sen-regression.R) or the [Python reproduction](../assets/data/theil-sen-regression.py).

## Windows dialog

![Theil–Sen input](../assets/images/026theilsen/026theilsen_input.png)

![Theil–Sen options](../assets/images/026theilsen/026theilsen_options.png)

![Theil–Sen results](../assets/images/026theilsen/026theilsen_results.png)

See [Kendall's Rank Correlation](kendalls-rank-correlation.md) and [chart descriptions and host limits](../implementation-notes.md#chart-descriptions-and-host-limits).
