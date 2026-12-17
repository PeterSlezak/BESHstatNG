# Kendall's Rank Correlation

Kendall’s tau-b measures monotonic association in paired observations. It uses the order of the measurements and adjusts the coefficient for ties on both axes.

## Select the data

In Windows Excel-DNA, open **Analyse → Nonparametric → Kendall's Rank Correlation**. Select the X column as Group 1 and the Y column as Group 2. The first intersecting cells supply the native labels. Numeric first cells can also be measurements.

In the Office task pane, select **Measurement X** and **Measurement Y** from different columns on the same worksheet. Choose whether the first cells are headers. Select **Validate**, **Run analysis**, and **Inspect**. Review the destination and choose **Write** to send the inspected result to Excel.

Both workflows align by physical worksheet row. Excluded rows stay identifiable. Complete pairs keep zeros and repeated measurements. Blank or error cells omit the whole pair. Numeric text is interpreted using the acquisition culture. Office applies the selected unexpected-cell policy to other nonnumeric observations. Use at least two complete pairs with variation in both columns. Both dialogs start from Global Settings alpha, with factory value 0.05, and enable full descriptive statistics on the admitted pairs.

## Coefficient and inference

Classify each unordered pair of rows as concordant, discordant, tied only on X, tied only on Y, or tied on both. Let \(N=n(n-1)/2\), \(S=C-D\), and \(T_X,T_Y\) count all pairs tied on each axis, including joint ties.

$$
\tau_b = \frac{S}{\sqrt{(N-T_X)(N-T_Y)}}.
$$

A zero denominator leaves tau-b undefined. In Office the result explains the unavailable coefficient and blocks writing it.

The report distinguishes three calculations.

- **Normal p-values.** The primary test uses \(z=S/\sqrt{\operatorname{Var}(S)}\) without continuity correction. For each axis, sum \(A=\sum t(t-1)(2t+5)\), \(B=\sum t(t-1)\) and \(C=\sum t(t-1)(t-2)\) over groups of size \(t\). With \(m=n(n-1)\), the variance for \(n>2\) is \([m(2n+5)-A_X-A_Y]/18+B_XB_Y/(2m)+C_XC_Y/[9m(n-2)]\). With two pairs varying on both axes, the variance is 1. Both tails are evaluated directly. The two-sided value is twice the small tail at \(|z|\), rounded to the available numeric precision.
- **Exact conditional permutation p-values.** For two through ten complete pairs, the calculation permutes labelled Y observations conditional on X. Equal-valued labels retain their multiplicities. For 11 through 29 pairs with both axes untied, integer inversion counts give the exact distribution. For either margin tied at 11 through 29 pairs, and for all samples of 30 or more pairs, the normal approximation is the only test. The exact lower and upper tails include equality. The exact two-sided p-value counts \(|S^*|\ge |S|\). With ties this can differ from twice the smaller inclusive tail.
- **Approximate confidence interval.** The inherited placement-score standard error estimates variability of the coefficient separately from the null variance used in the test. The interval uses the selected \(1-\alpha\) normal critical value and clips to [−1, 1]. It is a large-sample approximation. The historical placement-score calculation can collapse to an endpoint on perfectly ordered untied data. The review reproduces the calculation and its clipping. Coverage of the tied and boundary cases is a separate scientific question.

BESH.NP.KENDALL_TAU requires three usable pairs and returns the compiled coefficient. BESH.NP.KENDALL_P requires four and returns the primary normal two-sided p-value. Worksheet alpha defaults to 0.05 and does not change either worksheet return value. The worksheet functions return a numeric Excel error for a constant margin or a sample beyond the calculation limit. The compiled Windows dialogs, worksheet functions and Kendall correlation-matrix calculation share the corrected coefficient. The work limit is 5,000 complete pairs, or at most 12,497,500 comparisons for the coefficient. Cancellable callers can interrupt the pair comparisons or exact enumeration.

## Worked data

Copy the four columns into a worksheet. Run the untied columns together, then the tied columns together.

```csv
Untied X,Untied Y,Tied X,Tied Y
1,1,1,1
2,3,1,2
3,2,2,2
4,6,3,4
5,5,3,4
6,4,4,3
```

| Fixture | C | D | X only | Y only | Joint | S | Tau-b | Exact two-sided p |
| --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
| Untied | 11 | 4 | 0 | 0 | 0 | 7 | 7/15 | 196/720 |
| Tied | 10 | 2 | 1 | 1 | 1 | 8 | 8/13 | 84/720 |

For the tied data the inclusive lower tail is 688/720 and the inclusive upper tail is 48/720. Twice the smaller tail is 96/720. The absolute-score two-sided probability is 84/720. The tied null variance is 24.6 and the normal two-sided p-value is about 0.1067541. At alpha 0.05 the approximate placement-score confidence interval is [0.10619294, 1]. The preceding Windows calculation used the untied variance and gave about 0.0828898 for the normal p-value. See [R Kendall association inference](https://stat.ethz.ch/R-manual/R-devel/library/stats/html/cor.test.html).

Download the [R reproduction](../assets/data/kendall-rank-correlation.R) or the [Python reproduction](../assets/data/kendall-rank-correlation.py).

## Windows dialog

![Kendall input](../assets/images/025kendallstau/025kendallstau_input.png)

![Kendall options](../assets/images/025kendallstau/025kendallstau_options.png)

![Kendall results](../assets/images/025kendallstau/025kendallstau_results.png)

See [Spearman Rank Correlation](spearman-rank-correlation.md) and [Theil–Sen Simple Regression](theil-sen-simple-regression.md).
