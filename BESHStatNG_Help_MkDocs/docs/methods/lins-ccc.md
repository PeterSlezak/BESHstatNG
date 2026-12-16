# Lin's Concordance Correlation Coefficient

Lin’s concordance correlation coefficient (CCC) estimates agreement between two quantitative measurements of the same items. It combines linear association with how closely the measurements agree in location and spread. A high Pearson correlation can accompany a low CCC when one method systematically shifts or rescales the other.

## Select the paired measurements

In the Office add-in, open **Agreement → Lin's Concordance Correlation Coefficient**. Select a reference column (X) and a test column (Y) on the same worksheet. A pair comes from one physical row in the overlap of the two selections. With headers enabled, the first overlapping row supplies the names. The report and plot use the same admitted rows.

Use the same measurement units for both methods. At least three complete, finite pairs and variation in both columns are required. A blank member excludes the row. The Office unexpected-cell policy determines whether text, logical values and Excel errors block input or lead to whole-pair exclusions. Zeros, negative values and repeated pairs remain eligible. The method is for independent paired measurements. Repeated measurements clustered by subject require a different design.

## Choose confidence intervals

The Office panel and Windows dialog start with **Analytical**, a null concordance of 0, and the global alpha, which starts at 0.05. The Office controls accept alpha from 0.001 through 0.999 and a null concordance from −0.99 through 0.99.

| Method | Calculation |
| --- | --- |
| Analytical | A Fisher z-style approximation based on \(1/\sqrt{n-3}\) on the transformed scale. With exactly three pairs, only the point and decomposition are available under this option. |
| Bootstrap percentile | Resample whole pairs with replacement, retain usable fits and take empirical percentiles. |
| Bootstrap BCa | Use the paired bootstrap distribution and the complete leave-one-out set. Bias uses exact binary64 midranks, with half weight on ties. Each deletion must retain at least three eligible pairs and variation in both columns. Acceleration requires variation among the omission statistics. |

The bootstrap control starts at 2,000 and accepts 200 to 10,000,000 requested replicates. Increase it to reduce Monte Carlo variability when numerical eligibility permits. Computation notes report the effective seed and available draw counts. The dialogs use the global random seed when set and otherwise resolve a time-based seed. Worksheet functions also accept an explicit seed. A matched seed across different programs can yield different results because random streams, observation order, interval formulas and rounding can differ.

## Validate, run and inspect

1. Select the paired measurements and options. Choose **Validate input** to review rows and resolve any input warnings.
2. Choose **Run analysis**. Inspect the CCC, related statistics, and chart. The plotted-pair table identifies which worksheet row supplied each pair.
3. Choose an output destination and select **Inspect output destination**. After you review it, choose **Write inspected results** and confirm any overwrite prompt.

The workbook remains unchanged through input validation, analysis and destination inspection. If you change the inputs, options or destination, inspect the current result and destination before granting write consent.

## Method and interpretation

CCC uses sample variances \(s_x^2\) and \(s_y^2\) and sample covariance \(s_{xy}\), all with divisor \(n-1\).

$$
\rho_c = \frac{2s_{xy}}{s_x^2+s_y^2+(\bar x-\bar y)^2}
       = r\,C_b.
$$

| Statistic | Interpretation |
| --- | --- |
| CCC | Combined concordance between the two measurements |
| Pearson r | Linear association |
| Bias-correction factor \(C_b\) | Accuracy relative to the identity line |
| Location shift | \((\bar x-\bar y)/\sqrt{s_xs_y}\), positive when the reference averages higher |
| Scale shift | \(s_x/s_y\), above one when the reference measurements are more dispersed |

Exchanging X and Y leaves CCC, Pearson r and \(C_b\) unchanged. It reverses location shift and reciprocates scale shift. An exact common change of units preserves the coefficient. Expressing the columns in different units can change it.

The approximate two-sided test compares the transformed observed CCC with the transformed selected null using the same \(n-3\) scaling. Assess practical interchangeability using agreement criteria for the measurement setting.

## Chart meaning and access

The scatterplot compares raw reference measurements on X and raw test measurements on Y with a shared numeric domain. Each observed marker corresponds to an admitted row. The identity series \(Y=X\) marks equal readings across the combined observed range. It has no paired source rows. The figure shows agreement visually alongside the completed statistics. See [chart descriptions and host limits](../implementation-notes.md#chart-descriptions-and-host-limits).

## Worked example

Copy these six pairs and select the two columns with headers enabled. Choose Analytical, alpha 0.05 and null concordance 0.

| Reference | Test |
| ---: | ---: |
| 3 | 4 |
| 5 | 4 |
| 8 | 9 |
| 9 | 12 |
| 13 | 10 |
| 16 | 19 |

| Report field | Expected value |
| --- | ---: |
| CCC | 0.8935148118 |
| Analytical 95% confidence interval | [0.2981668360, 0.9883685329] |
| Pearson r | 0.9100605938 |
| Bias-correction factor | 0.9818190326 |
| Location shift | −0.1277079858 |
| Scale shift | 0.8660254038 |
| Approximate z | 2.4925806103 |
| Two-sided p-value | 0.0126818540 |

The identity reference spans (3,3) to (19,19). The downloadable scripts independently calculate the sample moments, decomposition and Fisher approximation using base R or the Python standard library. [Download the R example](../assets/data/lins-ccc.R) or [download the Python example](../assets/data/lins-ccc.py).

## Availability and numerical scale

Exact concordance of +1 or −1 remains a valid estimate and may be a valid bootstrap endpoint. The analytical Fisher interval and Fisher test are undefined at an exact endpoint. A genuinely interior estimate can round to an endpoint on display, so the approximation uses information from the observed pairs before that rounding. Near an endpoint, small changes to the measurements can have a large effect on the Fisher transform.

BCa reports unavailable limits if a required deletion fails or the omission statistics are identical. The point, independently available test, bootstrap standard error and plot can remain available. The computation notes explain affected fields. A numeric zero for a defined probability indicates underflow. An unavailable probability is left empty.

The sample moments are centered and scaled to retain small differences at large common origins and to avoid intermediate overflow at large or tiny finite scales. Precision already lost when measurements were entered cannot be recovered. The coefficient can remain representable when a supporting value exceeds the numeric range. The plot uses the original units. Inspect the axes when using extreme scales. [Agreement worksheet reference](../udf/agreement.md).

## Historical Windows example

In Windows Excel-DNA, open **BESH Stat NG → Analyse → Agreement → Lin's Concordance Correlation Coefficient**, select the two columns and the options, and choose **Compute**. The historical [example dataset](../assets/data/101passingbablok/101passingbablok.csv) uses the `refMethod` and `testMethod` columns.

![Historical Excel-DNA Lin input dialog](../assets/images/104linsccc/104linsccc_input.png)

![Historical Excel-DNA Lin options](../assets/images/104linsccc/104linsccc_options.png)

![Historical Excel-DNA concordance report](../assets/images/104linsccc/104linsccc_results1.png)

![Historical Excel-DNA agreement results](../assets/images/104linsccc/104linsccc_results2.png)

## References and related methods

- Lin, L. I.-K. (1989). A concordance correlation coefficient to evaluate reproducibility. *Biometrics*, 45(1), 255–268.
- Lin, L. I.-K. (2000). A note on the concordance correlation coefficient. *Biometrics*, 56(1), 324–325.
- [Bland–Altman agreement](bland-altman.md)
- [Deming regression](deming-regression.md)
- [Passing–Bablok regression](passing-bablok-regression.md)
- [Intraclass correlation coefficients](intraclass-correlation-coefficients.md)

## Agreement preparation

[Agreement input and result foundation](../implementation-notes.md#agreement-input-and-result-foundation)
