# Cohen's / Weighted Kappa

Cohen’s kappa estimates agreement beyond chance between two raters or classification methods on the same items. Use unweighted kappa for nominal categories. Use ordinal weights when a difference of one category is less serious than a difference of several categories.

## Select the paired ratings

In the Office add-in, open **Agreement → Cohen's / Weighted Kappa**. Select one column for each rater on the same worksheet. A pair comes from one physical worksheet row in the overlap of the ranges. If the columns have headers, the first overlapping row supplies the report labels. With headers disabled, that row can contribute a pair.

Leave at least two complete pairs and at least two distinct categories across both raters. Missing values, whitespace-only text and Excel errors exclude both ratings on that row. Numeric zero and logical values can be categories. The task pane uses at most 100 levels, which gives a category square of at most 10,000 cells.

Leading and trailing spaces are trimmed from text. Letter case remains significant. If text and a different cell type map to the same category code, Office points to the affected cells. For example, enter all occurrences of the category as numeric `1` or all as text `1`. Repeated items and repeated rating combinations remain in the estimate when their rows are eligible.

## Choose weights and confidence intervals

Both the Office panel and the Windows dialog start with **Unweighted**, **Analytical**, and the global alpha, which starts at 0.05. Alpha determines the two-sided confidence level \(100(1-\alpha)\%\). The Office control accepts values from 0.001 through 0.999.

| Weighting | Agreement weight for categories \(i,j\) among \(k\) levels |
| --- | --- |
| Unweighted | 1 for the same category and 0 otherwise |
| Linear or Cicchetti–Allison | \(1-\lvert i-j\rvert/(k-1)\) |
| Quadratic or Fleiss–Cohen | \(1-(\lvert i-j\rvert/(k-1))^2\) |

In the dialogs, levels follow first encounter down the aligned rows, reading rater 1 then rater 2 within each pair. With ordinal weights, check that this order reflects the intended distances. The confusion and weight matrices use that same order for rows and columns. The worksheet functions support a separate explicit category order. They default to Quadratic and Analytical. The worksheet custom weighting token returns an error because the worksheet signature has no matrix argument.

| Interval | Calculation and availability |
| --- | --- |
| Analytical | A centered multinomial influence calculation and a normal interval bounded to \([-1,1]\). Exact zero variance gives a singleton interval and an unavailable Wald test. |
| Jackknife | Leave out one complete pair at a time and form a t interval. Every deletion must give a defined estimate. With two pairs the method uses the analytical interval and reports the fallback. |
| Bootstrap percentile | Resample paired ratings with replacement and take the lower and upper percentiles of usable kappa estimates. |
| Bootstrap BCa | Adjust the percentile probabilities for bias and acceleration. Bias uses the fraction strictly below the observed kappa, excluding exact ties. Acceleration requires every deletion estimate and variation among them. An extreme rank or undefined adjustment leaves the BCa limits unavailable. |

Bootstrap accepts 200 to 10,000,000 requested replicates and starts at 2,000. Resampling keeps the original category and weight schema. The completion notes report the effective seed, attempted and usable replicates, and failed draws where applicable. The dialogs use the global seed when set and otherwise resolve a time-based seed. The worksheet functions also accept an explicit seed.

## Validate, run and inspect

1. Select both rating ranges and the options. Choose **Validate input** to review admitted pairs and excluded rows.
2. Choose **Run analysis** and inspect the coefficient, the available interval, and the disagreement cells in the confusion matrix.
3. Choose an output destination and select **Inspect output destination**. After you review it, choose **Write inspected results** and confirm any overwrite prompt.

Validation, analysis and inspection leave the workbook unchanged. If you change the input, options, or output destination, inspect the current result and destination before granting write consent.

## Read the report

Let \(p_{ij}\) be the observed proportion for the pair of categories \(i,j\). Let \(r_i\) and \(c_j\) be the row and column margins. The report computes weighted observed and expected agreement and then kappa.

$$
P_o = \sum_{ij}w_{ij}p_{ij}, \qquad
P_e = \sum_{ij}w_{ij}r_i c_j, \qquad
\kappa = \frac{P_o-P_e}{1-P_e}.
$$

An estimate of 1 represents perfect agreement. Zero represents agreement at the expected level given the margins, and negative values mean less agreement than expected. A value of \(P_e=1\) leaves kappa undefined. Compare the observed agreement alongside kappa when category proportions are uneven.

The report shows both ordinary and weighted agreement. The approximate two-sided Wald test of zero kappa uses the fitted standard error. The confusion matrix gives the number of items for each combination of ratings. The report also shows weights when there are at most ten categories. Kappa produces tables.

## Worked example

Enter 30 paired ratings using these counts. Expand each count into item rows, reading each matrix row from left to right. Enter the rater names in the first row and select both rating columns with headers enabled. The first-encounter order is Low, Medium, High.

| Rater 1 \ Rater 2 | Low | Medium | High |
| --- | ---: | ---: | ---: |
| Low | 8 | 1 | 1 |
| Medium | 2 | 5 | 1 |
| High | 0 | 3 | 9 |

At alpha 0.05, 22 of 30 pairs agree exactly. With unweighted kappa the expected agreement is \(76/225\).

| Weights | Weighted observed | Weighted expected | Kappa | Analytical 95% interval |
| --- | ---: | ---: | ---: | --- |
| Unweighted | 0.733333 | 0.337778 | 0.597315 | [0.361224, 0.833407] |
| Linear or Cicchetti–Allison | 0.850000 | 0.541111 | 0.673123 | [0.461648, 0.884599] |
| Quadratic or Fleiss–Cohen | 0.908333 | 0.642778 | 0.743390 | [0.535768, 0.951012] |

The independent scripts calculate the weights, chance agreements, and analytical standard errors directly from the counts. They use base R or the Python standard library. The analytical approximation in the add-in can differ in the last displayed digits. [Download the R example](../assets/data/cohens-kappa.R) or [download the Python example](../assets/data/cohens-kappa.py).

With Quadratic weights, alpha .05, seed 127 and 200 attempts on the row-major example, the percentile limits are [0.4841090709, 0.8937972569]. Genuine BCa gives [0.4466069817, 0.8875269568]. The 200 usable draws include 96 estimates strictly below the observed kappa and one tie.

## Availability and interpretation

When a required deletion leaves expected agreement equal to one, the point and tables can remain available while jackknife standard error and limits are unavailable. A BCa failure can leave a supported bootstrap standard error. The notes identify any separately supported analytical Wald fallback. When the test is defined, its small-tail probability is computed directly. A numeric zero denotes underflow. An unavailable test has empty inference fields. Office can write a supported partial report after the same inspection and consent steps. The [agreement worksheet reference](../udf/agreement.md) describes both exported kappa functions.

## Historical Windows example

The Windows ribbon route is **BESH Stat NG → Analyse → Agreement → Cohen's / Weighted Kappa**. Select paired rating columns, choose the options, and choose **Compute**. The historical example [106cohenskappa.csv](../assets/data/106cohenskappa/106cohenskappa.csv) contains 51 rating pairs and gives an unweighted kappa of approximately 0.707965.

![Historical Excel-DNA Kappa input dialog](../assets/images/106cohenskappa/106cohenskappa_input.png)

![Historical Excel-DNA Kappa options](../assets/images/106cohenskappa/106cohenskappa_options.png)

![Historical Excel-DNA Kappa summary](../assets/images/106cohenskappa/106cohenskappa_results1.png)

![Historical Excel-DNA Kappa matrices](../assets/images/106cohenskappa/106cohenskappa_results2.png)

## References and related methods

- Cohen, J. (1960). A coefficient of agreement for nominal scales. *Educational and Psychological Measurement*, 20(1), 37–46.
- Cohen, J. (1968). Weighted kappa. Nominal scale agreement with provision for scaled disagreement or partial credit. *Psychological Bulletin*, 70(4), 213–220.
- [Lin’s concordance correlation coefficient](lins-ccc.md)
- [Agreement input and result foundation](../implementation-notes.md#agreement-input-and-result-foundation)
