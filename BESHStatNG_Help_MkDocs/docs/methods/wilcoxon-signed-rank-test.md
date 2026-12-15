# Wilcoxon Signed Rank Test

The Wilcoxon signed-rank test compares two measurements taken on the same subjects or matched units. It tests whether the distribution of their differences is symmetric about zero. Under a symmetric location model, it tests for a zero location shift. Use independent pairs and measurements for which differences and their magnitudes are meaningful.

## Select paired measurements

Select one column for the first measurement and one for the second on the same sheet. The references can start and end at different rows or appear in either visual order. The analysis pairs cells at the same physical worksheet row in the overlap, then excludes a row when either member cannot be admitted as a number. The difference is always **first minus second**. Headers and cells outside the overlap do not enter the calculation. Changing either reference can change the admitted pairs.

In the Windows Excel-DNA add-in, choose **BESH Stat NG → Analyse → Nonparametric → Wilcoxon Signed Rank Test**. The first overlap row supplies the native column labels. Numeric values in that row are eligible for analysis. The **Options** tab starts with **Sign Test** and **Full Descriptive Statistics** checked. Alpha comes from the current settings (factory default .05), within .001 to .999. Select an existing location, a new worksheet, or a new workbook and click **Compute**. The add-in checks the destination and seeks overwrite consent when needed.

In the Office add-in development workflow, pick the references and header mode, then **Validate**, **Run**, and inspect the tables. The same two supplements are initially enabled. Alpha inherits the session preference until you override it. Use **Write** to choose a current-sheet range or a named new sheet and review any overwrite request. A change to the references or options requires a fresh inspection before writing. This analysis produces tables.

The worksheet functions [BESH.NP.WILCOX_P_NORM](../udf/nonparametric.md#beshnpwilcox_p_norm) and [BESH.NP.WILCOX_P_EXACT](../udf/nonparametric.md#beshnpwilcox_p_exact) pair their supplied arrays by position. Worksheet function arguments can therefore describe a different pair set from the two-reference dialog.

## Signed ranks and p-values

The report distinguishes all admitted pairs, \(n\), from the number of nonzero differences, \(m\). Both positive and negative zero are omitted from the signed-rank calculation. Every nonzero difference contributes a rank of its absolute magnitude. Equal magnitudes receive average ranks. The reported \(W^+\) is the sum of ranks for the positive differences. Other software may use the smaller of the positive and negative rank sums as its two-sided statistic.

Let \(S\) be the total rank sum and \(Q\) the sum of squared midranks. The null mean is \(S/2\), and the tie-adjusted variance is \(Q/4\). The normal approximation moves the signed deviation towards the mean by at most .5:

\[
Z=\frac{\mathrm{sign}(W^+-S/2)\max(0,|W^+-S/2|-0.5)}{\sqrt{Q/4}},
\qquad p=2\Phi(-|Z|).
\]

For \(1\le m\le60\), exact probabilities count all \(2^m\) equally likely labelled sign assignments to the observed midranks. The lower and upper tails include the observed rank sum. The two-sided tail includes every rank sum at least as far from the null mean. Tied absolute ranks are supported. Swapping the two measurements negates Z, exchanges the exact lower and upper tails, and preserves both two-sided p-values.

If complete pairs exist and all differences are zero, the report uses the historical primary p=1 convention and identifies that the differences supply no signed-rank information. Z and exact probabilities are unavailable. With no complete pairs the input is insufficient. A subtraction that overflows is reported as unavailable or invalid with an input diagnostic.

## Shift estimate and confidence interval

The Hodges–Lehmann estimate is the median of the \(n(n+1)/2\) Walsh averages \((d_i+d_j)/2\), where \(i\le j\). It includes zero differences and repeated Walsh averages with their multiplicity. It is an estimate on the difference scale with its sign determined by the selected order.

For at least four complete nonzero differences with distinct absolute magnitudes, the continuous symmetric shift model supports an interval from the ordered Walsh averages. Through 60 pairs, the method takes the largest integer \(k\) whose exact lower-tail probability is at most \(\alpha/2\), then uses the one-based Walsh ranks \(k+1\) and \(n(n+1)/2-k\). The report gives the attained confidence \(1-2\Pr(W^+\le k)\) and the nominal level \(1-\alpha\). A finite 95% exact interval is unattainable with four or five pairs. For more than 60 pairs, the same endpoint rule uses a continuity-corrected normal cutoff and reports the nominal level as approximate.

The report explains an unavailable interval, including ties, zeros, small samples or an unattainable cutoff. A valid shift estimate can still appear. The Walsh working array is bounded at 8,388,608 values. Large nonconstant samples outside this bound can still produce signed-rank and Sign Test results.

## Optional tables

The **Sign Test** counts the positive and negative differences. It tests equal conditional sign probabilities among the nonzero pairs. Its two-sided p-value doubles the inclusive smaller binomial tail under probability .5, capped at 1. An all-zero sample uses the labelled no-information p=1 convention.

**Full Descriptive Statistics** summarizes the first measurement, second measurement, and first-minus-second difference on exactly the admitted pairs. Complete pairs with zero differences contribute to all three columns.

## Worked examples

Download [the paired CSV](../assets/data/wilcoxon-signed-rank/worked-pairs.csv), [the Python/SciPy script](../assets/data/wilcoxon-signed-rank/reproduce.py), and [the R script](../assets/data/wilcoxon-signed-rank/reproduce.R) to one folder. Execute either script from that folder. The scripts explicitly use the test's sign-assignment and zero conventions. The R script also shows the installed library's normal test and interval for comparison. Their finite-sample confidence methods and default tie handling may differ from this workflow.

| First-minus-second differences | Admitted / nonzero | W+ | Normal p | Exact two-sided / lower / upper | HL estimate | Sign p |
|---|---:|---:|---:|---|---:|---:|
| 1, 2, 3, 4, 5, 6 | 6 / 6 | 21 | .0360316862 | 2/64, 64/64, 1/64 | 3.5 | .03125 |
| −1, −2, −3, −4, −5, −6 | 6 / 6 | 0 | .0360316862 | 2/64, 1/64, 64/64 | −3.5 | .03125 |
| 0, 1, −1, 2, −2, 3, 3, −4, 0 | 9 / 7 | 16 | .7987883079 | 102/128, 85/128, 51/128 | .5 | 1 |
| 3, −2, 5, 2 | 4 / 4 | 8.5 | .2692941367 | 6/16, 15/16, 3/16 | 2.25 | .625 |
| 0, 0, 0, 0 | 4 / 0 | 0 | 1, qualified | Unavailable | 0 | 1, qualified |

With alpha .05 the first two intervals are [1,6] and [−6,−1] and both attain confidence .96875. The other three examples have an unavailable interval. For the fourth example, select the references with headers in A20 and K20 from the [missing-pair data](../assets/data/paired-differences/missing-pairs.csv). The admitted physical rows are 21, 24, 25 and 26. The missing entries at rows 22 and 23 leave those row identities intact.

### Windows column selection — paired columns

A:A and B:B use the same physical pair rows as their occupied bounded equivalents. For rows `(10,8)`, `(blank,6)`, `(20,blank)`, and `(30,21)` below the headers, rows 2 and 5 are admitted. See [whole-column selection, headers, size limits and output anchors](../data-selection.md#whole-columns-in-windows-dialogs).

## Historical Windows screenshots

These screenshots show the Windows dialog and earlier report labels. The worked examples above use the current calculation. The original screenshot example uses the first two columns of [023skillingsmack.csv](../assets/data/023skillingsmack/023skillingsmack.csv).

![Wilcoxon Signed Rank Test – Input](../assets/images/019wilcoxon/019wilcoxon_input.png)

![Wilcoxon Signed Rank Test – Options](../assets/images/019wilcoxon/019wilcoxon_options.png)

![Wilcoxon Signed Rank Test – Earlier results](../assets/images/019wilcoxon/019wilcoxon_results1.png)

![Wilcoxon Signed Rank Test – Descriptive statistics](../assets/images/019wilcoxon/019wilcoxon_results2.png)

## References and related methods

- [Walsh averages and the signed-rank confidence interval](https://www.stat.purdue.edu/~dasgupta/np.pdf#page=19)
- [R signed-rank test documentation](https://search.r-project.org/R/refmans/stats/help/wilcox.test.html)
- [Paired (single sample) T tests](paired-t-tests.md)
- [Mann–Whitney test](mann-whitney-test.md)
- [Descriptive statistics](descriptive-statistics.md)
