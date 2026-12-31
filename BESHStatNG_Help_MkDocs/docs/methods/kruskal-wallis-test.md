# Kruskal-Wallis Test

Use **Nonparametric → Kruskal-Wallis Test** to compare two or more independent groups with numeric or ordered outcomes. The omnibus test asks whether the groups have systematically different ranks. You can also choose one method for all pairwise comparisons and request descriptive statistics, variance checks and box output.

Observations should be independent within and between groups. With similar distribution shapes and spreads, differences in ranks can support a shift in typical values. Groups can also differ in shape or spread, so a rank result alone does not establish a difference in medians. Small groups, heavy ties and unbalanced designs can limit the accuracy of the p-value approximations. The worked examples below illustrate the calculations using deliberately small datasets.

## Run the test in Excel

### Select the observations

- **Group by Column (wide).** Use one column per group. Include a text heading to name each group. Leave unused cells blank when group sizes differ.
- **Group by ID (long).** Use aligned ranges for the group IDs and numeric values. Each distinct ID defines a group. Keep the labels and observations on the same rows.

Blanks are missing observations. In Windows, nonnumeric observations are skipped. The Office [numeric input preference](../global-settings.md#non-numeric-input-cells-in-office) specifies how it handles unexpected nonnumeric cells. Every calculation uses the observations admitted for the run.

![Windows Kruskal–Wallis Input tab showing a group-by-column selection](../assets/images/020kruskalwallis/020kruskalwallis_input.png)

### Windows Excel

1. On the **BESH Stat NG** ribbon, choose **Nonparametric → Kruskal-Wallis Test**.
2. On **Input**, select the data and choose **Output Range**, **New Worksheet** or **New Workbook**.
3. On **Options**, choose the **Post hoc method** and, when available, the **P-value adjustment**. The tab shows the effective alpha from global settings. Select any supplementary outputs.
4. Select **Compute** to run the test and publish the report.

**Reset post hoc options** restores Dunn with Bonferroni. The descriptive, box and variance choices remain available on the same tab.

![Windows Kruskal–Wallis Options tab showing DSCF, its built-in single-step adjustment and the effective alpha](../assets/images/020kruskalwallis/kruskal-wallis-post-hoc-options.png)

### Office task pane

1. Choose **Kruskal-Wallis Test** under **Nonparametric** and select the data.
2. Set **Post hoc method**, **P-value adjustment** when available, and any supplementary outputs. The run inherits the global alpha unless you override it for this analysis.
3. Select **Run analysis**, review the preview, and select **Write results** to publish to an existing worksheet or a new worksheet. Use **Cancel** while a pairwise calculation is running to stop it before results are available.

![Office Kruskal–Wallis statistical options showing alpha, DSCF and the single-step adjustment](../assets/images/020kruskalwallis/kruskal-wallis-post-hoc-office-options.png)

The global [Input and Output limits](../global-settings.md) apply. An input limit can change the admitted groups and observations. An output limit can shorten the visible report. The post hoc adjustment still uses all pairs from the admitted input. Use the truncation notice to see whether more rows are available for the completed analysis. The post hoc calculation supports up to 250,000 pairs. DSCF also has work limits for ranking and evaluating the range probabilities. The report explains when pairwise inference is unavailable and retains the omnibus and selected supplements. In Office, the background calculation can also stop if its time or memory allowance is exceeded. A completed report can be sent to a different destination or written again with a higher Output limit.

## Options

Choose the method, adjustment and alpha before looking at p-values. Comparing several procedures and choosing the one with the smallest p-value increases the chance of reporting a false positive.

| Post hoc method | Ranks and reference | Adjustment | When pairwise inference is available |
|---|---|---|---|
| None | Omnibus and selected supplementary output only | — | No pair table |
| Dunn | Ranks pooled across all groups, normal reference | Holm or Bonferroni | Two or more groups with positive pooled rank variance |
| Conover–Iman | Ranks pooled across all groups, Student t reference using within-group rank variation | Holm or Bonferroni | Three or more groups, a valid tie-corrected omnibus p-value at or below alpha, and positive residual degrees of freedom and rank variance |
| Dwass–Steel–Critchlow–Fligner (DSCF) | Ranks recomputed within each pair, studentized-range reference | Single-step (built in) | Three or more groups. Individual pairs with zero pair rank variance or an unavailable numerical probability have no decision |

**Dunn with Holm is the recommended routine choice.** Holm controls family-wise error and can give smaller adjusted p-values than Bonferroni. Both hosts initially select and reset to **Dunn with Bonferroni** for continuity with earlier reports. When first selecting Conover–Iman, the suggested adjustment is Holm. DSCF supplies one simultaneous p-value per pair.

BESHStatNG uses the **protected Conover–Iman** convention. The tie-corrected omnibus probability must be at or below the effective alpha before Conover–Iman inference is reported. The report explains when pairwise inference is withheld. A prespecified Dunn or DSCF family can be evaluated independently of the omnibus decision. [Conover–Iman procedure and omnibus condition](https://rdrr.io/cran/conover.test/man/conover.test.html)

Dunn compares every pair of independent groups using ranks. **Dunnett** is a separate many-to-one procedure for comparing treatments with a designated control.

Optional outputs include full descriptive statistics, box summaries and plots, and Fligner–Killeen, median-centered Levene, squared ranks and Bartlett variance checks. Windows can draw the box chart. Office provides the box summary and prepared plot data. See [Descriptive Statistics](descriptive-statistics.md), [Box and Whiskers](box-and-whiskers.md) and [Homogeneity of Variance](homogeneity-of-variance.md).

## Read the report

The omnibus table reports the sample size, number of groups, uncorrected \(H\), tie-corrected \(H_c\), and their separate **P-value (uncorrected)** and **P-value (tie-corrected)**. These are upper-tail chi-square probabilities with \(k-1\) degrees of freedom. Use the tie-corrected result for omnibus inference when there are ties. If all observations are equal, the corrected inference is undefined.

The selected pair table follows the omnibus. It names the procedure and adjustment, effective alpha and the size of the full family. **Group A** and **Group B** follow admitted group order. The differences and signed statistics use **A minus B**. For example, a negative rank difference means A has a lower mean rank than B. Rank differences are measured in ranks and cannot be read as a difference in the original outcome units.

Dunn and Conover–Iman show the pooled mean rank difference, standard error, signed statistic, raw two-sided p-value and adjusted p-value. Conover–Iman also shows its residual degrees of freedom. DSCF shows the pair-local mean rank difference, signed standardized statistic, \(q\), and simultaneous two-sided p-value. Decisions use the unrounded adjusted or simultaneous p-value at or below alpha. An unavailable row or method has no significance decision. If a valid positive p-value is smaller than the worksheet can store, its cell shows **Below worksheet numeric range**. The report uses the computed probability for inference, including positive tails too small to store as ordinary numbers. A very small probability in one pair does not prevent adjustment of the complete family.

The optional descriptive statistics, homogeneity checks and box output follow the main tables. See these examples of the [Windows descriptive and box output](../assets/images/020kruskalwallis/020kruskalwallis_result2.png) and the [variance-homogeneity output](../assets/images/020kruskalwallis/020kruskalwallis_result3.png).

### Worksheet function

The Windows worksheet function [BESH.NP.KW_MCP](../udf/nonparametric.md#beshnpkw_mcp) returns the existing four-column Dunn–Bonferroni spill with a nonnegative \(Z\), a signed mean rank difference and an adjusted two-sided p-value. Use the interactive method for Holm, Conover–Iman or DSCF.

## Calculations

### Pooled ranks and omnibus

Let \(n_i\) be the number of admitted observations in group \(i\), \(N=\sum_i n_i\), and \(k\) the number of groups. Rank all observations from 1 to \(N\) and assign tied observations their average rank. Ties use exact equality of admitted numeric values. Let \(\bar R_i\) be group \(i\)'s mean of the pooled ranks, and let \(t_b\) be the size of tie block \(b\).

\[
H = \frac{12}{N(N+1)}\sum_i n_i\left(\bar R_i-\frac{N+1}{2}\right)^2,\quad
T = \sum_b(t_b^3-t_b),\quad C = 1-\frac{T}{N^3-N},\quad H_c = H/C.
\]

The uncorrected and corrected probabilities use \(\Pr(\chi^2_{k-1}\ge H)\) and \(\Pr(\chi^2_{k-1}\ge H_c)\), respectively. The pooled sample rank variance is

\[
S^2 = \frac{\sum_{i,j}(R_{ij}-(N+1)/2)^2}{N-1}
= \frac{N(N+1)}{12}-\frac{T}{12(N-1)} .
\]

### Dunn and Conover–Iman

For each pair \(i,j\), use \(\Delta=\bar R_i-\bar R_j\) and \(B=1/n_i+1/n_j\). Dunn uses

\[
SE=\sqrt{S^2 B},\qquad Z=\Delta/SE,\qquad p=2\Phi(-|Z|).
\]

Conover–Iman uses the residual variation of the pooled ranks. With \(\nu=N-k\),

\[
\mathrm{MSE}_r = \frac{\sum_{i,j}(R_{ij}-\bar R_i)^2}{\nu}
 = \frac{S^2(N-1-H_c)}{\nu},\qquad
SE=\sqrt{\mathrm{MSE}_r B},\qquad
t=\Delta/SE,\qquad p=2\Pr(T_\nu\ge |t|).
\]

Both methods use the complete family of \(m=k(k-1)/2\) pairwise comparisons. Bonferroni gives \(p_{\mathrm{adj}}=\min(1,mp)\). For Holm, sort the raw p-values \(p_{(1)}\le\dots\le p_{(m)}\), take the running maximum of the scaled values and restore the original pair order.

\[
p_{\mathrm{adj},(j)}=\min\!\left(1,\max_{\ell\le j}\{(m-\ell+1)p_{(\ell)}\}\right).
\]

With two groups, there is one Dunn pair and its adjusted p-value equals the raw p-value. [R documentation for multiplicity adjustments](https://stat.ethz.ch/R-manual/R-devel/library/stats/html/p.adjust.html)

### Dwass–Steel–Critchlow–Fligner (DSCF)

For each pair, rerank its \(L=n_i+n_j\) observations and use its own tie blocks of sizes \(t_b\). For group \(i\), \(U_i\) is its sum of pair ranks minus \(n_i(n_i+1)/2\). The statistic has no continuity correction.

\[
V=\frac{n_i n_j}{12}\left[L+1-\frac{\sum_b(t_b^3-t_b)}{L(L-1)}\right],\qquad
Z_{\mathrm{pair}}=\frac{U_i-n_i n_j/2}{\sqrt V},\qquad
q=\sqrt{2}|Z_{\mathrm{pair}}|.
\]

The simultaneous p-value is the upper tail \(\Pr(Q_{k,\infty}\ge q)\) using the full number \(k\) of admitted groups. This is a studentized-range approximation. A pair with zero rank variance is unavailable. Other pairs still use the full \(k\) in the reference distribution. [SAS description of pairwise rankings and DSCF](https://support.sas.com/documentation/cdl/en/statug/65328/HTML/default/statug_npar1way_details21.htm)

## Worked examples

### Example A · Three groups with ties

Download the [wide CSV](../assets/data/kruskal-wallis-post-hoc/example-a-wide.csv) and [expected pair results](../assets/data/kruskal-wallis-post-hoc/example-a-expected.csv). Use A = (1, 2, 2), B = (2, 3, 4) and C = (4, 4, 5).

The pooled mean ranks are \(7/3,\ 5,\ 23/3\), and the two tie blocks of size three give \(T=48\). Thus \(H=5.688888889\), \(C=14/15\), \(H_c=6.095238095\), and \(S^2=7\). The uncorrected p-value is \(0.058166573\). The corrected p-value is \(0.047471818\), which opens the Conover–Iman gate at \(\alpha=0.05\). At \(\alpha=0.01\), that gate is closed.

For **A minus C**, the pooled mean rank difference is \(-16/3\).

- **Dunn.** The standard error is \(\sqrt{14/3}\). This gives \(Z=-2.468853599\), \(p=0.013554666\), and Holm-adjusted \(p=0.040663998\).
- **Conover–Iman.** The within-group sum of squared rank deviations is \(40/3\), so \(\mathrm{MSE}_r=20/9\) at six degrees of freedom. This gives \(t=-4.381780460\), \(p=0.004659215\), and Holm-adjusted \(p=0.013977645\).
- **DSCF.** The pair ranks are \((1,2.5,2.5)\) for A and \((4.5,4.5,6)\) for C. The difference is \(-3\), \(U_A=0\) and \(V=4.95\), giving \(q=2.860387768\) and simultaneous \(p=0.106783347\).

If Dunn–Holm was specified at alpha 0.05, A and C are the only pair with evidence of a difference in ranks. Three observations per group make this an arithmetic illustration. Treat the apparent significance cautiously.

### Example B · Unequal group sizes

Download the [wide CSV](../assets/data/kruskal-wallis-post-hoc/example-b-wide.csv), [long group-ID CSV](../assets/data/kruskal-wallis-post-hoc/example-b-long.csv), and [expected pair results](../assets/data/kruskal-wallis-post-hoc/example-b-expected.csv). In the wide file, the blank padding leaves group sizes 5, 4, 6 and 5. Both files give \(N=20\), \(H=15.860119047619\), \(H_c=16.028843718338\) and corrected \(p=0.001118647562\) at three omnibus degrees of freedom.

| Pair | Dunn raw p | Dunn Holm p | Conover–Iman Holm p | DSCF simultaneous p |
|---|---:|---:|---:|---:|
| A–B | 0.4067648064 | 0.4959807814 | 0.07217525357 | 0.2815799004 |
| A–C | 0.0077846199 | 0.0389230995 | 0.00006658118 | 0.0297191387 |
| A–D | 0.0002581505 | 0.0015489031 | 0.00000155105 | 0.0418382731 |
| B–C | 0.1021858276 | 0.3065574829 | 0.00479202669 | 0.0639524825 |
| B–D | 0.0089108026 | 0.0389230995 | 0.00006658118 | 0.0646470674 |
| C–D | 0.2479903907 | 0.4959807814 | 0.03280541222 | 0.1780544823 |

For **B–D**, Dunn's raw p-value is third smallest, so its Holm product is \(4\times0.008910802608\). The previous product, \(5\times0.007784619895\) for A–C, is larger. The running maximum gives both A–C and B–D adjusted p-values of \(0.03892309948\). The B–D Bonferroni p-value is \(6\times0.008910802608\approx0.05346481565\). For this pair the chosen adjustment changes the decision at alpha 0.05.

### Reproduce the calculations

Save the [R script](../assets/data/kruskal-wallis-post-hoc/kruskal-wallis.R) and [Python script](../assets/data/kruskal-wallis-post-hoc/kruskal-wallis.py) alongside the CSVs. The R script uses base R. The Python script requires NumPy and SciPy. Each script prints pair results as CSV and sends the omnibus summary to standard error. These scripts illustrate all reference procedures side by side. In Excel, choose one procedure per run.

~~~text
Rscript --vanilla kruskal-wallis.R example-a-wide.csv 0.05 wide
Rscript --vanilla kruskal-wallis.R example-b-long.csv 0.05 long
python kruskal-wallis.py example-a-wide.csv --alpha 0.05
python kruskal-wallis.py example-b-long.csv --alpha 0.05 --long
~~~

Change alpha to 0.01 in the Example A commands to see Conover–Iman reported as unavailable. Both expected-result downloads use alpha 0.05. The original [relaxation-response example](../assets/data/020kruskalwallis/020kruskalwalliscsv.csv) is the data source for the Windows screenshots above.

## References

- Kruskal WH and Wallis WA (1952). Use of Ranks in One-Criterion Variance Analysis. [Journal of the American Statistical Association 47, 583–621](https://www.tandfonline.com/doi/abs/10.1080/01621459.1952.10483441).
- Dunn OJ (1964). Multiple Comparisons Using Rank Sums. [Technometrics 6, 241–252](https://stat.cmu.edu/technometrics/59-69/VOL-06-03/v0603241.pdf#page=1).
- Conover WJ and Iman RL (1979). On Multiple-Comparisons Procedures. [Los Alamos Scientific Laboratory technical report LA-7677-MS](https://doi.org/10.2172/6057803).
- Critchlow DE and Fligner MA (1991). On distribution-free multiple comparisons in the one-way analysis of variance. [Communications in Statistics – Theory and Methods 20, 127–139](https://www.tandfonline.com/doi/full/10.1080/03610929108830487).
- [GraphPad Kruskal–Wallis interpretation](https://www.graphpad.com/guides/prism/latest/statistics/how_the_kruskal-wallis_test_works.htm), [PMCMRplus Dunn reference](https://rdrr.io/cran/PMCMRplus/man/kwAllPairsDunnTest.html), [PMCMRplus Conover source](https://rdrr.io/cran/PMCMRplus/src/R/kwAllPairsConoverTest.R), and [scikit-posthocs DSCF reference](https://scikit-posthocs.readthedocs.io/en/latest/generated/scikit_posthocs.posthoc_dscf.html).

## See also

- [Mann-Whitney Test](mann-whitney-test.md) for two independent samples.
- [Friedman Test](friedman-test.md) for blocked or matched observations.
