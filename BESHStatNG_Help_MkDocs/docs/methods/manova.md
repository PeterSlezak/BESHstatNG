# MANOVA (one-way and two-way)

Use multivariate analysis of variance when each independent row contributes two or more numeric responses and you want to test a difference in their mean vector. The one-way model uses one categorical factor. The two-way model uses two crossed fixed categorical factors and includes their interaction by default. Choose the additive model when the scientific model calls for main effects only.

Use [one-way ANOVA](one-way-anova.md) for a single response, [Hotelling’s T-squared](hotellings-t-squared-test.md) for a prespecified comparison of two mean vectors, and [ANCOVA](ancova.md) when a single-response model needs a continuous covariate. For a single repeated response, see [repeated-measures ANOVA](one-way-repeated-measures-anova.md).

## Set up the analysis

1. In Windows Excel, open **BESHStatNG → Multivariate Analysis → MANOVA (one-way and two-way)**. In the Office task pane, select the same analysis under **Multivariate Analysis**.
2. Select the worksheet input and choose **Load columns**. Set the header option to match the range. Assign **Factor A**, **Factor B** for a two-way model, and at least two numeric response columns. Optionally select an observation ID. Worksheet letters distinguish duplicate headings.
3. Add responses in the order you want in tables. Choose the design and hypothesis type under **Model**. Leave **Pillai** selected unless you have prespecified another primary criterion.
4. Choose **Validate** to check the roles, complete rows, cell sizes and residual degrees of freedom. Select optional diagnostics, output tables and plots. Choose **Compute** on Windows or **Run analysis** in the Office task pane. Use the host’s output controls to choose where to write the report.
5. For planned comparisons, copy the headers from the validation coefficient template into worksheet cells. Keep each cell header exactly once. Enter a label and a signed weight in each column, including zero weights, then paste the tab-separated grid into the planned contrasts control.

![Windows MANOVA input controls with Factor A, the ID column, and two ordered responses selected](../assets/images/manova/windows.png)

![Office MANOVA task pane with the worksheet range, column roles, and fitted profile chart option](../assets/images/manova/office.png)

For example, the data can have the order **ID | Treatment | Site | Y1 | Y2**. A row is an independent observational unit. Factors can be text or numeric codes. Distinct factor values with an ambiguous common display label must be disambiguated in the data. Missing required values use a joint complete-case mask. **Skip incomplete observations** is on by default. Read the excluded-row list and correct any worksheet errors that block validation. Unused columns have no effect on admission.

You can use a rectangular range or separate single columns with the same bounded worksheet rows, such as A1:A25, C1:C25, E1:E25. Use one sheet for all roles. Select the same header row in every area when headers are present. A rectangular whole-column selection uses the occupied rows. In the Office task pane, type a qualified reference such as `'Input'!A:E` or select the columns in Excel and choose **Capture selected range**. For separate areas use explicit shared row bounds. If the Input setting limits the extract, review the complete rows and any omitted partial row before accepting it.

The crossed model requires an observation in every combination of factor levels. The additive model can use a connected subset of combinations. A singleton cell can contribute to the pooled fit. Cell-specific covariance diagnostics need more observations. The workbook’s Input and Output settings determine the acquired and published worksheet positions.

## Hypotheses and model

On the admitted rows, let \(Y\) be the response matrix, \(X\) the design matrix and \(\widehat B\) the fitted coefficient matrix. With \(v=N-\operatorname{rank}(X)\), the residual sum-of-squares and cross-products matrix is \(E=(Y-X\widehat B)^\mathsf{T}(Y-X\widehat B)\). The pooled residual covariance is \(S=E/v\).

| Choice | Hypothesis |
| --- | --- |
| Type I | Each term enters in order, first A, then B, then A × B. |
| Type II | A follows B and B follows A in an additive numerator. The interaction compares the crossed and additive fits. |
| Type III (default) | Each main effect compares equal-weight fitted margins. The interaction compares differences of cell effects. |

Every term uses the selected full model’s residual covariance and degrees of freedom. Choosing observed-proportion margins changes the displayed fitted margins and marginal comparisons. Type III omnibus tests still use equal weights. Adjusted term SSCPs need not add to the corrected total.

A hypothesis of rank \(q\) has the form \(L B M=C\), with response transformation \(M\), departure \(D=L\widehat B M-C\) and covariance multiplier \(G=L(X^\mathsf{T} X)^{-1}L^\mathsf{T}\). Its SSCP is \(H=D^\mathsf{T}G^{-1}D\). The generalized roots \(\lambda_i\) compare \(H\) with \(M^\mathsf{T}EM\). Ordinary MANOVA uses the original response coordinates.

## Read the report

| Table | What to look for |
| --- | --- |
| Primary omnibus tests | Effect, retained sample size, criterion, test statistic, F, degrees of freedom and upper-tail probability. |
| Four omnibus criteria and generalized roots | Pillai \(\sum\lambda_i/(1+\lambda_i)\), Wilks \(\prod(1+\lambda_i)^{-1}\), Hotelling–Lawley \(\sum\lambda_i\), and Roy \(\max\lambda_i\). Roy’s largest root and its rescaled value appear separately. |
| Response-wise ANOVAs | Outcome-specific SS, MS, F, raw and adjusted p-values, and partial \(\eta^2=H_{jj}/(H_{jj}+E_{jj})\). |
| Fitted and observed summaries | Raw group means and SDs, fitted cell and marginal means, SEs and pointwise intervals. |
| Joint contrasts and response estimates | Signed differences, full-model variance multiplier, pooled Hotelling \(T^2\), raw and adjusted probabilities, component estimates and two interval methods. |
| SSCP and covariance tables | Corrected total \(T\), residual \(E\), term \(H\), fitted SSCP, cell covariances, pooled within-cell covariance, residual covariance, and total covariance and correlation. In an additive model the residual and within-cell covariances can differ. |
| Diagnostics and source rows | Cell covariance, variance and normality checks, Mahalanobis screening, and optional observed, fitted and residual rows keyed by worksheet row. |

The transformations to F follow R’s MANOVA convention. A multivariate Roy row with \(\min(p,q)>1\) gives an upper bound on F and a lower bound on p. Choose the primary criterion before looking at results. The F-derived \(\eta^2=d_1F/(d_1F+d_2)\) is a criterion-specific summary. Compare it only under the same reporting convention.

## Follow up an effect

The default follow-up uses pooled Hotelling \(T^2\) with Holm adjustment. A crossed design starts with simple effects and comparisons of A within B and B within A. Compare marginal means only after considering interactions. Reversals across strata can cancel in a marginal mean. To test an interaction contrast, enter a signed difference of differences. Its coefficients sum to zero across each row and column of the crossed grid.

For a signed contrast with estimated difference vector \(d\) and multiplier \(c\), the joint statistic is \(T^2=dS^{-1}d^\mathsf{T}/c\). Each component has SE \(\sqrt{c S_{jj}}\). The Hotelling intervals are simultaneous across the responses and use \(\alpha/m\) for a family of \(m\) contrasts. Bonferroni intervals use the two-sided tail allocation \(\alpha/(mp)\) for \(p\) responses. A significant vector test can coexist with component intervals that all cover zero.

Each named comparison set is a family. Simple pairs are pooled across strata in each direction and have a separate omnibus family. Response ANOVAs are adjusted across responses within each term. Component p-values are adjusted across all contrasts and responses within the set. Planned contrasts form their own family. Holm is the default, with Bonferroni and unadjusted reporting available. Tukey–Kramer applies to all-pair response-wise tests for one-way groups or the complete crossed cell grid. Select it independently of multivariate cell pairs. A crossed design with six cells gives 15 comparisons per response. The table shows the signed estimate, pooled-model SE, and the studentized range computed as \(\sqrt{2}|d|/SE\). The choice is available for ordinary one-way and complete crossed designs. Independently named families provide familywise control within their stated scope.

## Repeated columns

Switch on **Repeated columns** for ordered measurements of the same quantity from the same subject. Use one wide row per subject. Supply unique subject IDs if you have them. Add the occasion columns in their intended order. A subject contributes a complete set of required measurements or is excluded from all tests.

For \(k\) occasions the within-subject tests use \(k-1\) successive differences, such as \(T_2-T_1\) and \(T_3-T_2\). The Occasion test uses the equal-weight fitted grand mean of these differences. Occasion interactions test whether the measurement profile varies with the between-subject factors. Separate between-subject tests use subject averages. Two occasions yield a scalar difference and an ordinary F test. The multivariate tests use their own reference degrees of freedom.

Optional occasion comparisons report signed differences and confidence intervals from the full model. Each row subtracts the second named occasion from the first. The fitted grand-mean and fitted cell comparisons share one family. Each pair uses the direct within-subject difference between its two named measurements. The pooled error and fitted comparison both use those differences. If a pair has zero residual variance or its inference is outside the numerical range, the report marks the test unavailable and leaves its F, probabilities and interval blank. An estimable difference can still be displayed. Such rows count toward the declared family size for Holm adjustment and Bonferroni intervals. Other pairs can remain estimable even when the joint occasion test is unavailable. In the repeated example there are three grand-mean pairs and nine cell-specific pairs. Read both the adjusted p-value and the Bonferroni interval under their labeled methods. The ordered profile chart uses the original occasion measurements on their common scale.

## Diagnostics and plots

Within-cell residual vectors should be approximately multivariate normal with a shared covariance matrix. Observations must be independent across rows. The Box M diagnostic is sensitive to nonnormality. It uses an F approximation and requires positive-definite covariance in the individual cells. Brown–Forsythe screens the variance of each response across groups. Henze–Zirkler screens joint normality within cells when its covariance and pair calculation are feasible.

Mahalanobis squared distances use the cell mean and internally estimated sample covariance. The flag uses the finite-sample scaled beta reference under multivariate normality. The Q–Q plot uses a labeled approximate chi-squared visual reference. Review any flag in the context of measurement and data quality. The procedure keeps flagged rows in the fit.

Fitted profiles and contrast interval views use chart series linked to worksheet cells at eligible destinations. Use the contrast table to map positions to labels. The contrast plot shows Bonferroni endpoints and a zero reference. Select **Diagnostic plots** to show the Q–Q screen, observed pair with cell centroids, and fitted-versus-residual plots. Set the horizontal and vertical response numbers in the selected response order. These axes are independent of the two H/E coordinates. Diagnostic plots can be published with fitted profiles turned off. Canonical views show observed response scores and cell centroids for a selected estimable effect, scaled to unit pooled residual variance. One estimable axis gives a strip plot. The H and E view uses the two selected coordinates and unit contours from H divided by hypothesis rank and E divided by residual degrees of freedom. Read the contours as descriptive geometry. The worksheet can still contain the full report when chart features are unavailable.

If Office stops while publishing charts, some tables may remain in the destination. When **Check worksheet and retry** is offered, it verifies the source and the affected worksheet cells and drawings without changing them. If the check succeeds, inspect the existing destination or a new one and confirm a fresh write. The original fit is available as long as its source and model are unchanged. You can leave the worksheet as is and check again later. If the check cannot verify cleanup or Excel is still settling the previous operation, writes stay blocked. Check the workbook itself for partial results and any edits. If the source data or model changed, run the analysis again after confirming the worksheet is safe to use.

When \(E\) is singular or has too few independent residual degrees of freedom, review repeated or linearly dependent responses, constant columns and group sizes. Report that a joint test could not be estimated. A response fitted exactly by its groups can still have a reported mean and SSCP. Its inferential SE and intervals are unavailable. Scalar tests for other responses can remain valid. A deliberate revised response set should be based on the measurement design and documented as a new analysis.

## Worked examples

| Download | Settings and expected results |
| --- | --- |
| [One-way CSV](../assets/data/manova/one.csv) | Factor A, responses Y1 and Y2, 12 rows and 9 residual df. Pillai = 1.261744966443, F(4, 18) = 7.690909090909, p = 0.000849619755361. |
| [Crossed two-way CSV](../assets/data/manova/two.csv) | Factors A and B, responses Y1 and Y2, 24 rows and 18 residual df. Pillai p for A × B is approximately 0.000139141239771. Compare A within B and B within A before reading the fitted margins. |
| [Unbalanced CSV](../assets/data/manova/unbalanced.csv) | Use the same two-way roles. Fit each hypothesis type to see how A changes with unequal cell sizes. |
| [Repeated CSV](../assets/data/manova/repeated.csv) | Use A as the between-subject factor, ID as the subject key and T1, T2, T3 in order. The Occasion × A Pillai statistic matches the one-way fit on the supplied difference coordinates. The Occasion main effect gives F(2, 8) = 4.44444444444444 and p = 0.050344917549743, so do not reject at 0.05. |
| [Planned contrasts CSV](../assets/data/manova/contrasts.csv) | Open in Excel and copy the header and coefficient cells into the planned contrast control with the crossed example. |

In the one-way example, A1 − A2 gives \(d=(-2,0)\), \(c=1/2\), and \(dS^{-1}d^\mathsf{T}=12\). Thus \(T^2=24\) and \(F(2,8)=10.666666666667\), with raw \(p=0.005532408988457\). The sorted raw probabilities correspond to A2 − A3, A1 − A3, and A1 − A2. Multiply by 3, 2 and 1 and take cumulative maxima. The last two adjusted probabilities are both 0.0078125.

In the crossed example, open the coefficient CSV as cells, copy its header and both data rows, and paste into **Planned contrasts**. The first row estimates \((A2_{B1}-A1_{B1})-(A2_{B2}-A1_{B2})\), so the response estimates are \(+1\) for Y1 and \(-1\) for Y2. Find the joint \(T^2=7.5\) and raw \(p=0.051787477746853\) in **Planned contrasts**. Find the signs and both interval methods in **Response estimates**. Reversing all weights reverses the signed estimates and interval endpoints while keeping the two-sided probabilities. The second compares the fitted A1 margin with the average of the A2 and A3 margins. The latter answers a different question from the simple comparisons highlighted by the interaction.

Download the [full-precision expected tables](../assets/data/manova/expected.json), [R script](../assets/data/manova/reference.R), and [Python script](../assets/data/manova/reference.py). The JSON records **Occasion**, **Occasion × A**, **Subject average · A**, and all 12 signed occasion comparisons in the repeated report. Save the scripts with the four sample CSVs and the planned contrasts CSV. From that directory run `Rscript --vanilla reference.R` or `python reference.py` with NumPy and SciPy available.

## References

- [R MANOVA summaries](https://stat.ethz.ch/R-manual/R-devel/library/stats/html/summary.manova.html) and [car multivariate hypotheses](https://rdrr.io/cran/car/man/Anova.html).
- [emmeans joint contrasts](https://rvlenth.github.io/emmeans/reference/mvcontrast.html) and [R multiplicity methods](https://stat.ethz.ch/R-manual/R-devel/library/stats/html/p.adjust.html).
- [Real Statistics one-way tool](https://real-statistics.com/multivariate-statistics/multivariate-analysis-of-variance-manova/real-statistics-manova-features/), [two-way example](https://real-statistics.com/multivariate-statistics/multivariate-analysis-of-variance-manova/two-way-manova-example/), and [repeated measurements](https://real-statistics.com/multivariate-statistics/multivariate-repeated-measures-tests/two-factor-multivariate-repeated-measures/). These tools also expose vendor worksheet functions. BESHStatNG provides this workflow through its dialogs.
- See [normality tests](normality-tests.md) and [discriminant analysis](discriminant-analysis.md) for related methods.
