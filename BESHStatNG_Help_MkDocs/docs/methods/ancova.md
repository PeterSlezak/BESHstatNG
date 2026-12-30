# Analysis of Covariance (ANCOVA)

Use ANCOVA to compare a continuous response between independent groups while adjusting for one or more continuous covariates. Select one categorical factor for a one-way model, or two categorical factors for a two-way model. Treatment groups, sites and coded categories are valid factor inputs. Numeric group codes are treated as labels.

## Input and analysis options

1. Put the data in one worksheet rectangle with one row per independent observational unit. Use one column for the response, one for each factor and one for each covariate. An optional column identifies observations in the residual table. Unused columns can be anywhere inside the rectangle.
2. In Windows, open **Analysis of Covariance (ANCOVA)** beside **One-Way ANOVA** on the BESH Stat menu. Pick the range in **Input**, indicate whether the first row contains headings, and click **Load columns**. On the Office task pane, select **Parametric → Analysis of Covariance (ANCOVA)** or open the ANCOVA ribbon command, select the rectangle, indicate headings and click **Load columns**.
3. Choose the response **Y**, **Factor A**, and **Factor B** for a two-way fit. Under the model options, select at least one covariate. The column letters distinguish repeated headings. Choose whether to skip incomplete observations. A skipped row is listed by worksheet row and reason. Invalid numbers and worksheet error cells in a model column require correction.
4. Choose **One-way**, **Two-way crossed**, or **Two-way additive**. Leave **Fit factor-dependent slopes** clear to fit common slopes. Select **Type I**, **II**, or **III** and set alpha. Leave a reference blank to use the mean of the retained values of that covariate. Enter a value in the original units to use a fixed reference, including zero if it is meaningful.
5. Click **Validate input** to review retained rows, level order, counts, covariate ranges, formula, design rank and residual degrees of freedom. Select optional pairwise families, coefficient and residual tables, and charts. In Windows, choose the destination and click **Compute**. In the Office task pane, click **Run analysis**, inspect the report and choose **Write results**.

For classical tests, observations should be independent and their conditional errors should have constant variance. Approximately Gaussian conditional errors are important for exact small-sample F and t inference. Check linearity within groups and review the residuals against fitted responses. Prefer covariates measured before treatment. Adjusting for a variable affected by treatment can change the scientific question. ANCOVA alone does not establish a causal effect.

The covariate reference should make sense for all groups. Outside a group's observed range, its adjusted estimate requires extrapolation. With multiple covariates, checking each range separately does not establish that their combination is supported. Small cells, little within-group variation, and dependent covariates can leave the slope diagnostic unavailable. Crossed effects require every cell for this procedure. In an estimable additive model, adjusted values for empty cells are model predictions and have no corresponding observed mean.

## Models and sums of squares

Let $Z_j=X_j-c_j$, where $c_j$ is the displayed reference for covariate $j$. The fitted intercept and factor contrasts use this covariate origin. Each listed $Z$ term is expanded separately for every covariate.

| Design | Common slopes | Factor-dependent slopes |
|---|---|---|
| One-way | $A + Z$ | $A + Z + A:Z$ |
| Two-way additive | $A+B+Z$ | $A+B+Z+A:Z+B:Z$ |
| Two-way crossed | $A+B+A:B+Z$ | $A+B+A:B+Z+A:Z+B:Z+A:B:Z$ |

The joint slope check compares the common and larger models on exactly the same observations. With residual sums of squares $SSE_0,SSE_1$, ranks $r_0,r_1$, and $n$ retained rows, it uses

$$
F=\frac{(SSE_0-SSE_1)/(r_1-r_0)}{SSE_1/(n-r_1)}
$$

with $r_1-r_0$ and $n-r_1$ degrees of freedom. The larger model supplies the residual mean square even when the reported fit uses common slopes. In the additive design this checks additive slope changes. Use the crossed design to check cell-specific slopes. A small p-value calls the common-slope assumption into question. A large p-value leaves parallelism uncertain. The choice of fitted model stays with you.

- **Type I** tests successive improvements, in displayed order. The covariates enter first, followed by A, B and their interaction where applicable, then slope interactions. Order matters in unbalanced data.
- **Type II** tests a term after the other terms that do not contain it. For example, an A main-effect test in a crossed common-slope model omits A:B from both numerator models.
- **Type III** tests a term with every other term present. Sum-to-zero contrasts test equal-weight factor margins at the declared covariate reference, differences of differences for interactions, and marginal covariate slopes when slopes vary. Changing the reference can change factor tests when slopes differ.

For an estimable contrast matrix $L$ of rank $q$, the partial hypothesis tests $L\beta=0$. With $G=(X^\mathsf{T}X)^{-1}$, its sum of squares is $(L\hat\beta)^\mathsf{T}(LGL^\mathsf{T})^{-1}(L\hat\beta)$. The selected fit's residual MSE is the denominator of its term tests. Partial $\eta^2=SS_H/(SS_H+SSE)$ expresses the effect relative to selected-model error. Partial sums of squares need not add to the model sum of squares.

## Adjusted means, comparisons and plots

An adjusted mean is a fitted value $l\hat\beta$ at the displayed reference vector. Its standard error is $\sqrt{lVl^\mathsf{T}}$, where $V$ is the estimated coefficient covariance. A two-way report gives each cell mean, an A margin averaging each B level equally, and a B margin averaging each A level equally. This weighting is independent of observed cell counts. Compare these numbers with the separately reported raw means and sample sizes. If factors interact, start with the cells and simple effects.

Each pair is reported in the direction **From − Subtract**. The standard error uses the covariance of the difference. A family is a single set of marginal pairs, a single simple-effect slice, all cell pairs, or slope pairs for a particular covariate. Holm gives adjusted p-values alongside pointwise confidence intervals. Bonferroni gives adjusted p-values and simultaneous intervals in each family. Unadjusted intervals and tests apply to individual contrasts. A pointwise interval excluding zero may accompany a non-significant Holm-adjusted result.

For a one-way fit with two levels, one covariate and factor-dependent slopes, **Johnson–Neyman intervals** find where the predicted directional difference differs from zero. The procedure evaluates the contrast within common observed support. In local coordinates $u=(x-m)/s$, it solves $(d_0+u d_1)^2=t^2[1,u]S[1,u]^\mathsf{T}$ using the support midpoint $m$, local scale $s$, and full estimated covariance $S$ of the contrast and scaled slope difference. The report gives boundaries in the original covariate units, excludes equality, and identifies the group with the higher fitted response. Changing the adjustment reference changes the adjusted means and can change factor tests, while the pointwise regions stay the same. The intervals provide pointwise inference across the covariate range.

The adjusted means chart uses pointwise confidence intervals for mean responses. The fitted-line chart uses a numeric horizontal axis, raw markers, and predictions through each group's observed range. In multiple-covariate fits, the remaining covariates are held at their reference values. The residual chart compares observed-minus-fitted residuals with fitted values. The Office pane offers a preview when native chart support is insufficient and requests permission before writing an image.

Review the admitted rows before fitting when the global **Input** allowance reduces the selection. Statistical omissions, such as incomplete model rows, are listed separately. A limited **Output** allowance can cut through a chart's coordinate table. Increase **Output** and write the results again to include a chart that needs the complete table. For high-dimensional analyses, the pane can report that the larger slope check or an optional result exceeds the available workspace. Check the report for the specific unavailable result.

## Example 1: Treatment by site

[Download treatment and site data](../assets/data/ancova/treatment-site.csv). Paste the following columns into A1 or open the CSV. Select **A1:D25** with headings. Choose Y as response, Treatment as A, and X as the covariate.

~~~csv
Treatment,Site,X,Y
A,L,1,9
A,L,3,12
A,L,5,12
A,L,7,16
A,H,2,8
A,H,5,14
A,H,7,15
B,L,1,9
B,L,2,11
B,L,4,15
B,L,6,20
B,L,8,20
B,H,1,14
B,H,4,15
B,H,5,20
B,H,7,21
C,L,2,11
C,L,4,12
C,L,7,18
C,H,1,8
C,H,3,9
C,H,4,13
C,H,6,16
C,H,8,19
~~~

Keep the common slope, Type III, alpha .05, and the pooled reference $103/24=4.291666667$. Select pairwise marginal means to see the Holm family. Run the one-way fit. Then choose **Two-way crossed**, set Site as B, and run again with the same rows and reference. Enable simple effects to compare the treatment effect within each site.

| Result | One-way | Two-way crossed |
|---|---:|---:|
| Residual df | 20 | 17 |
| SSE | 47.76567559 | 32.20142102 |
| Common X slope | 1.469790575 | 1.476536682 |
| Treatment Type III F | 14.75230288 | 19.69887631 |
| Treatment Type III p | 0.0001158361 | 0.00003741886 |
| Adjusted treatment A | 12.29446304 | 12.23014430 |
| Adjusted treatment B | 16.21317990 | 16.34843578 |
| Adjusted treatment C | 13.12751745 | 13.22259308 |
| Adjusted B − A | 3.91871686 | 4.11829147 |
| Joint slope F | 0.80116122 | 0.73217483 |
| Joint slope p | 0.46417825 | 0.61307410 |

For the crossed model, the treatment F statistic is 18.60028649 with Type I and 18.79072049 with Type II. The treatment-by-site interaction gives $F(2,17)=3.84134803$, $p=0.04202220$. The Site L treatment simple effect gives $F(2,17)=3.64747433$. Examine the site-specific differences alongside the averaged treatment results.

| Treatment contrast | Difference | SE | Raw p | Holm p |
|---|---:|---:|---:|---:|
| B − A | 4.11829147 | 0.69965108 | 0.00001795934 | 0.00005387802 |
| C − A | 0.99244878 | 0.72719635 | 0.19012117 | 0.19012117 |
| C − B | −3.12584270 | 0.68261213 | 0.00026660002 | 0.00053320004 |

These three comparisons form the treatment-margin family. At alpha .05 the Holm test detects differences for B − A and C − B.

## Example 2: Different slopes

[Download the two-group data](../assets/data/ancova/varying-slopes.csv). Select **A1:C11** with headings, Y as response, Group as Factor A and X as covariate. Use **One-way**, **Fit factor-dependent slopes**, pooled reference, alpha .05, and **Johnson–Neyman intervals**.

~~~csv
Group,X,Y
G1,-2,9
G1,-1,8
G1,0,10
G1,1,10
G1,2,13
G2,-2,5
G2,-1,6
G2,0,10
G2,1,12
G2,2,17
~~~

The fitted lines are $10+x$ and $10+3x$. The selected SSE is 8 with 6 residual df. The larger model reduces the common-slope SSE from 28 to 8, giving $F(1,6)=15$. Both adjusted means equal 10 at the pooled reference, yet the groups separate as X changes. Within $[-2,2]$, G1 is higher below approximately −1.15267728 and G2 is higher above approximately 1.15267728. Add 100 to every X value and repeat with a pooled reference. The fitted slopes and differences are unchanged, and the boundaries move to 98.84732272 and 101.15267728.

## Reproduce the worked examples

- [R script](../assets/data/ancova/ancova.R) uses base R and repeats selected checks with `car` and `emmeans` when those packages are installed.
- [Python script](../assets/data/ancova/ancova.py) uses NumPy and SciPy.

Keep the two CSV files beside the script. See the [car Anova documentation](https://cran.r-project.org/web/packages/car/car.pdf), [emmeans interaction examples](https://cran.r-project.org/web/packages/emmeans/vignettes/interactions.html), and [Penn State ANCOVA guidance](https://online.stat.psu.edu/stat502/Lesson09).

## Po slovensky

Analýza kovariancie porovnáva skupiny pri spoločných referenčných hodnotách spojitých kovariátov. Na každý nezávislý objekt použite jeden riadok. Vyberte odozvu, faktor A, pri dvojfaktorovom modeli aj faktor B a aspoň jeden kovariát. Prázdna referencia znamená priemer zo zahrnutých pozorovaní. Nula je platná pevná hodnota.

Overte prekrývanie rozsahov kovariátov a pozrite sa na rezíduá. Pri interakcii sa riaďte aj odhadmi pre jednotlivé kombinácie faktorov a jednoduchými efektmi. Upravené marginálne priemery používajú rovnakú váhu pre každú úroveň druhého faktora. Holm upravuje p-hodnoty, intervaly sú bodové. Bonferroni poskytuje simultánne intervaly v rámci rodiny porovnaní. Johnsonov–Neymanov postup uvádza bodové oblasti významnosti v spoločnom pozorovanom rozsahu.
