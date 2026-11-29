# What's New

## Ordinal-association confidence-interval plots (04A.67, development source)

- Existing RxC Ordinal Association selection automatically requests separate Kendall tau-b, tau-c, Goodman–Kruskal Gamma, and columns-dependent Somers D coefficient plots in report order, with null=0 and the selected confidence level.
- Original calculation-site Double estimates/SE/endpoints feed both unchanged legacy formatting and the new charts; no CI parsing, second statistical calculation, clipping, significance shading, or new inferential method is added.
- Common linear scales enclose [-1,1] and every eligible original untruncated Wald endpoint, explicitly distinguishing approximation endpoints outside theoretical bounds. Unavailable measures retain original reports and named diagnostics; chart-first ownership/placement is preserved. Native owner rendering retest remains pending.

## OR/RR method-specific forest plots (04A.66, development source)

- Existing Odds Ratio and Risk Ratio selections automatically request single-table horizontal confidence-interval plots: Woolf and Conditional mid-p (Cornfield) OR rows, then the current column-risk log-normal/Wald RR. Original numeric endpoints, alpha, availability and tables are retained.
- Raw positive ratios use a genuine base-10 logarithmic axis and null=1. Unavailable/nonpositive/nonfinite or degenerate graphical rows have explicit diagnostics; no clipping, zero-cell correction, finite infinity cap, pooling, or new inferential method is added.
- Charts follow the accepted create-before-report/move-same-owned-chart order. No new checkbox/UDF or native acceptance is implied; owner Excel rendering retest remains pending.

## Grubbs first-observation correction and plot (04A.65, development source)

Every admitted observation now competes in the Grubbs maximum, fixing an omitted index0 that could understate G and miss a first-position outlier. Existing Core/Common/GUI and `BESH.ASM.GRUBBS` receive the corrected statistic/consequent conclusion; unchanged arithmetic, strict critical comparison, table/UDF contracts and Rosner remain. Existing Grubbs selection automatically requests an original-measurement/admitted-ordinal marker plot with mean and Grubbs critical thresholds, exact unique rejected identity and explicit ambiguity/source limitations. Charts use owned create-before-write/move-same-object output. Native owner retest pending; no new checkbox/UDF/Office capability.


## KS exact-repeat approximation correction (29 November 2026, development source)

KS stays default-off. Exact repeated admitted values now request explicitly qualified **approximate continuous-reference** probabilities: fixed nulls use the limiting Kolmogorov law at every N; nonconstant fitted-normal samples reuse the existing refitted Monte Carlo. Numeric p/b/nominal decisions, model-error warnings and chart labels are consistent; no rounding/discrete correction is fitted. Coarse rounding/small fixed-null N can make inference materially inaccurate. Constants in fitted mode remain unavailable; untied numerics/defaults, geometry and renderer are unchanged. Newly eligible tied groups consume the existing shared budget in input order. Owner reports the integrated chart looks correct; correction native retest pending, NOT_RUN by Codex.


## Normal Plot 04A.68–69 (development source, unreleased)

- The Normal Plot **Options** tab gains a **Charts** group: **Normal Q-Q Plot** (checked by default, unchanged behavior) and **Detrended Normal Q-Q Plot** (unchecked by default). Either chart, both, or descriptive-only output can be selected; choosing no output at all is rejected before anything is created.
- The detrended chart plots each observation as an unconnected point at (observed value, signed deviation from the selected reference line) in normal-score units, with a horizontal zero reference line from min to max observed X; the title carries the variable and the selected score/line methods. The ordinary plot, score methods, reference lines and descriptive output are unchanged.
- The portable Core/Common 04A.68 contract (`DetrendedNormalPlot68`, `DetrendedNormalPlotSpec68`) supplies the values; Windows performs no second score/line computation. No UDF/export changes. The Office add-in, Excel Online and Mac remain unavailable; native Excel rendering is pending owner manual retest (NOT_RUN in the development checks).

## One-sample Kolmogorov–Smirnov (04A.62–64, development source)

Normality adds a default-off KS option with separate fixed-normal parameters or reproducible refitted-normal Monte Carlo (default9999, explicit faster1999), N rather than df, D+/D−/D, immutable witnesses and explicit ties/limits/uncertainty. Selected valid geometry automatically requests ECDF/reference and actual D-segment charts, created before report/box and moved afterward without recreation. Old options/results/CDF/Normal Plot/MW/Cochran paths remain unchanged; no new UDF or native acceptance. Owner manual review/retest pending.

## Cochran C point plot and integration 04A.61 (development source, unreleased)

- Cochran C - Classical equal-replication upper-tail variance-outlier inference adds typed maximum identities, strict decisions and explicit exact-disjoint/conservative p-bound and critical calibration. The independently checked ten-batch NIST GEAR.DAT example distinguishes raw variance sum, within SSE, pooled MSE and full-sample variance. No Q/G/trend, unequal-n, deletion or UDF changes.
- Mann–Whitney comparative histogram (owner v6) - Every successful Windows MW GUI run automatically requests the existing Comparative histogram vertical with Freedman–Diaconis binning of original admitted measurements. Common bins, separate within-group percentages, group 1 up/group 2 down, ordinary appearance and no checkbox. The failed rank chart is retired; numerical/Cochran work is preserved. Native v6 owner retest pending.
- Constrained single-step Hsu MCB adds both best directions, one row per group versus the best of its other groups, candidate-specific one-sided finite-df calibration and explicit unequal-size partition-projected bounds.
- [Two-sided single-step Dunnett comparisons](methods/one-way-anova.md#dunnett-multiple-comparisons-versus-a-prespecified-control-04a53) add unequal-n, finite pooled-df adjusted p-values and simultaneous intervals versus one prespecified control in one-way ANOVA. 
- The Windows Designer supplies Dunnett, **Load control choices** and an explicit control chooser. Dunnett is off by default; enable it, load admitted groups, explicitly select the control and Run. A successful available run produces the report and CI chart automatically, with no separate plot option. Failed loads clear stale choices and allow retry. Windows now uses the existing standard Excel MCP chart (blue circles, capped horizontal error bars, labels and zero line), while portable SVG retains the 04A.52 publication-style conventions. Native Excel, browser/WASM, Mac/Online and Release remain **NOT_RUN**.
- Whole-column selections now work in ordinary one-way ANOVA and Dunnett control loading/Compute. Selected-column occupancy bounds reads, paired inputs retain worksheet rows, and existing admission and size limits remain in force. A synthetic screenshot-equivalent tutorial compares whole columns with bounded input.
- [Friedman–Nemenyi plots](methods/friedman-test.md#critical-difference-diagram-and-mean-rank-plot-04a52) are independent, initially unchecked display options. Both use one stored Nemenyi result with the report: exact rank coordinates, ordinal labels, calibrated CD ruler and overlapping maximal pairwise non-rejection groups.
- [Friedman–Nemenyi](methods/friedman-test.md#four-treatment-worked-example) adds a separate classical asymptotic CD and all-pairs report after the existing Friedman/Mean Rank/Sum Rank/Conover/Dunn tables.
- [Friedman](methods/friedman-test.md#worked-example-ties-and-an-excluded-block) adds numeric **Sum Rank** after **Mean Rank** by default.
- The Windows [Violin Plot](methods/violin-plot.md#three-group-connecting-lines) adds independent **Connect means**, **Connect minima**, and **Connect maxima** controls.
- Mann–Whitney exact tails now use oriented group-1 U1 and inclusive lower/upper tails; indexed pooled labels and midranks define the tie-conditioned reference.
- Mantel–Haenszel clips the continuity-adjusted absolute score at zero before squaring; this intentionally differs from R below a nonzero half score. Stratum +0.5 and pooled OR/CI policies remain separate.
- Odds-ratio counts are promoted before products; known Cornfield endpoint accuracy limitations remain.
- Rosenbaum matched-pair sign sensitivity uses the approved directional/conservative envelope and unit-dependent abs(d)<=1e-12 tie rule. Sixteen tiny-tail relative discrepancies remain known limitations; no broader tail/grid repair is included.


## version 1.2.5.0 (2026-10-06)
- p-value formatting global settings implementation
- *Polar plot* and *Convex Hull plot* output options added to allow new sheet, new workbook, and specific location in current sheet.
- Bug fix: error when running Spearman's, Kendall's Tau, and Wilcoxon signed-rank test from GUI. "An error occurred: Unable to cast object of type 'System.Windows.Forms.ProgressBar' to type 'BESHStatNG.AppInfrastructure.IProgressReporter'. Check log for more information."

## version 1.2.0.0 (2026-09-17)
- Enhanced ANOVA multiple comparisons: One-way ANOVA post-hoc results now report the standard error of pairwise differences for Fisher’s LSD, Bonferroni, Tukey-Kramer, and Games–Howell tests, consistently respect the global alpha/confidence-level setting, and include new confidence-interval plots showing pairwise mean differences, interval estimates, and the zero-difference reference line. Global alpha handling was also corrected for post-hoc comparisons following repeated-measures ANOVA, Kruskal–Wallis, and Friedman tests.
- Histogram now has an option to show horizontal box plot immediately below the histogram while retaining the same horizontal measurement scale.
- Categorical histogram GUI now allows by-column data input
- *Horizontal and vertical comparative histogram* option added to the categorical histogram GUI
- Enhanced *Box and Whiskers plots* with configurable color palettes and appearance, optional jittered individual data points, mean markers with connected mean lines, and a legacy BESHStat rendering preset for backward-compatible output.
- Enhanced *PCA* score plots and biplots with optional row-label and grouping variables, allowing observations to be identified by meaningful record IDs and displayed with group-specific colors, marker shapes, and legends without affecting the PCA calculation.
- Added a new *Sankey Chart* for visualizing weighted flows between categorical stages, with support for both staged and Source/Target input formats, intermediate entry points, automatic layout, customizable labels, colors, ribbons, and chart sizing.
- Added a new *Dumbbell Plot* for comparing paired values across categories, with sorting, customizable markers and connectors, optional repeated observations with jitter, and support for both numeric and date/time axes.
- Added *Ladder Plot* for visualizing paired before–after measurements with connecting lines, optional grouping and endpoint labels, plus collision-aware horizontal jitter to separate overlapping observations.
- Added a new *Bullet Chart* for compact KPI dashboards, combining actual values, target markers, configurable qualitative performance ranges, independent scales, and support for both higher-is-better and lower-is-better measures.
- Added new *CDF/ECDF plots* with grouped comparisons, exact empirical and Minitab-style plotting positions, percentile reference lines, and optional fitted distribution curves including Normal, Lognormal, Gamma, Weibull, Logistic, and related families.

## version 1.1.0.0 (2026-08-23)
- Improved `BESH.REGR.MMRM_LSMEANS` so it now accepts profile/range specifications in addition to scalar group names, enabling LS-means to be computed for user-specified covariate or factor profiles directly from worksheet ranges.
- Added a new *Polar plot* to display observations whose position is defined by a magnitude (radius) and a direction, phase, or position within a cycle (angle).
- Added a new *2D Convex Hull Plot* with optional grouping, customizable markers and hull lines, collinear-point handling, and axis-specific padding controls.
- Added a new *Kite chart* - symmetric multi-series kite diagrams, one-range data selection, optional row and column labels, common scaling across series, missing-value gaps, automatic zero-width endpoints, direct series labels, and selectable chart destination.
- Added a new *Categorical Histogram* - Grouped density histograms, stacked density histograms, grouped frequency histograms for unequal sample sizes.
- Added a new *Violin plot* - Multi-group categorical violin plots, Gaussian kernel-density estimation, Silverman/Scott/manual bandwidths, bandwidth adjustment, configurable density resolution, equal-width/equal-area/sample-size scaling.
- Added a new Statistical Process control tools - *Control charts* and *Multivariate control charts*: BESHStatNG now provides a comprehensive statistical process control workflow for monitoring both individual and correlated process characteristics. The new Control Charts procedure supports Individuals, moving-range, X-bar, R, S, p, np, c, u, CUSUM, EWMA, and moving-average charts, including rational subgroups, Phase I/Phase II stages, historical limits, exclusions, exact attribute-chart limits, and configurable signal rules. The Multivariate Control Charts procedure adds Hotelling T-squared and generalized-variance charts for individual or subgroup data, PCA T-squared and PCA Q monitoring, MEWMA, and Crosier MCUSUM, together with covariance diagnostics, variable contributions, model details, signals, chart data, and complete settings and audit output.

## version 1.0.1.0 (2026-06-12)
- Toeplitz GEE covariance options Added
- GEE_LSMESTIMATE UDFs function added
- Bug fix: various shared WinForms control initialization issue fixed.

## version 1.0.0.0 (2026-06-05)
- The BESHStatNG MSI installer is now digitally signed.
- The signed installer should reduce Windows SmartScreen / unknown-publisher warnings and make installation easier in managed Windows environments.
- Users can verify the installer signature from **Properties → Digital Signatures** before installation.
- Bug fix: Box-and-whisker plot and homogeneity-of-variance backend wiring fixed.

## version 0.9.6.0 (2026-05-23)
- Added Linear Mixed Models (LMM) as a new regression workflow for modeling clustered and repeated-measures data with subject-specific random effects. The new LMM dialog supports random intercepts, random slopes, multiple random effects, and random-effect interactions, with flexible G-side covariance structures including Random Intercept, Random Intercept + Slope, Identity, Variance Components/Diagonal, CS, CSH, AR(1), ARH(1), Toeplitz, heterogeneous Toeplitz, and Unstructured. LMM also supports optional R-side residual covariance structures, ML/REML fitting, Kenward-Roger and Satterthwaite inference, fitted values, residuals, covariance/correlation output, BLUP/random-effect estimates, diagnostics, and worksheet-function.
- MMRM - added Toeplitz and heterogeneous Toeplitz to the R-side covariance options
- Propensity Score Matching (PSM) addition for causal-inference workflows, including logistic-regression or supplied propensity scores, nearest-neighbor and optimal pair matching, weighting, subclassification, coarsened exact matching, balance diagnostics, Love-plot output, matched-pair/result tables, worksheet UDFs `BESH.PS.*`.

## version 0.8.7.0 (2026-05-09)
- This release adds a new **Mixed Models for Repeated Measures (MMRM)** procedure for longitudinal and repeated-measures analyses with incomplete follow-up data. The implementation supports REML/ML estimation, flexible within-subject covariance structures, Kenward-Roger, Satterthwaite, between-within, residual, and large-sample inference options, Type III tests, LS-means, pairwise contrasts, custom linear estimates through `BESH.REGR.MMRM_LSMESTIMATE`, fitted values, residuals, covariance diagnostics, and worksheet-function workflows. MMRM is available from the Regression ribbon and through the `BESH.REGR.MMRM_*` worksheet functions.
- Added support for categorical-factor interactions in regression/GEE/MMRM model building and formula validation, enabling terms such as `factor(A):B` and `factor(A):factor(B)` for common MMRM use cases such as group-by-time effects.
- New Interrupt buttons were added to the regression forms, allowing long-running calculations to stop at the next safe point and return the latest available estimates where supported. Closing a form during a run now requests a clean cancellation instead of leaving the calculation running
- Multiple linear regression VIF output now includes a signed **Partial r** column for each modeled predictor column, computed from the coefficient t-statistic and residual degrees of freedom.

## version 0.7.6.0 (2026-04-26)
- Added model-reporting tools for fitted binary classifiers, including confusion matrix, threshold-performance table, sensitivity/specificity and precision/recall summaries, calibration analysis, Brier score, ROC tables, and ROC plot outputs for binomial GLM and binomial GEE models. The same reporting workflow is also available through new generic classification UDFs for scoring external or holdout predictions directly in Excel.
- Agreement-method bootstrap BCa intervals are now implemented in the backend for Lin's CCC, Cohen's / Weighted Kappa, Deming regression, and Bland–Altman analysis.
- The Excel dialog for Cohen's / Weighted Kappa now exposes the backend jackknife confidence interval option.
- Improved numerical accuracy of the linear regression estimation to pass NIST reference datasets results unittests.

## version 0.7.1.0 (2026-04-17)

- Excel user defined functions exposed (5th batch including Agreement related functions for Bland-Altman analysis, Passing-Bablok, Deming regression, ICC, Lin's CCC, and Cohen's Kappa. Multivariate analysis UDFs - PCA, Factor analysis, K-means clustering, Hierarchical clustering, Correspondence and Multiple corespondence analysis)
- fixed base URL for the UDFs help in the build in Excel formula windows form link
- New Sample size calculation methods including UDFs
- Addition of the Discriminant analysis including UDFs
- New methods for testing non-inferiority and equivalence for the unpaired t-test, two independent proportions, and bland-altman agreement

## version 0.6.5.0 (2026-04-11)

- Excel user defined functions exposed (4th batch including multiple linear regression model, generalized linear model, GLM NB2 with dispersion parameter estimation, Zero-Inflated Poisson regression, GEE)
- Addition of new methods:
  - the Cluster analysis including K-means clustering, and Hierarchical clustering with dendrogram
  - Exploratory Factor analysis
  - Weighted Deming Regression
  - Weighted kappa
  - Lin CCC
  - Bland–Altman

## version 0.5.8.0 (2026-03-29)

- Excel user defined functions exposed (3rd batch including ordinal and multinomial logistic regression functions, multiple comparison procedures for one-way ANOVA, one-way repeated measures ANOVA, Friedman test, and Kruskal–Wallis test, a set of assumption tests (normality, symmetry, etc.))
- Existing COX fit excel user defined functions enhancement of "FORMULA=" parameter that supports categorical factors, polynomial terms, and continuous-variable interaction terms specifications.
- GLM, NB2, ordinal logistic, and multinomial logistic Build Model tabs now support categorical factors, polynomial terms, and continuous-variable interaction terms.
- GEE Build Model tab now supports categorical factors, polynomial terms, and continuous-variable interaction terms.
- Zero-Inflated Poisson Build Model tabs now support categorical factors, polynomial terms, and continuous-variable interaction terms in both the Poisson and Logistic components.
- Zero-Inflated Poisson now uses separate authored-effect lists and separate starting-value vectors for the Poisson and Logistic parts.
- GLM-family, GEE, and ZIP regression pages now document expanded-design-matrix parameter counting for user-supplied starting values.
- Bug fix in Kendall's tau-b confidence interval calculation.
- Significance-level (alpha) option added to all applicable functions that returns confidence intervals.

## version 0.5.0.0 (2026-03-18)

- Excel user defined functions exposed (2nd batch including COX proportional hazard model functions, ANOVA tables ...)
- Multiple linear regression (linear model) now allows the categorical predictor to be specified as factor. The user does not need to create dummy variables in advance, and additionally the underlying class correctly handles the degrees of freedom in the ANOVA table.
- XYZ scatter plot now allows the manual axis scaling. User interface was slightly modified based on addition of new user controls.
- Internal dependency from NLOG package removed and in-house simple logger implemented. It resulted in about 20% size reduction of final addin .XLL file.

## version 0.4.6.0 (2026-03-13)

- Excel user defined functions exposed (1st batch including some distribution CDFs, nonparametric tests, survival analysis related tests)
- Auto update feature added
- XYZ 3D scatterplot enhancements. Option added to flip each axis. Overlay 3D wire frames objects (sphere, ellipsoid).
- bug fix with histogram normal curve overlay computation where with certain input data histogram bin midpoints coming into GaussOverlayComputation were wrong (rounded too aggressively), which then makes GaussOverlayComputation compute the wrong bin width and over-scaled the curve.

## version 0.4.0.0 (2026-02-08)

- Chart exporting dialog added. It supports excel chart exporting in various image formats and image quality suitable for publications.
- 3D scatterplot chart now supports creation of animated GIF.
- Multiple linear regression (linear model) now allows specification of polynomial and interaction terms.
- Internal regression data input handling was refactored to enable future enhancements.

## version 0.3.2.0 (2026-02-01)

- New agreement related methods added including Passing-Bablok and Deming Regression; Various versions of Intraclass correlation coefficients

## version 0.3.0.0 (2026-01-25)

- (Bug fix) Fixed input table dimensions check in 2x2 table by-worksheet-input where (3 x 3 had been actually checked instead of 2 x 2 dimensions)
- In all inputs containing built-in RefEdit control, the 1st control is selected on Windows form start



### 04A.59–61 bounded corrections and owner v6 replacement (development source)

The failed pooled-rank chart and its experimental corrections are retired. MW now uses the existing ordinary FD comparative vertical histogram on raw observations; there is no histogram checkbox. Valid numerical tables and optional box output retain their original behavior and guarded output boundary. Cochran prepares once per eligible request and preserves all exactly tied maximum identities under row permutations, with no rounding tolerance. Source acquisition and live destination guards, reentry/retirement checks and chart-only failure notices are covered by managed tests. All 04A.48 gates remain unchanged.



Owner v6 supersedes the earlier redraw/data-first/readback claims. The stopped F5 rank-chart run failed in the real form; earlier managed counts were not native acceptance. The original typed ordinary renderer and Core/statistical bodies are restored exactly. Native v6 Excel/COM/UIA/RefEdit NOT_RUN by Codex, MayRunNative=False; owner must compare with the dedicated categorical form before any native success claim.
