# What's New

## version 1.3.5.0 (2027-xx-xx)
- Added [PK/PD → Noncompartmental analysis](methods/pk-nca.md) in Excel-DNA, with input validation, extravascular, IV bolus and infusion profiles, and an auditable worksheet report.
- Added a stepwise model selection option on LM, GLM, ZIP, NB2 models with functionality similar to the R's step() function.
- Added [Jitter Plot](methods/jitter-plot.md) to compare individual values in one or more groups with editable Excel scatter markers.
- Added [MANOVA](methods/manova.md) for one or two factors, with repeated columns, fitted contrasts, diagnostics and worksheet charts.
- Multiple Linear Regression: Added automatic weighted least squares (WLS), UCLA-compatible weighting methods, robust standard errors (HC0–HC3), and observation-level weight diagnostics.
- Added new post-hoc tests to the Kruskal–Wallis tests: Conover–Iman, DSCF, Holm.
- New normality tests added - Shapiro–Francia, and Cramér–von Mises test.
- Added dedicated one and two-way ANOCOVA interface.
- Dunnett's MCP after one-way ANOVA numerical precision defect in the one-way ANOVA implementation in specific input datasets resolved. 
- Covariance PCA now keeps constant variables when other variables vary and shows N/A for their undefined standardized values.
- Covariance PCA skips plots that need more components than the data support and explains when a requested view is unavailable.
- PCA score plots and biplots now plot each observation once and distinguish groups by letter case and worksheet cell type.
- PCA score plots and biplots now adjust automatic axis limits when component ranges differ widely.
- Three-dimensional PCA, factor loading and XYZ scatter plots now handle axis ticks more reliably when the axis ranges differ greatly or are very small.
- Simple and multiple correspondence analysis now omit unsupported dimensions and show N/A for undefined contributions.
- Contribution charts in correspondence analysis now suppress extra bar labels while keeping category names on the axis.
- Correspondence maps now use the same physical scale on both axes at creation when Excel supports the layout.
- Hierarchical clustering now identifies worksheet rows for which cosine or correlation distances are undefined.
- Hierarchical clustering now calculates distances more reliably when values are very large or very small.
- Dendrograms now start at zero and show whole-number ticks in merge-step views.
- Hierarchical clustering now warns when merge heights decrease or a cluster-count cut splits tied heights.
- Factor analysis now accounts for negative eigenvalues during principal axis and alpha extraction.
- Varimax, Equamax and Promax now give more reliable rotated loadings in factor analysis.
- Factor analysis now skips rotation when it retains only one factor and says so in the results.
- Factor analysis now leaves unavailable sampling adequacy and sphericity results blank so they can be distinguished from genuine zeros.
- Factor analysis now computes regression scores for estimable duplicate-variable fits instead of reporting misleading zeros.
- Factor analysis now keeps the loadings and explains when requested regression scores cannot be estimated.
- Factor analysis now checks whether the data support the requested factor count.
- Selecting 100% cumulative variance in principal-components factor analysis now retains all supported factors.
- Factor analysis now gives more reliable starting communalities when variables duplicate one another.
- The discriminant analysis dialog now flags ambiguous class labels, invalid priors and impossible cross-validation settings before fitting.
- Leave-one-out classification now keeps probabilities and distances under the correct class headings.
- Discriminant analysis now reports the generated seed so randomized validation can be repeated.
- Linear discriminant analysis now gives more reliable class assignments and probabilities for large predictor values or widely separated class means.
- Linear discriminant analysis now reports corrected canonical correlations, eigenvalues and Wilks’ lambda.
- Propensity-score matching can report the design and balance when no outcome is selected.
- Optimal propensity-score pairing now finds the most eligible pairs at the lowest total distance.
- Propensity-score subclassification and coarsened exact matching now use corrected overlap weights and offer matching weights as a separate choice.
- Matched effects suppress confidence intervals based on independent sets when a subject appears in more than one set.
- Propensity-score designs can refit the treatment model once after trimming, using the retained observations.
- Weighting reports can show bootstrap draws and explain when a percentile interval is unavailable.
- Multi-column exact matching keeps different combinations separate even when text contains separators, and reports the original worksheet rows where available.
- Augmented weighting uses the selected target's variance calculation for supplied scores, so a constant shift in one arm no longer changes the interval width.
- Control charts now separate connected traces at phase and stage changes and show coincident exclusion and signal markers together.
- Love plots now preserve covariate names when an adjusted standardized mean difference is undefined.

## version 1.3.0.0 (2026-12-25)
- LMM/MMRM - convergence and SE precision improvements
- Addition of Fine–Gray subdistribution-hazard regression
- Addition of Aalen–Johansen cumulative incidence estimator
- [Anderson-Darling fitted-normal normality test](methods/normality-tests.md#3-anderson-darling-fitted-normal-test-adjusted-statistic): restored Stephens Case 3 approximate upper-tail p-values for n=8-8192 and adjusted statistic 0 through 1.159. In-domain tied nonconstant data retain numeric p with a continuous-reference warning. A valid statistic above 1.159 now displays **“Beyond the approximate 0.005 critical value”** with unavailable p and the ties qualification when applicable.
- Ordinary and Categorical Histogram add independent default-On Pretty bin boundaries checkboxes. Off uses stored unsnapped edges for all four rules, pooled grouped bins, exact raw widths and overlay/box alignment.
- Paired T-test adds an independent, initially unchecked Box and Whiskers Plot of Differences. It plots the exact tested first-minus-second differences with standard quartiles/outliers and a zero reference.
- Ordinal-association confidence-interval plots
- Existing Odds Ratio and Risk Ratio selections automatically request single-table horizontal confidence-interval plots
- New Grubbs first-observation correction and plot 
- Added the detrended Normal chart plots 
- Normality adds a One-sample Kolmogorov–Smirnov test
- Cochran C - Classical equal-replication upper-tail variance-outlier inference adds typed maximum identities, strict decisions and explicit exact-disjoint/conservative p-bound and critical calibration. The independently checked ten-batch NIST GEAR.DAT example distinguishes raw variance sum, within SSE, pooled MSE and full-sample variance. No Q/G/trend, unequal-n, deletion or UDF changes.
- Mann–Whitney comparative histogram - Every successful Windows MW GUI run automatically requests the existing Comparative histogram vertical with Freedman–Diaconis binning of original admitted measurements. Common bins, separate within-group percentages, group 1 up/group 2 down, ordinary appearance and no checkbox.
- Constrained single-step Hsu MCB adds both best directions, one row per group versus the best of its other groups, candidate-specific one-sided finite-df calibration and explicit unequal-size partition-projected bounds.
- [Two-sided single-step Dunnett comparisons](methods/one-way-anova.md#dunnett-multiple-comparisons-versus-a-prespecified-control) add unequal-n, finite pooled-df adjusted p-values and simultaneous intervals versus one prespecified control in one-way ANOVA.
- In Excel for Windows, use Dunnett, **Load control choices** and an explicit control chooser. Dunnett is off by default; enable it, load admitted groups, explicitly select the control and Run. A successful available run produces the report and CI chart automatically, with no separate plot option. Failed loads clear stale choices and allow retry. Windows now uses the existing standard Excel MCP chart (status-labeled square, circle and diamond markers, capped horizontal error bars, labels and zero line).
- Whole-column selections now work in ordinary one-way ANOVA and Dunnett control loading/Compute. Selected-column occupancy bounds reads, paired inputs retain worksheet rows, and existing admission and size limits remain in force. A synthetic screenshot-equivalent tutorial compares whole columns with bounded input.
- [Friedman–Nemenyi plots](methods/friedman-test.md#critical-difference-diagram-and-mean-rank-plot) are independent, initially unchecked display options. Both use one stored Nemenyi result with the report: exact rank coordinates, ordinal labels, calibrated CD ruler and overlapping maximal pairwise non-rejection groups.
- [Friedman–Nemenyi](methods/friedman-test.md#four-treatment-worked-example) adds a separate classical asymptotic CD and all-pairs report after the existing Friedman/Mean Rank/Sum Rank/Conover/Dunn tables.
- [Friedman](methods/friedman-test.md#worked-example-ties-and-an-excluded-block) adds numeric **Sum Rank** after **Mean Rank** by default.
- The Windows [Violin Plot](methods/violin-plot.md#three-group-connecting-lines) adds independent **Connect means**, **Connect minima**, and **Connect maxima** controls.
- Mann–Whitney exact tails now use oriented group-1 U1 and inclusive lower/upper tails; indexed pooled labels and midranks define the tie-conditioned reference.
- Mantel–Haenszel clips the continuity-adjusted absolute score at zero before squaring; this intentionally differs from R below a nonzero half score. Stratum +0.5 and pooled OR/CI policies remain separate.
- Odds-ratio counts are promoted before products; known Cornfield endpoint accuracy limitations remain.
- Rosenbaum matched-pair sign sensitivity uses the approved directional/conservative envelope and unit-dependent abs(d)<=1e-12 tie rule.

## version 1.2.5.0 (2026-10-06)
- p-value formatting global settings implementation
- *Polar plot* and *Convex Hull plot* output options added to allow new sheet, new workbook, and specific location in current sheet.
- Fixed an error when running Spearman’s correlation, Kendall’s tau and Wilcoxon signed-rank from a Windows dialog.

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
- The Windows add-in file is about 20% smaller.

## version 0.4.6.0 (2026-03-13)

- Excel user defined functions exposed (1st batch including some distribution CDFs, nonparametric tests, survival analysis related tests)
- Auto update feature added
- XYZ 3D scatterplot enhancements. Option added to flip each axis. Overlay 3D wire frames objects (sphere, ellipsoid).
- bug fix with histogram normal curve overlay computation where with certain input data histogram bin midpoints coming into GaussOverlayComputation were wrong (rounded too aggressively), which then makes GaussOverlayComputation compute the wrong bin width and over-scaled the curve.

## version 0.4.0.0 (2026-02-08)

- Chart exporting dialog added. It supports excel chart exporting in various image formats and image quality suitable for publications.
- 3D scatterplot chart now supports creation of animated GIF.
- Multiple linear regression (linear model) now allows specification of polynomial and interaction terms.

## version 0.3.2.0 (2026-02-01)

- New agreement related methods added including Passing-Bablok and Deming Regression; Various versions of Intraclass correlation coefficients

## version 0.3.0.0 (2026-01-25)

- (Bug fix) Fixed input table dimensions check in 2x2 table by-worksheet-input where (3 x 3 had been actually checked instead of 2 x 2 dimensions)
- Windows dialogs with range fields open with the first range field selected.


## Additional method notes

- Games–Howell reports pair-specific Welch degrees of freedom and intervals. Large complete families can exceed the 6,000-point chart height limit while retaining the statistical tables. See [One-Way ANOVA](methods/one-way-anova.md#unequal-family-execution-and-large-comparison-plots).
- Nonunit-weight GEE automatic initialization requires an interior Independence reference. A boundary failure provides no fitted handle. See [GEE numerical availability](methods/generalized-estimating-equations-gee.md#automatic-initialization-and-numerical-availability).
- Kaplan–Meier charts place tied censor marks after events. Binomial models with links other than logit label exponentiated coefficients by their link scale. See the [Kaplan–Meier](methods/kaplan-meier-plot.md) and [GLM](methods/generalized-linear-models-glm.md) guides.
