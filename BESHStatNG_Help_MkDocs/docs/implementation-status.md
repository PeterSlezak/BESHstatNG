# Feature availability and limits

The distributed BESHStatNG add-in runs in desktop Excel for Windows. The Office task pane described in some method guides is a development host. See the [installation guide](getting-started.md) for the Windows product and check the method page for the commands and options available in your host.

<a id="products-and-contracts"></a>

## Choose your Excel host

| Where you work | What you can use |
|---|---|
| Excel desktop for Windows | The **BESH Stat NG** ribbon, worksheet functions and editable charts where offered. Install the package that matches the bitness of Excel. |
| Office development task pane | Select an analysis listed in **Analyse**, validate a worksheet range, edit the available options, and inspect results before writing them. Destination and chart choices vary by method. The signed Windows installer is for desktop Excel on Windows. |

### Worksheet charts

The Office development add-in can publish editable
[Passing–Bablok](methods/passing-bablok-regression.md) and
[Kaplan–Meier](methods/kaplan-meier-plot.md) charts when the workbook and
Excel APIs support the chart. The pane preview uses SVG. **Allow a static
worksheet image** lets Excel insert a PNG when an editable chart is
unavailable. A PNG supports moving and resizing. To change series values or
formatting, use the editable Excel chart.

[Polar plots](methods/polar-plot.md#office-development-pane) retain an SVG preview and worksheet-row audit. The Office pane offers a static worksheet picture with permission, or tables only. The Windows ribbon creates an editable XY chart with polar rings and spokes.

The Office development pane also offers [Scatter Plot Matrix](methods/scatter-plot-matrix.md),
[XYZ 3D Scatterplot](methods/xyz-3d-scatterplot.md), [Dumbbell Plot](methods/dumbbell-plot.md),
[Ladder Plot](methods/ladder-plot.md), [Bullet Chart](methods/bullet-chart.md),
[Convex Hull Plot](methods/convex-hull-plot.md) and [Kite Chart](methods/kite-chart.md).
Each method retains a worksheet audit and offers local chart export when the preview fits.
Numeric Dumbbell plots with the supported label and grid settings can create an editable
range-linked XY chart. The other geometries use a consented static picture or tables.
An XYZ picture captures the current camera view. Use the retained preview to change the view.

A report can contain editable, static and omitted charts alongside its result
tables. Review each chart’s status and the proposed worksheet ranges before
you confirm. Result tables use the Output allowance first. Every position in
each additional chart data range counts toward the same allowance, including
headings, source-row labels and padding. Keep linked cells with their charts.
For a destination or limit change, write the retained result again.

#[Histograms](methods/histogram.md), [categorical histograms](methods/categorical-histogram.md),
[box and whisker plots](methods/box-and-whiskers.md) and [violin plots](methods/violin-plot.md)
are available from **Graphics**. A worksheet chart uses an editable Excel column or bar chart when its category spacing
represents the prepared data. The pane offers a static image for plots requiring the prepared fills or interval geometry.
The image option also applies to optional distribution plots in supported analyses. Tables remain writeable when a
chart route is unavailable.

## Interrupted worksheet writes

Wait for the write to finish, then inspect the destination for tables, charts
and their linked data. A drawing that remains may still depend on the nearby
chart data cells. Keep those cells with the drawing. To remove an unwanted
result, check the chart’s series sources before removing its data. Close and
reopen the task pane before starting another write.

### Grafy a prerušený zápis v Office

Pred potvrdením skontrolujte stav každého grafu aj rozsahy na hárku. Jeden
výsledok môže obsahovať upraviteľné grafy, statické obrázky aj tabuľky bez
grafu. Statický obrázok sa vloží len s vaším súhlasom. Tabuľky majú prednosť
pri čerpaní limitu výstupu. Započítavajú sa všetky pomocné bunky grafov vrátane
hlavičiek, označení zdrojových riadkov a prázdnych buniek.

Pri prerušení počkajte na dokončenie operácie a skontrolujte cieľový hárok.
Zachovajte údaje prepojené s grafmi, ktoré na hárku zostali. Pred ďalším
zápisom zatvorte a znovu otvorte pracovnú tablu.

### Survival and competing risks

| Analysis | What to expect |
|---|---|
| [Kaplan–Meier](methods/kaplan-meier-plot.md) and [log-rank](methods/logrank-test.md) | Survival estimates and group comparisons for a right-censored endpoint. Check the method page for the plot and supported weighting options. |
| [Aalen–Johansen](methods/aalen-johansen.md) | Observed cumulative incidence with competing events, optional unadjusted Gray comparisons, and editable incidence curves on Windows. Curve standard errors, intervals and bands are unavailable. |
| [Fine–Gray](methods/fine-gray.md) | Coefficients, baseline and profile predictions. Coefficient inference depends on the fitted information and censoring adjustment. Baseline and prediction uncertainty are unavailable. Windows offers editable observed and predicted incidence charts. |
| [Cox regression](methods/cox-regression.md) | Right-censored fits with optional strata and a choice of tie handling. The optional proportional hazards score tests use the chosen transformation of time. Check the coefficient, term and global rows for availability. |

### Repeated measures and regression

- [MMRM](methods/mixed-models-for-repeated-measures-mmrm.md) supports long-format repeated measures, commonly used covariance structures, estimated means and contrasts. The fitting method, covariance structure and pattern of missing visits can affect which degrees-of-freedom adjustments and tests are available.
- [LMM](methods/linear-mixed-models-lmm.md) supports subject random effects and ordinary inference for supported models. In the Office development pane, random effects and degrees-of-freedom options depend on the residual structure and fitting method. Follow the [Office workflow and limits](methods/linear-mixed-models-lmm.md#office-task-pane-workflow).
- Check the applicable guide for [linear models](methods/multiple-linear-regression-lm.md), [GEE](methods/generalized-estimating-equations-gee.md), [negative binomial](methods/negative-binomial-regression-nb2.md) and [zero-inflated Poisson](methods/zero-inflated-poisson-office.md). Sparse, poorly conditioned or boundary designs can return unavailable inference or an unsuccessful fit. The fit summary and diagnostics explain which output is supported.

### Multivariate analysis

- [Principal component analysis](methods/principal-component-analysis.md) supports correlation and covariance fits on Windows and in the Office development pane. Both retain constant variables in covariance fits with positive total variance. Office offers basic linked score, loading and scree plots. Windows also offers biplots and 3D views when the fitted directions support them.
- [Hotelling’s T²](methods/hotellings-t-squared-test.md) provides one-sample, paired and pooled independent mean-vector tests and simultaneous coordinate intervals. The independent analysis identifies supplementary covariance diagnostics when estimable.
- [Correspondence analysis](methods/correspondence-analysis.md) maps the rows and columns of a count table. [Multiple correspondence analysis](methods/multiple-correspondence-analysis.md) fits a complete indicator design and maps categories by variable. Both run on Windows and in the Office development pane. Source names, chart eligibility and worksheet limits are described in the method guides.
- [Hierarchical clustering](methods/hierarchical-clustering.md) provides the merge schedule, memberships and four dendrogram orientations. [K-means clustering](methods/k-means-clustering.md) provides assignments, centers and the effective seed. Office provides fitted reports for these methods and can publish eligible dendrograms. Use the leaf order and membership tables for full observation identities.
- [Factor analysis](methods/factor-analysis.md) fits exploratory models in Windows and in the Office development pane. Both use signed reduced spectra for principal-axis and alpha extraction, shared rotation criteria and qualified factorability diagnostics. Office offers distinct **Validate inputs** and **Run analysis** actions, fitted reports, and eligible scree and 2D loading charts. Windows also offers eligible 3D loading plots.
- [Discriminant analysis](methods/discriminant-analysis.md) fits linear and quadratic models in Windows and the Office development pane. Use **Validate inputs** for a separate Office input review and **Run analysis** for classification and optional held-out validation. Windows worksheet functions also score new observations.

V paneli Office môžete pri [faktorovej analýze](methods/factor-analysis.md#faktorova-analyza-office) a [diskriminačnej analýze](methods/discriminant-analysis.md#diskriminacna-analyza-office) samostatne overiť vstupy, vypočítať model a zapísať výsledky. Pri diskriminačnej analýze možno porovnať klasifikáciu trénovacích a validačných pozorovaní. Funkcie hárka v Exceli pre Windows umožňujú klasifikovať aj nové pozorovania.

## Statistical and chart interpretation

- **Intervals and decisions.** Read the method and confidence level before interpreting an interval. Dunnett intervals are simultaneous contrasts versus a specified control. Hsu MCB uses constrained bounds. The Friedman–Nemenyi critical-difference ruler describes pairwise comparisons. Kaplan–Meier limits are pointwise.
- **Descriptive charts.** Histogram, box and violin plots show the admitted measurements or their summaries. In control charts, the process control limits, specification limits and targets each have a separate meaning. Plot data can be available in a report even when the host does not draw an editable chart.
- **Unavailable limits.** A blank statistic, p-value or interval endpoint indicates an unavailable calculation when the report gives an availability reason. For example, the fitted-normal Anderson–Darling approximation can display **Beyond the approximate 0.005 critical value** without a numeric p-value. Read the note and report any available quantity with its limitations.

See [reading reports and charts](implementation-notes.md#chart-descriptions-and-host-limits) for chart descriptions and export behavior.

<a id="output-and-native-observations"></a>

## Where results are written

Check the proposed output range, workbook or worksheet before writing. Destination options depend on the method and host. In the Office task pane review the proposed destination and confirm the write. When **Input** is limited, the analysis may use fewer rows. When **Output** is limited, a table can be clipped even when the calculation completed. See [Cell limits](global-settings.md#cell-limits) for recovering a complete report.

For numerical [Correspondence Analysis](methods/correspondence-analysis.md#numerical-only-worked-example), a count table with no row or column labels uses generated labels. Check the totals and axes against the example before relying on a plot.

<a id="known-issues-and-open-decisions"></a>

## When a command or result is unavailable

If a command or option is absent or disabled, check its host, input roles and design requirements in the method guide. For example, Skillings–Mack requires a connected treatment-comparison graph, and two-way ICC requires complete rater rows for each retained subject. If a valid result is accompanied by a chart warning, inspect the worksheet table and reduce optional plot content if appropriate. Use [the data selection guide](data-selection.md) to check headers, missing observations and shape.

<a id="scientific-reconciliation-and-fit-lifecycle"></a>

## Before reporting a model

Inspect the fitted cohort and convergence before reporting a model. A supported point estimate can appear without a standard error, test or interval. Use the availability reason to distinguish a limit of the current analysis from a numerical zero. Re-run after changing the data, model or Input limit.

<a id="agreement-foundation-at-0507"></a>

## Agreement and reliability

For [Deming](methods/deming-regression.md), [Passing–Bablok](methods/passing-bablok-regression.md), [Bland–Altman](methods/bland-altman.md), [ICC](methods/intraclass-correlation-coefficients.md), [Lin concordance](methods/lins-ccc.md) and [weighted kappa](methods/cohens-kappa.md), check the orientation of the paired measurements, the complete sample and the model-specific uncertainty. Confidence intervals for agreement limits and the limits of agreement describe different quantities. See [selecting agreement measurements](data-selection.md#selecting-agreement-measurements).
