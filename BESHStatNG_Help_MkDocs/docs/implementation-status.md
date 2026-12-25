# Feature availability and limits

The distributed BESHStatNG add-in runs in desktop Excel for Windows. The Office task pane described in some method guides is a development host. See the [installation guide](getting-started.md) for the Windows product and check the method page for the commands and options available in your host.

<a id="products-and-contracts"></a>

## Choose your Excel host

| Where you work | What you can use |
|---|---|
| Excel desktop for Windows | The **BESH Stat NG** ribbon, worksheet functions and editable charts where offered. Install the package that matches the bitness of Excel. |
| Office development task pane | Select an analysis listed in **Analyse**, validate a worksheet range, edit the available options, and inspect results before writing them. Destination and chart choices vary by method. The signed Windows installer is for desktop Excel on Windows. |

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

## Statistical and chart interpretation

- **Intervals and decisions.** Read the method and confidence level before interpreting an interval. Dunnett intervals are simultaneous contrasts versus a specified control. Hsu MCB uses constrained bounds. The Friedman–Nemenyi critical-difference ruler describes pairwise comparisons. Kaplan–Meier limits are pointwise.
- **Descriptive charts.** Histogram, box and violin plots show the admitted measurements or their summaries. In control charts, the process control limits, specification limits and targets each have a separate meaning. Plot data can be available in a report even when the host does not draw an editable chart.
- **Unavailable limits.** A blank statistic, p-value or interval endpoint indicates an unavailable calculation when the report gives an availability reason. For example, the fitted-normal Anderson–Darling approximation can display **Beyond the approximate 0.005 critical value** without a numeric p-value. Read the note and report any available quantity with its limitations.

See [reading reports and charts](implementation-notes.md#chart-descriptions-and-host-limits) for chart descriptions and export behavior.

Internal chart descriptions can carry prepared Passing–Bablok and Kaplan–Meier coordinates for development and verification. For charts you can create or export in Excel today, use the method guide and the host options shown there.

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
