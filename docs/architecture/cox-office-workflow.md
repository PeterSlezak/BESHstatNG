# Cox proportional hazards in Office

The Office catalog registers `survival.cox-ph` for `SpreadsheetRangeSetData`
and `PreparedCoxInput`. Both routes pass through the same Common application
service and existing Core fitter. The editor uses one worksheet rectangle with
distinct time, event, predictor and optional stratum roles. It offers the shared
design controls with the Cox no-intercept convention. The range compiler checks
the selected roles jointly with the predictors before expanding the design.
The event value is checked exactly before conversion. Time zero is admissible,
and strata retain separate risk sets with common coefficients.

The pane acquires and validates the workbook range. The managed worker takes the
captured request through the cancellable fit. A source, design or analysis-option
change invalidates the run. Destination changes invalidate the worksheet plan
and consent while retaining the fitted report. The output planner refuses a
failed fit and rechecks the inspected source and destination before writing.

## Windows and Office parity

| Windows form or output | Office behavior and fit path | Verification |
|---|---|---|
| Time, censoring, predictor and optional stratum roles | Exact 1 for event and 0 for censoring. Finite, nonnegative time. A common retained row sample feeds the expanded design and partitioned Core risk sets. Office uses physical worksheet row keys. | Offset and exclusion cases, control A and repository strata comparisons |
| Categorical factors, interactions and polynomial terms | Shared formula and effect expansion with categorical reference omission and no intercept. The start vector follows the expanded order. | Factor/reference fixtures and Common tests |
| Alpha preference, 50 iterations, epsilon `1e-6` | Alpha is captured with the request. Office initially uses .05 in the absence of a changed preference. Report options include iteration history. | Native designer and Common defaults, forced iteration limit and .10 confidence controls |
| Breslow, Efron, Exact | Breslow initially. Core groups exactly equal times within strata. Exact uses a dynamic-programming workspace that grows with tied failures and expanded design width. The Office request checks this workspace before fitting. | Controls A/B, adjacent-time and asymmetric-tie references |
| Model-based or sandwich variance, optional covariance and coefficient tests | Covariance, standard errors, Wald statistics and hazard ratio intervals use the selected basis. Likelihood-ratio and score statistics follow the ordinary model. Exact uses model-based inference. | Covariance and tail comparisons, control B |
| Observation and event residuals | Native keyed values are projected with physical row IDs and expanded coefficient names. Schoenfeld output contains only event rows. The report marks unsupported combinations or unverified quantities unavailable. | Native and Common keyed residual checks |
| PH score output | Native scaled Schoenfeld time trend with its existing transforms and availability checks. | Native reporting cases and tied/zero-time guards |
| Trace, native baseline and adjusted charts | The Office workflow has iteration tables, capture diagnostics and inspected worksheet tables. Baseline prediction and chart work have separate planned batches. | Office worksheet plan and consent replay |

The Windows form writes separate model, adjusted-curve and residual sheets.
Office uses a single inspected destination for its result tables, including the
retained stratum counts and physical worksheet row IDs. The separate Cox
sample-size calculator keeps its own worksheet-free editor and analysis ID.

The shared optimizer supplies a convergence state. The portable workflow checks
it alongside the fitted covariance and likelihood, and reports when estimates
or inference are unavailable. It checks structurally uninformative designs and
specific demonstrably monotone likelihoods before computing a fit. The report
can withhold an unreliable tail while retaining other valid estimates. [Cox regression Help](../../BESHStatNG_Help_MkDocs/docs/methods/cox-regression.md)
