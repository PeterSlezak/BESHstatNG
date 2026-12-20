# Fitted Cox, MMRM and LMM artifacts in Office

| Workflow | Windows authority | Shared Office report | Independent comparator and boundary |
|---|---|---|---|
| Cox proportional hazards | Native workflow and Core Cox fit, baseline, prediction and residual APIs | Fitted baseline, worksheet-keyed residuals, scored profiles at captured time slots, and ordered step vertices | Exact partial likelihood and Breslow/Efron risk-set sums, R survival curves for comparable methods. Exact uses a Breslow baseline. Values beyond terminal follow-up are carried forward and marked. |
| MMRM | Native observed-design and reference-grid machinery and linear inference workspaces | Fit report with bounded simple directed comparisons or explicitly requested advanced mean, change and group-comparison tables. Each advanced comparison family retains its original membership and adjustment through browsing and output selection. | Analytical UN repeated measures, independent GLS and R mmrm on the incomplete interaction design. Comparisons requiring unsupported inference retain the eligible descriptive quantities. |
| LMM | Native subject-keyed random effects and observation order, ordinary and KR fixed-effect inference | Random intercept with Identity R, keyed marginal and conditional values, residuals, optional subject BLUPs and population fixed-effect mean | Balanced variance-component identities and independent R/Python. Repeated visit labels are allowed. The population mean uses fixed effects alone. |

Both existing typed Run registrations per workflow reach the corresponding
shared application service. The fit worker prepares optional fitted artifacts
before its runtime is retired. The pane receives finite typed tables and
diagnostics through the existing portable output document. It retains a
bounded document for the current model, a model-specific choice catalog and a
unique fit ID scoped to the originating Run and source capture. Table IDs
identify choices within that document. Worksheet row coordinates, source
revision, stratum labels and prediction-profile ordinals retain independent
meanings. Output placements have guarded write identities.

The pane checks the returned family, fit ID, source range, source revision,
alpha and fitted artifact axes before exposing the report. When Office omits
a source revision, the pane assigns a revision to the captured and pinned
input. Source verification continues to use the workbook's pinned cells and
formulas. Post-fit selection
checks the captured source again and replaces the inspected document projection,
retiring older consent. Output relocation also retires inspection and consent.
The writer checks the sources and exact destination again before creating cells
or a supported chart. A model setting change, source invalidation, or changed
Cox profile capture requires an explicit new Run.

MMRM contrasts use the fully expanded fitted design and full covariance.
Observed-design profiles give equal weight to eligible retained rows in that
profile. Reference-grid profiles use the fit's declared settings. The report
states the directed first profile minus comparator, both profiles' labels,
grid, alpha, ordinary variance and supported inferential variance. Between-
within coefficient-specific degrees of freedom do not define a denominator
for these arbitrary post-fit combinations. An unavailable requested inference
leaves the supported quantities visible and retains any model-level write hold.

The Cox baseline uses the fitted coefficients in the risk sums. Curve
vertices follow the native step convention. Office can preview and place a
bounded curve using the existing survival renderer and guarded plot placement.
A table remains available when the chart's display bounds are exceeded.
New proportional-hazards assumption tests, extra curve options, broader mixed
contrasts and covariance variants retain their own roadmap entries.

[Cox workflow](cox-office-workflow.md) · [MMRM workflow](mmrm-office-workflow.md) · [LMM workflow](lmm-office-workflow.md)
