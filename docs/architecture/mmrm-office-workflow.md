# Mixed models for repeated measures in Office

The Office catalog registers `regression.mmrm` for `SpreadsheetRangeSetData`
and `PreparedMmrmInput`. Both shapes use the shared fixed-design compiler,
mixed-model request and MMRM fitter. The worksheet pane supplies one rectangle.
The subject and numeric visit roles identify the covariance blocks. The fixed
design may also include the visit column as a continuous or categorical effect.

The input compiler processes all required roles and predictors together. It
retains incomplete subjects and attaches physical worksheet rows to exclusions
and admitted values. Core uses a shared grid of distinct, sorted visits.
Incomplete subject blocks refer to positions on that grid. Arithmetic
differences between raw numeric visit labels do not determine their lag.

The managed worker owns fitting and report preparation. It returns a captured
output document with completed tables, diagnostics and a write hold when
needed. Subsequent result viewing and output planning use that document.
Destination changes invalidate inspection and consent. The source and exact
target are rechecked before a consented write.

## Windows and Office parity

| Windows setting or output | Office workflow |
|---|---|
| Subject, response, numeric visit, fixed effects, intercept and categorical references | Common feeds the established Core subject blocks with original row keys and expanded fixed-effect names. Covariance visit and fixed design selections have separate roles. |
| Identity and heterogeneous diagonal | Identity has one common residual variance. Heterogeneous diagonal uses one variance per visit. Both have zero off-diagonal entries. |
| CS and heterogeneous CS | CS has common marginal variance and covariance. Heterogeneous CS uses visit-specific scales with a common correlation. |
| AR(1) and heterogeneous AR(1) | Correlation powers use differences in positions on the shared retained visit grid. Heterogeneous AR(1) also has independent visit-specific scales. |
| Toeplitz and heterogeneous Toeplitz | The existing lag bands are indexed on the shared grid. The heterogeneous structure combines visit scales and lag-specific correlations. |
| Unstructured covariance | A joint covariance matrix on the retained visit grid, with the appropriate subject submatrix for incomplete observations. |
| ML or REML and coefficient inference | The initial fit is unstructured REML with Kenward–Roger inference. Office discloses the effective REML choice for ML plus Kenward–Roger. The selected inference basis and available degrees of freedom are reported. |
| Iteration settings and diagnostics | The existing average-information optimizer, gradient policy and settings feed the same fit lifecycle. A reported iteration count, optimizer status and available diagnostic fields accompany the model. |
| Fitted values, raw residuals and covariance output | Observation output joins the Core vector axis to original physical worksheet rows. Residual covariance uses visit names. Fixed-effect covariance uses the expanded column names. |
| Estimated means and directed comparisons | The fit uses the chosen observed design or reference grid and reports its reference population and available uncertainty. The advanced request can include overall and grouped visit means, changes from a retained baseline, group differences by visit and differences in change. |

## Advanced post-estimation

The advanced request identifies the grouping factor by source column and the
explicit group selections by fitted category identity. The covariance visit
axis, fixed-effect visit term, coding reference and post-estimation baseline
retain separate meanings. Group pairs are canonical within a family and the
direction applies to the complete linear row. A difference in change uses
four profile rows and its inference uses the full fitted covariance.

Observed design averages retained rows within each profile. The advanced
reference grid evaluates profiles against a common retained distribution of
occupied nuisance cells with equal or frequency weights and continuous
covariates held at retained means or zero. The report indicates missing
observed profiles and unavailable fitted linear functions. The existing
simple comparison path retains its original grid behavior.

Families are evaluated within the fit worker and detached with the fitted
artifact receipt. Available raw p-values within each requested contrast table
enter that table's adjustment. Means keep their raw inference. The intervals
are pointwise. Selecting existing tables preserves the original family and
fit identity and retires the previous write consent. A changed baseline,
family, grid or inference choice requires Run. The 96-row directed comparison
bound applies before constructing comparison families.

For unstructured and homogeneous AR(1) REML MMRM, Core differentiates the
analytic restricted-likelihood score in optimizer coordinates with symmetric
step refinement. The result is checked for refinement stability, approximate
symmetry, rank, positive definiteness and inverse accuracy. The inverse,
multiplied by two for the minus-two-log-likelihood scale, is kept with the
completed fit. Kenward–Roger and Satterthwaite apply their existing
parameter-coordinate and inference rules. The estimation path is shared with
ordinary models and is unchanged.

The original incomplete-panel holds covered unstructured Kenward–Roger,
unstructured Satterthwaite and homogeneous AR(1) Satterthwaite. Each can now
publish validated results with incomplete visits under effective REML,
including the existing coercion for a Kenward–Roger request with ML.
The common advanced report and receipt verifier use the fitted covariance
type and retained block sizes on the global visit axis. Under effective ML,
the two Satterthwaite scopes keep the estimate and ordinary variance and omit
inference fields. Nonestimable rows retain their existing disposition.

The existing per-fit and per-contrast availability checks still apply. If the covariance information
or a required moment is unreliable, supported estimates and ordinary
model variance remain available and unsafe write requests are refused.

Advanced contrast families exclude unrepresentably small positive p-values
from their multiplicity divisor. The homogeneous AR(1) REML Satterthwaite
coefficient report withholds affected tests and intervals in the shared table
builder. Other supported rows remain eligible for ordinary worksheet consent.

Read the [MMRM Help](../../BESHStatNG_Help_MkDocs/docs/methods/mixed-models-for-repeated-measures-mmrm.md)
for the worked controls and the distinction between covariance and fixed
effects.
