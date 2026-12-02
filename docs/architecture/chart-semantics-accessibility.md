# Chart semantics and accessible projection

Scope: 04A.71 only, based on owner-approved Revision 2.31 and the separately confirmed integrated 80 baseline. Detailed route/mode/source/test and before/after evidence is in the private 04A71 review packet. Source inspection, managed execution and native observation are separate evidence classes.

## Ownership and meaning

Core owns the stored numbers and geometry. Common derives semantic descriptions from typed results and existing fields; derived descriptions are functions rather than new serialized properties. Windows applies supported shape/ChartObject properties on the same owned chart, before reporting success. The existing ordered report/chart output remains authoritative. Chart-source UDFs never write workbooks.

| Route family | Interval/reference/decision contract |
|---|---|
| Dunnett | Treatment minus captured control; two-sided single-step simultaneous CI; null 0; stored decision/boundary status in text and glyphs. |
| Hsu MCB | Selected best direction; mean minus best of others; simultaneous constrained bounds; weak zero is not equivalence. |
| Friedman | Stored sum/mean ranks and CD; ruler is a critical difference in ranks; non-rejected cliques are not transitive equality. |
| Ratio / ordinal forests | Stored method-specific limits, log null 1 / linear null 0; no endpoint truncation or inferred replacement. |
| KS | Actual ECDF steps, reference CDF and D witnesses; fixed/fitted/ties qualification; simulation Wilson uncertainty is not a CDF band. |
| Cochran / Grubbs | Original stored maximum/candidate/flag identities and alpha; descriptive overall variance distinct from critical raw variance. |
| Histogram / box / violin / paired | Actual admitted observations and edges/quartiles/KDE summaries; connections and spread are descriptive. |
| Q-Q / ROC / CDF | Selected score/reference, zero residual / chance diagonal / empirical/fitted reference roles; no invented CI. |
| Agreement / PSM | Bias and LoA distinct from CIs; LoA remain ±1.96 SD; Love threshold is an imbalance guideline. |
| KM / Cox / SPC | Pointwise log-log Greenwood limits and censor roles / baseline+adjusted curves without plotted CI / center, control, specification and rule roles. |
| Multivariate / specialty | Prepared coordinates, contribution identities, fitted/identity references, targets, ranges, paired endpoints and flow roles are descriptive. |

## Rendering and failure rules

Never derive a p-value, decision or CI from chart values or formatted report text. Retain raw Double values, direction, row/group IDs, unavailable metadata and source order. The same prepared result supplies tables, chart commands and available neutral SVGs. No new neutral renderer is created merely to fill the route matrix.

Keep chart-first paths consent → create owned objects → write report/box → move those same objects. Keep valid report-first paths intact. Annotation/style/alternative-text failure is a chart failure, with only current-run objects eligible for cleanup and secondary cleanup failures retained. Optional chart faults must preserve computed statistics and existing report/source tables. For the optional-chart routes covered by `StatisticalOutputSession`/`OptionalChartOutput`, New Worksheet uses the captured data owner, New Workbook binds the returned owner, explicit ranges validate once, and disabled output fields are not read for stamps or acquisition. CA uses the separate `CreateRefEditResultWriter` helper and available-view renderer, covered by its three-mode destination tests. These guarantees are not inferred for unrelated legacy or standalone routes without their own evidence.

Use names, statuses and distinguishable glyph/line roles in addition to color. Descriptions retain duplicate display labels with source ordinals; callers own practical finite group/label limits. Measured default-white contrast and retained palette exceptions are disclosed in the packet. Native font/theme/layout and screen-reader behavior are owner checks, not consequences of passing managed callbacks.

## Owning seams and verification

Use `ChartSemanticDescription` for plain derived quantity/reference/warning text and `ChartAccessibility.Apply` at the native effect boundary. Metadata failures propagate through the current chart's ownership boundary. Keep descriptions as functions on frozen models; adding a serialized property requires the later contract audit. `ComparisonChartPolicy` reads original comparison status and effective alpha; it does not infer a decision from rounded limits. `MultivariateChartPresentation.CorrespondencePlotDiagnostic` reads existing dimensions, availability and stored finite values; actual CA/MCA writers append unavailable-view warnings before bounds/write and retain other charts.

| Current consumer | Owning result and projection | Managed checks |
|---|---|---|
| Standard MCP | Core prepared comparisons ? `ComparisonChartPolicy` ? `MultipleComparisonPlotExcel.RenderMcp` | `ChartSemanticCommandTests`, `LegacyComparisonIdentityRouteTests` |
| Generic interval/outlier plots | Existing `StatisticalPlotSpec` ? `StatisticalPlotExcel` | `ChartAccessibilityCommandTests`, `GrubbsCandidateSemanticTests` |
| Distribution charts | Existing histogram/box/violin/Q-Q/KS/Cochran data ? actual renderer | `ChartDistributionAccessibilityTests`, `ChartDistributionSemanticTests` |
| Agreement and Love plot | Existing agreement/PSM preparation ? named native roles and bounded labels | `ChartSemanticCommandTests` |
| CA/MCA/PCA/FA/XYZ | Core geometry ? existing Common presentation ? captured returned native owner | `MultivariateCapturedCommandTests`, `CorrespondenceCaptionCommandTests`, `CorrespondenceChartAvailabilityTests` |
| Native series/shapes | Existing specialty geometry ? actual series/shape drawing commands | `LegacyChartAccessibilityTests`, `SpecialtySeriesIdentityCommandTests` |
| Output destinations | Accepted optional output capture and real session lifecycle callbacks | `ChartDestinationSemanticTests` and existing input/output/lifecycle suites |

Run the repository Debug verifier with `-NoRestore -Legacy -VisualStudio 2026` and the approved private/signing/packaging/date exclusions. A nonzero runner containing retained failures is not a passing command. Distinguish exact canonical test identities and overlapping postcommit subsets from totals. Neutral SVG checks apply only where a production SVG renderer exists; detached arrays/specs are not rendered pictures.

## Host and later-batch boundaries

Embedded Shape and ChartObject.ShapeRange support alternative text in the installed Excel interop. Chart sheets expose no Chart.AlternativeText; preserve meaningful names/titles/labels and record the property limitation. Exported images lose interactive alternative text. No native Excel/COM/UIA/RefEdit session, actual browser/WASM/Office host, Release, packaging or deployment is executed by Codex.

Serialization expansion remains 73; broader Help/Ribbon/screenshots reconciliation remains 72; numerical MCP optimization remains 76. Batch 48 stays STOPPED_BY_OWNER_INCOMPLETE with every original gate unchanged. This batch does not close inherited scientific failures or certify Mac/Online availability.


The owner confirmed the original numerical-only CA B2:E6/New Worksheet failure resolved on 2 December 2026 after the narrow mapping correction. This is owner-reported native evidence for that scenario, not Codex execution or completion of the remaining native/accessibility checklist. The historical dormant input candidate and diagnostic remain unchanged compatibility APIs; shipping numerical-only CA now uses the active preparation. See [documentation reconciliation](documentation-reconciliation.md).
