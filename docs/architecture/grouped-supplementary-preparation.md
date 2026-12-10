# Shared grouped supplementary preparation

The standalone [Descriptive Statistics workflow](descriptive-summary-preparation.md) now reuses the same `AssumptionReportPolicy`/Core summary owner with explicit immutable statistic selection. The ANOVA/Kruskal–Wallis supplementary layout and defaults described here remain unchanged.

Batch 05.01 keeps the two existing analysis identities, `anova.oneway` and
`nonparametric.kruskal-wallis`, and their four typed registrations: each accepts
`SpreadsheetRangeData` or `GroupedNumericData`. Core/Common remain netstandard2.0.
The original options schemas and public constructors remain compatible; omitted
new options are off. No new worksheet export, analysis identity or renderer is
introduced. This document describes the implementation, not native certification
or owner acceptance of the batch.

## Option and host parity matrix

W denotes the effective Windows `UibyID` constructor/Designer defaults; O denotes
existing production Office drafts and default typed requests. The Windows
Designer initially assigns Dunnett checked, but `InitializeDunnettPreparation`
overrides it to **off** before a request can be captured. The following defaults
are the effective runtime defaults.

| Option | W / O default | Eligibility and owning API | Prepared output and actual consumer route | Remaining limitation |
|---|---|---|---|---|
| Classical ANOVA | on / on | admitted independent groups; `Core.parametric.OneWayANOVA.compute` | omnibus table; shared handler, both writers | Original df/constant/nonfinite result semantics retained |
| Welch | on / off | existing per-group variance/df semantics; `OneWayANOVA.WelshANOVA` | Welch omnibus fields in existing table; `AnovaOptions` | Undefined quantities remain explicit |
| Fisher LSD / Bonferroni / Tukey--Kramer / Games--Howell | all on / all off | existing Core `FisherLSD`, `TukeyKramer`, `GamesHowell`; alpha/family budgets unchanged | pairwise tables, stored comparison data and portable geometry; ANOVA editor; Windows standard MCP charts | GH numerical unavailability is isolated; native chart height guard is independent |
| Dunn--Bonferroni (KW only) | always requested / on, selectable | `Core.nonparametric.KruskallWalis.MCP`; pooled midranks and tie correction | all ordered `i<j` pairs; signed mean-rank difference, nonnegative Z, adjusted p; `KruskalWallisOptions` | No raw-p column, CI or native Dunn forest chart; alpha does not change adjusted p |
| Fligner--Killeen / median-centered Levene / squared ranks / Bartlett | all on / all off | selected `HomogeneityMethods`; `AssumptionReportPolicy` and existing Core assumptions functions | one selected homogeneity table; both editors use `GroupedSupplementaryOptions` | Existing method assumptions/undefined states retained; no alternative missing-value policy |
| Descriptive summaries | on / off | `AssumptionReportPolicy` and Core `DescriptiveStat` | per-group descriptive table; both editors | Undefined standardized moments retained; no new estimator |
| Box summary and plot data | on / off | `BoxPlotDataCore.Compute`, existing CDF/SAS Method 5 quartiles | summary table plus `BoxPlotSeriesData`: raw/sorted values, group positions, quartiles, means, segments, whiskers, outliers, observation geometry; both editors | Complete data remain in memory; portable payloads have explicit size limits and Office does not render a chart; spread intervals are not mean CIs |
| Dunnett | off / off | explicit `DunnettControlSelection`, `DunnettPrepared`; finite pooled variance/df, existing 2--21-group and count-ratio/alpha limits | established summary/pair tables, simultaneous signed treatment-minus-control bounds and status; `AnovaOptions` control selector; Windows standard MCP chart | A stale/missing control rejects the request; original unresolved/domain statuses retained; no omnibus-rejection prerequisite |
| Hsu MCB | off / off; highest mean if enabled | `HsuMcbPrepared`, `HsuMcbBoundSpec`; existing 2--20-group, pooled variance/df/count-ratio/alpha limits | constrained all-group bounds, candidates and endpoint drivers; highest/lowest selector; Windows standard bound chart | Original boundary/candidate semantics remain; no observed-winner substitution or omnibus gate |
| Cochran C | off / off | `CochranCPrepared`; equal admitted n>=2, independent normal groups/common-variance null | separate summary/group tables, conservative p-bound footnote and variance scene; actual captured group-size hint; Windows variance point chart | Unequal n/all-zero/unresolved states remain unavailable without discarding other valid outputs |

Windows captures `AppGlobals.DefaultAlpha` once. Office drafts inherit the
effective preference `DefaultAlpha` until explicitly overridden. Typed default
and invalid-alpha fallback remain 0.05, with the established defaulting warning.
Each shared service normalizes/captures options before computation. All ordinary
supplements and optional ANOVA families remain independent selections. English
and Slovak Office resources retain Force English as the default.

## Owning preparation and provenance

`OneWayAnovaApplicationService` and `KruskalWallisApplicationService` capture an
immutable `AssumptionReportInput` from admitted grouped values, names and sources.
The omnibus engines, selected supplementary producers and box geometry consume
that snapshot. `GroupedAnalysisSupplementaryResult` owns the ordinary
homogeneity/descriptive/box tables and the existing Dunnett/Hsu/Cochran prepared
contracts. It does not duplicate their numerical algorithms.

`AnovaWorkflowPolicy.BuildSupplements` retains the established ordinary report
ordering and legacy sorted scratch for compatibility. The admitted original
input and source mapping remain separate. ANOVA order is primary/Welch and
selected legacy MCP tables, Dunnett, Hsu, Cochran, homogeneity, descriptives, box.
KW order is omnibus, selected Dunn, descriptives, homogeneity, box. Omitted
sections add no replacement tables. Existing footnotes, p-value roles, CI
direction, null/nonfinite values and decision statuses remain on the prepared
tables. No global p-value or scientific convention changes.

Physical worksheet rows are provenance, never compact vector indexes. Unequal
lengths, interior blanks, first-appearance long-format category order and Unicode
labels survive admission. Host-specific A1, date, error and coercion rules stay
in the existing adapters/policies. The direct header-required
`SpreadsheetRangeData` overload and configurable production Office grouped
admission retain their existing distinct entry contracts; supplements do not
read ranges again or change either contract.

The Windows route is Ribbon -> `UibyID` -> existing grouped acquisition ->
`WindowsAnovaWorkflowAdapter` -> `AnovaWorkflowPolicy.RunGrouped` -> registered
shared handler. `CaptureGroupedAnalysisOptions` captures controls once.
`PrepareSupplements(workflow)` consumes `workflow.Supplements`; it does not
recapture mutable host input. The existing prepared `graphics.BoxPlot`
constructor hydrates native series from stored Core aggregates, flags, segments
and whiskers. Its axis uses the shared prepared box series. The old public
`PrepareSupplements(data, options)` overload remains available and replays its
legacy scratch mutation for compiled callers. Repeated-measures and standalone
box workflows are outside this batch.

Scalar/UDF report routes keep their public signatures and established producers:
`ParametricUdfReports.BuildOneWayAnovaTable` and
`UdfInferencePreparation.BuildKruskalMcpTables`, with scalar KW routines using
the existing Core engine. They do not gain task-pane supplementary parameters.

## Production Office and output transport

`AnalysisEditorRegistry` binds the two existing schemas to `AnovaOptions` and
`KruskalWallisOptions`. Their drafts snapshot typed choices; the shared
`GroupedSupplementaryOptions` component contains independently labeled native
checkboxes. Dunnett choices are loaded through Validate input, then an explicit
identity-bound selection is required. Run rereads/revalidates admitted values
and source locations. Missing/stale selections return
`options.dunnett-control-stale`; Hsu direction is validated instead of silently
substituted. Cochran eligibility uses the captured actual counts.

The shipping route is `AnalysisPilotState.RunAsync` ->
`SharedAnalysisApplicationService.RunDocument` -> `OutputDocument.FromPreparedAnalysis`
-> `OutputPlanPresentation.Prepare` -> existing semantic/layout policy and
`OfficeOutputPlanAdapter` -> `IWorkbookAdapter.WriteAsync` / `WorkbookAdapter`
-> `WorkbookTransport` -> `wwwroot/js/productionWriter.mjs`. Range acquisition
uses the existing workbook/range capture transport. C#/Razor/JS contain no
supplementary statistical calculations. The same prepared document drives
preview/preflight and writing; JS does not reconstruct report layout.

Input, options, output destination or active-document changes invalidate stale
prepared writes under the existing execution/version/source-token ownership.
Overwrite consent is bound to the inspected plan and workbook session. A failed
or cancelled run cannot write a prior report. Partial mutation remains an
explicit terminal recovery state, not an asserted rollback. Worksheet values
are not added to diagnostic logs.

Only existing/current and new-worksheet table writes are supported. NewWorkbook
is refused and Chart Export remains disabled. `OutputPlotData` version 1 retains
complete typed neutral data in memory and projects lossless payloads within the
existing portable codec budgets. Box payloads contain their geometry; comparison payloads additionally
contain a complete `StatisticalPlotSpec`. An artifact reference alone is not a
geometry claim. Accessibility descriptions identify axes, categories, interval
meaning and relevant decision/status roles. The pane distinguishes **Plot data
available; chart not rendered** from numerical/geometry unavailability. No
native/SVG/Canvas renderer expansion is included.

Documents containing the new typed plot data use explicit portable document
**version 2**. The pre-existing version 1 remains exact for the old presentation
without these additive payloads; a version 1 envelope cannot silently carry the
new data member. The typed supplementary result retains computed MCP plot data
independently of descriptive/box selections. `OutputDocument.FromPreparedAnalysis`
projects every completed selected plot for production Office, including
MCP-only requests. `FromAnalysis` / `FromResult` retain the old v1 presentation
for MCP-only legacy requests and add new plot payloads when new supplementary
selections are present. Neither projection changes the five-table worksheet
envelope.

The passive readers in `BESHStat.WasmSmoke/wwwroot/js/portableOutputContracts.mjs`
and `portableStatisticalContracts.mjs` also decode document v2 and the box v1
payload. They reuse the existing MCP, scatter, Cochran and stored box-series
decoders, preserve raw IEEE/UTF-16 tokens beside decoded views, and validate
source coordinates, compact observation ordinals and permutation/outlier
correspondence. Each supplied box source must identify an existing stored group
and an observation within that group's admitted count, including when geometry
is unavailable. Empty or partial provenance remains valid; no source is invented
to complete a mapping. Both managed read/write and passive read boundaries apply
these membership rules and retain the established integer grammar.

For available comparison geometry, both readers also bind procedure identity,
pair order, interval endpoints, estimate markers, Y positions, labels and stored
roles to the numerical comparison payload. Values are compared by their stored
IEEE bits, including signed zero; the boundary neither recomputes inference nor
parses displayed statistics. A changed interval that still fits the axis is
rejected if it contradicts its stored comparison. Separately declared unavailable
geometry and meaningful native-only diagnostics retain their distinct meanings.
Unknown future metadata keeps its existing treatment. Nonrepresentable box axes or derived statistics remain stored
data with explicit geometry-unavailable status. These reader changes add no
smoke-harness UI, statistical calculation or renderer. Managed production
documents are supplied to this reader by the passive Office transport tests;
synthetic wire mutations separately verify rejection paths.

`OutputPlotData.TransportAvailable` describes its nested lossless payload,
separately from `Available`, which describes geometry. Box, comparison and
Cochran data are captured before optional serialization; recognized codec-budget
failures retain the full typed data and a transport diagnostic. The enclosing
document has additional provenance, metadata and UTF-16/base64 budgets, so a
nested payload that fits can still exceed the complete document budget.
`GroupedPlotTransportPolicy` removes only the affected optional plot payload,
retains its description and independent tables, and adds a visible
`plot.transport-unavailable` diagnostic. It does not truncate observations,
raise caps, rerun statistics or substitute a rendered chart. Tables alone remain
subject to the ordinary writer limits; malformed data and unrelated failures are
not treated as capacity failures.

The legacy grouped route can admit a finite group with 100,001 observations,
above the existing box codec's per-group limit. Optional box serialization must
therefore not turn an otherwise valid shared/native preparation into a failed
analysis. The bounded correction retains this full in-memory box result and
the native route, while Office explicitly reports the unavailable portable
payload. The existing 1,024-series geometry limit and all cell, metadata and byte
limits remain unchanged. Geometry, transport and native chart availability are
separate states; none establishes actual host rendering.

The separate Office **table wire v2** opts into a `portable-error` discriminator
only when error cells need transport. Its descriptor retains error kind, code,
original error/value, native code, safe detail and the captured display string.
The existing worksheet text-write primitive writes quoted `Undefined (NaN)`,
`Undefined (+Infinity)` or `Undefined (-Infinity)` diagnostic text. It does not
create native Excel error cells or formulas, recalculate statistics, or replace
undefined inference by a finite value. The original shared document remains
unchanged. Default wire v1 error refusal is preserved, and finite-only plans
retain the original v1 shape/bytes even through the explicit additive path.

Windows retains its existing standard native charts and guarded cleanup.
The owner-approved ANOVA/KW shared writer remains table-first: primary tables,
supplements, then chart actions, with its existing consent and cleanup ownership.
Existing MCP placement and the **6,000-point chart height** guard
remain; the guard drops no comparison or inference data and does not paginate
charts. A 20/32-group GH numerical result can remain available while its full
native chart exceeds that height. Windows-only display guards do not mark the
portable data numerically unavailable.

## Verification boundary

The ordinary reference input is A=(1,2,3), B=(2,3,4), C=(5,6,7), alpha=.05.
Classical F=13, df=(2,6), exact p=27/4096=0.006591796875; Welch F=78/7,
df=(2,4). With only Welch and the four legacy MCP choices at C6, the retained
five-table envelope is C6:K34 and GH is C29:H34 including its numerical footnote.
New optional outputs append without changing those values. KW midrank sums are
8,13,24, H=268/45 and corrected H=1072/177. The method pages explain the selected
supplements and pair order for this input.

Managed fake adapters and passive Node checks establish software behavior, not
observed Office hosting. Fresh live Excel, browser/WASM and actual Excel Online
execution remain NOT_RUN unless separately authorized/observed. Mac desktop
verification remains unobserved. Existing accepted scientific packets and all
historical residual limitations remain binding; this batch is review-pending
until the owner accepts it.

## Reviewed source lineage and evidence qualifications

The owner approved a prospective source-binding successor for the exact 33
authenticated Common net10 executions affected by the original 05.01 candidate.
Their C30 fixture bodies, original historical source pins, NOT_GOLDEN semantics,
identities and substantive assertions remain unchanged. The unchanged
`GroupedNumericRangeParser.vb` keeps its original namespace pin and receives no
successor disposition.

The test-only `GroupedAnalysisSourceLineage` validates an immutable version 1
[source identity register](../../BESHStat.Excel.Common.Tests/TestData/SourceProvenance/GroupedAnalysis/lineage.v1.json)
and exact source snapshots. Its manifest SHA256 is
`3d7e0569647529301495f6acf9871e96b89f23e9d877bcd236b29f5f85ce4552`.
The three authorized paths under `BESHStat.Excel.Common/src/Analysis` have these
fixed predecessor-to-original-candidate bindings:

| Source | Accepted predecessor SHA256 | Original candidate and corrected successor SHA256 |
|---|---|---|
| `SpreadsheetAnalysisContracts.vb` | `28a7ea65314c07204ae2501a3f327e1f6a572473df33987a0c3fba5cc0947c6c` | `1a325a04adf72d1909429e23806b9d7b9d4096e82128e6ede1a7b3f147437edf` |
| `OneWayAnovaApplicationService.vb` | `f8d5142eee3eb6a2f02ebff896bc198a03a4d7f816a49ee03754d9a5058e0f1f` | `b1be2b3648efedff2b99d1508277cd12c074120c5859405c74a263dc8ac9a40e` |
| `KruskalWallisApplicationService.vb` | `a464220f4a5d125f739d0ba063733e3075cce1fef739d1f603b7259b19e5079a` | `e1ddcde8d41039d55a15bb62e375c2ff8b22bd08ae8cd170b00e8069a5c94da7` |

Each register entry also retains its original historical fixture pin. Transition
1 binds the accepted predecessor to the supplementary candidate; transition 2
explicitly records that this bounded correction leaves these three production
files unchanged. ANOVA still requires the original exact namespace/Games--Howell
predecessor transformation and baseline pin. Acceptance requires the fixed
reviewed successor bytes, not a hash computed from arbitrary current source.
Canonical snapshots are UTF-8/noBOM/LF/finalLF; physical bytes are checked without
implicit EOL/BOM normalization. Negative cases cover unauthorized source bytes,
paths, pins, stages, fixture mutations and the original GH/namespace guards. The
fresh execution evidence, rather than a source-pin update alone, determines
whether all 33 original cases reach and pass their substantive checks.

The owner accepted the disclosed missing historical physical-before absence
observation for `BESHStat.OfficeAddin/tests/helpers/groupedSupplementaryTransport.mjs`.
Canonical base absence is authenticated; an unrecorded OS observation is not
reconstructed. Four owner-local Cox input files remain untouched and the strict
owner-root protected-input preflight remains nonpassing. Isolated verification
uses the original 437-file, 6,002,676-byte population under the accepted 87 plan
SHA256 `942b8a203a5b4200369023f2432d3cf8afa12d5f25d9b9031c937ec26328b270`.
These scoped dispositions do not assert historical scientific completion or
native certification. Phase 04A remains closed by owner; 05.01 remains pending
independent software-owner review.
