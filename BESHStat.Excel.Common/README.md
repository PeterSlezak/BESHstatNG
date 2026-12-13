# BESHStat.Excel.Common — shared spreadsheet application services

`BESHStat.Excel.Common` is the **.NET Standard 2.0** application layer between [`BESHStat.Core`](../BESHStat.Core/README.md) and spreadsheet hosts. It is shared by the existing .NET Framework 4.8 Excel-DNA add-in and the .NET 10 Office.js/WebAssembly development application. It is a library, not an installable add-in.

## .NET namespace

The project uses `RootNamespace=BESHStatNG.Excel.Common`. The former `ExcelCommon` source wrapper is removed, so `AnalysisIds` is `BESHStatNG.Excel.Common.AnalysisIds` and chart preparation is under `BESHStatNG.Excel.Common.ChartPreparation`. The project/assembly name remains `BESHStat.Excel.Common`. See the [namespace migration note](../docs/architecture/portable-namespace-ownership.md) for the intentional CLR source/binary change, stable wire constraints and managed verification and owner review status.

Active managed names describe their function; roadmap-based names have descriptive replacements. .NET consumers must update references and recompile. See the [implementation naming guide](../docs/architecture/descriptive-implementation-names.md). Stable Excel and wire identities remain unchanged.

## What is implemented

- **Source contracts:** workbook, worksheet, range and selection identity; normalized cell types; explicit error, missing-value and date policies; bounded acquisition limits and host capability/preflight metadata.
- **Typed inputs and validation:** scalar/vector/paired/grouped data, rectangular and categorical frames, contingency tables, survival/subject/repeated-measures data, formulas and model inputs, matrix/classification/PSM/SPC/chart-source inputs. Parsing emits structured diagnostics rather than host exceptions.
- **Analysis orchestration:** stable analysis identifiers, a typed descriptor/handler registry, strongly typed options, validated requests and safe result artifacts. The current registry exposes **five IDs / ten typed handlers**: One-Way ANOVA, Kruskal–Wallis, Descriptive Statistics, independent two-sample t-test and Mann–Whitney. Each has a range-data and grouped-data handler; admissible arrangements and roles depend on the method. Catalog/help metadata alone cannot dispatch other analyses.
- **Result and output semantics:** ordered tables and other artifacts; cell/style/p-value presentation; output-document conversion, layout and target planning; composite outputs; safe-write inspection/consent/outcome contracts. Actual workbook mutations are implemented by host adapters, including Office.js readback verification and explicit overwrite consent; Common does not itself mutate worksheets.
- **Portable chart/report preparation:** reusable series ordering, axes, reference/threshold lines, labels, legend/annotation instructions and chart sizing/formatting policies. Accepted Windows integrations consume shared preparation for multiple comparisons, agreement, PSM Love plots, Kaplan–Meier/Cox and SPC, Bullet/Sankey/CDF/Dumbbell/Ladder and other specialty graphics. Core computes numerical plot geometry; Common does not create native Excel charts.
- **Application infrastructure:** versioned settings, diagnostics/run correlation, safe faults/warnings, help/version/availability metadata, progress/cancellation coordination, and document/operation lifecycle protection. The Office task pane uses these contracts for persisted preferences, guarded source retirement and numeric p-value presentation.

See [`src/Input`](src/Input), [`src/Analysis`](src/Analysis), [`src/Output`](src/Output), [`src/Host`](src/Host) and [`src/Infrastructure`](src/Infrastructure) for the actual source. Detailed design decisions and historical validation reports are maintained in [`../docs/architecture/`](../docs/architecture/README.md).

## Boundary rules

Core computes statistical results. Common interprets typed spreadsheet data, coordinates analyses and describes output. The Windows host performs COM/Excel-DNA read/write and WinForms presentation; OfficeAddin performs Office.js read/write and Blazor presentation. No COM types, Office.js handles, WinForms controls or platform-specific runtime dependencies should enter Common. Shared host-neutral operation and data semantics should also allow a future non-Excel adapter without promising an implemented LibreOffice integration.

## Current shared workflows and foundations

The owner closed Phase 04A (86/88 verified) and accepted Phase 05 through 05.08. The source now includes the following distinct boundaries:

| Scope | Implementation |
|---|---|
| 05.01–05.04 | Shared ANOVA/KW supplements, descriptive summaries, independent t and Mann–Whitney. One prepared result supplies tables, metrics and applicable neutral plot data. |
| 05.05 | `BlockedSubjectPreparation`: aligned subject/visit/treatment roles, complete-wide versus supported incomplete layouts, original coordinates and rejection diagnostics. |
| 05.06 | `CategoricalPreparation`: immutable count cells or aligned pairs, typed levels/axes, separate count/rate denominators and existing contingency/proportions report owners. |
| Office usability | `UnexpectedNumericObservationAdmission` and role-specific parser overloads support Ignore/Warn/Error. Numeric observations may be skipped together where the method requires alignment; subject/rater/group/parameter roles retain their own policies. |
| 05.07 | `AgreementInputAxis`, `AgreementExecution` and `AgreementPreparedReport`: six agreement families, source-role/membership checks, one owning fit and detached reports/neutral plots. |
| 05.08 | `SampleSizeScalarSchema`, `SampleSizeScalarRequest`, `SampleSizeScalarDraft` and `SampleSizeScalarExecution`: thirteen validated range-free variants, explicit optional presence, effective alpha and detached results through existing planning owners. |

These foundations do not register new Office analysis commands. Office's blocked, categorical, agreement and scalar planning seams are read-only engineering preparation, not new public fit/Run/Write workflows. Native Windows consumes the corresponding shared contracts through host adapters.

### Report, transport and numerical compatibility

The opt-in [typed output transport](../docs/architecture/typed-output-contracts.md) restores existing tables, metrics, intervals and supported portable plot objects. The latest accepted review preserves 19 typed version-one schemas, 527 fields, 43 historical raw payloads and 17 historical chart probes; those protected inventories do not mean every in-memory artifact has a renderer or a public analysis route. Keep raw schema compatibility, typed values, signed-zero/optional-field semantics and output-consent contracts intact. The scalar foundation reuses passive table transport without adding a sample-size command or range contract. See the [coverage matrix](../docs/architecture/manifests/typed-output-contracts.json).

Preserve existing native/UDF admission and compatibility behavior. The stricter sample-size request rejects invalid scalar options regardless of the worksheet observation preference. Agreement fit tables, intervals and plot metadata must come from the same authoritative execution. The Lin CCC sample-moment convention, ICC `FromComplete` compatibility provenance and categorical `FromCountSelection` provenance retain their separately documented qualifications; see the [roadmap](../planning/BESHStatNG_CrossPlatform_MasterPlan.md).

## Build and test

From the repository root with restored packages:

```powershell
dotnet build BESHStat.Excel.Common/BESHStat.Excel.Common.vbproj -c Debug --no-restore
dotnet test BESHStat.Excel.Common.Tests/BESHStat.Excel.Common.Tests.vbproj -c Debug --no-restore --settings BESHStat.Excel.Common.Tests/test.common.serial.runsettings
```

The library targets `netstandard2.0`; its tests target `net10.0` and selected source files also compile into the Windows Legacy test assembly. 

## Development direction

Next authorized work is 05.09 — Normality tests and distribution checks, after verified integration of 05.08. Reuse shared result owners, existing normality calibrations and source-aware admission. Later method activations require their own verified handler, editor, output lifecycle and host checks. Office chart rendering/export remains planned, not inferred from neutral geometry. Genuine Excel-DNA, live Office/Edge and browser WASM were NOT_RUN for the latest reviewed generation; Mac remains UNOBSERVED.
