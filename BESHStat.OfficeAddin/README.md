# BESHStat.OfficeAddin — Office.js / Blazor WebAssembly Excel host

`BESHStat.OfficeAddin` is the production-oriented **.NET 10** Office.js/Blazor WebAssembly development implementation for an Excel task pane. Statistical computation belongs to [`BESHStat.Core`](../BESHStat.Core/README.md); typed spreadsheet inputs, request/report contracts, preferences and lifecycle policies belong to [`BESHStat.Excel.Common`](../BESHStat.Excel.Common/README.md). JavaScript adapts these services to Office.js; it is not a second statistical engine.

**Development availability (16 December 2026).** The catalog includes distinct Deming regression and Bland–Altman workflows. They prepare the report and scatter geometry from a checked worksheet capture and use the explicit-inspection writer. The candidate holds results affected by inherited scientific findings. These two workflows remain pending owner acceptance. Genuine Office or Excel Online in Edge and browser WASM are NOT_RUN. Mac is UNOBSERVED.

The supported and distributed product remains the [Windows Excel-DNA add-in](../BESHstatNG/README.md). The latest owner-accepted 05.08 generation did not run genuine native Excel-DNA, live Office/Edge or browser WASM (`NOT_RUN`); Mac is `UNOBSERVED`. Earlier host observations do not certify this generation or a release. Portable chart preparation in Core/Common is not an Office chart renderer.

Kendall rank correlation and Theil–Sen simple regression use two worksheet columns paired by physical row. Theil–Sen takes predictor X first and response Y second. Validate the selected rows, run the analysis and inspect the output destination before consenting to write.

## Current capabilities

- **Office host and lifecycle:** readiness, retry and failure handling, standalone-browser fallback, scoped services, documented host requirements and no automatic workbook mutation on page load.
- **Method catalog and Ribbon:** group/method navigation using the authoritative generated catalog; Office commands open the existing task pane. Only supported runnable methods are enabled. Other documented methods and the Ribbon Chart Export command are unavailable, not silently emulated.
- **Runnable analyses:** 42 accepted analysis IDs and 84 typed handlers after Gaussian/identity integration. The NB2 candidate adds one ID and two typed handlers. Supported regression diagnostics can render and write worksheet images through inspected output. The general Chart Export command is unavailable.
- **Input experience:** RefEdit-like worksheet-qualified range capture and manual entry; groups in columns, groups in rows and long format with two independently selected, possibly nonadjacent columns. Bounded whole-column acquisition, actual worksheet-row alignment, missing-value semantics, overhang warnings and source revalidation are enforced.
- **Read-only specification builders:** formula/design, categorical and reference-level, subject/visit and mixed-model role previews. Variables are discovered from the active or chosen worksheet, named like Excel-DNA (`Header | VarA` or `VarA`), with blank physical columns omitted but original Excel letters retained. These previews **do not fit or write unsupported public models**. Additional engineering preparation boundaries are described below.
- **Results and guarded output:** Common result artifacts and numeric/p-value presentation; current or another existing worksheet, or a new worksheet. `Write results` performs fresh inspection, requests explicit consent for occupied cells, supports safe numeric suffixes for new worksheet names, and verifies submitted values and styles. **New Workbook output is unavailable**. Native writes cannot be rolled back as an atomic transaction.
- **Global Options:** alpha, seed, trace, p-value display, language and [Non-numeric input cells](../BESHStatNG_Help_MkDocs/docs/global-settings.md#non-numeric-input-cells-in-office). Ignore (default) skips unexpected non-numeric observations, Warn admits the same data and reports one count with expandable details, and Error refuses the input. Numeric date serials remain numeric; literal date-like text follows the observation policy. Group/subject/rater identifiers, invalid model parameters and scalar planning options retain their own admission rules. Browser-local Save persists all options together; session-only changes are available when storage is unavailable. Force English starts enabled. An older reader may refuse an explicitly saved extended preference record; its raw bytes are preserved rather than silently downgraded.
- **Help and diagnostics:** version-aware documentation links; persistent About/Help header links (About includes Apache License 2.0); a sanitized, bounded in-memory Diagnostics/Log pane; truthful progress, faults and partial-write warnings.

## Registered analyses and editor defaults

`AnalysisIds.vb`, `AnalysisHandlerRegistry.vb`, `AnalysisEditorRegistry.cs` and the navigation/command registry jointly determine the runnable scope. Generated catalog and Ribbon entries alone do not enable a calculation.

| Method (stable Common ID) | Initial and Reset choices |
|---|---|
| One-Way ANOVA (`anova.oneway`) | Welch, Fisher LSD, Bonferroni, Tukey–Kramer, Games–Howell, all four variance tests, descriptives and box data on; Dunnett, Hsu MCB and Cochran C off. |
| Kruskal–Wallis (`nonparametric.kruskal-wallis`) | Dunn and grouped supplementary outputs on. |
| Descriptive Statistics (`descriptive.statistics`) | All statistics and box data on. |
| Independent two-sample t-test (`parametric.unpaired-t-test`) | Superiority/ordinary two-sided, Welch, descriptive and box outputs on; no default NI/equivalence margin. |
| Spearman rank correlation (`nonparametric.spearman-rank-correlation`) | Two measurements paired by physical row, inherited alpha with explicit override, original-variable descriptives on, and consented table writes. |
| Wilcoxon signed-rank (`nonparametric.wilcoxon-signed-rank`, candidate) | Ordered complete pairs, inherited alpha with explicit override, Sign Test and descriptives on, and consented table writes. |
| Mann–Whitney (`nonparametric.mann-whitney`) | Shift estimate, descriptive and box outputs on, with the automatic Freedman–Diaconis comparative histogram payload. |
| Negative Binomial Regression (NB2, log link) (`regression.negative-binomial-2`, candidate) | Estimated NB2 dispersion, intercept on, 50 iterations, tolerance 1e-6, automatic coefficient starts and inherited significance level. Residuals, covariance, iteration details, fitted rows and plots off. [NB2 Office Help](../BESHStatNG_Help_MkDocs/docs/methods/negative-binomial-2-office.md) |

Effective alpha follows the global preference unless explicitly overridden. Eligibility checks may suppress an ineligible optional result without silently substituting another statistical method. Use method Help for exact options and inference.

The independent t-test supports Welch/pooled and the existing ordinary, noninferiority and TOST equivalence options. Separate control/reference and experimental/test columns may have unequal row counts or different worksheets in the current workbook; directional comparisons require explicit roles and reject ambiguous grouped/by-ID direction. Blanks are excluded independently. Ordinary uses input1−input2; NI/TOST uses input2−input1. See [independent t-test Help](../BESHStatNG_Help_MkDocs/docs/methods/unpaired-two-sample-t-tests.md).

Mann–Whitney preserves independent unequal samples and eligible singleton inputs. Long input uses physical row alignment. See [Mann–Whitney Help](../BESHStatNG_Help_MkDocs/docs/methods/mann-whitney-test.md).

Descriptive box-only preparation runs without Shapiro–Wilk and can produce zero statistical tables and a single neutral box artifact. Such a result has no table-write action. The accepted signed-zero constant fixture retains existing geometry availability and finite zero-range axes; it does not invent spread or establish Excel bit-level readback. The nonconstant zero-mean CV qualification remains deferred. No Office chart renderer is implied by these outputs.

## Workspace

The sticky workspace header includes **About BESHStatNG** and **Help home**. Four tabs are available:

| Tab | Purpose |
|---|---|
| **Analysis** | Select a supported method, edit options, capture inputs, run, inspect results and write with explicit safeguards; open the *specification builder preview* separately from runnable analyses. |
| **Options** | Edit, save, discard or restore global preferences and language policy; session-only Save is identified when browser persistence fails. |
| **Export Chart** | **Informational placeholder** and chart-export Help link. Export is not implemented in this host; its Ribbon action is disabled. |
| **Diagnostics / Log** | Review and copy sanitized session diagnostics; opt-in development probes remain separate from normal user workflows. |

The Office command registry derives method-editor capability from the registered navigation and editors. Utilities include About, Settings, Help and Show Log. Runtime host capability checks also gate Ribbon dispatch. Genuine Excel manifest loading and Ribbon rendering are separate host checks.

For NB2, bind the response counts, predictors, optional log-scale offset and optional prior weights, then validate the selected rows. Run once and review the fit status, dispersion and warnings. Inspect the worksheet target for the entire table and image footprint, then consent to write. A target change requires a fresh inspection. Training or prediction source changes invalidate the old result.

## Running an analysis in a disposable workbook

1. Sideload the **development manifest**, start the Office host and open the task pane in Excel. Select **Analysis**, then an available method and options.
2. Choose the grouped-data arrangement, enter or capture the source range(s), and click **Run analysis**. Input is acquired and validated afresh; separate Validate is optional. For long-format input, the group and value ranges use matching physical worksheet rows, with explicit warnings for excluded unmatched overhang.
3. Review the read-only results. Set the existing-sheet start cell or a new worksheet name and anchor, then click **Write results**. Inspection is automatic; if occupied cells would change, the add-in asks for fresh **No / Yes** consent. Declining writes nothing.
4. Verify the returned **Completed** status and resulting tables. A verified write can be followed by another independent analysis or a rerun after changing options. Changes retire old results and consent, not the editable source references.

When a write outcome is uncertain or partially written, **inspect the workbook manually and do not automatically retry that write**. The writer deliberately retains a protective uncertainty state. Sheet names, source references, destinations and preferences are revalidated as required; never interpret an occupied or populated sheet by itself as proof of successful readback.

New worksheet names use the lowest unused positive suffix if the requested base is occupied (`ANOVAresults`, `ANOVAresults1`, `ANOVAresults2`), preserving the user's original base field. This is not permission to overwrite an existing worksheet. Output formatting follows the shared numeric p-value/significance presentation; actual Excel number and style readback remains an acceptance requirement.

## Read-only engineering preparation

The following services reuse checked input captures or immutable scalar intent. They do not add a public method card, registered handler, output permission or write plan.

| Foundation | Current boundary |
|---|---|
| Blocked/subject (05.05) | `SpecificationBuilderState.PrepareBlockedInput` and `BlockedSubjectCompilation`: explicit worksheet catalog roles, preserved nonadjacent physical columns, source-token/draft checks and stale/invalid-role refusal. See [blocked preparation](../docs/architecture/blocked-subject-preparation.md). |
| Categorical (05.06) | Existing specification preparation distinguishes count-cell, paired-rating and proportions roles; original source/axis identity and role-specific admission are retained. |
| Agreement (05.07) | Checked capture and explicit catalog roles prepare numeric pairs, ICC measurement slots or categorical raters; source token, draft generation and effective preferences are verified. Numeric observation roles use Ignore/Warn/Error; rater, subject, group and auxiliary roles retain their own admission rules. Managed shared execution/report and neutral plot contracts cover all six existing families, not a public Office fit/write flow. |
| Sample size (05.08) | Scoped `SampleSizePlanningState` validates scalar drafts for all 13 existing variants, uses effective preference alpha and prepares detached typed results and native-style text without worksheet or source-token acquisition. |

Scalar preparation is range-free: it uses no dummy data selection and grants no workbook write permission. Edits, preference changes, cancellation, readiness retry, existing host invalidation/document-change seams and disposal retire prior presentation. It does not create a new workbook observer or independently monitor every workbook switch. Public sample-size editors and worksheet output remain for 05.21/05.22/05.27/05.28. See the [scalar framework notes](../BESHStatNG_Help_MkDocs/docs/implementation-notes.md#range-free-sample-size-planning).

## Source and ownership

| Concern | Primary locations |
|---|---|
| Workspace shell, tabs, header and About | `App.razor`, `wwwroot/` |
| Analysis navigation, options and controls | `Components/AnalysisShell.razor`, `Components/AnalysisPilot.razor`, `Components/OptionEditors/`, `Components/RangePicker.razor`, `Components/OutputPicker.razor` |
| Read-only model builders | `Components/ModelBuilder/`, `Components/RoleEditors/` |
| Global options, Help and diagnostic UI | `Components/GlobalOptions.razor`, `Components/DiagnosticLog.razor`, `Components/HelpAction.razor` |
| Typed host/operation services | `Services/`, `Infrastructure/`; `AnalysisEditorRegistry.cs`, `AnalysisPilotState.cs`, `SpecificationBuilderState.cs`, `SampleSizePlanningState.cs` |
| Office.js transport, range, writer and commands | `wwwroot/js/officeHost.mjs`, `workbookAdapter.mjs`, `productionWriter.mjs`, `ribbonCommands.mjs` |
| Office development manifest and tests | `manifest-dev.xml`, [`tests/`](tests/README.md) |

Maintain host-neutral contracts in Common, numerical methods in Core, and browser-specific Excel requests here. Keep the authoritatively documented method catalog separate from the actually runnable handler/command set. Historical implementation evidence is in [`../docs/architecture/`](../docs/architecture/README.md); this README describes the **current** product behavior, not individual corrective amendments.

## Build and local development

Use Visual Studio 2026 with the **.NET 10 SDK** and WebAssembly workload, Node.js 20+, a trusted local HTTPS certificate, and a supported Excel test environment. Restore required packages/workloads separately before running no-restore commands. From the repository root:

```powershell
dotnet build BESHStat.OfficeAddin/BESHStat.OfficeAddin.csproj -c Debug --no-restore
dotnet run --project BESHStat.OfficeAddin/BESHStat.OfficeAddin.csproj --launch-profile https
```

The Office host normally serves **https://localhost:7141/**. Sideload `manifest-dev.xml` in a **disposable** Excel workbook, following tenant policy; re-sideload after manifest command changes. The independent [`BESHStat.WasmSmoke`](../BESHStat.WasmSmoke/README.md) harness has its **own manifest and port 7131** and must not be substituted for this host. No production deployment is implied by local HTTPS, sideloading or a successful standalone browser run.

## Verification and live-host evidence

```powershell
# Run from repository root
dotnet test BESHStat.OfficeAddin/tests/OfficeAddin.Tests.csproj -c Debug --no-restore
# Optional full foundation wrapper (normal build/restore behavior; use only with approved prerequisites)
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/verify-office-foundation.ps1 -Configuration Debug

# JavaScript adapter and writer tests
cd BESHStat.OfficeAddin
npm test
```

The latest accepted 05.08 isolated Debug generation contains **708 Office managed PASS / 0 FAIL**, including 13 new scalar-state tests. This is predecessor evidence, not a fresh run of the supplied snapshot. C# service/Razor-component tests are in `tests/OfficeAddin.Tests.csproj`. The `tests/browser/` scripts provide opt-in Edge simulations for readiness, workbook acquisition, inputs, builders, settings, Ribbon commands and guarded output. The repository also includes a **genuine authenticated Excel Online** regression runner, `tests/browser/live-edge-workflow.mjs`, which requires an explicitly prepared and authorized Edge workbook session. Follow [`tests/README.md`](tests/README.md) before using browser automation; do not confuse simulated Office objects with live Office.js operations.

For any host acceptance, check both empty and occupied outputs, option-change reruns, stale references, new-sheet naming, workbook controls, numeric p-value formatting, the About/Help links, all four tabs, Force English and Ribbon activation. Record Excel Online, Windows desktop and Mac evidence **separately**, and redact workbook content and credentials from diagnostic artifacts.

## Development direction and limits

Phase 05 implementation, 06.01 and 06.02 are integrated. The Office GLM workflow uses Poisson/log with separate log-offset and prior-weight roles. The 06.03 shared GLM family contract is integrated. The dedicated 06.04 GEE editor offers cluster and visit roles, five working correlations and three covariance estimators. [GEE Help](../BESHStatNG_Help_MkDocs/docs/methods/generalized-estimating-equations-gee.md#worked-weighted-ar1-example) It reuses the native IRLS fit and the typed, explicitly inspected writer. Live Excel-DNA, genuine Office or Excel Online in Edge, and browser WASM are NOT_RUN for this candidate. Mac is UNOBSERVED. [Poisson/log Help](../BESHStatNG_Help_MkDocs/docs/methods/generalized-linear-models-glm.md#office-poissonlog-worksheet-workflow)

Continue using the existing Core/Common owners, typed handlers, editor/lifecycle guards, explicit result availability and supported destinations. Public chart rendering/export (Phase 10), additional statistical workflows, possible Office Custom Functions, deployment/hosting and platform qualification remain separate work. New Workbook output and native Office chart export are unavailable. Do not equate transport/geometry compatibility or a built browser asset with real Excel rendering or release certification.

See the [current cross-platform roadmap](../planning/README.md), [architecture/acceptance evidence](../docs/architecture/README.md) and [repository verification guide](../scripts/README.md).
