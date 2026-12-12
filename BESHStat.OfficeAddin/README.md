# BESHStat.OfficeAddin — Office.js / Blazor WebAssembly Excel host

The production subject/visit builder exposes `SpecificationBuilderState.PrepareBlockedInput` as a guarded read-only managed boundary. `BlockedSubjectCompilation` reuses its captured `WorksheetColumnCatalog`, explicit role map and Common blocked preparation. It preserves nonadjacent physical columns and refuses stale/cancelled/invalid roles. No blocked statistical method, Run/Write action, output artifact or sixth analysis ID is added. Five registered methods/ten handlers and guarded table destinations remain unchanged. See [blocked architecture](../docs/architecture/blocked-subject-preparation.md). Real Office/browser NOT_RUN.

Mann–Whitney is now the fifth registered shared method (ten typed signatures), under software-owner review. Its production editor exposes the existing shift/descriptive/box selections and HL alpha, all enabled at the default0.05. Group1/Group2 ranges admit independent unequal samples including eligible singletons; long input aligns physical rows. Guarded current/new-sheet writes reuse one prepared document and retire it on destination/input/options/workbook edits. Prepared box data and the existing categorical histogram payload are available with explicit diagnostics; neither is a rendered Office chart. Native/browser execution remains NOT_RUN. See [method help](../BESHStatNG_Help_MkDocs/docs/methods/mann-whitney-test.md).


`BESHStat.OfficeAddin` is the **production-oriented Office.js/Blazor WebAssembly implementation under development**. It targets **.NET 10** and runs in an Excel task pane. Its numerical calculations come from [`BESHStat.Core`](../BESHStat.Core/README.md), while typed spreadsheet inputs, analysis requests, result documents, application preferences and lifecycle contracts come from [`BESHStat.Excel.Common`](../BESHStat.Excel.Common/README.md). JavaScript adapts these services to Office.js; it must not become an independent statistical engine.

**Availability:** This is a managed-test-covered development implementation, **not a released or supported Mac/Excel Online edition**. Implemented development flows include ANOVA/Kruskal–Wallis and Descriptive Statistics runs and guarded writes, options, specification previews and workspace/Ribbon navigation. The extensive Core/Common portability work now available to Windows—including ROC/Q–Q, specialty charts, multiple-comparison/CI, agreement and Love geometry—**does not yet make those plots or additional analyses runnable in this Office host**. Managed/simulated-host checks and prior software-scope acceptances are not genuine Office-host observations and are not a substitute for a complete Windows desktop, Mac desktop, tenant, accessibility, deployment and security release matrix. The supported product remains the [Windows Excel-DNA add-in](../BESHstatNG/README.md).

**Bounded descriptive correction under review (10 December 2026):** A box-only request uses the shared prepared summary/box path with Shapiro–Wilk off, yielding zero statistical tables, one box artifact and no table-write action. The forty-observation alternating signed-zero constant fixture is serializable in managed/passive checks with its existing geometry availability/status preserved: flat boxes use the finite legacy zero-range axis fallback, without invented data spread. Office still does not render a chart. These fixture checks do not establish that real Excel preserves signed-zero bits. The old direct public Core constructor and Windows legacy empty-table/box-summary behavior remain unchanged. The nonconstant zero-mean CV initialized-zero policy is explicitly deferred, not scientifically endorsed. No new method ID, schema or renderer is added; native/Excel Online/Edge/browser-WASM execution remains NOT_RUN and Mac UNOBSERVED.

## Current capabilities

- **Office host and lifecycle:** readiness, retry and failure handling, standalone-browser fallback, scoped services, documented host requirements and no automatic workbook mutation on page load.
- **Method catalog and Ribbon:** group/method navigation using the authoritative generated catalog; Office commands open the existing task pane. Only supported runnable methods are enabled. Other documented methods and the Ribbon Chart Export command are unavailable, not silently emulated.
- **Runnable analyses:** One-Way ANOVA, Kruskal–Wallis, Descriptive Statistics, the independent two-sample t-test, and Mann–Whitney use registered Common/Core handlers. ANOVA initially selects Welch, Fisher LSD, Bonferroni, Tukey–Kramer, Games–Howell, all four variance tests, descriptives and box data. Dunnett, Hsu MCB and Cochran C start off. Kruskal–Wallis selects Dunn and all grouped supplements. Descriptive Statistics selects all statistics and box data. Independent t selects superiority, Welch, descriptives and box data. Mann–Whitney selects shift, descriptives and box data with the automatic Freedman–Diaconis comparative histogram payload. **Reset form** restores these choices. See the selected method's Help for eligibility, output and statistical interpretation. The Office task pane can write supported tables and preview plot data. Rendered charts and Chart Export are unavailable.
- **Input experience:** RefEdit-like worksheet-qualified range capture and manual entry; groups in columns, groups in rows and long format with two independently selected, possibly nonadjacent columns. Bounded whole-column acquisition, actual worksheet-row alignment, missing-value semantics, overhang warnings and source revalidation are enforced.
- **Read-only specification builders:** formula/design, categorical and reference-level, subject/visit and mixed-model role previews. Variables are discovered from the active or chosen worksheet, named like Excel-DNA (`Header | VarA` or `VarA`), with blank physical columns omitted but original Excel letters retained. These previews **do not fit or write unsupported models**.
- **Results and guarded output:** Common result artifacts and numeric/p-value presentation; current or another existing worksheet, or a new worksheet. `Write results` performs fresh inspection, requests explicit consent for occupied cells, supports safe numeric suffixes for new worksheet names, and verifies submitted values and styles. **New Workbook output is unavailable**. Native writes cannot be rolled back as an atomic transaction.
- **Global Options:** alpha, seed, trace, p-value display, language and [Non-numeric input cells](../BESHStatNG_Help_MkDocs/docs/global-settings.md#non-numeric-input-cells-in-office). Office defaults to skipping unexpected text, Booleans and Excel errors in numeric observation cells. Warn reports one count with expandable details. Error refuses the input. Browser-local Save persists all options together. Session-only changes are available when storage is unavailable. Force English starts enabled.
- **Help and diagnostics:** version-aware documentation links; persistent About/Help header links (About includes Apache License 2.0); a sanitized, bounded in-memory Diagnostics/Log pane; truthful progress, faults and partial-write warnings.

## Workspace

The sticky workspace header includes **About BESHStatNG** and **Help home**. Four tabs are available:

| Tab | Purpose |
|---|---|
| **Analysis** | Select a supported method, edit options, capture inputs, run, inspect results and write with explicit safeguards; open the *specification builder preview* separately from runnable analyses. |
| **Options** | Edit, save, discard or restore global preferences and language policy; session-only Save is identified when browser persistence fails. |
| **Export Chart** | **Informational placeholder** and chart-export Help link. Export is not implemented in this host; its Ribbon action is disabled. |
| **Diagnostics / Log** | Review and copy sanitized session diagnostics; opt-in development probes remain separate from normal user workflows. |

The Office Ribbon links to the existing workspace, with enabled One-Way ANOVA, Kruskal–Wallis and Descriptive Statistics and working About, Settings, Help and Show Log commands. Other methods remain disabled based on capabilities. Ribbon rendering, command activation and task-pane behavior must be checked in genuine Excel; a validated manifest and synthetic browser tests alone are insufficient.

## Running an analysis in a disposable workbook

1. Sideload the **development manifest**, start the Office host and open the task pane in Excel. Select **Analysis**, then an available method and options.
2. Choose the grouped-data arrangement, enter or capture the source range(s), and click **Run analysis**. Input is acquired and validated afresh; separate Validate is optional. For long-format input, the group and value ranges use matching physical worksheet rows, with explicit warnings for excluded unmatched overhang.
3. Review the read-only results. Set the existing-sheet start cell or a new worksheet name and anchor, then click **Write results**. Inspection is automatic; if occupied cells would change, the add-in asks for fresh **No / Yes** consent. Declining writes nothing.
4. Verify the returned **Completed** status and resulting tables. A verified write can be followed by another independent analysis or a rerun after changing options. Changes retire old results and consent, not the editable source references.

When a write outcome is uncertain or partially written, **inspect the workbook manually and do not automatically retry that write**. The writer deliberately retains a protective uncertainty state. Sheet names, source references, destinations and preferences are revalidated as required; never interpret an occupied or populated sheet by itself as proof of successful readback.

New worksheet names use the lowest unused positive suffix if the requested base is occupied (`ANOVAresults`, `ANOVAresults1`, `ANOVAresults2`), preserving the user's original base field. This is not permission to overwrite an existing worksheet. Output formatting follows the shared numeric p-value/significance presentation; actual Excel number and style readback remains an acceptance requirement.

## Source and ownership

| Concern | Primary locations |
|---|---|
| Workspace shell, tabs, header and About | `App.razor`, `wwwroot/` |
| Analysis navigation, options and controls | `Components/AnalysisShell.razor`, `Components/AnalysisPilot.razor`, `Components/OptionEditors/`, `Components/RangePicker.razor`, `Components/OutputPicker.razor` |
| Read-only model builders | `Components/ModelBuilder/`, `Components/RoleEditors/` |
| Global options, Help and diagnostic UI | `Components/GlobalOptions.razor`, `Components/DiagnosticLog.razor`, `Components/HelpAction.razor` |
| Typed host/operation services | `Services/`, `Infrastructure/` |
| Office.js transport, range, writer and commands | `wwwroot/js/officeHost.mjs`, `workbookAdapter.mjs`, `productionWriter.mjs`, `ribbonCommands.mjs` |
| Office development manifest and tests | `manifest-dev.xml`, [`tests/`](tests/README.md) |

Maintain host-neutral contracts in Common, numerical methods in Core, and browser-specific Excel requests here. Keep the authoritatively documented method catalog separate from the actually runnable handler/command set. Historical implementation evidence is in [`../docs/architecture/`](../docs/architecture/README.md); this README describes the **current** product behavior, not individual corrective amendments.

## Build and local development

Use Visual Studio 2026 with the **.NET 10 SDK** and WebAssembly workload, Node.js 20+, a trusted local HTTPS certificate, and a supported Excel test environment. From the repository root:

```powershell
dotnet build BESHStat.OfficeAddin/BESHStat.OfficeAddin.csproj -c Debug
dotnet run --project BESHStat.OfficeAddin/BESHStat.OfficeAddin.csproj --launch-profile https
```

The Office host normally serves **https://localhost:7141/**. Sideload `manifest-dev.xml` in a **disposable** Excel workbook, following tenant policy; re-sideload after manifest command changes. The independent [`BESHStat.WasmSmoke`](../BESHStat.WasmSmoke/README.md) harness has its **own manifest and port 7131** and must not be substituted for this host. No production deployment is implied by local HTTPS, sideloading or a successful standalone browser run.

## Verification and live-host evidence

```powershell
# Run from repository root
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/verify-office-foundation.ps1 -Configuration Debug
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/verify-office-foundation.ps1 -Configuration Release

# JavaScript adapter and writer tests
cd BESHStat.OfficeAddin
npm test
```

C# service/Razor-component tests are in `tests/OfficeAddin.Tests.csproj`. The `tests/browser/` scripts provide opt-in Edge simulations for readiness, workbook acquisition, inputs, builders, settings, Ribbon commands and guarded output. The repository also includes a **genuine authenticated Excel Online** regression runner, `tests/browser/live-edge-workflow.mjs`, which requires an explicitly prepared and authorized Edge workbook session. Follow [`tests/README.md`](tests/README.md) before using browser automation; do not confuse simulated Office objects with live Office.js operations.

For any host acceptance, check both empty and occupied outputs, option-change reruns, stale references, new-sheet naming, workbook controls, numeric p-value formatting, the About/Help links, all four tabs, Force English and Ribbon activation. Record Excel Online, Windows desktop and Mac evidence **separately**, and redact workbook content and credentials from diagnostic artifacts.

## Development direction and limits

Agreement has a read-only engineering preparation path over the specification builder’s checked worksheet capture. It requires explicit catalog roles and verifies the source token, draft generation and effective preference revision before returning. Numeric pairs and ICC measurement slots follow the existing **Non-numeric input cells** preference. Rater and subject roles keep their own rules. Fit and plot examples are managed proofs. The task pane continues to expose its five existing analyses and their existing output permissions.

The Windows migration inventory and substantial reusable Core/Common graphics work have already been accepted. Remaining work includes the unresolved scientific/native and Gate C restrictions, additional verified Common handlers and Office editors, browser/Office chart renderers and export, possible Office Custom Functions, deployment/hosting and platform qualification. Reusable survival and SPC plot payloads are now present in Core/Common and consumed by Windows; corresponding Office features still require their own authorized host integration and validation. A documented method is not an implemented Office method. New Workbook output and native Office chart export remain unavailable. No Mac general-availability or LibreOffice integration is asserted.

See the [current cross-platform roadmap](../planning/README.md) and [architecture/acceptance evidence](../docs/architecture/README.md).

## Independent means workflow under review

`parametric.unpaired-t-test` is the fourth development method (eight total typed signatures). The real production editor exposes Welch/pooled, ordinary two-sided difference or existing NI/TOST, hypothesis-specific alpha, a finite positive explicit margin, and independent descriptive/box selections. Defaults: Welch, ordinary two-sided,.05,both supplements on; no default margin. Separate control/reference and experimental/test columns may have different row bounds or worksheets in the current workbook; grouped rows are explicitly ordered and long/by-ID direction is refused for NI/TOST. Blanks are excluded independently. Ordinary uses input1−input2; NI/TOST input2−input1.

The state captures one Common preparation for preview, plan and the existing guarded current/new-sheet writer. Every relevant edit retires result/plan/consent. Full descriptive rows include existing SW; box-only does not run SW. Office exposes prepared box data and explicit geometry/transport diagnostics, without a renderer or NewWorkbook support. [Worked examples, exact semantics and limitations](../BESHStatNG_Help_MkDocs/docs/methods/unpaired-two-sample-t-tests.md). Managed/passive software coverage does not claim production Office/Excel Online/Edge execution; native launch/sideload/deployment are NOT_RUN and Mac UNOBSERVED.


## Scalar planning engineering preparation

The scoped SampleSizePlanningState compiles scalar drafts for the existing thirteen planning variants and prepares read-only results with the effective preference alpha. It requires no selected range or source token. Draft edits, preference application and the existing pane lifecycle retire its prepared presentation. Public sample-size editors and worksheet output await the later method-specific batches. See the [scalar framework](../BESHStatNG_Help_MkDocs/docs/implementation-notes.md#range-free-sample-size-planning).
