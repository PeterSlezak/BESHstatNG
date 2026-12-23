# Engineering architecture and verification notes

The Normality Tests workflow dispatches a typed range or admitted grouped request. Common projects the existing assumption reports, box geometry and optional fixed or refitted KS result. The Office editor previews those prepared values and uses the existing consented worksheet table writer.

This folder contains implementation decisions, contract descriptions, migration reviews, numerical/input/output invariants, testing instructions and historical acceptance reports. It complements the current source and project-level READMEs; it is not the public BESHStatNG help site.

## Where to start

- [`typed-output-contracts.md`](typed-output-contracts.md) describes opt-in lossless output/chart transport, protected legacy profiles and managed consumer boundaries.

- [`descriptive-implementation-names.md`](descriptive-implementation-names.md) explains current source/API naming, the managed-client migration and preserved wire identities.

- [`portable-namespace-ownership.md`](portable-namespace-ownership.md) describes the distinct Core/Common namespaces, .NET consumer migration and stable external contracts; managed software verification is recorded in the batch status.
- [`shared-excel-contracts.md`](shared-excel-contracts.md) describes the shared application boundary.
- [`development-validation.md`](development-validation.md) covers repository-wide verification, prerequisites and reproducibility.
- [`binomial-glm-office.md`](binomial-glm-office.md) records the binary event, link, contrast and report contracts for Office.
- [`gamma-glm-office.md`](gamma-glm-office.md) records the Gamma link, dispersion, reporting and diagnostic contracts.
- [`lmm-office-workflow.md`](lmm-office-workflow.md) records LMM design roles, available inference and worksheet output.
- [`dotnet-10-migration.md`](dotnet-10-migration.md) describes the modern SDK/test/WASM toolchain update.
- [`gate-b-common-v1-contract-freeze.md`](gate-b-common-v1-contract-freeze.md) captures approved Common contract stability and exceptions.
- Additional topic-specific reports cover metadata, input parsing, output semantics, host lifecycle, Office readiness, selected-range acquisition, guarded writes, worksheet-based model specification, global Options/localization and Office Ribbon integration.

Some historical reports retain **pending** wording from the time they were authored. Read them as **historical evidence**, then consult the current [`cross-platform master plan`](../../planning/BESHStatNG_CrossPlatform_MasterPlan.md) and project READMEs for reconciled status. The Windows migration member inventory has since been completed and substantial Core/Common extraction accepted. The current evidence chain includes the [specialty-graphics completion dossier](batch-04A-34-owner-review.md) and [comparison/agreement/Love dossier](batch-04A-35-owner-review.md), with their immutable `evidence/` manifests and original-test identity records. The next planned development area is survival/SPC chart payloads; it is not accepted implementation. Acceptance of software extractions does not release any native controls or certify Mac/desktop deployment. Scientific/native restrictions remain `P=NO`, `N1=NO GO`, `N2=NO`, `Gate C2=UNMET` and `Gate C3=UNAPPROVED`. A simulated browser test is not a substitute for real Excel Online/Mac/Windows desktop host acceptance.

## Documentation maintenance

When shared contracts or host behavior change, update the relevant report, add tests near the implementation and preserve the distinctions among computed statistical results, spreadsheet semantic planning and host-specific mutation. Do not publish raw workbook data, credential-bearing diagnostic traces or proprietary assets in development logs.

The [worksheet cell policy](worksheet-cell-policy.md) describes the shared allowance, the standard analysis entry points and the separate host transfer rules. The [plot acquisition plan](windows-plot-input-acquisition.md) and [owner whole-column checklist](../testing/windows-whole-column-owner-checklist.md) describe bounded native reads, source ownership and row alignment.

Fitted-normal inference: [Anderson-Darling policy](fitted-normal-anderson-darling.md) records the statistic, published approximation, availability and warning boundary; the [owner checklist](../testing/anderson-darling-owner-checklist.md) separates native checks from managed evidence.


Current source-to-Help, UDF signature, host-availability and evidence dispositions are maintained in [documentation reconciliation](documentation-reconciliation.md). Dated batch reports and Stage304 manifests remain historical records; their earlier counts and names are not current inventories.

## Scientific reconciliation and fit lifecycle

[Regression, survival and mixed-model evidence](regression-survival-mixed-science.md) records current owning corrections, retained scientific/policy gaps and native limits. Counts and final pins belong to the current batch status and sealed review receipts.
## Agreement preparation and execution

[`AgreementPairPreparation`](../../BESHStat.Excel.Common/src/Input/AgreementPairPreparation.vb) and [`AgreementIccPreparation`](../../BESHStat.Excel.Common/src/Input/AgreementIccPreparation.vb) own agreement role admission over detached spreadsheet transport. `AgreementExecution` uses completed Core fits to build immutable intervals, table artifacts and available plot series. Chart reference geometry stays with `AgreementPlotPolicy`. Repeated Bland–Altman supplies fitted contributor indices from the owning analysis. Native compatibility adapters retain original acquisition, fit options and output lifecycle. The Office specification builder verifies the raw capture and its preference generation for read-only preparation.

For native captures with physical evidence, the Windows adapter binds the evaluated measurements from the existing importer to the selected roles before fitting. Known-pointwise Deming also binds the two SD selections to their roles and to each retained pair's physical row. Physical origins and excluded observations are reported only where acquisition retained the evidence. The internal ICC compatibility route for complete blocks still carries its deferred provenance limitation.

The Deming and Bland–Altman Office adapters use distinct typed handlers over the same detached agreement frame. The first uses X/Y overlap to admit pairs and checks companion SD coverage against each admitted row. The second keeps subject IDs with their original rows. The Office scatter document binds fit and limits lines to the stored report. The lifecycle retires stale source leases and write consent and uses the existing worksheet writer for all consented output.

Deming degeneracy and bootstrap eligibility are decided in Core and carried through the report from the same fit. Bland–Altman uses the requested mode before admitting rows by subject. It preserves the pair-weighted bias and within-subject limits and determines interval availability separately for the bias and each limit. The Office writer can deliver available estimates without decision limits. It refuses a requested decision-limit assessment with unavailable uncertainty. Both portable readers check the trend table against the recorded mode and reject ordinary inference in a repeated report.

Passing–Bablok freezes the coefficients, confidence limits, mode and alpha when the Core fit completes. Its prepared tables, intervals and plot come from that completion. The native output path checks overwrite consent, writes the tables and then draws the owned chart.

See the [Help implementation notes](../../BESHStatNG_Help_MkDocs/docs/implementation-notes.md#agreement-input-and-result-foundation) for examples and the managed/passive transport limits.


## Scalar sample-size preparation

The range-free sample-size schema binds role names, types, presence and effective preferences to one validated request. Execution uses the existing planning dispatcher once and detaches tables, typed fields and native text before exposure. Four Office calculators share this path, and advanced variants retain an internal execution seam. [Scalar execution and future activation](sample-size-scalar-execution.md) · [Scalar contracts and examples](../../BESHStatNG_Help_MkDocs/docs/implementation-notes.md#range-free-sample-size-planning).
