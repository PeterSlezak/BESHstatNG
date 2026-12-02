# Portable .NET namespace ownership

This page retains the namespace-migration checkpoint and its dated counts. Current descriptive names and documentation/host status are in [documentation reconciliation](documentation-reconciliation.md); old-to-new identifiers below are historical migration witnesses, not current API examples.

The portable projects use distinct CLR namespaces: `BESHStatNG.Core` for the numerical assembly and `BESHStatNG.Excel.Common` for spreadsheet application contracts. Windows types retain the `BESHStatNG` root. This migration changes .NET source and binary type identities; consumers must update references and recompile. Assembly/project names and target frameworks remain unchanged.

| Owning assembly | Previous type | Type at namespace checkpoint |
|---|---|---|
| `BESHStat.Core` | `BESHStatNG.ResultTable` | `BESHStatNG.Core.ResultTable` |
| `BESHStat.Core` | `BESHStatNG.Matrix.MatrixArithmeticCore` | `BESHStatNG.Core.Matrix.MatrixArithmeticCore` |
| `BESHStat.Core` | `BESHStatNG.WorksheetCompatibility.UdfNumericPreparation38` | `BESHStatNG.Core.WorksheetCompatibility.UdfNumericPreparation38` |
| `BESHStat.Excel.Common` | `BESHStatNG.ExcelCommon.AnalysisIds` | `BESHStatNG.Excel.Common.AnalysisIds` |
| `BESHStat.Excel.Common` | `BESHStatNG.ExcelCommon.Chart34.CdfChartPreparation34` | `BESHStatNG.Excel.Common.Chart34.CdfChartPreparation34` |
| Windows `BESHStatNG` | `BESHStatNG.AppInfrastructure.AppGlobals` | unchanged |

The Common source wrapper `Namespace ExcelCommon` is removed. Its child `ExcelCommon.Chart34` becomes relative `Chart34`, avoiding an extra `Excel.Common.ExcelCommon` segment. Core keeps its ordinary child namespace spelling. Three explicit Core global declarations receive deliberate treatment: the two compiled NB candidate types inherit the new Core root, and the smoke probe becomes `BESHStatNG.Core.BESHStatCoreSmoke`. Their comments do not change which files actually compile. Explicit global test-fixture namespaces retain their identities.

The examples above record the namespace checkpoint. Subsequent descriptive API/file naming is documented in the [implementation naming guide](descriptive-implementation-names.md); in current code, `Chart34` is `ChartPreparation`, `CdfChartPreparation34` is `CdfChartPreparation`, and `UdfNumericPreparation38` is `UdfNumericPreparation`. The historical previous-type column and the original wire namespace names remain version-bound records.

## Updating .NET consumers

VB consumers use the owning namespace, for example:

```vb
Imports BESHStatNG.Core
Imports BESHStatNG.Core.regression
Imports BESHStatNG.Excel.Common
```

C# and Razor consumers use the corresponding `using` or `@using` names. Existing assembly names remain `BESHStat.Core.dll`, `BESHStat.Excel.Common.dll` and `BESHStatNG.dll`. Type references, aliases, overloads, generic arguments, extension methods, named arguments, reflection strings and generated sources must resolve to the same owning implementation after migration. A shared old prefix is insufficient evidence: `BESHStatNG.AppInfrastructure` previously contained both Core and Windows types, and the Windows types remain under their original root.

There is no duplicate old-namespace facade layer. This is an intentional .NET source/binary compatibility break, including fully qualified and assembly-qualified CLR type names. The compiler-derived type/member map records the exact changes; repository consumers migrate together. Unknown external .NET consumers are not claimed audited.

## Stable external contracts

Worksheet function names, parameters/defaults, Ribbon callbacks, analysis IDs, model handle prefixes, resource identities, URLs, Help routes and settings filenames remain stable. Statistical algorithms, inference/report shapes and chart ownership/lifecycle policies are outside the namespace change. This batch does not rename existing numbered implementation APIs or reduce callable counts; the separate facade cleanup owns its earlier reduction.

Stable serialized identities are checked separately from CLR names. Existing XML/data-contract names and namespaces and result-snapshot detail identifiers remain compatibility constraints, with explicit wire handling and before/after payload captures. A round-trip test that derives its expected value from a new CLR name is insufficient to establish compatibility with an old saved payload. Settings XML roots/elements, JSON field/discriminator names and host model handles must not be renamed by a namespace text replacement.

The canonical method catalog remains authored in `BESHStatNG_Help_MkDocs/docs/_meta/methods.yml`. Real metadata and Help generators emit the current owning namespaces. Checksum strings remain generated from the actual catalog bytes. Historical reports and frozen receipts keep their original CLR names as version-bound evidence; active compiled reference fixtures migrate their necessary bindings while preserving substantive expectations.

## Verification status

Managed namespace and compatibility verification passes against the fresh corrected-main baseline. Actual ten-project Debug compilation, complete symbol/member/binding reconciliation and emitted metadata/resource checks preserve the owning contracts. Production Function/Sub counts remain Windows 2,780, Core 3,380 and Common 1,472 (combined 7,632). The unique final managed selection contains 23,022 PASS and the same 359 baseline FAIL; all 2,994 previously selected identities are covered. The private review report records exact commits, raw receipts and postcommit checks; native owner acceptance remains pending.

Core and Common retain `netstandard2.0`; Windows and legacy tests retain `net48`; modern tests and existing Office/WASM-compatible compile consumers retain their targets. Managed tests use the same single-worker settings before and after migration, with explicit scope records for historical-campaign projects. The three initially excluded KR Performance cases were separately replayed before/after; their old-source compiler reconstruction matches all four original PE declaration/reference/resource tables and raw method IL hashes. This supplemental reconstruction is distinguished from the actual pre-edit MSBuild baseline. No scientific expectations, tolerances or existing failing tests are retired by this work.

Native Excel/COM/UIA/RefEdit, browser/WASM execution, Release, restore/install, signing/installer/publishing, merge and push are not part of this software checkpoint. Compile receipts and managed chart recorders do not certify native chart pixels, future host availability or formal scientific/phase acceptance. The stopped 04A.48 gates remain unchanged. See the [batch status](../../planning/BATCH_04A78_STATUS.md) and [current plan](../../planning/BESHStatNG_CrossPlatform_MasterPlan.md) for scope and final receipt reconciliation.
