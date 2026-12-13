# BESHStat.Core — portable statistical and numerical engine

`BESHStat.Core` is the reusable numerical foundation for BESHStatNG. It is written primarily in VB.NET, targets **.NET Standard 2.0**, and builds for both the Windows .NET Framework 4.8 add-in and modern .NET/WebAssembly runtimes. It has **no dependency on Excel, Excel-DNA, COM, WinForms or Office.js**.

## .NET namespace

The project uses `RootNamespace=BESHStatNG.Core`. For example, `ResultTable` is `BESHStatNG.Core.ResultTable` and the matrix utilities are under `BESHStatNG.Core.Matrix`. The project/assembly name remains `BESHStat.Core`; consumers must update imports, reflection names and compiled references. See the [namespace migration note](../docs/architecture/portable-namespace-ownership.md) for compatibility and the current verification status.

Active managed names describe their function; roadmap-based names have descriptive replacements. .NET consumers must update references and recompile. See the [implementation naming guide](../docs/architecture/descriptive-implementation-names.md). Stable Excel and wire identities remain unchanged.

## Implemented responsibilities

Core contains statistical distributions and special functions; matrix, decomposition and linear-algebra utilities; typed statistical data/result models; descriptive, assumption, parametric, nonparametric and agreement procedures; linear, generalized, categorical and mixed regression; survival analysis; resampling; multivariate analysis; statistical process control; propensity-score matching; and reusable plot calculations such as histogram binning, ECDF, violin and other chart geometry. Results and algorithms are covered by numerical and reference-case tests, including NIST data.

Following the completed Windows portability work, reusable graphics code includes ROC/Q–Q plot series, box/whisker and histogram data, violin domain geometry, XYZ/scatter-matrix and 3D wire-object coordinates, and selected geometry across the audited specialty-chart families (including Bullet, Sankey, CDF, Dumbbell and Ladder). Multiple-comparison confidence-interval coordinates and survival/SPC plot geometry also live here. The native host consumes those prepared data, not a new Office renderer. These are **plot data and geometry contracts**, not Excel or Office chart renderers; accepted compatibility work did not automatically discharge scientific or native-host restrictions.

Core owns *statistical computation*. It should not know where spreadsheet cells are located, how a host opens a workbook, what a Ribbon button is, or how native Excel charts are rendered. User-facing spreadsheet acquisition, validation, output semantics and orchestration belong to [`BESHStat.Excel.Common`](../BESHStat.Excel.Common/README.md); Excel COM and browser operations belong to their respective hosts.

## Current numerical and workflow status

The owner closed Phase 04A with 86/88 verified batches. Its stopped 04A.48 and administrative 04A.74 closures are not scientific passes. The later shared-workflow development does not implicitly change existing Core estimators.

- Normality calculations retain the Shapiro–Wilk tiny-tail protection, the restored bounded fitted-normal Anderson–Darling p-value approximation and the fixed-normal/refitted-normal KS distinction (including ties and Monte Carlo limits). The 05.09 Office workflow is next, not already activated.
- Multiple comparisons include the existing Dunnett, Hsu MCB and Games–Howell owners; preserve their numerical work limits and separate performance/reference evidence.
- GEE supports case weights and the existing model/covariance availability qualifications; unsupported inference must remain explicitly unavailable. Later owner-side GEE fixture/test recoveries are distinct from statistical-engine changes.
- The accepted 05.07 agreement foundation uses existing fitted owners for Passing–Bablok (ordinary/grouped), Deming, Bland–Altman, ICC, weighted kappa and Lin CCC. Passing–Bablok's completed-fit snapshot binds coefficients, intervals, mode, fit-time alpha and input membership. Lin CCC retains its established sample-moment convention; reassessment remains planned for 05.26.
- The accepted 05.08 range-free framework wraps the existing 13 sample-size variants; numerical formulas, search limits, approximations and method-specific rounding remain in their current owner. New strict scalar validation and immutable presentation belong to Common, not a replacement Core solver.
- Cox PH diagnostic equivalence to modern R `survival::cox.zph()` is a planned 07.11 enhancement. Do not equate present marginal diagnostics with the future joint score-information test or assume that existing Cox comparison failures will all be resolved by that work.

## Build and verification

Run from the repository root with the .NET 10 SDK and already restored dependencies:

```powershell
dotnet build BESHStat.Core/BESHStat.Core.vbproj -c Debug --no-restore
dotnet test BESHStat.Core.Tests/BESHStat.Core.Tests.vbproj -c Debug --no-restore
```

The library targets `netstandard2.0`; its tests target `net10.0`.
For statistical changes use independent reference calculations, justified tolerances, edge cases, deterministic fixtures and portable/runtime checks as appropriate. Record original failures rather than overwriting them with later retries. Release builds and genuine native/browser tests have their own acceptance gates.

## Ongoing direction

Keep statistical engines and reusable chart geometry in Core, spreadsheet input/orchestration and reporting in Common, and actual workbook/chart operations in host adapters. Use descriptive identifiers (no roadmap suffixes), typed portable APIs, `Option Strict On`, immutable input snapshots and deterministic results. The current [roadmap](../planning/BESHStatNG_CrossPlatform_MasterPlan.md) plans 05.09 next, followed by additional workflows, chart rendering, Custom Functions and platform qualification. An existing Core algorithm is not an executable Office feature without the associated verified handler, editor and lifecycle.

**Product status:** this library is not a standalone application. The supported product remains the [Windows Excel-DNA add-in](../BESHstatNG/README.md); current managed review does not certify native Excel, Office Online, browser WASM or Mac.
