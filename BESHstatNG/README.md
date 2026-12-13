# BESHStatNG — supported Windows Excel-DNA add-in

This project is the existing, released **Windows desktop Excel** implementation. It targets **.NET Framework 4.8** and uses VB.NET, Excel-DNA, Microsoft Excel COM/Interop, WinForms and native Excel charting. Users should install an official signed package from [beshstat.eu/download](https://beshstat.eu/download/), not this source directory.

## Responsibilities and source layout

- `Resources/RibbonXML.xml`: actual Windows Ribbon commands/callbacks.
- `src/UI/`: Windows dialogs, selection controls and host UI handling, including RefEdit lifecycle integration.
- `src/DM/`: Excel data/import, workbook and result-writer adapters.
- `src/ExcelUDFs/`: registered worksheet functions and Windows-specific registration/Excel value conversion.
- `src/Graphics/`: native Excel chart construction, renderers and export.
- `src/Help/`: Windows help launch and generated route integration.
- `tools/`: metadata generation, validation and support scripts.

Statistical algorithms and chart calculations are increasingly owned by [`BESHStat.Core`](../BESHStat.Core/README.md). Shared parsing, analysis options/orchestration, result/output semantics and lifecycle contracts belong to [`BESHStat.Excel.Common`](../BESHStat.Excel.Common/README.md). Windows-specific API calls and the WinForms presentation layer remain here.

## Current migration state and development direction

Phase 04A is owner-closed (86/88 verified, 04A.48 stopped incomplete and 04A.74 administratively closed). The Windows source audit and extensive shared report/plot preparation are complete for their accepted scopes: ROC/Q–Q, box/histogram/violin, XYZ/scatter-matrix/3D, specialty charts, comparisons, agreement, PSM Love series and Kaplan–Meier/Cox and SPC geometry. **Native chart/shape rendering, Excel error bars, labels applied through COM, events, RefEdit, resource lifetime and file export remain Windows responsibilities.**

Phase 05 through 05.08 preserves the existing Windows workflows while strengthening reusable boundaries:

- Common descriptive, independent-sample and grouped supplementary outputs (including numeric p-value presentation and the signed-zero box-only correction).
- Blocked/subject and categorical source-role preparation without altering the established native parser/worksheet-function compatibility contracts.
- Six agreement families, with native observation and Deming auxiliary-role provenance, completed-fit binding and the existing chart adapter/table-first output behavior. Valid prepared reports retain the fitted result's actual coefficients, intervals, source membership and geometry.
- Thirteen scalar sample-size variants, with a stricter shared range-free request/result framework and unchanged numerical owners; the native dialogs retain their existing conversion/default/mode behavior, accumulated text output and manual Save to worksheet. Existing UDF entry points remain compatible.

The Office-only numeric observation preference must not silently change native conversion or admission behavior. Preserve the current Windows normality corrections (Shapiro–Wilk tiny positive tails, restored bounded Anderson–Darling approximation, fixed/refitted KS and tied-data qualifications). 05.09 is the next authorized Office workflow, not an already completed migration. The roadmap's new 07.11 is a future R-compatible Cox PH diagnostic enhancement, not a change to the current fitting algorithms.

See the [current roadmap](../planning/BESHStatNG_CrossPlatform_MasterPlan.md) and [architecture acceptance dossiers](../docs/architecture/README.md). Software acceptance does not discharge inherited scientific/native gates or enable Office rendering.

## Build and verify

Use **Visual Studio 2026 on Windows**, the .NET Framework 4.8 targeting pack, restored Excel-DNA/Interop packages, and an appropriate Excel installation. Open `../BESHStatNG.sln`, restore packages and build the matching x86/x64 configuration. For ongoing review, use Debug with already restored packages and the applicable Core/Common/Legacy verification paths; use Release, signed packaging and actual Excel smoke tests only in their separately authorized workflows. The latest accepted 05.08 isolated Legacy census is **15,006 PASS / 0 FAIL**, not a fresh test of this snapshot. See the [Legacy test README](../BESHStatNG.Test/README.md) and [verification guide](../scripts/README.md). Actual Excel checks cover Ribbon actions, UDF spill/results, output targets, overwrite refusal, Help, native chart/COM behavior and MSI. Genuine Excel-DNA was NOT_RUN for the latest reviewed generation.

The Windows XLL release is built/packed/signed through the existing Windows process and delivered using [`BESHStatNG_Installer`](../BESHStatNG_Installer/README.md). A passing `dotnet build` for a portable project does not validate Excel COM behavior or an MSI.

See the [online method and UDF help](https://beshstat.eu/beshstatng/help/latest/) and the [root README](../README.md) for public capabilities and support scope.
