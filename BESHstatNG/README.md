# BESHStatNG for Windows

The supported desktop add-in uses VB.NET, Excel-DNA, WinForms and Excel COM on **.NET Framework 4.8**. For installation, use the [Windows download](https://beshstat.eu/download/). For a worked example, see [the project overview](../README.md).

## Find a feature

| Area | Source and responsibility |
|---|---|
| Ribbon | [RibbonXML.xml](Resources/RibbonXML.xml) defines commands and callback names. |
| Dialogs | [UI](src/UI/) owns the Windows forms, RefEdit selection and user interaction. |
| Data and results | [Data management](src/DM/) owns Excel transfers, destination checks and report sessions. |
| Formulas | [ExcelUDFs](src/ExcelUDFs/) contains the 274 registered worksheet functions and Excel value conversions. |
| Charts | [Graphics](src/Graphics/) creates editable native charts, shapes, labels and exports. |
| Help | [Help](src/Help/) and [tools](tools/) connect the ribbon and worksheet functions to the documentation. |

[Core](../BESHStat.Core/README.md) contains numerical algorithms. [Common](../BESHStat.Excel.Common/README.md) prepares and validates shared requests and results.

## Reporting and survival workflows

- [Ui4KMandLogRank](src/UI/Ui4KMandLogRank.vb) houses Kaplan–Meier, log-rank and Aalen–Johansen. Preserve the shared whole-column importer, internal row gaps and status confirmation after source changes.
- [Ui4Cox](src/UI/Ui4Cox.vb) houses ordinary Cox and Fine–Gray regression. Keep their options, status semantics and predictions separate. The optional Cox PH diagnostic includes KM, rank, identity and log transforms.
- Use fixed Designer controls. Keep form and Excel calls on the owning thread during progress, error handling, cancellation and cleanup.
- Input and Output default to Unlimited. Apply saved finite settings through the same shared I/O path. Use [StatisticalOutputSession](src/DM/StatisticalOutputSession.vb) to describe values and drawings before creating destinations. An output-only retry should reuse the validated result.
- Check each drawing’s own dependencies and footprint. Theil–Sen and Kolmogorov–Smirnov use planned positions. Their placement may differ from earlier automatic Excel locations. A generous finite limit must preserve the same chart contents as Unlimited.

## Build and smoke test

Open [BESHStatNG.sln](../BESHStatNG.sln) in Visual Studio 2026 on Windows. Provision the .NET Framework 4.8 targeting pack and restore dependencies. Build `BESHStatNG` in Debug for the Excel architecture being tested. Follow the [Windows test guide](../BESHStatNG.Test/README.md).

In a disposable workbook, compare a bounded range with the same whole columns. Decline a shortened report and check that no sheet or workbook appeared. Accept a retry and confirm the first omitted cell was untouched. Check chart placement and notes after saving and reopening. Run UI checks separately from the [MSI release workflow](../BESHStatNG_Installer/README.md).
