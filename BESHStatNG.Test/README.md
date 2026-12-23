# Windows integration and regression tests

[BESHStatNG.Tests.vbproj](BESHStatNG.Tests.vbproj) builds `BESHStatNG.Test.dll` for .NET Framework 4.8. The project includes Windows-specific regression tests and linked portable cases. Its suite is called **Legacy** in the verification scripts.

## Run on Windows

Use Visual Studio 2026 with the .NET Framework 4.8 targeting pack and restored dependencies. Start at the repository root.

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/verify-beshstatng.ps1 -Configuration Debug -NoRestore -Legacy -VisualStudio 2026
```

If the wrapper stops before Legacy, use the [direct MSBuild and VSTest commands](../scripts/README.md#direct-windows-tests). Retain the original wrapper outcome.

The default reference profile is [serial](../test.serial.runsettings). The [selective parallel profile](../test.parallel.runsettings) enables `BESHSTAT_WINDOWS_SELECTIVE_PARALLEL=1` for approved classes. Follow the [Windows policy](src/WindowsParallelTestPolicy.vb). Keep shared configuration, form state and reference capture isolated. These profiles apply only to this project.

## When a real Excel check is needed

Use a disposable workbook and record Excel version, bitness, add-in build, locale and display scaling.

1. Launch from the ribbon and select the source through the actual dialog. Compare bounded ranges and whole columns. Confirm status codes after a source change.
2. Compare the worksheet result with the reference, including numeric p-values and unavailable statistics. Check the Cox PH options separately from Fine–Gray.
3. Decline an extract before writing to a new workbook or sheet. Check for unwanted destinations. Accept an extract over an existing range and verify the first omitted cell.
4. Cancel during calculation and close the form. Check the UI thread, Excel state and subsequent run. Inspect chart anchors, series and labels after saving and reopening.

Record real Excel, Designer and physical DPI checks separately from compiled probes with simulated Excel objects. [Windows host](../BESHstatNG/README.md) · [Verification guide](../scripts/README.md)
