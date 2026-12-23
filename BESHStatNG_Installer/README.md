# Windows installer

**Installing BESHStatNG?** [Download the signed Windows installer](https://beshstat.eu/download/) for your Excel bitness. Close Excel before setup. See [Getting started](https://beshstat.eu/beshstatng/help/latest/getting-started/) for activation.

## Packaging the Windows add-in

Open [Installer.sln](Installer.sln) with Visual Studio 2026 and compatible WiX HeatWave tools.

| Project | Purpose |
|---|---|
| [ExcelAddInDeploy](ExcelAddInDeploy/) | MSI authoring, localization and Windows add-in payload |
| [ExcelAddInBundle](ExcelAddInBundle/) | Bootstrapper and bundle resources |
| [InstallerCA](InstallerCA/) | Windows custom actions, including prompts to close Excel |

1. Read [Directory.Build.props](../Directory.Build.props). Match the four-part `BeshVersion` application version and three-part `BeshVersion3` MSI version. Check the versioned Help route.
2. Verify the [Windows host](../BESHstatNG/README.md) and shared libraries. Build the intended x86 and x64 packed XLLs and check which architecture each package contains.
3. Review the WiX file list. Include only intended application and installer files. Exclude Office development manifests, WebAssembly assets, diagnostics, private workbooks and test output.
4. Follow the release signing procedure for the XLLs and installers. Verify the final signatures and archive the artifact hashes with the release record.
5. On clean test systems exercise install, launch, upgrade, repair and removal. Check Excel registration, ribbon loading, a worksheet function, Help and a survival analysis report for each supported Excel bitness.

Keep release evidence separate from [Debug development checks](../scripts/README.md). The [Office task pane](../BESHStat.OfficeAddin/README.md) has a separate deployment plan.
