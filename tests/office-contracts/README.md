# Independent Office contract verification

These fixtures and readers are shared by the Common, Legacy and Office tests. The production Office writer has no dependency on this directory. The portable readers decode snapshots without using the production writer. Keep their encoded fixture bytes stable.

```powershell
npm.cmd test --prefix tests/office-contracts
dotnet test tests/office-contracts/Execution/Execution.Tests.csproj -c Debug --no-restore
```

The former standalone prototype app and development manifest are retired. The migration preserves all 1,360 Node and 48 managed Execution test identities. Baseline fixture directories and filenames are preserved under `fixtures/`. The `js/` modules include passive transport readers and the former independent Office bridge, preferences and diagnostics scripts used by the Node tests. The `execution-reference/` sources compile only in `Execution.Tests`. Their original namespaces preserve managed test identities.

The two Node source guards named **Home active statistical writer uses Common document/semantic/layout and planned interop only** and **task-pane consent awaits actual buttons with no second analysis invocation** now inspect the Office production pane. `RazorHelpBindingHasNoExecutionOrConsentEventAndKeepsTaskPane` checks the current method Help anchor. `ManifestAndLaunchProfileAreDistinctLocalWorkbookTaskPane` pins the retired manifest's identity and checks the current manifest and launch profile directly.

The Office add-in's existing opt-in [browser readiness workflow](../../BESHStat.OfficeAddin/tests/browser/readiness-browser.mjs) exercises the actual Debug WASM Core CDF probe and Common registry. The production [analysis pane workflows](../../BESHStat.OfficeAddin/tests/README.md) exercise calculation and guarded writing. The retired weather, counter, synthetic yielding-operation and composite demo screens were development UI. The execution, cancellation, composite transport and mutation checks live in the independent suites and the current Office pane. Run documented genuine Excel checks in an authorized disposable workbook.

Archived batch scripts, historical architecture records, roadmap snapshots and fixture provenance retain original paths. Use their corresponding Git snapshots for historical replay. Current verification uses the paths above.
