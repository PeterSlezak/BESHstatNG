# Office add-in verification

Use these checks for the [Office development pane](../README.md). Start in a restored checkout at the repository root.

```powershell
dotnet test BESHStat.OfficeAddin/tests/OfficeAddin.Tests.csproj -c Debug --no-restore
npm test --prefix BESHStat.OfficeAddin
```

| Check | What it exercises |
|---|---|
| [Managed tests](OfficeAddin.Tests.csproj) | .NET 10 services, typed requests, editor state, routing, preferences, cancellation and result lifetime |
| Node tests | JavaScript range adapters, workbook identity, transfer order, warnings, overwrite consent and staged output |
| [Independent contracts](../../tests/office-contracts/README.md) | Portable value types, worker messages, numerical payloads and publication rules |
| [Browser scenarios](browser/) | Debug WebAssembly, user interaction and workbook simulation in an isolated browser |

## Browser checks

Start the HTTPS project on port 7141 using the [development instructions](../README.md). For an isolated browser already listening on the local debugging port 9227, use a Node runtime with the WebSocket API.

```powershell
node BESHStat.OfficeAddin/tests/browser/readiness-browser.mjs --fixture=excel
```

Check the 62 registered analysis IDs against their editors and typed handlers. Exercise English and Slovak, status rediscovery, cancel, stale replies and occupied destinations. Verify that declining reduced input yields zero fits and writes. Increase only Output after a large Cox, Aalen–Johansen, Fine–Gray or PCA run and check that publication reuses the result.

## Live Excel Online

The following opt-in workflow requires an authorized, isolated Edge session, a sideloaded add-in and a disposable workbook. It checks that an option change requires fresh consent before overwriting occupied cells.

```powershell
node BESHStat.OfficeAddin/tests/browser/live-edge-workflow.mjs my-run-label
```

Report the host, language, workbook type and actual actions. A simulated workbook does not establish Excel Online, desktop or Mac support.
