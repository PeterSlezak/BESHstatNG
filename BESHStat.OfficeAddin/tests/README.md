# Office add-in test suites

This folder validates the development [`BESHStat.OfficeAddin`](../README.md) through several complementary layers:

- `OfficeAddin.Tests.csproj` and the C# test sources exercise linked production services, lifecycle contracts, navigation, Razor-component bindings, global options/locale changes, ribbon dispatch and guarded output on **.NET 10**. The test-only [specification fixture](fixtures/ModelSpecificationEditor.razor) exercises the shared preview builders.
- The managed suite includes the five registered analysis workflows, native-style defaults, numeric observation admission, stale-source/output retirement, read-only blocked/categorical/agreement preparation and the 13 `SampleSizePlanningStateTests` executions added in 05.08. Scalar preparation is tested without worksheet/plan/write calls; it is not a public sample-size UI.
- `*.test.mjs` use Node's built-in test runner to exercise Office JavaScript adapters, diagnostics, workbook/whole-column acquisition, physical-row matching, persisted preferences, command routing, presentation readback and production writer/consent paths.
- `browser/*.mjs` are **opt-in** isolated Chromium or Edge scenarios running real WASM/Blazor with simulated Office interfaces. `specification-builder-browser.mjs` verifies that the production pane exposes all 46 available analyses and checks 2×2 orientation, keyboard order, localizations and direct Run and Write. It accepts `BESH_OFFICE_CDP`, `BESH_OFFICE_URL` and `BESH_OFFICE_EVIDENCE` overrides.

From the repository root, with the .NET 10 SDK and restored dependencies:

```powershell
dotnet test BESHStat.OfficeAddin/tests/OfficeAddin.Tests.csproj -c Debug --no-restore
# Full foundation wrapper (normal build/restore behavior; separately provisioned prerequisites)
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/verify-office-foundation.ps1 -Configuration Debug
```

In this project's parent directory run `npm test` for the Node suite. Browser automation requires a running HTTPS development host on 7141 and an isolated Edge debugging session; follow the parent README and architecture notes rather than using a personal browser profile.

For an **authorized, genuine Edge/Excel Online** session and disposable workbook, `browser/live-edge-workflow.mjs` can automate the occupied-output → option-change → fresh-overwrite-consent workflow. This is an opt-in integration test requiring manual authentication/sideloading and the local Office host; it is not part of `npm test` or the synthetic browser suite.

```powershell
# Use only after preparing an explicitly authorized disposable Excel Online session
node BESHStat.OfficeAddin/tests/browser/live-edge-workflow.mjs my-run-label
```

## Reviewed verification status

The latest owner-accepted 05.08 isolated Debug run recorded **708 PASS / 0 FAIL** in this managed project (13 additions). The broader reviewed Node population is 1,860 passing identities across Office, WASM and Help, not 1,860 Office-only tests. The snapshot contains five registered IDs and ten typed handlers; unsupported methods, sample-size public activation and Office chart rendering remain outside this scope. New tests must preserve the existing registry, navigation, preference and write-consent contracts unless a later authorized batch deliberately extends them.

No new build/test run was performed for this README update. Genuine native Excel-DNA, live Office/Edge and browser WASM are `NOT_RUN` for the latest reviewed generation; Mac is `UNOBSERVED`.

**Acceptance labels matter:** unit/component tests and synthetic browser fixtures can show safe wiring but do not prove Excel Online/desktop compatibility, writable workbook behavior or Mac support. Portable plot-series and chart-policy tests added to Core/Common/Windows during the current migration are not tests of an Office chart renderer; no new Office graphics or unsupported method should be marked enabled on that basis. Record manual host evidence separately.
