# BESHStat.WasmSmoke — independent WebAssembly/Office.js regression harness

`BESHStat.WasmSmoke` is a **.NET 10 Blazor WebAssembly proof-of-compatibility application**. It executes real `BESHStat.Core` calculations under WASM and exercises selected spreadsheet acquisition/output paths via Office.js and `BESHStat.Excel.Common`. It deliberately remains separate from the production-oriented [`BESHStat.OfficeAddin`](../BESHStat.OfficeAddin/README.md).

This project is **not** a released Excel Online/Mac add-in and does not supply the main production-oriented Ribbon or Options UI. It is useful for catching WebAssembly runtime regressions and testing the original Office.js bridge independently of the newer host.

## Key files and behavior

- `Pages/Home.razor` presents the manual calculation/Office bridge probes.
- `wwwroot/js/officeBridge.js` contains the smoke bridge for selected range acquisition, host capability checks and supported output paths.
- `office-manifest.xml` is a **local development** manifest, normally pointing to `https://localhost:7131/`.
- `tests/*.test.cjs` and `package.json` hold dependency-free Node tests and syntax checks.

The bridge supports bounded typed cell snapshots and selected-area validation. It does not guarantee every workbook destination or unlimited-size import. It must report unsupported operations explicitly rather than guessing, and it must not claim Mac Excel validation based on a standalone browser run.

## Build and test

From the repository root with restored dependencies and the .NET 10 SDK/WASM workload:

```powershell
dotnet build BESHStat.WasmSmoke/BESHStat.WasmSmoke.csproj -c Debug --no-restore
dotnet test BESHStat.WasmSmoke/tests/Execution/Execution.Tests.csproj -c Debug --no-restore
cd BESHStat.WasmSmoke
npm test
```

Node's built-in test runner executes `.test.cjs` tests; these do not appear in MSTest Test Explorer. For manual Office testing, use the project's own HTTPS launch profile, trust its local certificate, sideload `office-manifest.xml` in a disposable workbook and verify explicit read/write actions. Keep this harness on **port 7131**, distinct from OfficeAddin's **7141**.

## Current regression scope and maintenance

Managed typed-contract checks use the current Core/Common project references and
the passive `portableOutputContracts.mjs` / `portableStatisticalContracts.mjs`
readers. Tests consume actual emitted fixtures and inspect types, bits, identities,
diagnostics and geometry without a host. See
[typed output contracts](../docs/architecture/typed-output-contracts.md), the
[typed-output fixture provenance](tests/fixtures/typed-output/README.md) and
[integer-token corpus](tests/fixtures/integer-tokens/README.md). The accepted
05.07 agreement and 05.08 scalar sample-size work reuses existing passive table
transport; event-only and explicit signed-zero values retain their typed meanings.
It introduces no new public method dispatch or chart renderer in this harness.

Keep this project intentionally small: WASM compatibility, bridge regressions
and interoperability experiments. The production-oriented four-tab workspace,
five registered public analysis IDs/ten handlers, persisted Options, read-only
builders and guarded table writers belong in `BESHStat.OfficeAddin`. Maintain
separate manifests/ports; run managed, Node and authorized browser/live-host
checks as distinct evidence populations. The next Office workflow (05.09) and
future chart rendering, Custom Functions and deployment remain separate roadmap
work.
