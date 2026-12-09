# Development validation

For the current five-project coverage, exact ignored-input preflight, serial
Debug/NoRestore setup, optional current-build fast profile and retirement rules,
see [managed test architecture](managed-test-architecture.md). That guide
qualifies retained failures and timing evidence; this page's older historical
receipts do not establish an all-green current census.

Core/Common remain `netstandard2.0`; portable MSTest projects run on `net10.0`.
The Windows host and legacy tests remain .NET Framework 4.8. WasmSmoke remains
an experimental smoke host and targets `net10.0`; installers retain their targets.

## Reproducing validation from a checkout

Prerequisites: .NET 10 SDK/runtime for portable tests and WasmSmoke,
Node 20+ for JS tests, and Python 3.10+ with PyYAML for generators and Python tests.
WASM uses matching stable 10.0.13 WebAssembly/DevServer packages and a compatible
WASM workload. MSTest 3.6.4 and Microsoft.NET.Test.Sdk 17.12.0 are retained;
both modern suites pass on .NET 10. See the separate
[migration validation](dotnet-10-migration.md) and
[batch 01.09 adapter notes](batch-01-09-acquisition-adapters.md).
The [batch 01.10 quota notes](batch-01-10-large-range-acquisition.md) document
bounded opt-in acquisition, deterministic chunk fixtures and separate manual
large-range/cancellation checks; live Office acceptance remains manual.
Windows legacy builds require VS 2022 or 2026, the .NET Framework 4.8 targeting
pack and the existing `packages.config` packages restored. The script does not
install Python packages, workloads, Visual Studio or legacy packages.

```powershell
# Existing default and TRX paths are preserved.
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/verify-beshstatng.ps1

# Optional checks; specify an executable path, not a command plus arguments.
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/verify-beshstatng.ps1 -Python -PythonExe C:\Python311\python.exe -Js -Wasm
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/verify-beshstatng.ps1 -Legacy -VisualStudio 2026 -PythonExe C:\Python311\python.exe
```

`-Python` runs the frozen Stage 3.04 inventory check, authored method validator,
generated metadata `--check`, retired-helper audit, Windows tooling unittests,
MkDocs/UDF documentation unittests and Python discovery regression tests.
The generated metadata check does not rewrite its VB output. Python tests use
temporary directories for negative cases and help/UDF generation.

`Core.trx`, `Common.trx` and optional `Legacy.trx` retain their existing names in
`TestResults/Codex`. Repeated runs overwrite these reports. `-Wasm` builds only;
it does not demonstrate browser or Excel integration. `-Js` runs the existing
dependency-free mocked Office bridge tests.

## Python discovery and help generation

The shared `scripts/resolve-beshstatng-python.ps1` accepts an explicit `PythonExe`
(also inherited from the environment). Otherwise it probes `python`, `python3`,
then `py -3`, returning the actual interpreter path. It requires Python 3.10+
and an importable PyYAML, skips interactive Windows Store aliases, and fails with
an actionable message. An invalid explicit override fails without fallback.
No machine-specific interpreter location is stored in the project.

For direct MSBuild/Visual Studio use, set `/p:PythonExe=...` or the `PythonExe`
environment variable before starting Visual Studio. The existing Windows
`GenerateHelpLinks` target still generates `HelpLinks.vb` and `HelpContext.vb`
before build using the authored `methods.yml`. Both VS toolchains use Windows
PowerShell for discovery. Paths containing spaces must be quoted at the caller.

## Source files exposed by narrow Git exceptions

Only `docs/architecture/*.md`, the three named Stage 3.04 inventory CSVs, the
two named manual-smoke CSVs, `tools/verify_stage304_inventory.py`, and the seven
named files in `BESHstatNG/tools` and its tests are exposed. These preserve
existing batch contracts, frozen compatibility inputs, generator dependencies
and regression tooling. Other ignored docs/tools content stays ignored.
`__pycache__`, bytecode and local Python environments remain ignored. Existing
previously tracked artifacts are not removed by this infrastructure change.

## Legacy generation and pre-push review

Before legacy validation, preserve byte-for-byte copies of
`BESHstatNG/Generated/VersionAttributes.vb`, `BESHstatNG/src/Help/HelpLinks.vb`
and `BESHstatNG/src/Help/HelpContext.vb`, including any user edits. The Windows
build regenerates these files. Record its diff and preserve generated copies
under ignored `TestResults` before restoring only files that this run changed
from their captured state. Never use a broad reset or discard unrelated edits.
Debug validation does not invoke the PreRelease signing routine.

`.githooks/pre-push` is an optional Git for Windows hook which runs only the
default portable checks and blocks pushes on failure. Merely tracking it does
not activate it: `core.hooksPath` must be configured separately. This change
does not enable the hook, change Git ownership exceptions or push anything.
Python/JS/WASM/legacy coverage must be requested through the verification script.

Manual checks remain separate: Windows Ribbon ANOVA/Kruskal output to current
and new worksheets; Office/WASM selected-range analysis to a new worksheet.
No live Excel, installer or publishing workflow is launched by these checks.

## Active test contracts and complete censuses

See [active test contracts](active-test-contract-review.md) and its fixed retirement
map. A complete review includes all five actual managed assemblies, executed
parameter rows and the three legacy performance cases; no category filter is
implicit. Preserve every raw failure/attempt and separate historical campaigns
from active collection. Help/Python subtest and Node results have separate
censuses. A failing wrapper is fail-fast: execute only the missing remaining
suites rather than repeat a completed red suite.

For the 04A.80 owner review, use the installed Debug/NoRestore policy and exact
private run receipts. The root and standalone legacy solutions build under the
authenticated private-config/packaging/sign/debug-launch/BuildDate omissions;
these omit no additional active tests. Production framework and source contracts
remain unchanged. A reviewed local commit receives one complete final managed
run plus full Help/tooling/Node checks. Existing failures are not suppressed and
a reduced failure count is not evidence of scientific acceptance.

## MCP numerical performance verification

See [Dunnett/Hsu execution](mcp-numerical-performance.md) for exact keys, bounds,
budget bypass, telemetry and process-level fallback. Measure actual Debug
Core/Common owners and both net10/net48 consumers. Freeze original assemblies
privately; retain their source/compiler/runtime hashes. Serialize builds,
profiling and timing. Record load, warmups, deadlines and every failed attempt.

The private 04A.76 delivery contains compiler commands, frozen inputs/protocol,
raw samples, named-field comparisons and independent R/Python results. A timeout
has no finite speed factor. Cache payload bounds are not measured CLR heap
sizes. Unsupported net48 allocation metrics remain unavailable. Same-object
transport fidelity differs from separately calculated outputs and telemetry;
immutable fixtures are never reblessed for a changed stopwatch/work cell.

Run the Debug/NoRestore wrapper and remaining five-project suites after a
retained-failure fail-fast exit. Reconcile all identities and failure messages;
historical outcomes are not fresh executions. Native owner checks remain
separate from managed adapters and passive Node tests.

## Games-Howell correction verification

See [bounded GH computation](games-howell-numerics.md). Compare all15 ordinary
pairs independently at.05/.03; retain original500k probability and accuracy
requirements. Test forced explicit limits, larger unequal unavailable/cancelled
cases and repeated successful/failed calls. GUI method-only status must preserve
all independent selected results while exposing no GH partial/stale chart.
Worksheet GH/ALL/BOTH shapes, selectors and unsupported rejection remain exact.

The correction uses an isolated worktree; preserve owner-root outputs and source.
Existing reference DLLs are historical observations, not fresh pre-edit builds.
Final committed Debug/NoRestore five-project validation reconciles all25,892
reviewed76 identities (25,633PASS/259retainedFAIL) plus new tests. Raw relocated
source paths in stack traces are retained and explicitly distinguished from
changed failure messages or unexplained frames. No test retirement or broader
83-87 repair is part of this supplement. Native checks remain owner pending.

## Games-Howell scalability validation

The performance supplement enters at accepted correction d543 and its reconciled
25,944 identities / 259 retained failures. Require a fresh complete five-project
census for the new shared numerical path; do not label carried historical runs
fresh or repair unrelated 83-87 failures. Link the scalability tests/helper once
to legacy; keep direct Core, Common mapping and actual Windows adapter coverage.

Before a separate-worktree build or census, verify the approved 437 ignored input
plan (6,002,676 bytes; SHA256
`942b8a203a5b4200369023f2432d3cf8afa12d5f25d9b9031c937ec26328b270`).
Copy only genuinely existing missing approved inputs with their exact hashes;
never regenerate/promote goldens or turn missing-input failures into product
claims. Preserve physical DNA/Ribbon CRLF, canonical methods.yml LF/no BOM/final
LF, all five metadata checksums and the Common namespace/source provenance guard.

Freeze original/candidate Debug assemblies, independent references and case
definitions. Serialize builds, oracle work and timings. Separate original
unavailable, original-law diagnostic, optimized cold, density-cache-off and
repeated changed-mean scopes. Keep all raw samples, excluded warmups, failures,
work/CPU/allocations and reference uncertainty; unavailable has no speed factor.
See [GH architecture](games-howell-numerics.md) for the original-route switch,
unchanged budgets and the existing 6000-point chart limit. Full statistical
availability and automatic native chart allocation are separate contracts.

The 04A.87 backlog must review reproducible ignored-input preflight and narrowly
authenticated source-provenance guard transitions. No deduplication, test
retirement or broad source-hash bypass is authorized in this supplement.
