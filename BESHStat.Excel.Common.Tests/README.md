# BESHStat.Excel.Common.Tests — shared contract and workflow tests

This **.NET 10 MSTest** project validates [`BESHStat.Excel.Common`](../BESHStat.Excel.Common/README.md) without using a real Excel workbook. It protects the shared boundary used by both the Windows and Office.js hosts.

Tests cover typed range/cell and host-identity contracts, date/error/missing policies, numeric/categorical/longitudinal/model/SPC/PSM parsers, stable method metadata, analysis-handler dispatch, statistical workflow assembly, output formatting/layout/targets, safe-write contracts, settings, diagnostics, faults, cancellation and lifecycle safeguards. Approved regression snapshots live under `TestData/Stage304/` and related fixture folders.

## Run and selective-parallel policy

From the repository root with the .NET 10 SDK and already restored packages:

```powershell
# Standalone Common: serial / reference-capture profile
dotnet test BESHStat.Excel.Common.Tests/BESHStat.Excel.Common.Tests.vbproj -c Debug --no-restore --settings BESHStat.Excel.Common.Tests/test.common.serial.runsettings

# Standalone Common: reviewed selective-parallel profile
dotnet test BESHStat.Excel.Common.Tests/BESHStat.Excel.Common.Tests.vbproj -c Debug --no-restore --settings BESHStat.Excel.Common.Tests/test.common.parallel.runsettings
```

The current snapshot includes `src/CommonParallelTestPolicy.vb`, with 30 reviewed classes eligible for class-level parallel execution (five workers in the parallel runsettings). The `CommonParallelPolicyTests` guard requires every other class to be explicitly serial and checks protected method-level exclusions. Reference-capture variables and shared-state/timing-sensitive work require the serial profile. `SampleSizeScalarFrameworkTests` and `AgreementProtocolTests` remain explicitly serial. Do not link the standalone Common policy into Legacy or Core; each test assembly has its own policy.

## Current regression coverage

- Shared analysis dispatch and supplements for the five registered Office methods; actual result types, p-value flags and output-consent semantics.
- Numeric observation Ignore/Warn/Error policies, physical-row/column identity and missing-value handling; explicit refusals for incompatible roles and stale captures.
- Blocked/subject and categorical preparation, including count-versus-pair provenance and eligible data layouts.
- Six agreement families with source-role membership, immutable fit/report binding and neutral geometry; rejection of contradictory input/metadata.
- All 13 range-free sample-size variants, validation/omission, allocation and rounding, optional Cox enrollment, exact ICC repetitions and immutable text/table output.
- Historical typed wire fixtures, actual producer/reader paths, signed-zero and numeric-token controls; no fictitious native rendering.

Test positive and negative contracts independently. Keep golden bytes, test identities and tolerances unchanged unless a reviewed numerical or contract change warrants a versioned successor. The remaining 13 failures (Cox, binomial, MMRM Toeplitz and GLM) are retained comparison failures, not a sample-size regression. Preserve nonzero command exits. A focused rerun does not replace a full census.

These tests check shared semantics only. Actual Office.js request ordering, native Excel charting and workbook mutation require their own adapter and live-host checks.
