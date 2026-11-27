# 04A.50 — Friedman tie-aware Sum Rank — 27 November 2026

04A.50 software implementation and focused verification are complete for owner
software review only. Exact local commit, active-checkout and archive receipts
are supplied outside Git. No owner acceptance, phase exit or release is claimed.
Only this batch is authorized; 04A.51 and later work is not performed.

## Authority and baseline

The actual repository is `C:/Users/peter/source/repos/BESHstatNG`. Preflight found
clean `main` at `5e4a9cc331d2b76f4c0e89a07344bef724fcbe3b`, one worktree,
no untracked files and no existing `04A.50`. `main` contains reviewed 04A.49
`9ebcd48cd3ae23db1ee48e4556d114a140cb4ba0` and inherited Help commit
`a88c7ceea6f5d512ff7d72f9695e9692f0af5862`. The two subsequent owner commits
are `639c36d050ec54d1e4fba28b5edca8ddb1737618` (violin designer) and
`5e4a9cc331d2b76f4c0e89a07344bef724fcbe3b` (What's New). Their changes are
compatible with this additive Friedman report. `04A.50` was created from that
verified `main`; this task does not advance `main` or change `04A.49`.

The live master plan and root `AGENTS.md` were inspected. Its original **226**
batch IDs and charter remain unchanged. The current owner request supersedes
the obsolete sequencing blocker for 04A.50, preserving
`04A48_STOPPED_BY_OWNER_INCOMPLETE`. No historical reconciliation or Campaign 15.

Git initially rejected the sandbox account's ownership. Owner-context Git was
used through normal approval, without changing safe.directory or global config.
Root ignore rules protect `.vs`, `.vibe`, local evidence, caches and build output.
No protected contents or private configuration were read/copied. Authored Help
paths under the blanket directory exclusions and the two new downloadable CSVs
require explicit force-add under existing ignore rules; no ignore policy is
changed. Text follows existing LF Git attributes.

## Implementation and contracts

- Core `nonparametric.Friedman.SumRanks` returns a copy of the existing rank
  accumulator, in treatment order, after a completed finite nonempty calculation.
  Each block uses ascending average ranks for ties. Existing mean-rank arithmetic,
  inference and Conover/Dunn calculations retain their original order and values.
- The existing report builder actually lives in Core, not Common. Its treatment
  table alone grows from two to three columns: `Group | Mean Rank | Sum Rank`.
  Common `FriedmanReportPolicy.Create` is the shared typed report entry point used
  by Windows `RunFriedman` and the existing Common MCP preparation path.
- `MeanRanks` is private in this baseline; its report remains unchanged. No public
  MeanRanks API is invented. New numeric sums are never strings or rounded means.
  SumRanks is Nothing before compute, after a failed compute, or for empty or
  nonfinite direct input; new report cells are blank when unavailable.
- Windows retains complete-block admission, dynamic widths, row placement,
  optional following sections, writer styles, alpha, and repeated execution.
  All-tied finite blocks have meaningful rank summaries while legacy NaN
  inference remains unavailable. Direct Core accepts some degenerate/nonfinite
  matrices without rejection; those inherited inference behaviors are preserved.
  GUI admission permits one complete block; the scalar UDF requires two. Neither
  policy is changed. Production Common calls create fresh instances.
- Scalar UDFs remain numeric. MCP exports still select tables 2/3 (zero based),
  retaining four columns, existing marked p-value display text and spill shapes.
  No new export, option, inference method or host dependency. Core/Common remain
  `netstandard2.0`; Windows remains `net48` with unchanged packaging definitions.

## Verification

All executions were Debug only, using installed .NET 10, VS2026 MSBuild/VSTest
and installed Python. Existing cached dependencies sufficed; the temporary probe
used an empty local NuGet source with audit disabled. No network/package install.
The external omission target removes app.config and Settings items before config
discovery/compilation; packaging, debugger setup and post-build signing are disabled
through MSBuild properties. The baseline BuildDate is retained; generated version
metadata has no canonical Git change. No native Excel was started.

Baseline captures: Core 8 PASS; Common 95 PASS / 1 FAIL; Windows paired adapter
15 PASS. Frozen `TestData/Friedman50/legacy.tsv` captures seven representative
pre-change cases, including all-tied, one-block, empty and nonfinite direct input.

Final focused command uses the existing wrapper, extended with optional filters,
no-restore, external result directory and legacy build arguments. Defaults remain
unchanged. The exact invocation and omission target accompany the private ZIP:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/verify-beshstatng.ps1 `
  -Legacy -VisualStudio 2026 -Configuration Debug -NoRestore `
  -TestFilter 'FullyQualifiedName~Friedman|FullyQualifiedName~NonparametricReferenceTests|FullyQualifiedName~PairedBlockPolicyTests|FullyQualifiedName~PairedBlockAdapterTests' `
  -ResultsDirectory <external-results> -PythonExe <installed-python> `
  -LegacyBuildArguments <configuration-omission-and-packaging-disabled-properties>
```

| Final verification | Outcome |
|---|---|
| Focused wrapper, including real net48 host/test compilation | exit 0: Core **18/18**, Common **66/66**, Windows **20/20** PASS |
| Expanded Common baseline comparison (`dotnet test -c Debug --no-restore`, PairedBlockPolicy/UdfPreparation38/FriedmanReport50 filters) | exit 1: **112 PASS / 1 inherited FAIL / 113** |
| New managed cases within those totals | **31 PASS**: Core 10, Common 17, Windows 4 |
| Frozen pre/post comparison | **28 statistics, 252 MCP cells, 378 old report cells**, 28 table shapes/metadata, all identical at IEEE bit/type/string level after mapping the added column |
| `python -B scripts/friedman-sum-ranks50-reference.py` | exit 0; explicit average-tie ranks, sums `[8.5,8,7.5]`, means `[2.125,2,1.875]`, total 24; missing-block sums `[6,5.5,6.5]`, total 18 |
| Catalog, analysis metadata, Help links, resolver routes, UDF docs `--check` | all exit 0 |
| Metadata/catalog/Help metadata unit tests | **3 + 12 + 5 PASS**, all exit 0 |
| Strict MkDocs latest and v1.2.6.0 builds | both exit 0 |
| Full affected Help tooling tests | exit 1: **22 PASS / 4 inherited FAIL / 26**, including **3 new PASS** |

Do not add repeated wrapper/subset executions to expanded totals. The unique
managed final selection is **150 PASS / 1 inherited FAIL / 151**. Test discovery,
individual IDs, raw TRX, exact commands/exits and baseline comparison receipts
are outside Git. Earlier compile/assertion development attempts are not counted
as additional final cases.

Inherited Common FAIL is
`UdfPreparation38Tests.ScalarChoicesRetainTruncationAndDistinctBooleanRules`:
`Assert.IsTrue failed.` Its exact identity/message matches baseline. Four Help
FAILs also retain baseline identities/assertions: stale 272/274 export count,
268/274 export count, 13/14 page count, and the expected explicit violin-designer
`.Checked = False` assignment absent after the owner's designer commit. No test
or tolerance is weakened. Historical ROC/scatter and other retained C5/C11/C12/C14
failures remain FAIL and are not rerun or repaired here.

## Code-to-documentation crosswalk

| Code/report surface | Same-batch documentation |
|---|---|
| Core SumRanks, ties, admitted-block denominator, unavailable inference | `docs/methods/friedman-test.md`, worked tied/missing tables and two downloadable CSVs |
| Common report and Windows default output | Friedman output description; `docs/data-selection.md` worked tutorial; `docs/implementation-notes.md` |
| Method description | canonical `docs/_meta/methods.yml`, generated Common metadata, HelpLinks/HelpContext and resolver checksum headers |
| Release/platform scope | `docs/whats-new.md`, Friedman limitations and implementation availability notes |

There is no new UI option or localized resource key; existing English report
headers are extended consistently. No option metadata or localization change is
needed. UDF source/contracts are unchanged and canonical UDF documentation checks
pass without regenerated UDF pages. Existing screenshots predate the column and
are explicitly identified as such; no new screenshot is fabricated.

## Retained gates and manual checks

C2 **UNMET**; C3 **UNAPPROVED/NOT_GOLDEN**; S0/S1 **UNPROVEN**; S2 **DENY**;
**MayRunNative=False**; N1/N2 **NOT_RELEASED_NOT_EXECUTED**. Historical scientific
and preservation records remain binding and are not reopened.

Manual checklist — all **NOT_RUN**, pending separate native authorization:

1. Run Friedman on 3+ matched groups; compare both rank summaries to within-row
   worksheet average ranks with ties and the missing-block variant.
2. Confirm old inference and following Conover/Dunn/descriptive/plot sections,
   three-column treatment table, output offsets, and repeated output cleanup.
3. Open updated Help and its downloadable examples.

Native Excel/COM/UIA/RefEdit, screenshots, manual Help navigation, browser/WASM,
Release, installers, deployment and publication are **NOT_RUN**. No merge/push.
