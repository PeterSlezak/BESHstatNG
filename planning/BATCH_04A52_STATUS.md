# 04A.52 — Friedman–Nemenyi CD diagram and mean-rank plot

Software implementation checkpoint for owner review, 27 November 2026.
No owner acceptance, native/golden/phase acceptance or release is asserted.
04A.53 is not started. The master plan and its original 226 batch IDs are unchanged.

## Baseline and authorization

Actual root: `C:\Users\peter\source\repos\BESHstatNG`. Entry was clean `main`
at reviewed 04A.51 `ec131a4d770ed9b6298e56151fdd59571d65efe9`, parent
`301d47e4c1c615c4fda40f02b24c3872f8ec5bfe`; no additional owner commits.
Read root `AGENTS.md` and live master plan, including 04A.52 dependencies
04A.51/04A.34 and the earlier neutral geometry/Excel renderer charter.
Owner's explicit 04A.52 direction supersedes historical sequencing restrictions,
without discharging scientific/native gates. Created normal local `04A.52`
from verified main; main and 04A.49/50/51 refs are retained. The feature commit,
physical/blob identities, clean activation and unchanged refs are authenticated
in the external delivery receipts, avoiding a self-referential commit hash here.

## Implementation and limits

- Common `FriedmanReportPolicy.Prepare` exposes one immutable Nemenyi result,
  its tables and requested specs. Existing `Create` and `CreateWithNemenyi`
  behavior/signatures and old GUI seam remain compatible. Global alpha is
  captured once in actual `RunFriedman`; no second fit, ranking or probability
  evaluation occurs in chart paths. Core inference/distributions are unchanged.
- Version-1 copy-safe DataContract `FriedmanPlotSpec52` retains exact ranks,
  ordinal identities, source status/diagnostics, alpha/CD, same-scale extended
  ruler domain and maximal pairwise non-rejection groups. It validates stored
  `Reject` graph soundness, maximality and complete coverage; inconsistent
  contiguous representations are explicitly unavailable. Separate lanes retain
  overlapping groups; coincident groups use a diamond without rank jitter.
  Snapshot fingerprints use invariant IEEE bits across net48/net10.
- Shared `FriedmanPlotScene52` produces measured vector instructions for both
  SVG and Excel, reusing 04A.34 MapX/OrdinalY geometry. Labels include ordinals
  and separate rows. CD is a comparison ruler, never a CI; ticks remain 1..k
  even when CD exceeds k−1. Mean-rank dots have no trend line/error intervals.
- Actual Windows form has two independent initially unchecked Friedman-only
  controls. Both off retains old tables/optional box behavior. The actual
  vector surface creates requested charts after successful write/overwrite,
  below all tables at the output origin, gap 24 points, optional box last.
  Resize redraws/reflows owned charts. Failed/cancelled transactions delete
  only new objects; pre-existing user charts are not enumerated or removed.
  The box ownership callback is scoped and absent for every legacy caller.
- Portable layout covers 3–200 treatments, bounded at 16000×12000 points.
  Excel initial drawings require ≤60 treatments and ≤6000 points per dimension.
  Larger/invalid drawings have an explicit diagnostic; no labels/groups are
  silently dropped, and inference admission is unchanged. Native font/layout,
  resize/close event behavior and performance remain manual NOT_RUN limits.

## Focused Debug evidence

External bounded evidence: `%TEMP%\BESHStatNG-04A52-20261127`.
No private app.config/settings or `.vs`/`.vibe` contents were read/copied.
The byte-authenticated existing omission target was used for Windows builds.
Installed .NET 10/VS2026/Python and cached dependencies only; no network restore,
installation, framework/package change, packaging, signing or native execution.

| Execution | Actual final results / exit |
|---|---|
| Pre-edit focused wrapper | Core 123, Common 79, Windows 93 PASS; exit 0 |
| Final focused wrapper, Debug/net48 host+test compile | Core 123, Common 98, Windows 108 PASS (329/329); exit 0 |
| New tests discovered | Common 19 and Windows 15 cases PASS (34); included above |
| Additional Common UDF/style/layout guards | 98 PASS / 2 inherited FAIL; exit 1 |
| Final distinct managed IDs, no repeat counting | 427 PASS / 2 inherited FAIL, 429 total |
| Isolated baseline ANOVA layout check | 5 PASS / identical inherited FAIL; exit 1, excluded from final distinct count |
| Seven legacy captures | Exact 28 stats, 252 MCP cells, 406 report cells, shapes/types/IEEE bits/format metadata |
| Twelve typed Nemenyi captures (.05/.01) | All 48 pairs, source fields/diagnostics/decisions exactly unchanged; timing excluded |
| Independent standard-library Python oracle | 22 actual typed inference/spec/SVG captures PASS; exit 0 |
| Actual managed Windows recording vs portable scene | Exact shared source fingerprint, alpha/CD/ranks, 75 primitives/styles and 3 container placements; exit 0 |
| Catalog/generators/UDF-docs checks | All five checks exit 0; metadata/catalog/Help metadata 20 tests PASS |
| Strict MkDocs latest and v1.2.6.0 | Both exit 0; affected links/downloads checked |
| Help test discovery | 27 PASS / 4 inherited FAIL, 31 total; exit 1 |

Focused wrapper:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/verify-beshstatng.ps1 `
  -Legacy -VisualStudio 2026 -Configuration Debug -NoRestore `
  -TestFilter 'FullyQualifiedName~Friedman|FullyQualifiedName~NonparametricReferenceTests|FullyQualifiedName~PairedBlockPolicyTests|FullyQualifiedName~PairedBlockAdapterTests|FullyQualifiedName~Graphics34AdapterTests|FullyQualifiedName~Graphics34Tests|FullyQualifiedName~Graphics34CompletionPolicyTests' `
  -ResultsDirectory <external-task>/logs/final `
  -PythonExe C:/Users/peter/Desktop/WPy64-31470/python/python.exe `
  -LegacyBuildArguments @('/p:BuildDate=2026-11-27','/p:RunExcelDnaPack=false',
    '/p:ExcelDnaCreate32BitAddIn=false','/p:ExcelDnaCreate64BitAddIn=false',
    '/p:RunExcelDnaSetDebuggerOptions=false','/p:PostBuildEvent=',
    '/p:CustomBeforeMicrosoftCommonTargets=<external-task>/omit-private.targets','/v:minimal')
```

The final wrapper script, raw expanded child commands, exits and project-qualified
TRX test IDs are in the private delivery. Independent maximal-clique enumeration
uses exhaustive subsets for k≤10; k=200 checks every group/pair and every possible
one-vertex extension. It does not reproduce the production sliding-window algorithm.
Boundary/equality/adjacent representable contrasts, p/CD disagreement, missing
blocks, equal aggregate vs all-tied ranks, mixed ties, shuffled identities,
duplicate/blank/long/Unicode labels, CD beyond axis span and malformed/unavailable
snapshots are covered. All four option masks, optional sections, non-default
origin, repeat runs, failure/cancellation/decline and resize stack are recorded.
The accepted 04A.51 numerical distribution campaign was not repeated.

Inherited managed failures remain FAIL:

- `UdfPreparation38Tests.ScalarChoicesRetainTruncationAndDistinctBooleanRules`:
  `Assert.IsTrue failed.` Exact prior 04A.51 identity/message retained.
- `OutputLayoutPlannerTests.AcceptedGoldenDocuments_KeepSemanticMetadataAndLegacyFactoryWhileAddingLayout("anova-all-posthoc")`:
  old fixture expects envelope R6C3:R33C11 / last table 5×6; actual baseline and
  feature both R6C3:R34C11 / 6×6. Reproduced using baseline Common blobs linked
  to unchanged Core/tests/fixtures in bounded external projects, without checkout
  changes. Exact assertion messages match. No unrelated expectation was edited.

Inherited Help failures retain exact IDs/assertions: 272 vs 274 exports, 268 vs
274 exports, 13 vs 14 pages, absent explicit violin `Checked=False` designer
guard. The affected Friedman wiring guard was updated only for the actual new
single-preparation route; old numerical/shape expectations are unchanged.
Historical ROC/scatter and other preservation records remain retained, not
rerun or repaired. No blanket suite PASS is claimed.

## Code-to-docs crosswalk

| Code / contract | Actual updated documentation / verification |
|---|---|
| Shared preparation, spec/groups, axes, ruler, diagnostics | Friedman method page; implementation-notes; data-selection |
| Two unchecked controls, Excel placement/cleanup/limits | Friedman method Options/availability; What's New; implementation-notes |
| Four/mixed existing downloads, five-treatment overlap | Reused 04A.51 CSVs; new `friedman-cd-five.csv`; expected bars at .05/.01 |
| Same measured scene for SVG/Excel | Actual five-CD/four-mean SVG schematics; executable geometry snapshots and oracle |
| Authored method description | methods.yml; regenerated Common metadata, Windows HelpContext/HelpLinks, help-routes.mjs |
| UDF/locale contracts | Existing exports/spills and inference unchanged; no new localization authority or options registry affected; invariant/sk-SK tests |

## Native/manual checklist — every item NOT_RUN

- Four treatments at .05/.01; both off, CD alone, mean alone, both on.
- Mixed/overlapping groups, ties/duplicate labels, strict-boundary interpretation,
  ruler scale and existing inference/table comparison to worked examples.
- Descriptives/box combinations and non-default output origin; resize, repeat
  execution, cancellation/failure and cleanup without deleting user charts.
- Unavailable/all-tied cases and actual Help navigation.
- Native Excel/COM/UIA/RefEdit, screenshots, browser/WASM, Mac/Online and Release.

## Retained restrictions

`04A48_STOPPED_BY_OWNER_INCOMPLETE`; C2 UNMET; C3 UNAPPROVED/NOT_GOLDEN;
S0/S1 UNPROVEN; S2 DENY; MayRunNative=False;
N1/N2 NOT_RELEASED_NOT_EXECUTED. No campaigns, ballots, reconciliation or
restricted controls reopened. No merge, push, release or owner acceptance.

## Generated-metadata reproducibility correction

Owner-authorized bounded follow-up to reviewed feature commit
`b723aa52449365a3a5efb9d41053e06b980e2014`. The physical methods.yml used CRLF,
so its generated checksum differed from the unchanged canonical LF blob.
Restored exact committed LF bytes for methods.yml, geometry.json and the form
designer; these physical normalizations introduce no tracked content changes.
Normal generators changed only five hash occurrences in four generated files:
canonical SHA-256 `a91ba44e3a51fc138759bd53f19967f6d1e2433830abddc0a6ae2d8612828d06`
replaces CRLF SHA-256 `c683cc476fa4d4fb865afa504675d9661cc483cb9158710c4bc462517ddd8924`.
The metadata blob, generator algorithms, attributes, chart/UI and inference
semantics remain unchanged. Only those four artifacts and this appended note
are included in the additive local correction commit on 04A.52.

From actual LF source: catalog and four generation/UDF-doc checks PASS; affected
metadata/catalog/Help metadata tests 20 PASS; strict latest and v1.2.6.0 MkDocs
builds PASS. Help remains 27 PASS / 4 inherited FAIL (same IDs/assertions above).
Successor-blob readback, repeated read-only checks, all 32 feature physical/blob
identities and compact command/EOL/hash receipts are in the private correction
delivery. Prior managed/geometry/legacy results above are historical, not rerun.
No executable algorithm changes, native/Release run, new acceptance or gate
promotion. All retained restrictions above remain binding.
