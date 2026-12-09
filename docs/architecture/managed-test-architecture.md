# Managed test architecture and reproducible verification

This guide describes the test-only consolidation proposed in 04A.87. The full
five-project managed population remains authoritative. No existing test,
DataRow, provider case, runtime execution or unique assertion is retired by this
change. Shipping statistical algorithms, accepted numerical budgets, immutable
reference inputs and host contracts are unchanged.

## Source and fixture ownership

Core and Common production libraries retain `netstandard2.0`; modern tests use
`net10.0`, and the Windows host and Legacy tests retain .NET Framework 4.8.
Shared test source is deliberately compiled once in each necessary runtime.
That cross-runtime execution is coverage, not implementation duplication.

The entry inventory joins all 27,964 entry executions to 5,580 compiled/source
method groups. It records evaluated Compile/Link items, attributes, providers,
setup, calls, references and raw identity occurrences. The 75 pairs of matching
AST token bodies remain candidates for semantic review. Matching text alone
does not establish equivalent inputs, independent oracles, routes or ownership.
The historical audit's missing 68-name scan ledger remains an evidence gap;
the fresh current inventory has no unmapped method groups. Reconstructed Office
Roslyn analysis has 40 missing Razor-generated-type diagnostics, qualified by
the successful actual compiler inputs, compiled types and call evidence.

`OriginalNb2Data` owns fresh parsing of the unchanged original NB2 CSV. Each
call returns independent arrays. Existing row IDs, weights, offsets, line-count
guards, fitting calls and assertions remain with their tests. No fitted model
or mutable array is cached between tests. Cox reference rows are parsed once
per case rather than once per field; independent reference values and budgets
remain unchanged. Kaplan–Meier references load only for a nonempty result.

`ReferenceFixtureLines` reads a selected row from the large GEE reference TSV
without constructing strings for every preceding ASCII/LF row. It still scans
and validates the prefix. BOM, non-ASCII, CR and invalid/split UTF-8 input use
the original framework reader, preserving its encoding and error behavior.
Streams and buffers belong to each call. Every weighted GEE fitting and
reference assertion remains active; this is reference-reading work reduction,
not a solver or global cache change.

The normality, MCP, independent calibration, tiny-tail, actual preparation,
report, serialized-bit, culture, lifecycle, cancellation and host routes remain
distinct. The Hsu repeated-call candidate is left unchanged because its second
call guarantees a warm-cache route whose equivalence was not established.

## Identities and retirement decisions

Runtime-qualified identity includes project, TFM, assembly, class, method, raw
display and occurrence. Typed provider provenance is recorded separately.
Fifty Legacy executions in 25 null/empty display-collision groups receive
unambiguous prospective labels. Their typed input sets and multiplicities are
preserved. Historical raw occurrence numbers cannot be assigned retrospectively
to null or empty: that relationship remains `NOT_OBSERVABLE`. Modern attributes
and raw adapter names remain unchanged; their quoting differs from the public
Legacy formatter. All other Legacy display names retain the original fallback.

Moving helpers, retaining runtime-linked executions, reducing repeated parsing
within a case, and mapped display successors do not authorize retirement.
Removing any existing execution or unique assertion/route requires a separate
exact owner election. A proposal must name the full identity and typed input,
old clauses and oracle, real production route, replacement coverage proof,
runtime/culture/state boundaries, measured cost, risks and count effect. Until
elected, its status is `PROPOSED_NOT_APPLIED`. The review delivery includes
`RETIREMENT_PROPOSALS` even when empty. The 184 retained failures remain visible.

## Reproducible local setup

Use the installed VS2026 and SDK/runtime, cached dependencies, Debug and
NoRestore. Build serially with `/m:1`; do not overlap resource-heavy runs. Record
the actual interpreter, compiler, adapter, framework, assembly/reference hashes,
MVIDs, environment, commands, streams and child exits. This batch uses at most
eight Python workers and a 32 GiB working-resource ceiling. Put TEMP, TMP,
TMPDIR, results and generated review outputs in a fresh local review directory.
No package acquisition, native Office launch or Release workflow is implied.

The approved original provisioning plan pins 437 ignored inputs, 6,002,676
bytes, and SHA256
`942b8a203a5b4200369023f2432d3cf8afa12d5f25d9b9031c937ec26328b270`.
`scripts/protected_test_inputs.py` verifies that fixed authority and the genuine
source and destination bytes. Its default writes receipts only. A separately
authorized `--provision-missing` copies only exact missing members after saving
all pre-copy observations. Wrong existing bytes, wrong sources, unsafe paths,
reparse points, collisions and partial failures fail closed. Existing inputs
are never overwritten. Nothing generates or promotes goldens.

```powershell
& $PythonExe -B scripts/protected_test_inputs.py --plan $InputPlan --source-root $OriginalInputRoot --receipt-dir $NewReceiptDirectory
```

Supply actual local absolute paths; use a new receipt directory for every
attempt. Original `CANDIDATE` and `NOT_GOLDEN` qualifications remain in force.
The owner's ignore rules, VersionAttributes/BuildDate, physical DNA/Ribbon,
private configuration and historical deletions must be preserved. Only the
authenticated existing build omissions are permitted; they do not prove XLL
loadability.

## Full and optional fast verification

The existing script and its fail-fast behavior are unchanged. The required full
review command is:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/verify-beshstatng.ps1 -Configuration Debug -NoRestore -Legacy -VisualStudio 2026 -ResultsDirectory $ResultsDirectory -PythonExe $PythonExe
```

Build the root and standalone Legacy solutions, actual Legacy test project,
four modern test projects and existing modern consumers serially. If inherited
failures stop the wrapper, run each remaining full suite once with NoBuild and
NoRestore. Retain the actual nonzero exit. Count one complete population; do
not add focused runs, discovery, benchmarks or fast executions to that census.

The separate `scripts/run_managed_verification.py` defaults to an unfiltered
five-project **prebuilt** full profile. Without `--execute` it creates only a
`NOT_RUN` plan. A prebuilt run needs separate actual fresh build/source proof
before it can support owner review. The coordinator attempts all selected
projects and preserves nonzero child exits.

```powershell
& $PythonExe -B scripts/run_managed_verification.py --input-plan $InputPlan --original-input-root $OriginalInputRoot --settings $SerialSettings --results-directory $NewResultsDirectory
```

The opt-in `--profile fast --binding $CurrentBuildBinding` is a bounded
**current-build snapshot recheck**. It requires a genuine current full census,
all five pinned primary TRXs, exact source/provider and compiled-declaration
joins, assembly/reference pins, serial settings, input and policy authority.
It reparses primary TRXs and checks exact selection and actual execution
multiplicity. Binary, source, settings or policy drift requires a refreshed
complete snapshot; this tool does not discover a new untested build for free.

Fast includes all modern projects and a curated Legacy adapter/UDF, numerical,
lifecycle, derivative, ownership and geometry selection. Whole selected
providers retain their cases, including known failures. Every omitted identity
is `NOT_RUN_FAST_PROFILE`, including omitted failures. Fast is not a green
release gate, full-suite acceleration or scientific waiver. The exact current
selection/omission manifest and actual nonzero exits belong to each receipt.

Synthetic tool tests exercise unsafe/missing/different inputs, copy isolation,
selection drift, invalid profiles/frameworks, duplicate/missing cases, settings,
catalog/source binding and exit propagation. These are separate from managed
census additions and actual host execution.

## Timing and limits

Measure monotonic wall time separately for setup/build, discovery, each suite,
runner overhead and post-processing. Record process-tree CPU and working set
with the observer's sampling limits; summed TRX durations are not suite wall
time. Keep execution counts, runtime, settings, culture and input hashes
comparable. Repeated focused slices use three samples on each side and report
median, range, warm/cold conditions and actual work reduction.

The fresh entry full census is 27,964 = 27,780 PASS / 184 FAIL. Its execution
wall is 1,491.886 seconds. A disclosed Python bookkeeping overlap confounds late
Common/early Legacy timing, so that one full observation cannot establish a
causal full-suite speedup. Three exclusive quiet before slices each execute
391 Core, 42 Common and 433 Legacy cases; their median walls are 61.478,
2.328 and 82.037 seconds. Each uses fresh runner/JIT processes with an already
warmed filesystem; no cold-disk measurement is claimed. Final measured
comparisons and exact coverage accounting are recorded in the batch status and
private review receipts.

All accepted scientific limitations remain, including 120 GEE, 12 extended NB2
and 52 regression/survival/mixed retained failures. Native Excel/COM/UIA,
browser/WASM, Mac/Online, trim/AOT, signing, installer, deployment and release
remain `NOT_RUN`. The stopped 04A.48 dispositions and separate formal 04A.74
exit requirements are not discharged by managed test consolidation.

## Verified review result

`READY_FOR_04A87_SOFTWARE_OWNER_REVIEW`; separate owner review remains pending. The final full census is28050=27866PASS/184FAIL, with86passing additions and0missing/retired/skipped/outcome changes. Core/Legacy quiet focused median walls improve8.475%/8.118%; Common varies+.573%. Full-wall causality is not inferred. Actual declaration anchors4688/shared920/token candidates78 include three conditional-header pairs sharing common bodies; helper owners3to1 is the maintenance reduction. Fast executes16693cases with11357NOT_RUN and preserves its real nonzero exit.

Additional unfiltered historical Python discovery remains NOT PASS (666 tests;84FAIL348ERROR;432 raw blocks/419 method-lifecycle identities). All owning test sources are exact at accepted entry/final;316 FileNotFoundError observations reference114 missing paths outside437,113 owner-local files not copied. Posthoc unfiltered BASE-source reproduction is qualified593/83FAIL351ERROR/nonzero, with431 raw display/occurrence pairs,1093 exact named path operations,6 same-failed-filename clauses whose dumped project text changes only with authorized Compile registration, and explicitly named disposable-Git/omitted-input/2refused-read-only-command contexts. No blanket inherited/PASS/native/retirement claim. Mandatory five-managed/Node/Help/protected/new73 gates remain separately observed; no specific new87 regression is demonstrated.

See [batch status](../../planning/BATCH_04A87_STATUS.md) and the private exact coverage/performance/source/decision receipts. No shipping method metadata changed.
