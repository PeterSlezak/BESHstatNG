# 04A.68 — Portable detrended normal Q–Q residuals and neutral specification

**Status: READY_FOR_04A68_SOFTWARE_OWNER_REVIEW** (no formal owner acceptance claimed).
Branch `vibe/04A-68`, created from the unchanged local `main` (`a164d8a2`) in a clean
linked worktree; the pre-existing dirty `04A.59-61` checkout was left untouched (no
stash/reset/checkout of dirty work). One local feature commit on the branch only; no
merge, no push, no main change.

## What was implemented (portable Core/Common only, netstandard2.0)

- `BESHStat.Core/src/Graphics/DetrendedNormalPlot68.vb` — derives a detrended snapshot
  from one existing `NormalPlotSeriesData` snapshot (`Build`) or via the convenience
  `Compute(values, scoreMethod, lineMethod)` which calls the existing
  `NormalPlotSeriesData.Compute` exactly once. Fixed convention: ordinary axes kept
  (X = sorted observed value, Y = normal score); for the stored 2×2 endpoints
  (rows = endpoints, columns = X/Y) `yRef(x) = y0 + (y1-y0)*(x-x0)/(x1-x0)` and
  `delta(x) = y - yRef(x)`, the vertical difference in normal-score units. Endpoints
  reuse the stored reference y exactly. One slot per observation; `SortedToSource` /
  `SourceToSorted` passed through unchanged; every getter copies. All nine legacy
  score/line combinations (`Blom`/`Rankit`/`Van Der Waerden` × `SPSS`/`OLS`/`R`,
  case-sensitive) are supported. Conservative new-feature-only availability policy:
  missing/incomplete snapshot, unknown methods, missing/mismatched score vector,
  invalid 2×2 endpoints, fewer than two distinct observed X values, non-finite
  coordinates, invalid span, observations outside the reference domain, or
  non-representable interpolation/delta all yield `Available = False` with an explicit
  diagnostic and empty vectors — never a partial series, extrapolation, clamp or
  invented values. Zero and all-zero residual series remain available.
- `BESHStat.Excel.Common/src/Analysis/DetrendedNormalPlotSpec68.vb` — neutral typed
  spec built from the same Core result with no second computation: observed X/delta
  points, score/line labels, available/diagnostic state, exact source observation
  ordinals (`SortedToSource` preserved; no physical row invented), explicit
  zero-reference line `{minX, maxX}` × `{0, 0}`, unambiguous chart/axis text, and
  `PointOrder(groups, groupOrdinal)` reusing only the existing
  `OrderedPlotGroups.PointOrder` seam for actual source matching. No Excel option,
  Office dispatch, serialization contract or UI capability was added; 04A.69 is not
  implemented.

No existing Core score/reference computation, Windows source, UDFs, public legacy
APIs, project targets or historical fixtures were modified; SDK-style projects pick
up the four new files automatically.

## Checks actually executed (Debug, --no-restore, focused filter)

Baseline (pre-edit): Core `Graphics31NormalPlotTests` 13/13 PASS; Common
`Graphics31SourceIdentityTests` 3/3 PASS. Final (post-edit, same filter plus the new
classes): Core 28/28 PASS (13 ordinary Q–Q unchanged + 15 new
`DetrendedNormalPlot68Tests`), Common 17/17 PASS (3 source-identity unchanged + 14 new
`DetrendedNormalPlotSpec68Tests`); TRX: `TestResults/vibe-04A68-baseline/{Core,Common}.trx`,
`TestResults/vibe-04A68-final/{Core,Common}.trx`. The repo wrapper
`scripts/verify-beshstatng.ps1` was NOT run because the managed approval denied the
`-ExecutionPolicy Bypass` invocation; the identical `dotnet test` commands were run
directly (`-c Debug --no-restore --filter ... --logger trx`), so no policy was bypassed
or changed. NOT_RUN: `-Legacy`, `-Wasm`, `-Js`, full Python campaign, Release, native
Excel/COM, mkdocs site builds (mkdocs not installed; no network installs performed).

Tests cover the exact linear example (sorted X = 1,2,3; endpoints (1,3),(3,7);
Y = 4,4,8 → deltas +1,−1,+1), endpoint exact reuse where the raw formula would round,
zero/all-zero residuals, all nine legacy combinations verified against the actual
existing line (bit-exact), unsorted/tied inputs with permutation and no-aliasing
proofs, signed-zero ties, and the full unavailable-diagnostic matrix (missing,
pre-score, mismatched, invalid 2×2, constant/singleton/empty, unknown/case-mismatched
methods, non-finite, invalid span, outside domain, overflow/unrepresentable).

## Documentation

- `BESHStatNG_Help_MkDocs/docs/methods/normal-plot.md` — new section “Portable
  detrended residual data (04A.68, unreleased)” with the fixed formula, the worked
  example above, the availability policy and the explicit statement that the Windows
  Normal Plot is unchanged and no dialog option/UDF/Office command exists (04A.69 UI
  not implemented).
- Canonical metadata entry `NormalPlot` in `docs/_meta/methods.yml` was inspected and
  **intentionally not changed**: no new option, checkbox, UDF or What's New claim of a
  shipped chart was added, so no truthful metadata correction was required and no
  checksum annotation changed. Decision recorded here. The existing deterministic
  generator checks (`generate_help_resolver_routes.py --check`,
  `validate_methods_catalog.py`, `generate_analysis_metadata.py --check`,
  `generate_help_links.py --check`) were run and pass; the Help unittest suite and a
  focused stdlib check of the new page/example were run with the installed uv-managed
  CPython + cached PyYAML (offline). Strict mkdocs latest/versioned builds are
  NOT_RUN (mkdocs not installed, no network).
- This status file is the batch record. The master plan is not modified by this batch.

## Limitations

- Renderer (04A.69), physical worksheet-row acquisition, and native/Windows chart
  regression remain future work; the spec deliberately exposes ordinals only.
- Extreme finite inputs that overflow the documented interpolation are reported
  unavailable rather than redesigned.
