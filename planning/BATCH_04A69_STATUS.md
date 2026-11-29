# 04A.69 — Windows detrended normal Q–Q plot option

**Status: READY_FOR_04A68_69_COMBINED_SOFTWARE_OWNER_REVIEW** (no formal owner acceptance claimed).

Branch `vibe/04A-68` in the linked worktree `BESHstatNG-04A68-wt`. Commits: 68 `51745e3e`
(reviewed ZIP SHA-256 `d80c847b…368052`, 54,436 bytes), then one additive 69 commit.
Base `a164d8a2` (local `main` at 68 time). During this session the shared `main` ref moved
to `4cad2229` (owner merged 04A.59–61 incl. `f5d687e7`; Codex works 04A.62–64 in the normal
checkout on branch `04A.62-64`). This branch was **not** rebased/merged onto the new main;
integration risks (shared UibyID/Designer/metadata/Help) are recorded for the later
owner-controlled combined merge.

## What was implemented (Windows net48, additive; portable 68 untouched)

- `BESHstatNG/src/Graphics/DetrendedNormalPlotChart69.vb` (new, registered in
  `BESHstatNG.vbproj`): `NormalPlotChartSelection69` (ordinary/detrended/descriptive
  selection + pre-destination validation), `DetrendedNormalPlotPlan69` (pure plan from the
  68 spec: marker-only X/delta series, zero line, titles, finite axis scales whose Y bounds
  always include zero and all deltas), `IDetrendedChartSurface69` (PIA-free recorder seam),
  `ExcelDetrendedChartSurface69` (native renderer: xlXYScatter, marker-only data series,
  two-point red zero-reference series, explicit anchor, owned `ChartObject` returned,
  incomplete creations deleted), and the guarded route `RenderDetrendedChart` (unavailable
  plan throws — never a false plot).
- `NormalPlot.vb`: added `DetrendedSpec()` / `DetrendedPlan()` (build the 68 spec **once**
  from the completed `PlotSeries()` snapshot after legacy `compute`/`computeRefLIne`; no
  second score/line computation), `addChartAt(ws,left,top)` (ordinary chart, explicit anchor,
  owned `ChartObject`; combined mode only) and `addDetrendedChart(ws,left,top)`. Public
  `addChart(ws)` ABI and body unchanged.
- `UibyID.Designer.vb`: new `grpCharts_NormalPlot` in `TabPage_OptionsNormalPlot` with
  `ckNormalPlot` (“Normal Q-Q Plot”, checked) and `ckDetrendedNormalPlot` (“Detrended
  Normal Q-Q Plot”, unchecked). No other Designer state touched.
- `UibyID.vb` `RunNormalPlot`: selection validated before destination creation (no output →
  explicit MsgBox, nothing created). Ordinary-only default path kept byte-identical. New
  detrended-enabled path: preflight overwrite consent first (decline ⇒ nothing
  created/written), create requested owned charts on the destination **before** any
  descriptive write (04A.59 v8 lesson), write the unchanged descriptive table, then move the
  same chart objects after the final report extent (post-AutoFit column, selected origin if
  no table, 24 pt stacking, ordinary-then-detrended per variable). Creation/write failures
  clean only newly owned provisional charts; unavailable detrended specs skip only that
  chart with a notice while other outputs are preserved. Legacy compute exceptions are not
  swallowed.
- `BESHStatNG.Test/src/Charts/Graphics69DetrendedAdapterTests.vb` (new, registered in
  `BESHStatNG.Tests.vbproj`): 13 tests — all nine score/line combos through the production
  Windows route vs the 68 spec and vs the actual stored line endpoints (bit-exact),
  recorder-surface render route + unavailable guard, axis bounds incl. zero for
  signed/all-zero/negative/positive residuals and the +1,−1,+1 example, selection
  validation, Designer defaults/containment.

## Verification actually executed (Debug; receipts in the review ZIP)

- Portable replay (unchanged 68): Core 28/28, Common 17/17 PASS (dotnet test, --no-restore,
  focused filter, TRX in ZIP).
- net48 build: MSBuild 18.11 (VS2026 Community) `BESHStatNG.Tests.vbproj` Debug, exit 0, with
  prior-receipt omissions (`RunExcelDnaPack=false`, `ExcelDnaCreate32/64BitAddIn=false`,
  `RunExcelDnaSetDebuggerOptions=false`, `PostBuildEvent=`, `BuildDate=2026-11-28`, plus a
  worktree-local `CustomAfterMicrosoftCommonTargets` that empties the help/version
  regeneration targets so the compile-only build does not rewrite tracked generated files).
  Focused legacy vstest (`Graphics69*|Graphics31AdapterTests`): 24 tests, **23 PASS, 1 FAIL**;
  the single FAIL is `RocActualAdapterSnapshotsSeedStateAndTablesWithoutRendering`,
  reproduced **identically on pristine 68 commit 51745e3e** in a separate worktree →
  inherited, not from this batch.
- Docs: focused 69 Help check 21/21 PASS; `generate_help_resolver_routes.py --check`,
  `generate_analysis_metadata.py --check`, `generate_help_links.py --check`,
  `validate_methods_catalog.py`, `tools/verify_stage304_inventory.py`,
  `audit_transitional_officejs.py` all exit 0 with the owner Python
  (`C:\Users\peter\Desktop\WPy64-31470\python\python.exe`, Python 3.14.7, mkdocs 1.6.1).
  methods.yml `NormalPlot.short` extended; all five generated checksum/SourceRevision
  occurrences across the four outputs regenerated and verified to carry the new physical
  methods.yml SHA-256 `065e7eff…b16e03` (LF/no-BOM, methods.yml keeps its original
  no-final-newline convention). Strict `mkdocs build --strict` latest + versioned: see ZIP
  logs. Help unittest discover: current failures compared against the pristine-68 baseline
  run in the ZIP; no new failures introduced.
- NOT_RUN: native Excel/COM/UIA rendering (owner manual retest only), Release, packaging,
  signing, WASM/browser, full historical suites. No network, no package installs.

## Docs

- `docs/methods/normal-plot.md`: new user-facing “Chart outputs: Normal Q-Q and Detrended
  Q-Q (04A.69, development source)” section (choices/defaults, signed convention, worked
  +1,−1,+1 example, zero line, both layouts, unavailable-notice behavior, truthful Windows
  availability); the 68 section’s availability paragraph is retained as a dated historical
  note superseded by 04A.69.
- `whats-new.md` and `implementation-notes.md`: 04A.68–69 sections added.
- `methods.yml`: only the `NormalPlot` `short` text extended; regenerated outputs committed.
