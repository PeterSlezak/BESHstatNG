# Worksheet acquisition and report extracts

Cell limits are application-wide preferences. Analysis authors provide role semantics, results and drawing requirements to the worksheet services.

Preference storage preserves the difference between an omitted setting and an explicit numeric override. The Office pane resolves both omitted settings to 100,000. Native unset settings are Unlimited on the paths that honor the options. A run uses one configuration for its acquisition. Applied input changes retire the Office source lease. Output-only changes in Office retire the write plan and consent while retaining the admitted source and result.

Office worksheet values arrive through bounded reads of at most 10,000 cells per request, with smaller Excel.js tiles. WorksheetCellPrefix resolves a rectangular prefix. WorksheetColumnReadPlan resolves aligned and independent columns and merges repeated physical positions. Readers retain the original selection separately from the captured shape. Output writers inspect only the value footprint and independently guarded drawing areas. Destination consent is bound to the planned coordinates and value chunks.

The descriptive reader refreshes its no-progress deadline only after a bounded tile has passed coordinate, shape and snapshot-size checks. The snapshot also has a fixed total deadline and keeps the original worksheet selection for source verification. The validated detached data can be transferred to the analysis without cloning those cells a second time.

The Office profile adapter reuses overlapping positions from the detached training rectangle and the admitted fragment of its terminal row on the same worksheet. It reads additional positions up to the remaining allowance and excludes incomplete profile rows. Generic worksheet workers, including Cox, MMRM, LMM, normality, blocked analyses, survival and regression, share bounded UTF-8 input transfer with GEE and competing-risk analyses. The generic worker sends its report pages on demand. The parent verifies page identity, coverage, integrity and the completed receipt before publication. Standalone document codecs retain their own bounds.

The Windows sample-size form starts from scalar inputs and makes no analytical worksheet reads. A publication cap applies to the title and report lines, including blank lines. In Office, grouped descriptive reports and GEE reports can each be replayed through their raw and prepared registrations from the same admitted worksheet snapshot. The pane uses its established registration for each workflow and the two registration checks share the captured input.

Native mixed-model calculations capture the input preference before acquisition. The typed reader receives the input allowance and excludes an incomplete physical row. The forms warn before calculation when only part of the selected history was admitted. An input change invalidates the run. An output-only change before publication projects the existing fit against the latest setting. The Data, Model and Trace layout shares one output allowance and is previewed before creating the workbook. The last retained row can be narrower than the report width. Each written sheet receives an attempted anchored note with the applicable notices.

The competing-risk worker transports table fragments with explicit run, artifact, shape and offset identities. The parent table and its body-relative p-value addresses are reconstructed before scientific receipt checks. The generic portable codec still validates each bounded fragment. It also retains its original limits for standalone legacy documents. The competing-risk reader checks covariance in standardized units using the producer’s Cholesky and conditioning checks. Gray receipts are checked against the selected causes, admitted group counts and reported probabilities. No optimizer is invoked for these checks.

The competing-risk request uses acknowledged UTF-8 fragments and decodes one typed request. Verified worker phase changes and ordered result pages renew the inactivity deadline. A separate total deadline and cancellation cover acquisition, worker transfer and reconstruction. The Fine–Gray worksheet producer checks staged report dimensions and text capacity. The standalone document route also checks the portable codec envelope.

The output plan concerns value positions and drawing footprints. Report tables may be retained in full or projected to a prefix with a narrow final row. A drawing based on retained fitted values can be independent of worksheet table clipping. Worksheet series and formula backings have their own data requirements. Supported notes mark owned result anchors without using a value position. A host failure after confirmed writes leaves those values in place.

## Shared host boundaries

`WorksheetCellPolicy` holds independent Input and Output allowances. Windows resolves unset settings to Unlimited. Office resolves each unset setting to 100,000. Finite allowances account for admitted worksheet positions with checked 64-bit counts. A zero remaining allowance represents exhaustion. Excel grid bounds, transfer size, validation and cancellation still apply to every physical request.

On Windows the command opens a `WindowsWorksheetIo` scope. The standard importer obtains Input and resolves the effective selection before reading values. The writer resolves Output at the first publication and shares the remaining allowance with subsequent writers in the scope. A settings change before or during a transfer is checked at the host boundary. The prefix planner clips the last row to its admitted columns. Rows with incomplete required inputs are kept out of the statistical dataset.

The input allowance stores merged row intervals per workbook, worksheet and column. An acquisition plans against an interval snapshot, performs the bounded transfer and commits the snapshot after validating the result. Typed and positional roles can reuse an admitted position even when no new positions remain. Bounded provenance rereads preserve the separate Excel value and typed transport semantics.

```vb
Using WindowsWorksheetIo.BeginCommand()
    Dim acquisition = ExcelDnaDataImporter.PrepareImports(addresses, alignedRoles, sourceBook)
    acquisition.ImportInto(0, data)
    acquisition.ConfirmInput()
    ' Calculate the full report and prepare each requested drawing.
    StatisticalOutputSession.PublishWorksheetReport(form, document, inputPicks, outputPick,
                                                   destinationKind, AddressOf acquisition.Verify,
                                                   acquisition.InputWarning, drawings:=drawings)
End Using
```

Use `EnsureOperation` in compatibility adapters that may be invoked from inside a worksheet command. For RefEdit output, pass the ordered tables, original selections and symbolic destination to `StatisticalOutputSession`. Use `NativeWorksheetDrawing` for individual drawings and describe any required backing values in the report. `DeferredWorksheetWorkbook` collects multiple worksheet sections and permitted chart sheets. The publisher inspects the retained regions and drawing footprints before acquiring a writer. It checks the observed contents again before the first write. `WorksheetReportSession` lets a form retain a result and reproject it when the source and analysis settings still match.

In Office the pane owns the operation snapshot. `WorkbookAdapter` reads typed ranges in bounded tiles. It acquires a partial terminal row separately from complete rows. The caller can retain that fragment for a secondary role where the worksheet identity and coordinates match. When Input truncates the cohort, the pane requires affirmative consent for the validated snapshot before the analysis runs. `OutputPlanPresentation` projects the completed analysis before the guarded workbook writer receives it. An output projection uses the same admitted cohort. Input setting changes require a fresh capture of the originally selected range.

Office sends larger worksheet output plans in ordered fragments. The writer validates the complete retained plan and binds consent to per-fragment digests. The tiled destination inspector retains compact fingerprints for values, formulas, types and formats. It rechecks those fingerprints before any mutation.

Some legacy command sessions still need end-to-end migration or equivalent placement and replay evidence. Native tests using controlled interop and Chromium tests with simulated workbook interop are software evidence. Live host behavior, workbook save and reopen, and physical Designer display require separate observations.
