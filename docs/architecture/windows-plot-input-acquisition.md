# Windows plot input acquisition

`WindowsPlotInputPlan` owns one operation's bounded input planning for the Windows
Dumbbell, Ladder, Bullet and Sankey forms. It does not change statistical algorithms,
portable address parsing, chart renderers, framework targets or worksheet exports.

The form resolves each enabled input through its `Excel2007RefEdit.ResolveInputRange`
and supplies the actual ranges and controls to `WindowsPlotInputPlan.Create`. The
control retains the selected workbook/sheet. An operation captures the range
coordinates and workbook/sheet identities, checks control addresses and owners again
at metadata/read boundaries, and fails if a source changes or closes. Planning never
activates a workbook or opens an external reference. Output fields instead use
`OutputAddress`; whole-column input support does not make a whole column an output
anchor.

The managed `Prepare` seam and the COM entry use the same plan and acquisition
state. Operation-local metadata and value delegates allow host-free tests without
global Excel overrides. Source linkage is separate evidence from native event/COM
verification.

## Bounds and role contracts

Only a resolved rectangle beginning at row 1 and spanning the selected worksheet's
actual row height is treated as whole-column input. `PlanningReference` represents
that shape at the canonical modern height for the existing planning policy while
the original actual reference remains identity authority. This includes a legacy
65,536-row worksheet. A row-1-through-65,536 selection on a modern worksheet remains
explicit, as does an offset range ending at the last row. Ordinary bounded ranges
retain their selected extent, including trailing blanks.

Whole-column occupancy uses `ExcelDnaDataImporter.LastOccupiedRow` over the actual
selected rectangle. Its explicit `Find` options use `LookIn:=xlFormulas`, row order,
reverse search and disabled search formatting. Empty-string formulas, errors, text
and constants therefore participate in occupied bounds. Formatting and cells in
unrelated columns do not. This is one metadata operation per whole rectangle, not
one query per observation. A missing found cell currently yields the existing row-1
sentinel; each consumer still performs its no-data/header validation.

Aligned all-whole inputs use the largest occupied row among their selected roles.
Mixed whole/bounded inputs use that bound intersected with the selected explicit
physical intervals. An explicit interval is never extended. All-bounded aligned
inputs retain the existing equal-start/equal-length requirement. Columns are never
independently compacted before pairing.

| Shipping form | Alignment and value semantics |
|---|---|
| `Ui01DumbbellPlot` | Category, First and Second form one aligned group. Optional observation category/value form a separate aligned group and may have a different length/owner. Both groups are planned before either is read. `Range.Value` preserves date-axis values. |
| `Ui01LadderPlot` | First, Second, optional labels and groups share physical rows and one selected worksheet. Text headings immediately above effective offset intervals are separate planned single-cell reads; their cells count in the same budget. Existing leading-header/missing-row policies remain. |
| `Ui01BulletChart` | Measure labels, actual, target, the full qualitative-boundary matrix, and optional subtitle/direction/maximum/interval fields share physical rows and one selected worksheet. `Range.Value` semantics remain. |
| `Ui01SankeyPlot` | Staged matrix and optional weights share physical rows; the existing separately selected owner for staged weights remains supported. Source/Target and optional link roles require one selected worksheet. The existing pinned `CoreDataTable` importer retains its conversion semantics; this helper does not implement a second importer. |

## Preflight and operation lifetime

All enabled roles, independent auxiliary groups and derived header reads enter
`InputAcquisitionBudget` before the first payload callback or result-array allocation.
The default 10,000-cell range/combined policy and unchunked Windows ceiling remain.
Wide shapes receive a minimum-dimension preflight before occupancy work. Oversized
data fail normally; no chunking, padding, silent truncation or quota relaxation is
introduced. Enforcing the established acquisition policy on the previously direct
plot readers is an intentional oversize-validation correction.

Merge validation also completes for every effective acquired rectangle, including
derived header cells, before the first value callback. A merge outside the acquired
whole-column bound does not make an otherwise valid bounded dataset fail. The
shipping callback checks merge state again at read time for stale changes.

Each planned role is read once. A duplicate read, invalid shape, cancellation,
identity failure or reader fault closes the operation, preventing later reads from
continuing with partial data. Group/role configuration and input references are
copied before even the first caller checkpoint can run. Checkpoints before and after each read include the
last payload. Once all payloads have been acquired, the pre-output checkpoint checks
source identity without extending the acquisition time limit to consumer analysis
or rendering.

These checks establish control-generation, workbook/sheet and range-shape ownership.
They do not supply a separately observed worksheet content-revision token. Native
content/event races remain part of the owner checklist rather than an implied
managed event-capture result.

## Verification boundary

`BESHStatNG.Test/src/WholeColumnPlotInputTests.vb` exercises the shipping managed
metadata/value seam and the actual Core consumers. Its synthetic fixtures cover
bounded equivalence, date and raw value types, missing physical pairs, separate
auxiliary lengths, matrix last-column extent, mixed intervals and derived headings,
quota failure before reads, source owners, cancellation, callback mutation, one-shot
reads and fault closure. Build/test commands and actual outcomes belong to the batch
review receipts; this architecture note is not a test execution receipt.

Native Excel event capture, COM `Find`/`Value`, workbook attribution during interactive
selection, chart rendering and immediate visibility remain **OWNER_PENDING /
NOT_RUN**. The batch owner checklist must cover these four form families, output
anchor/new sheet/new workbook choices and cancel/retry behavior using disposable
synthetic workbooks. No native or browser execution follows from this managed seam.
