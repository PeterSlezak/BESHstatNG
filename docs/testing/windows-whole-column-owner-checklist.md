# Whole-column Windows owner checklist

Every case in this document is **OWNER_PENDING / NOT_RUN**. Codex has not started Excel,
COM, UIA, a debugger, a browser or an Office host. Managed tests and source wiring do
not establish interactive RefEdit event capture, COM Find/value behavior, workbook
attribution, chart rendering or immediate visibility. The owner performs these checks
only in disposable synthetic workbooks, after reviewing the software change.

Use the reviewed Debug build and preserve the existing stopped/release gates. This is
not a release, installation, signing, publication or phase-acceptance procedure. Do
not use production/private data. Do not execute every scientific option permutation
as a new calibration campaign: compare the same options and data between each input
control and its bounded equivalent. Record failures with exact form/field, input,
observed row counts/message and owner-only screenshot if useful.

## Short priority smoke

1. **Selected owner and syntax.** Make `Selected.xlsx` and `Wrong.xlsx`, each with
   `Data` and `O'Brien, Trial!One` sheets. Use recognizably different numeric values
   in Wrong (add 1000). Select in Selected, switch the active book/sheet, then run.
   Repeat mouse column-header selection and typed `A:A`, `$A:$A`, `A:B`, `$A:$B`,
   `'O''Brien, Trial!One'!A:A` and `'[Selected.xlsx]O''Brien, Trial!One'!A:A` where
   that field accepts the shape. Expected: Selected only; no fallback or activation
   needed to acquire data. Close Selected or type an unopened/mismatched book:
   normal refresh/invalid-context warning, no report/chart and no book opened.
2. **Grouped and independent.** Run One-Way ANOVA by ID and by column on Grouped;
   include selected post-hoc controls. Run MW on the two-group copy and on separate
   columns with different lengths. Whole and bounded results/plots agree, preserving
   source rows and independent sample lengths. Include Descriptive/Normality KS
   fixed/fitted, Normal Plot normal/detrended, Grubbs and categorical histogram.
3. **Paired.** Use Paired B/C with one missing First row and another missing Second
   row. Compare paired t/Wilcoxon, difference plot, rank/agreement and Deming SD
   modes. A retained pair always comes from one physical row, and difference sign
   remains First minus Second where documented. SD values follow those same rows.
4. **Models and selectors.** Run one LM and one KM source-owner check, one PSM
   optional score/ID check, PCA selected labels, and one univariate/multivariate SPC
   case. Verify second/last selected column can extend effective bounds; one
   unrelated far-down column cannot. Source row IDs and optional roles stay aligned.
5. **Special plots.** Run Dumbbell with a longer optional observation set, Ladder
   missing rows/labels, Bullet full boundary block, and both Sankey tabs. Compare
   whole/bounded plot payload, category order, labels and placement. Repeat a date
   Dumbbell and mixed whole+offset Ladder; no inferred zip after filtering.
6. **Quota/output/cancel.** Add a selected value in row 10001, then in row 1048576.
   Select a large multi-column/combined input. Expect a specific normal acquisition
   limit before output, no truncation/hang. Formatting-only far-down cells and an
   unselected far-down value have no effect. Output J:J must warn before creation;
   J2 places the report/chart there. New sheet/book ignore disabled destination.
   Decline any existing overwrite prompt, cancel, then retry; preserve pre-existing charts.
7. **Visual Studio.** Open root `BESHStatNG.sln`, then standalone
   `BESHStatNG.Test/BESHStatNG.Test.sln`; use installed VS2026 and Debug. Apply the
   authenticated private-config omission and packaging/debug-launch/signing/postbuild
   exclusions from the review receipt. Use Build without restore/install, confirm
   `MultivariateChartAdapterTests.vb` is compiled once with ordinary Compile, no
   self-Link, valid sibling links/references, and discover the new RefEdit/import/plot
   tests in Test Explorer. Run managed tests without F5 or starting Excel. Record
   the actual build/discovery results separately from interactive add-in checks.

## Actual worksheet height

If the disposable workbook uses a supported 65,536-row worksheet, also compare
mouse selection and typed `A:A` with its emitted `$A$1:$A$65536` coordinate form.
Use the grouped/independent priority case above: both acquire only the small
occupied range. The same full-height coordinate form is invalid in an output
picker. On a modern 1,048,576-row worksheet, `A1:A65536` is an explicit bounded
selection and retains its bounded meaning and applicable size validation. Do not
create legacy workbooks or enable compatibility features solely for this review
if that format is outside the owner's supported environment. These cases are
**OWNER_PENDING / NOT_RUN**, including actual range/Find attribution.

## Shared procedure for every active input field

Use the exact Ribbon label and mode in the mapping below. Enter the fixture's whole
column reference by typing, then repeat by selecting its column header with the
mouse. Run with a fresh empty output. Repeat with the stated explicit bounded
reference and unchanged options. Compare admitted counts/physical rows, table
labels/estimates/decisions and stable chart points/series/order/placement. Selection
text may differ in provenance; effective coordinates and numeric observations must
agree. For a list-selector form, there is no typed bounded-address input: inspect
the stated effective rectangle, compare the compact-data workbook and the review's
managed bounded fixture. Do not describe that control run as a literal bounded
RefEdit run.

Repeat each distinct acquisition group's adversarial variations: empty/header-only;
one observation; interior/trailing blanks; real blank versus `=""`; error, date,
Boolean and locale/numeric-text cells; selected second/last column longest; reversed
roles and duplicates where permitted; mixed whole+bounded/offset; invalid/reversed/
overflow/multi-area/merged/wrong-shape selections; closed or changed source between
selection/metadata/run; cancel before run and at available progress/collision prompts.
Expect the established method validation, not a generic invalid-A1/COM/memory error.
Explicit bounded trailing rows are preserved. Unsupported discontiguous/mixed shapes
must reject normally. A typed external reference must not open another workbook.

For supported independent multi-area column routes, additionally type `B:B,D:D` and
the bounded `B1:B25,D1:D25` in that order. Repeat quoted sheet names containing comma
and exclamation mark; neither character inside a quoted name is an area delimiter.
Try resolved full-height `$B$1:$B$1048576`. Do not treat bare `B` as `B1` or a column.

## Synthetic fixtures and scenario expectations

### NATIVE_GROUPED — grouped/univariate/post-hoc paths

Create Grouped with headings `Group, First, Second, Third` in A1:D1. In rows 2–25,
let n run 1–24: Group=A for n≤8, B for n≤16, otherwise C; First=10+n+(n mod 3),
Second=First+2+(n mod 2), Third=First−1+(n mod 4). Enter numbers as values. Use
Group/First by ID, or First/Second/Third by column. For two-group MW/unpaired/ROC,
make a copy with Group=A for n≤12, otherwise B. For independent sample lengths,
clear C19:C25 and compare B1:B25 with C1:C18, preserving the longer First sample.
Leave middle blanks in copies to check existing admission and source IDs. All
optional descriptive, box, histogram, KS/Q-Q, Grubbs and post-hoc outputs must use
the same admitted data as their parent analysis. Inferential/AD policies remain
unchanged by this checklist.

### NATIVE_PAIRED — paired/correlation/agreement/nested paths

Create Paired A1:F13 with headings `ID, First, Second, Third, SDX, SDY`; in rows
2–13 enter ID P1…P12, First=10+n, Second=12+2n+(n mod 3), Third=8+n,
SDX=0.5+0.01n and SDY=0.8+0.02n. On a copy clear B5 and C8; the retained pairs
are rows 2–4, 6–7 and 9–13. Deming pointwise SD must match those retained row
coordinates. Test lambda, CV and pointwise SD modes, header-on/off Kappa using
categorical First/Second values, Lin, Spearman/Kendall/Theil–Sen and Hotelling's
unpaired/paired/single-row modes. For Hotelling use Multivariate described below.

Create Nested A1:D13 headings `Group,NestedID,First,Second`: two outer groups,
two nested IDs per group, three rows per nested ID; First/Second use the Paired
values. Nested ANOVA uses A, B and C:D; Passing–Bablok and Bland–Altman use C,D
and optional A subject/group. Compare subject IDs and retained physical rows. Do
not compare a statistical option with a different option in the bounded run.

### NATIVE_BLOCKS_COUNTS — block/table/special single-rectangle paths

Use Grouped B:D for Friedman/RM/ICC/Skillings–Mack (on a Skillings copy clear one
middle value). For Cochran Q, Binary A1:C9 contains headings and eight binary rows:
`1,1,0; 1,0,0; 0,1,1; 1,1,1; 0,0,1; 1,0,1; 0,1,0; 1,1,0`.
TwoByTwo A1:B2 is numeric `12,5; 8,15` without headings. Counts A1:C3 is
`12,5,8; 7,14,9; 6,8,16` without headings. For labelled CA, Labels A1:D4 adds
row labels R1–R3 and column labels C1–C3 around that same count matrix, with blank
A1. Preserve each method's selected header/label option. Stratified A1:B4 is
`12,5; 8,15; 10,4; 7,13`, two vertically stacked 2x2 strata without headings.
Kite A1:C5 has `Position,S1,S2` then `P1,1,4; P2,2,3; P3,3,2; P4,4,1`.
Compare count tables, labels, block rows and optional forest/CA/kite plots.
The unlabelled CA consumer retains an inherited source-index fault: its unchanged
`RunCA` loop writes column `j−1` starting at j=0. This source finding is recorded
separately in the private review; no native failure has been claimed. Do not mark
that consumer verified from acquisition tests or reinterpret it as a new RefEdit
failure. Labelled CA and unlabelled acquisition are separate coverage entries.

### NATIVE_SURVIVAL — KM/logrank

Survival A1:D7 has `time,status,group,stratum` then
`1,1,A,S1; 2,0,A,S1; 3,1,B,S1; 4,1,B,S2; 5,0,A,S2; 6,1,B,S2`.
KM time A/censor B/group C (also leave optional group empty); Logrank additionally
uses optional D strata and requires group C. Compare six physical data rows,
event/censor totals, survival steps/logrank weights and report/plot payload. Fill B8
only on a copy: bounding includes row 8 but missing time cannot create an observation.
The duplicate KM Ribbon buttons map to the same scenario and are not extra passes.

### NATIVE_PLOTS — separate plot roles

- Dumbbell A1:E7 headings `Category,First,Second,ObservationCategory,ObservationValue`:
  rows 2–4 endpoints `A,10,14; B,20,19; C,30,35`; D2:E7 observations
  `A,11; A,12; B,18; B,21; C,32; C,34`. Repeat B/C as actual Excel dates.
- Ladder A1:D7 headings `ID,Before,After,Group` and rows
  `P1,10,12,A; P2,20,23,A; P3,30,28,A; P4,40,45,B; P5,50,53,B; P6,60,58,B`.
  Clear B3 and C5 on a copy, select omit-incomplete, expect pairs from rows 2,4,6,7.
  Mix B:B with C4:C7 and A4:A7/D4:D7; compare B4:B7/C4:C7 and adjacent text side labels.
- Bullet A1:J4 headings `Measure,Actual,Target,Band1,Band2,Band3,Subtitle,Direction,Maximum,Interval`:
  `M1,10,15,12,18,24,units,Higher is better,30,5`;
  `M2,20,18,10,20,30,units,Lower is better,40,10`;
  `M3,30,35,20,40,50,units,Higher is better,60,10`.
- Staged A1:D5 headings `Before,Middle,After,Weight`:
  `A,B,C,2; A,B,D,3; A,,C,1; X,B,D,2`. Test bridge-missing on/off. Links A1:E5
  headings `Source,Target,Weight,SourceStage,TargetStage`:
  `A,B,2,1,2; A,B,3,1,2; B,C,4,2,3; B,D,1,2,3`. Test both tabs separately;
  inactive-tab fields must not be read. Staged weights may come from a separately
  captured workbook with the same physical interval; source/target roles remain
  restricted to one worksheet.
- XYZ A1:E7 headings `Group,X,Y,Z,Label` with two groups of three distinct points,
  e.g. `A,1,2,3,P1; A,2,4,5,P2; A,3,1,4,P3; B,5,3,2,P4; B,6,6,7,P5; B,7,4,6,P6`.
  Objects A1:E2 has `type,X,Y,Z,diameter` then `sphere,2,2,2,1`.
  Frames A1:F3 has `RotationX,RotationZ,Zoom,ShiftX,ShiftY,Delay` then
  `120,60,0,50,50,100; 130,70,0,50,50,100`. Owner may export only to a disposable
  chosen GIF path; cancel the path prompt first. This file action is not run by Codex.
- Polar A1:C7 headings `Angle,Radius,Group` and rows
  `0,1,A; 60,2,A; 120,3,A; 180,2,B; 240,3,B; 300,4,B`. Convex Hull uses XYZ X/Y/Group.

Compare exact retained point/category/link membership and order, numeric/date axis
kind, header handling, optional-role lengths, and the same output sheet/anchor. No
renderer/speculative redraw or scientific-domain expansion is part of this test.

### NATIVE_MULTIVARIATE — list roles and centers

Create Multivariate A1:F13 headings `RowLabel,First,Second,Third,Extra,Group`.
Use P1…P12 labels, First=10+n+(n mod 3), Second=12+2n+(n mod 2),
Third=5+3n−(n mod 4), Extra=8+n²/10, Group A for n≤6 otherwise B. Select
First/Second/Third as indicated for PCA/FA/clustering/SPM; MCA uses a categorical
copy of these selected columns. DA uses Group and at least two numeric predictors.
Exercise PCA labels/group, DA labels, KMeans/HC labels, missing-policy modes and
KMeans automatic versus user centers. Centers A1:B2 is `14,20; 22,35` without
headings; use two clusters and First/Second variables. Compare effective geometry,
source-row label mapping and existing report/plot outputs. List selectors generate
whole columns internally; use compact-data control rather than inventing a RefEdit.

### NATIVE_MODELS — detailed role selectors

Use ModelSource.xlsx / Model with 8 subjects × 3 visits (24 data rows; headings on
row 1). Columns are `Subject,Visit,Y,X1,X2,Weight,Offset,Time,Event,Stratum,Score,Treatment,Outcome,ID,Exact`.
For n=1…24 enter Subject=S(1+floor((n−1)/3)), Visit=1+((n−1) mod 3),
Y=(3n mod 8), X1=n+(n mod 3), X2=(n mod 5)+n²/100,
Weight=1+(n mod 3)/2, Offset=0, Time=n+1, Event=0 every fourth row otherwise 1,
Stratum=T1 for n≤12 otherwise T2, Score=0.1+0.8(n−1)/23,
Treatment=0 for odd n otherwise 1, Outcome=2+n+(n mod 4), ID=P1…P24,
Exact=E1 for n≤12 otherwise E2. Keep a second book with the same headers and
Outcome/Y increased by 1000 to expose wrong-owner reads. Use categorical Y with
three levels for multinomial/ordinal; ordinary LM/Gaussian may use Outcome.

| Ribbon / form | Exact selectors and modes |
|---|---|
| LM / UiGLM | Response lbY=Outcome; predictors X1/X2 via lbXs and authored effects; optional lbWeights=Weight; hidden offset stays unused. |
| GLM, NB2 / UiGLM | Response Y; predictors X1/X2; optional lbOffset=Offset and lbWeights=Weight; exercise Gaussian/Poisson and NB2 separately. |
| ZIP / UiGLM | Response Y; Poisson-part X1 and separate Logistic Build Model X2; optional Offset; weights disabled. |
| Multinomial/Ordinal / UiGLM | Three-level categorical Y, X1/X2 and active optional roles; preserve chosen reference/order/intercept behavior. |
| GEE / Ui13GEE | lbY=Y, lbXs=X1/X2, lbClusterID=Subject, optional lbTime=Visit/lbOffset=Offset; disabled weights unused. |
| Cox / Ui4Cox | lbTime=Time, lbCensoring=Event, optional lbStrata=Stratum, predictor effects X1/X2. Both Ribbon locations share the path. |
| MMRM / Ui18MMRM | lbClusterID=Subject, lbY=Outcome, lbTime=Visit, fixed predictors X1/X2; long layout. |
| LMM / Ui19LMM | Subject, Outcome, optional Visit; fixed X1/X2, random intercept and one varying slope. |
| PSM / Ui20PropensityScoreMatching | lbTreatment=Treatment, lbOutcome=Outcome, lbCovariates/authored effects X1/X2; LogisticRegression and Supplied score modes; lbScore=Score only when active; optional lbId=ID/lbExact=Exact. Exercise available backend methods on a fitting small fixture; keep each bounded-control comparison's options identical. |

Clear one middle X1, one later outcome/weight/score on separate copies. Check actual
retained row IDs/cluster and subject/visit relationships. A duplicate predictor in
fixed/random roles follows existing role reuse; PSM child roles intersect source
row IDs. ZIP secondary predictors and PSM final optional roles must be included in
pre-read aggregate quota failure. List forms provide no literal bounded selector:
effective rows 1–25 and the same compact workbook/managed bounded fixtures are the
control. Existing scientific convergence/domain warnings must agree between equal
data/options; do not relabel an unrelated numerical fault as a RefEdit fix.

For every model run its Populate/reload/sheet-switch checks: cbSheetsList changes to
another sheet in the selected book; header discovery, role resets and numeric probes
use that selected sheet. Include blank/error headers and formatting-only far cells.
MMRM/LMM numeric-role probes reject a character-only column normally while character
Subject remains allowed. Model list forms use their existing new-workbook report/
diagnostic paths, not a nonexistent destination RefEdit.

### NATIVE_SPC — layouts and separate metadata imports

SPC A1:M13 headings `Subgroup,Values,Second,Third,Label,Sequence,Count,SampleSize,Exposure,Stage,Phase,Excluded,Reason`.
For n=1…12 use Subgroup=G(1+floor((n−1)/3)), Values=10+n+(n mod 3),
Second=12+2n+(n mod 2), Third=9+n, Label=P1…P12, Sequence=n,
Count=(n mod 5)+1, SampleSize=10, Exposure=100, Stage=S1 for n≤6 otherwise S2,
Phase=Phase I for n≤6 otherwise Phase II, Excluded=1 only for n=5 otherwise 0,
Reason=synthetic only for n=5. Exercise individual, wide, stacked and aggregated
univariate layouts; P/NP require SampleSize, U requires Exposure, C uses Count.
Exercise multivariate individual/grouped structures using Values/Second and
Subgroup when required. Import Stage/Phase and Excluded/Reason through the named
combos; verify logical point map and original worksheet row membership, not filtered
array positions. Historical A1:A2 is numeric `15;25`; C1:D2 is `4,1;1,9` without
headings. Select current ranges by mouse/typed name box then Import mean/covariance,
including whole-column selections and bounded controls. Check the expected vector/
matrix size, oversize rejection before read, and no grid mutation after failure.

### NATIVE_OUTPUT and NATIVE_UNUSED — all destination/disabled modes

For each form's mapped output field use Output!J2, then a supported small bounded
rectangle. Check report/diagnostic cells and owned chart placement/visibility. Fill
the destination with a sentinel; decline an overwrite prompt where the existing
report workflow provides one, cancel, then retry elsewhere. Standalone chart anchor
workflows do not acquire a new report-overwrite prompt from this correction.
No pre-existing chart may be deleted. Where chart-first lifecycle applies, consent
precedes owned chart creation, report/optional plots follow, and that same chart is
moved. Invalid/cancelled input must not create output. Try J:J and resolved fullheight
J1:J1048576 as output: clear destination warning before writes/consent/creation,
never a silent J1 anchor. Switch to New Worksheet/New Workbook with invalid text
left in the disabled field: it must be ignored. Scalar sample-size/proportions,
settings/help/log/About/export utilities have no statistical input RefEdit. Exercise
the stated inactive mode without inventing a range field; utility output save paths
remain owner actions using disposable locations.

## Exhaustive source-row mapping

All rows below remain **OWNER_PENDING / NOT_RUN**. `UI-####` refers to every one of
the frozen 473 source-matrix rows (all 66 controls), including inactive/output modes.
`MODEL-####` refers to the 112-row model subset after linking its 14 KM/logrank rows
to the existing UI/survival mappings. The two matrices overlap; these are coverage
links, not additive test counts. The machine-readable crosswalk records every
original row, path-native ID and duplicate link.

### Direct Help action

| Mapping | Ribbon / Tag and mode | Field | Scenario | Whole / bounded control or inactive reason |
|---|---|---|---|---|
| UI-0470 | btn00_2Help / OnbtmHelpPressed / ordinary | (no RefEdit) | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — Utility/settings/help/chart export action; no statistical range acquisition RefEdit |

### Ui01BulletChart

| Mapping | Ribbon / Tag and mode | Field | Scenario | Whole / bounded control or inactive reason |
|---|---|---|---|---|
| UI-0164 | btm2_16Bullet / BulletChart / ordinary | RefEdit_Subtitles | NATIVE_PLOTS | Bullet!G:G / G1:G4 |
| UI-0165 | btm2_16Bullet / BulletChart / ordinary | RefEdit_ActualValues | NATIVE_PLOTS | Bullet!B:B / B1:B4 |
| UI-0166 | btm2_16Bullet / BulletChart / ordinary | RefEdit_MeasureLabels | NATIVE_PLOTS | Bullet!A:A / A1:A4 |
| UI-0167 | btm2_16Bullet / BulletChart / ordinary | RefEdit_TargetValues | NATIVE_PLOTS | Bullet!C:C / C1:C4 |
| UI-0168 | btm2_16Bullet / BulletChart / ordinary | RefEdit_Directions | NATIVE_PLOTS | Bullet!H:H / H1:H4 |
| UI-0169 | btm2_16Bullet / BulletChart / ordinary | RefEdit_QualitativeRanges | NATIVE_PLOTS | Bullet!D:F / D1:F4 |
| UI-0170 | btm2_16Bullet / BulletChart / ordinary | RefEdit_MajorIntervals | NATIVE_PLOTS | Bullet!J:J / J1:J4 |
| UI-0171 | btm2_16Bullet / BulletChart / ordinary | RefEdit_ScaleMaximums | NATIVE_PLOTS | Bullet!I:I / I1:I4 |
| UI-0172 | btm2_16Bullet / BulletChart / existing range | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0173 | btm2_16Bullet / BulletChart / new worksheet | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0174 | btm2_16Bullet / BulletChart / new workbook | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |

### Ui01ConvexHullPlot

| Mapping | Ribbon / Tag and mode | Field | Scenario | Whole / bounded control or inactive reason |
|---|---|---|---|---|
| UI-0105 | btm2_9CHP / ConvexHull / ordinary | RefEdit_GroupID | NATIVE_PLOTS | XYZ!A:A / A1:A7 |
| UI-0106 | btm2_9CHP / ConvexHull / ordinary | RefEdit_Y | NATIVE_PLOTS | XYZ!C:C / C1:C7 |
| UI-0107 | btm2_9CHP / ConvexHull / ordinary | RefEdit_X | NATIVE_PLOTS | XYZ!B:B / B1:B7 |
| UI-0108 | btm2_9CHP / ConvexHull / existing range | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0109 | btm2_9CHP / ConvexHull / new worksheet | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0110 | btm2_9CHP / ConvexHull / new workbook | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |

### Ui01DumbbellPlot

| Mapping | Ribbon / Tag and mode | Field | Scenario | Whole / bounded control or inactive reason |
|---|---|---|---|---|
| UI-0147 | btm2_14Dumbbell / DumbbellPlot / ordinary | RefEdit_FirstValues | NATIVE_PLOTS | Dumbbell!B:B / B1:B4 |
| UI-0148 | btm2_14Dumbbell / DumbbellPlot / ordinary | RefEdit_CategoryLabels | NATIVE_PLOTS | Dumbbell!A:A / A1:A4 |
| UI-0149 | btm2_14Dumbbell / DumbbellPlot / ordinary | RefEdit_AdditionalObservationCat | NATIVE_PLOTS | Dumbbell!D:D / D1:D7 |
| UI-0150 | btm2_14Dumbbell / DumbbellPlot / ordinary | RefEdit_AdditionalObservationValues | NATIVE_PLOTS | Dumbbell!E:E / E1:E7 |
| UI-0151 | btm2_14Dumbbell / DumbbellPlot / ordinary | RefEdit_SecondValues | NATIVE_PLOTS | Dumbbell!C:C / C1:C4 |
| UI-0152 | btm2_14Dumbbell / DumbbellPlot / existing range | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0153 | btm2_14Dumbbell / DumbbellPlot / new worksheet | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0154 | btm2_14Dumbbell / DumbbellPlot / new workbook | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |

### Ui01LadderPlot

| Mapping | Ribbon / Tag and mode | Field | Scenario | Whole / bounded control or inactive reason |
|---|---|---|---|---|
| UI-0155 | btm2_15Ladder / LadderPlot / ordinary | RefEdit_SecondValues | NATIVE_PLOTS | Ladder!C:C / C1:C7 |
| UI-0156 | btm2_15Ladder / LadderPlot / ordinary | RefEdit_RecordLabels | NATIVE_PLOTS | Ladder!A:A / A1:A7 |
| UI-0157 | btm2_15Ladder / LadderPlot / ordinary | RefEdit_FirstValues | NATIVE_PLOTS | Ladder!B:B / B1:B7 |
| UI-0158 | btm2_15Ladder / LadderPlot / ordinary | RefEdit_GroupingVariable | NATIVE_PLOTS | Ladder!D:D / D1:D7 |
| UI-0159 | btm2_15Ladder / LadderPlot / adjacent variable label above offset selection | RefEdit_FirstValues | NATIVE_PLOTS | Ladder!B:B / B1:B7 |
| UI-0160 | btm2_15Ladder / LadderPlot / adjacent variable label above offset selection | RefEdit_SecondValues | NATIVE_PLOTS | Ladder!C:C / C1:C7 |
| UI-0161 | btm2_15Ladder / LadderPlot / existing range | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0162 | btm2_15Ladder / LadderPlot / new worksheet | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0163 | btm2_15Ladder / LadderPlot / new workbook | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |

### Ui01PolarPlot

| Mapping | Ribbon / Tag and mode | Field | Scenario | Whole / bounded control or inactive reason |
|---|---|---|---|---|
| UI-0099 | btm2_8Polar / Polarplot / ordinary | RefEdit_Angle | NATIVE_PLOTS | Polar!A:A / A1:A7 |
| UI-0100 | btm2_8Polar / Polarplot / ordinary | RefEdit_Radius | NATIVE_PLOTS | Polar!B:B / B1:B7 |
| UI-0101 | btm2_8Polar / Polarplot / ordinary | RefEdit_GroupID | NATIVE_PLOTS | Polar!C:C / C1:C7 |
| UI-0102 | btm2_8Polar / Polarplot / existing range | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0103 | btm2_8Polar / Polarplot / new worksheet | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0104 | btm2_8Polar / Polarplot / new workbook | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |

### Ui01SankeyPlot

| Mapping | Ribbon / Tag and mode | Field | Scenario | Whole / bounded control or inactive reason |
|---|---|---|---|---|
| UI-0130 | btm2_13Sankey / SankeyPlot / staged | RefEdit_StagedWeight | NATIVE_PLOTS | Staged!D:D / D1:D5 (also separate Weights owner) |
| UI-0131 | btm2_13Sankey / SankeyPlot / staged | RefEdit_Stages | NATIVE_PLOTS | Staged!A:C / A1:C5 |
| UI-0132 | btm2_13Sankey / SankeyPlot / staged | RefEdit_LinkWeight | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — input field belongs to other Sankey input tab; disabled/inactive mode |
| UI-0133 | btm2_13Sankey / SankeyPlot / staged | RefEdit_Target | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — input field belongs to other Sankey input tab; disabled/inactive mode |
| UI-0134 | btm2_13Sankey / SankeyPlot / staged | RefEdit_Source | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — input field belongs to other Sankey input tab; disabled/inactive mode |
| UI-0135 | btm2_13Sankey / SankeyPlot / staged | RefEdit_SourceStage | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — input field belongs to other Sankey input tab; disabled/inactive mode |
| UI-0136 | btm2_13Sankey / SankeyPlot / staged | RefEdit_TargetStage | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — input field belongs to other Sankey input tab; disabled/inactive mode |
| UI-0137 | btm2_13Sankey / SankeyPlot / source-target | RefEdit_StagedWeight | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — input field belongs to other Sankey input tab; disabled/inactive mode |
| UI-0138 | btm2_13Sankey / SankeyPlot / source-target | RefEdit_Stages | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — input field belongs to other Sankey input tab; disabled/inactive mode |
| UI-0139 | btm2_13Sankey / SankeyPlot / source-target | RefEdit_LinkWeight | NATIVE_PLOTS | Links!C:C / C1:C5 |
| UI-0140 | btm2_13Sankey / SankeyPlot / source-target | RefEdit_Target | NATIVE_PLOTS | Links!B:B / B1:B5 |
| UI-0141 | btm2_13Sankey / SankeyPlot / source-target | RefEdit_Source | NATIVE_PLOTS | Links!A:A / A1:A5 |
| UI-0142 | btm2_13Sankey / SankeyPlot / source-target | RefEdit_SourceStage | NATIVE_PLOTS | Links!D:D / D1:D5 |
| UI-0143 | btm2_13Sankey / SankeyPlot / source-target | RefEdit_TargetStage | NATIVE_PLOTS | Links!E:E / E1:E5 |
| UI-0144 | btm2_13Sankey / SankeyPlot / existing range | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0145 | btm2_13Sankey / SankeyPlot / new worksheet | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0146 | btm2_13Sankey / SankeyPlot / new workbook | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |

### Ui0OneRefeditMulticol

| Mapping | Ribbon / Tag and mode | Field | Scenario | Whole / bounded control or inactive reason |
|---|---|---|---|---|
| UI-0111 | btm2_10kite / KiteChart / labels on | RefEdit1 | NATIVE_BLOCKS_COUNTS | Kite!A:C / A1:C5 (labels on); Kite!B:C / B1:C5 (labels off, same header fixture); B2:C5 separately checks an explicit offset |
| UI-0112 | btm2_10kite / KiteChart / labels off | RefEdit1 | NATIVE_BLOCKS_COUNTS | Kite!A:C / A1:C5 (labels on); Kite!B:C / B1:C5 (labels off, same header fixture); B2:C5 separately checks an explicit offset |
| UI-0113 | btm2_10kite / KiteChart / existing range | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0114 | btm2_10kite / KiteChart / new worksheet | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0115 | btm2_10kite / KiteChart / new workbook | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0203 | btm3_4OneWayRMANOVA / OneWayRepeatedMeasuresANOVA / ordinary | RefEdit1 | NATIVE_BLOCKS_COUNTS | Grouped!B:D / B1:D25 |
| UI-0204 | btm3_4OneWayRMANOVA / OneWayRepeatedMeasuresANOVA / existing range | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0205 | btm3_4OneWayRMANOVA / OneWayRepeatedMeasuresANOVA / new worksheet | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0206 | btm3_4OneWayRMANOVA / OneWayRepeatedMeasuresANOVA / new workbook | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0234 | btm4_4Friedman / FriedmanTest / ordinary | RefEdit1 | NATIVE_BLOCKS_COUNTS | Grouped!B:D / B1:D25 |
| UI-0235 | btm4_4Friedman / FriedmanTest / existing range | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0236 | btm4_4Friedman / FriedmanTest / new worksheet | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0237 | btm4_4Friedman / FriedmanTest / new workbook | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0238 | btm4_5CochranQ / CochranSQTest / ordinary | RefEdit1 | NATIVE_BLOCKS_COUNTS | Binary!A:C / A1:C9 |
| UI-0239 | btm4_5CochranQ / CochranSQTest / existing range | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0240 | btm4_5CochranQ / CochranSQTest / new worksheet | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0241 | btm4_5CochranQ / CochranSQTest / new workbook | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0242 | btm4_6Skilling / SkillingsMackTest / ordinary | RefEdit1 | NATIVE_BLOCKS_COUNTS | Grouped!B:D / B1:D25 |
| UI-0243 | btm4_6Skilling / SkillingsMackTest / existing range | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0244 | btm4_6Skilling / SkillingsMackTest / new worksheet | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0245 | btm4_6Skilling / SkillingsMackTest / new workbook | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0275 | btm5_2RxC / RxCTable / ordinal off | RefEdit1 | NATIVE_BLOCKS_COUNTS | Counts!A:C / A1:C3 (unlabelled); Labels!A:D / A1:D4 (labelled CA only) |
| UI-0276 | btm5_2RxC / RxCTable / ordinal on | RefEdit1 | NATIVE_BLOCKS_COUNTS | Counts!A:C / A1:C3 (unlabelled); Labels!A:D / A1:D4 (labelled CA only) |
| UI-0277 | btm5_2RxC / RxCTable / existing range | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0278 | btm5_2RxC / RxCTable / new worksheet | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0279 | btm5_2RxC / RxCTable / new workbook | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0280 | btm5_2RxC / RxCTable / existing range / chart session | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0281 | btm5_3Mantel / MantelHaenszelTest / ordinary | RefEdit1 | NATIVE_BLOCKS_COUNTS | Stratified!A:B / A1:B4 (four numeric rows; no headings) |
| UI-0282 | btm5_3Mantel / MantelHaenszelTest / existing range | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0283 | btm5_3Mantel / MantelHaenszelTest / new worksheet | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0284 | btm5_3Mantel / MantelHaenszelTest / new workbook | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0288 | btm5_5CA/btm8_3CA / CorrespondenceAnalysis / labels on | RefEdit1 | NATIVE_BLOCKS_COUNTS | Counts!A:C / A1:C3 (unlabelled); Labels!A:D / A1:D4 (labelled CA only) |
| UI-0289 | btm5_5CA/btm8_3CA / CorrespondenceAnalysis / labels off | RefEdit1 | NATIVE_BLOCKS_COUNTS | Counts!A:C / A1:C3 (unlabelled); Labels!A:D / A1:D4 (labelled CA only) |
| UI-0290 | btm5_5CA/btm8_3CA / CorrespondenceAnalysis / existing range | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0291 | btm5_5CA/btm8_3CA / CorrespondenceAnalysis / new worksheet | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0292 | btm5_5CA/btm8_3CA / CorrespondenceAnalysis / new workbook | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0415 | btn10_6icc / IntraclassCorrelationCoefficients / ICC1 independent missing | RefEdit1 | NATIVE_BLOCKS_COUNTS | Grouped!B:D / B1:D25 |
| UI-0416 | btn10_6icc / IntraclassCorrelationCoefficients / ICC2/3 paired blocks | RefEdit1 | NATIVE_BLOCKS_COUNTS | Grouped!B:D / B1:D25 |
| UI-0417 | btn10_6icc / IntraclassCorrelationCoefficients / existing range | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0418 | btn10_6icc / IntraclassCorrelationCoefficients / new worksheet | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0419 | btn10_6icc / IntraclassCorrelationCoefficients / new workbook | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |

### Ui10ShowLog

| Mapping | Ribbon / Tag and mode | Field | Scenario | Whole / bounded control or inactive reason |
|---|---|---|---|---|
| UI-0472 | btn00_4logShow / OnbtmShowLogPressed / ordinary | (no RefEdit) | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — Utility/settings/help/chart export action; no statistical range acquisition RefEdit |

### Ui11AboutAddin

| Mapping | Ribbon / Tag and mode | Field | Scenario | Whole / bounded control or inactive reason |
|---|---|---|---|---|
| UI-0469 | btn00_1About / OnbtmAboutPressed / ordinary | (no RefEdit) | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — Utility/settings/help/chart export action; no statistical range acquisition RefEdit |

### Ui11PCA

| Mapping | Ribbon / Tag and mode | Field | Scenario | Whole / bounded control or inactive reason |
|---|---|---|---|---|
| UI-0094 | btm2_7ScatPlotMat / ScatterPlotMatrix / ordinary | refKmeansCenters | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — center selector only belongs to KMeans user-specified initialization |
| UI-0095 | btm2_7ScatPlotMat / ScatterPlotMatrix / selected variables | lbXs | NATIVE_MULTIVARIATE | Multivariate: choose First/Second/Third headers; effective B1:D13 |
| UI-0096 | btm2_7ScatPlotMat / ScatterPlotMatrix / Populate | lbAllColumns / worksheet header discovery | NATIVE_MULTIVARIATE | Load/reload Multivariate, then the quoted-name sheet; inspect discovered headers |
| UI-0097 | btm2_7ScatPlotMat / ScatterPlotMatrix / optional row metadata | cbRowLabel | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — selector hidden for this method; underlying helper does not establish a shipping field route |
| UI-0098 | btm2_7ScatPlotMat / ScatterPlotMatrix / group variable | cbGruppingVar | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — group selector hidden for this method |
| UI-0325 | btn8_2PCA / PrincipalComponentAnalysis / ordinary | refKmeansCenters | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — center selector only belongs to KMeans user-specified initialization |
| UI-0326 | btn8_2PCA / PrincipalComponentAnalysis / selected variables | lbXs | NATIVE_MULTIVARIATE | Multivariate: choose First/Second/Third headers; effective B1:D13 |
| UI-0327 | btn8_2PCA / PrincipalComponentAnalysis / Populate | lbAllColumns / worksheet header discovery | NATIVE_MULTIVARIATE | Load/reload Multivariate, then the quoted-name sheet; inspect discovered headers |
| UI-0328 | btn8_2PCA / PrincipalComponentAnalysis / optional row metadata | cbRowLabel | NATIVE_MULTIVARIATE | Multivariate: choose RowLabel (A1:A13) |
| UI-0329 | btn8_2PCA / PrincipalComponentAnalysis / group metadata | cbGruppingVar | NATIVE_MULTIVARIATE | Multivariate: choose Group (F1:F13) |
| UI-0330 | btm8_4MCA / MultipleCorrespondenceAnalysis / ordinary | refKmeansCenters | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — center selector only belongs to KMeans user-specified initialization |
| UI-0331 | btm8_4MCA / MultipleCorrespondenceAnalysis / selected variables | lbXs | NATIVE_MULTIVARIATE | Multivariate: choose First/Second/Third headers; effective B1:D13 |
| UI-0332 | btm8_4MCA / MultipleCorrespondenceAnalysis / Populate | lbAllColumns / worksheet header discovery | NATIVE_MULTIVARIATE | Load/reload Multivariate, then the quoted-name sheet; inspect discovered headers |
| UI-0333 | btm8_4MCA / MultipleCorrespondenceAnalysis / optional row metadata | cbRowLabel | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — selector hidden for this method; underlying helper does not establish a shipping field route |
| UI-0334 | btm8_4MCA / MultipleCorrespondenceAnalysis / group variable | cbGruppingVar | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — group selector hidden for this method |
| UI-0335 | btm8_5KMC / KMeansClustering / user-specified initialization | refKmeansCenters | NATIVE_MULTIVARIATE | Centers!A:B / A1:B2; choose 2 clusters and 2 analysis variables |
| UI-0336 | btm8_5KMC / KMeansClustering / automatic initialization | refKmeansCenters | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — automatic initialization does not consume center range |
| UI-0337 | btm8_5KMC / KMeansClustering / selected variables | lbXs | NATIVE_MULTIVARIATE | Multivariate: choose First/Second/Third headers; effective B1:D13 |
| UI-0338 | btm8_5KMC / KMeansClustering / Populate | lbAllColumns / worksheet header discovery | NATIVE_MULTIVARIATE | Load/reload Multivariate, then the quoted-name sheet; inspect discovered headers |
| UI-0339 | btm8_5KMC / KMeansClustering / optional row metadata | cbRowLabel | NATIVE_MULTIVARIATE | Multivariate: choose RowLabel (A1:A13) |
| UI-0340 | btm8_5KMC / KMeansClustering / group variable | cbGruppingVar | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — group selector hidden for this method |
| UI-0341 | btm8_6HC / HierarchicalClustering / ordinary | refKmeansCenters | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — center selector only belongs to KMeans user-specified initialization |
| UI-0342 | btm8_6HC / HierarchicalClustering / selected variables | lbXs | NATIVE_MULTIVARIATE | Multivariate: choose First/Second/Third headers; effective B1:D13 |
| UI-0343 | btm8_6HC / HierarchicalClustering / Populate | lbAllColumns / worksheet header discovery | NATIVE_MULTIVARIATE | Load/reload Multivariate, then the quoted-name sheet; inspect discovered headers |
| UI-0344 | btm8_6HC / HierarchicalClustering / optional row metadata | cbRowLabel | NATIVE_MULTIVARIATE | Multivariate: choose RowLabel (A1:A13) |
| UI-0345 | btm8_6HC / HierarchicalClustering / group variable | cbGruppingVar | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — group selector hidden for this method |
| UI-0346 | btm8_7FA / FactorAnalysis / ordinary | refKmeansCenters | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — center selector only belongs to KMeans user-specified initialization |
| UI-0347 | btm8_7FA / FactorAnalysis / selected variables | lbXs | NATIVE_MULTIVARIATE | Multivariate: choose First/Second/Third headers; effective B1:D13 |
| UI-0348 | btm8_7FA / FactorAnalysis / Populate | lbAllColumns / worksheet header discovery | NATIVE_MULTIVARIATE | Load/reload Multivariate, then the quoted-name sheet; inspect discovered headers |
| UI-0349 | btm8_7FA / FactorAnalysis / optional row metadata | cbRowLabel | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — selector hidden for this method; underlying helper does not establish a shipping field route |
| UI-0350 | btm8_7FA / FactorAnalysis / group variable | cbGruppingVar | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — group selector hidden for this method |
| UI-0351 | btm8_8Discr / DiscriminantAnalysis / ordinary | refKmeansCenters | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — center selector only belongs to KMeans user-specified initialization |
| UI-0352 | btm8_8Discr / DiscriminantAnalysis / selected variables | lbXs | NATIVE_MULTIVARIATE | Multivariate: choose First/Second/Third headers; effective B1:D13 |
| UI-0353 | btm8_8Discr / DiscriminantAnalysis / Populate | lbAllColumns / worksheet header discovery | NATIVE_MULTIVARIATE | Load/reload Multivariate, then the quoted-name sheet; inspect discovered headers |
| UI-0354 | btm8_8Discr / DiscriminantAnalysis / optional row metadata | cbRowLabel | NATIVE_MULTIVARIATE | Multivariate: choose RowLabel (A1:A13) |
| UI-0355 | btm8_8Discr / DiscriminantAnalysis / group variable | cbGruppingVar | NATIVE_MULTIVARIATE | Multivariate: choose Group (F1:F13) |

### Ui12GlobalSettings

| Mapping | Ribbon / Tag and mode | Field | Scenario | Whole / bounded control or inactive reason |
|---|---|---|---|---|
| UI-0471 | btn00_3Settings / GlobalSettings / ordinary | (no RefEdit) | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — Utility/settings/help/chart export action; no statistical range acquisition RefEdit |

### Ui12SampleSizeTtestSingleProp

| Mapping | Ribbon / Tag and mode | Field | Scenario | Whole / bounded control or inactive reason |
|---|---|---|---|---|
| UI-0356 | btn9_1PairedT / PairedTTest / ordinary | (no RefEdit) | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — Scalar-only sample-size dialog; no worksheet input or RefEdit |
| UI-0357 | btn9_2UnPairedT / UnpairedTTest / ordinary | (no RefEdit) | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — Scalar-only sample-size dialog; no worksheet input or RefEdit |
| UI-0358 | btn9_3SingleProp / SingleProportion / ordinary | (no RefEdit) | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — Scalar-only sample-size dialog; no worksheet input or RefEdit |
| UI-0359 | btn9_4IndProp / IndependentProportions / ordinary | (no RefEdit) | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — Scalar-only sample-size dialog; no worksheet input or RefEdit |
| UI-0360 | btn9_5logrank / SSlogrank / ordinary | (no RefEdit) | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — Scalar-only sample-size dialog; no worksheet input or RefEdit |
| UI-0361 | btn9_6cox / SScox / ordinary | (no RefEdit) | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — Scalar-only sample-size dialog; no worksheet input or RefEdit |
| UI-0362 | btn9_7icc / SSicc / ordinary | (no RefEdit) | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — Scalar-only sample-size dialog; no worksheet input or RefEdit |
| UI-0363 | btn9_8ba / SSblandaltman / ordinary | (no RefEdit) | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — Scalar-only sample-size dialog; no worksheet input or RefEdit |

### Ui13GEE

| Mapping | Ribbon / Tag and mode | Field | Scenario | Whole / bounded control or inactive reason |
|---|---|---|---|---|
| UI-0304 | btm7_4_GEE / GeneralizedEstimatingEquationsGEE / ordinary | (no RefEdit) | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — No RefEdit; model-derived selectors covered by separate model inventory |
| MODEL-0049 | btm7_4_GEE / GeneralizedEstimatingEquationsGEE / shipping | lbY | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0050 | btm7_4_GEE / GeneralizedEstimatingEquationsGEE / shipping | lbSelectedEffectsList | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0051 | btm7_4_GEE / GeneralizedEstimatingEquationsGEE / shipping | lbClusterID | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0052 | btm7_4_GEE / GeneralizedEstimatingEquationsGEE / shipping | lbTime | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0053 | btm7_4_GEE / GeneralizedEstimatingEquationsGEE / shipping | lbOffset | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0054 | btm7_4_GEE / GeneralizedEstimatingEquationsGEE / shipping | lbWeights | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — Designer Enabled=False; no shipping assignment enables it |
| MODEL-0055 |  / GeneralizedEstimatingEquationsGEE / new workbook only | (no RefEdit) | NATIVE_MODELS | Existing new-workbook report/diagnostic destination; no destination RefEdit — No destination RefEdit; managed writer/report semantics still regression-sensitive |
| MODEL-0056 |  / GeneralizedEstimatingEquationsGEE / Populate | lbAllColumns / cbSheetsList | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0057 |  / GeneralizedEstimatingEquationsGEE / reload | lbAllColumns / cbSheetsList | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |

### Ui18MMRM

| Mapping | Ribbon / Tag and mode | Field | Scenario | Whole / bounded control or inactive reason |
|---|---|---|---|---|
| UI-0305 | btm7_9MMRM / MixedModelsForRepeatedMeasuresMMRM / ordinary | (no RefEdit) | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — No RefEdit; model-derived selectors covered by separate model inventory |
| MODEL-0065 | btm7_9MMRM / MixedModelsForRepeatedMeasuresMMRM / shipping | lbClusterID | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0066 | btm7_9MMRM / MixedModelsForRepeatedMeasuresMMRM / shipping | lbY | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0067 | btm7_9MMRM / MixedModelsForRepeatedMeasuresMMRM / shipping | lbTime | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0068 | btm7_9MMRM / MixedModelsForRepeatedMeasuresMMRM / shipping | lbSelectedEffectsList | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0069 |  / MixedModelsForRepeatedMeasuresMMRM / new workbook only | (no RefEdit) | NATIVE_MODELS | Existing new-workbook report/diagnostic destination; no destination RefEdit — No destination RefEdit; managed writer/report semantics still regression-sensitive |
| MODEL-0070 |  / MixedModelsForRepeatedMeasuresMMRM / Populate | lbAllColumns / cbSheetsList | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0071 |  / MixedModelsForRepeatedMeasuresMMRM / reload | lbAllColumns / cbSheetsList | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0111 |  / MixedModelsForRepeatedMeasuresMMRM / TryRequireNumericColumn / IsAvailableColumnNumeric | role-dependent numeric selection | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |

### Ui19LMM

| Mapping | Ribbon / Tag and mode | Field | Scenario | Whole / bounded control or inactive reason |
|---|---|---|---|---|
| UI-0306 | btm7_10LMM / LinearMixedModelsLMM / ordinary | (no RefEdit) | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — No RefEdit; model-derived selectors covered by separate model inventory |
| MODEL-0072 | btm7_10LMM / LinearMixedModelsLMM / shipping | lbClusterID | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0073 | btm7_10LMM / LinearMixedModelsLMM / shipping | lbY | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0074 | btm7_10LMM / LinearMixedModelsLMM / shipping | lbTime | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0075 | btm7_10LMM / LinearMixedModelsLMM / shipping | lbSelectedFixedEffectsList | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0076 | btm7_10LMM / LinearMixedModelsLMM / shipping | lbSelectedRandomEffectsList | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0077 |  / LinearMixedModelsLMM / new workbook only | (no RefEdit) | NATIVE_MODELS | Existing new-workbook report/diagnostic destination; no destination RefEdit — No destination RefEdit; managed writer/report semantics still regression-sensitive |
| MODEL-0078 |  / LinearMixedModelsLMM / Populate | lbAllColumns / cbSheetsList | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0079 |  / LinearMixedModelsLMM / reload | lbAllColumns / cbSheetsList | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0112 |  / LinearMixedModelsLMM / TryRequireNumericColumn / IsAvailableColumnNumeric | role-dependent numeric selection | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |

### Ui20PropensityScoreMatching

| Mapping | Ribbon / Tag and mode | Field | Scenario | Whole / bounded control or inactive reason |
|---|---|---|---|---|
| UI-0420 | btmCausal_PSM / PropensityScoreMatching / ordinary | (no RefEdit) | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — No RefEdit; model-derived selectors covered by separate model inventory |
| MODEL-0080 | btmCausal_PSM / PropensityScoreMatching / score=LogisticRegression; all backend methods (same import graph) | lbTreatment | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0081 | btmCausal_PSM / PropensityScoreMatching / score=Supplied; all backend methods (same import graph) | lbTreatment | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0082 | btmCausal_PSM / PropensityScoreMatching / score=LogisticRegression; all backend methods (same import graph) | lbCovariates | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0083 | btmCausal_PSM / PropensityScoreMatching / score=Supplied; all backend methods (same import graph) | lbCovariates | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0084 | btmCausal_PSM / PropensityScoreMatching / score=LogisticRegression; all backend methods (same import graph) | lbSelectedEffectsList | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0085 | btmCausal_PSM / PropensityScoreMatching / score=Supplied; all backend methods (same import graph) | lbSelectedEffectsList | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0086 | btmCausal_PSM / PropensityScoreMatching / score=LogisticRegression; all backend methods (same import graph) | lbOutcome | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0087 | btmCausal_PSM / PropensityScoreMatching / score=Supplied; all backend methods (same import graph) | lbOutcome | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0088 | btmCausal_PSM / PropensityScoreMatching / score=LogisticRegression; all backend methods (same import graph) | lbScore | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — disabled unless Supplied; stale stored list value remains a separate source-only risk because GetData builds key from Items.Count |
| MODEL-0089 | btmCausal_PSM / PropensityScoreMatching / score=Supplied; all backend methods (same import graph) | lbScore | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0090 | btmCausal_PSM / PropensityScoreMatching / score=LogisticRegression; all backend methods (same import graph) | lbId | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0091 | btmCausal_PSM / PropensityScoreMatching / score=Supplied; all backend methods (same import graph) | lbId | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0092 | btmCausal_PSM / PropensityScoreMatching / score=LogisticRegression; all backend methods (same import graph) | lbExact | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0093 | btmCausal_PSM / PropensityScoreMatching / score=Supplied; all backend methods (same import graph) | lbExact | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0094 |  / PropensityScoreMatching / new workbook only | (no RefEdit) | NATIVE_MODELS | Existing new-workbook report/diagnostic destination; no destination RefEdit — No destination RefEdit; managed writer/report semantics still regression-sensitive |
| MODEL-0095 |  / PropensityScoreMatching / Populate | lbAllColumns / cbSheetsList | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0096 |  / PropensityScoreMatching / reload | lbAllColumns / cbSheetsList | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |

### Ui21ControlCharts

| Mapping | Ribbon / Tag and mode | Field | Scenario | Whole / bounded control or inactive reason |
|---|---|---|---|---|
| UI-0421 | btm12_1ControlCharts / ControlCharts / individual sequence | lbValues | NATIVE_SPC | SPC: Values (B1:B13); Wide: B:D (B1:D13) |
| UI-0422 | btm12_1ControlCharts / ControlCharts / individual sequence | lbSubgroupID | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — role not used in selected data layout |
| UI-0423 | btm12_1ControlCharts / ControlCharts / individual sequence | lbCounts | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — role not used in selected data layout |
| UI-0424 | btm12_1ControlCharts / ControlCharts / individual sequence | lbSampleSize | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — role not used in selected data layout |
| UI-0425 | btm12_1ControlCharts / ControlCharts / individual sequence | lbExposure | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — role not used in selected data layout |
| UI-0426 | btm12_1ControlCharts / ControlCharts / individual sequence | lbLabels | NATIVE_SPC | SPC: Label (E1:E13) |
| UI-0427 | btm12_1ControlCharts / ControlCharts / individual sequence | lbSequence | NATIVE_SPC | SPC: Sequence (F1:F13) |
| UI-0428 | btm12_1ControlCharts / ControlCharts / wide subgroups | lbValues | NATIVE_SPC | SPC: Values (B1:B13); Wide: B:D (B1:D13) |
| UI-0429 | btm12_1ControlCharts / ControlCharts / wide subgroups | lbSubgroupID | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — role not used in selected data layout |
| UI-0430 | btm12_1ControlCharts / ControlCharts / wide subgroups | lbCounts | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — role not used in selected data layout |
| UI-0431 | btm12_1ControlCharts / ControlCharts / wide subgroups | lbSampleSize | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — role not used in selected data layout |
| UI-0432 | btm12_1ControlCharts / ControlCharts / wide subgroups | lbExposure | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — role not used in selected data layout |
| UI-0433 | btm12_1ControlCharts / ControlCharts / wide subgroups | lbLabels | NATIVE_SPC | SPC: Label (E1:E13) |
| UI-0434 | btm12_1ControlCharts / ControlCharts / wide subgroups | lbSequence | NATIVE_SPC | SPC: Sequence (F1:F13) |
| UI-0435 | btm12_1ControlCharts / ControlCharts / stacked observations | lbValues | NATIVE_SPC | SPC: Values (B1:B13); Wide: B:D (B1:D13) |
| UI-0436 | btm12_1ControlCharts / ControlCharts / stacked observations | lbSubgroupID | NATIVE_SPC | SPC: Subgroup (A1:A13) |
| UI-0437 | btm12_1ControlCharts / ControlCharts / stacked observations | lbCounts | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — role not used in selected data layout |
| UI-0438 | btm12_1ControlCharts / ControlCharts / stacked observations | lbSampleSize | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — role not used in selected data layout |
| UI-0439 | btm12_1ControlCharts / ControlCharts / stacked observations | lbExposure | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — role not used in selected data layout |
| UI-0440 | btm12_1ControlCharts / ControlCharts / stacked observations | lbLabels | NATIVE_SPC | SPC: Label (E1:E13) |
| UI-0441 | btm12_1ControlCharts / ControlCharts / stacked observations | lbSequence | NATIVE_SPC | SPC: Sequence (F1:F13) |
| UI-0442 | btm12_1ControlCharts / ControlCharts / aggregated counts | lbValues | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — role not used in selected data layout |
| UI-0443 | btm12_1ControlCharts / ControlCharts / aggregated counts | lbSubgroupID | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — role not used in selected data layout |
| UI-0444 | btm12_1ControlCharts / ControlCharts / aggregated counts | lbCounts | NATIVE_SPC | SPC: Count (G1:G13) |
| UI-0445 | btm12_1ControlCharts / ControlCharts / aggregated counts | lbSampleSize | NATIVE_SPC | SPC: SampleSize (H1:H13) |
| UI-0446 | btm12_1ControlCharts / ControlCharts / aggregated counts | lbExposure | NATIVE_SPC | SPC: Exposure (I1:I13) |
| UI-0447 | btm12_1ControlCharts / ControlCharts / aggregated counts | lbLabels | NATIVE_SPC | SPC: Label (E1:E13) |
| UI-0448 | btm12_1ControlCharts / ControlCharts / aggregated counts | lbSequence | NATIVE_SPC | SPC: Sequence (F1:F13) |
| UI-0449 | btm12_1ControlCharts / ControlCharts / Import stages | cbStageColumn | NATIVE_SPC | SPC: Stage (J1:J13) |
| UI-0450 | btm12_1ControlCharts / ControlCharts / Import stages | cbPhaseColumn | NATIVE_SPC | SPC: Phase (K1:K13) |
| UI-0451 | btm12_1ControlCharts / ControlCharts / Import exclusions | cbExclusionColumn | NATIVE_SPC | SPC: Excluded (L1:L13) |
| UI-0452 | btm12_1ControlCharts / ControlCharts / Import exclusions | cbExclusionReasonColumn | NATIVE_SPC | SPC: Reason (M1:M13) |
| UI-0453 | btm12_1ControlCharts / ControlCharts / Populate | lbAllColumns / worksheet header discovery | NATIVE_SPC | Load/reload SPC; inspect header discovery |

### Ui22MultivariateControlCharts

| Mapping | Ribbon / Tag and mode | Field | Scenario | Whole / bounded control or inactive reason |
|---|---|---|---|---|
| UI-0454 | btm12_2MultControlCharts / MultivariateControlCharts / individual observations | lbVariables | NATIVE_SPC | SPC: Values/Second (B1:C13) |
| UI-0455 | btm12_2MultControlCharts / MultivariateControlCharts / individual observations | lbSubgroupID | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — role not used in selected data layout |
| UI-0456 | btm12_2MultControlCharts / MultivariateControlCharts / individual observations | lbLabels | NATIVE_SPC | SPC: Label (E1:E13) |
| UI-0457 | btm12_2MultControlCharts / MultivariateControlCharts / individual observations | lbSequence | NATIVE_SPC | SPC: Sequence (F1:F13) |
| UI-0458 | btm12_2MultControlCharts / MultivariateControlCharts / grouped observations | lbVariables | NATIVE_SPC | SPC: Values/Second (B1:C13) |
| UI-0459 | btm12_2MultControlCharts / MultivariateControlCharts / grouped observations | lbSubgroupID | NATIVE_SPC | SPC: Subgroup (A1:A13) |
| UI-0460 | btm12_2MultControlCharts / MultivariateControlCharts / grouped observations | lbLabels | NATIVE_SPC | SPC: Label (E1:E13) |
| UI-0461 | btm12_2MultControlCharts / MultivariateControlCharts / grouped observations | lbSequence | NATIVE_SPC | SPC: Sequence (F1:F13) |
| UI-0462 | btm12_2MultControlCharts / MultivariateControlCharts / Import stages | cbStageColumn | NATIVE_SPC | SPC: Stage (J1:J13) |
| UI-0463 | btm12_2MultControlCharts / MultivariateControlCharts / Import stages | cbPhaseColumn | NATIVE_SPC | SPC: Phase (K1:K13) |
| UI-0464 | btm12_2MultControlCharts / MultivariateControlCharts / Import exclusions | cbExclusionColumn | NATIVE_SPC | SPC: Excluded (L1:L13) |
| UI-0465 | btm12_2MultControlCharts / MultivariateControlCharts / Import exclusions | cbExclusionReasonColumn | NATIVE_SPC | SPC: Reason (M1:M13) |
| UI-0466 | btm12_2MultControlCharts / MultivariateControlCharts / Populate | lbAllColumns / worksheet header discovery | NATIVE_SPC | Load/reload SPC; inspect header discovery |
| UI-0467 | btm12_2MultControlCharts / MultivariateControlCharts / import from current Excel selection | btImportHistoricalMean | NATIVE_SPC | Historical!A:A / A1:A2 numeric vector; Import mean |
| UI-0468 | btm12_2MultControlCharts / MultivariateControlCharts / import from current Excel selection | btImportHistoricalCovariance | NATIVE_SPC | Historical!C:D / C1:D2 numeric 2x2 matrix; Import covariance |

### Ui3XYZplot

| Mapping | Ribbon / Tag and mode | Field | Scenario | Whole / bounded control or inactive reason |
|---|---|---|---|---|
| UI-0087 | btm2_6XYZ / XYZ3DScatterplot / scatter | RefEdit1_X | NATIVE_PLOTS | XYZ!B:B / B1:B7 |
| UI-0088 | btm2_6XYZ / XYZ3DScatterplot / scatter | RefEdit2_Y | NATIVE_PLOTS | XYZ!C:C / C1:C7 |
| UI-0089 | btm2_6XYZ / XYZ3DScatterplot / scatter | RefEdit3_Z | NATIVE_PLOTS | XYZ!D:D / D1:D7 |
| UI-0090 | btm2_6XYZ / XYZ3DScatterplot / scatter | RefEdit4_Group | NATIVE_PLOTS | XYZ!A:A / A1:A7 |
| UI-0091 | btm2_6XYZ / XYZ3DScatterplot / scatter | RefEdit5_Labels | NATIVE_PLOTS | XYZ!E:E / E1:E7 |
| UI-0092 | btm2_6XYZ / XYZ3DScatterplot / animated GIF settings | RefEdit6_AnimatedGif | NATIVE_PLOTS | Frames!A:F / A1:F3 |
| UI-0093 | btm2_6XYZ / XYZ3DScatterplot / 3D object schema | RefEdit1_3Dobjects | NATIVE_PLOTS | Objects!A:E / A1:E2 |

### Ui4Cox

| Mapping | Ribbon / Tag and mode | Field | Scenario | Whole / bounded control or inactive reason |
|---|---|---|---|---|
| UI-0300 | btm6_3Cox/btm7_5Cox / CoxRegression / ordinary | (no RefEdit) | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — No RefEdit; model-derived selectors covered by separate model inventory |
| MODEL-0058 | btm6_3Cox/btm7_5Cox / CoxRegression / shipping | lbTime | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0059 | btm6_3Cox/btm7_5Cox / CoxRegression / shipping | lbCensoring | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0060 | btm6_3Cox/btm7_5Cox / CoxRegression / shipping | lbStrata | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0061 | btm6_3Cox/btm7_5Cox / CoxRegression / shipping | lbSelectedEffectsList | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0062 |  / CoxRegression / new workbook only | (no RefEdit) | NATIVE_MODELS | Existing new-workbook report/diagnostic destination; no destination RefEdit — No destination RefEdit; managed writer/report semantics still regression-sensitive |
| MODEL-0063 |  / CoxRegression / Populate | lbAllColumns / cbSheetsList | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0064 |  / CoxRegression / reload | lbAllColumns / cbSheetsList | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |

### Ui4KMandLogRank

| Mapping | Ribbon / Tag and mode | Field | Scenario | Whole / bounded control or inactive reason |
|---|---|---|---|---|
| UI-0073 | btm2_4KM/btm6_1KM / KaplanMeierPlot / ordinary | RefEdit1_SurvivalTime | NATIVE_SURVIVAL | Survival!A:A / A1:A7 |
| UI-0074 | btm2_4KM/btm6_1KM / KaplanMeierPlot / ordinary | RefEdit2_Censor | NATIVE_SURVIVAL | Survival!B:B / B1:B7 |
| UI-0075 | btm2_4KM/btm6_1KM / KaplanMeierPlot / ordinary | RefEdit3_GroupID | NATIVE_SURVIVAL | Survival!C:C / C1:C7 |
| UI-0076 | btm2_4KM/btm6_1KM / KaplanMeierPlot / ordinary | RefEdit4_StrataID | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — KM constructor disables strata; stale nonempty text import is source risk requiring characterization |
| UI-0077 | btm2_4KM/btm6_1KM / KaplanMeierPlot / existing range | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0078 | btm2_4KM/btm6_1KM / KaplanMeierPlot / new worksheet | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0079 | btm2_4KM/btm6_1KM / KaplanMeierPlot / new workbook | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0293 | btm6_2Logrank / LogrankTest / ordinary | RefEdit1_SurvivalTime | NATIVE_SURVIVAL | Survival!A:A / A1:A7 |
| UI-0294 | btm6_2Logrank / LogrankTest / ordinary | RefEdit2_Censor | NATIVE_SURVIVAL | Survival!B:B / B1:B7 |
| UI-0295 | btm6_2Logrank / LogrankTest / ordinary | RefEdit3_GroupID | NATIVE_SURVIVAL | Survival!C:C / C1:C7 |
| UI-0296 | btm6_2Logrank / LogrankTest / ordinary | RefEdit4_StrataID | NATIVE_SURVIVAL | Survival!D:D / D1:D7 |
| UI-0297 | btm6_2Logrank / LogrankTest / existing range | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0298 | btm6_2Logrank / LogrankTest / new worksheet | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0299 | btm6_2Logrank / LogrankTest / new workbook | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |

### Ui82x2

| Mapping | Ribbon / Tag and mode | Field | Scenario | Whole / bounded control or inactive reason |
|---|---|---|---|---|
| UI-0267 | btm5_12x2 / T2x2Table / worksheet counts / ratio plots off | RefEdit1_WorksheetData | NATIVE_BLOCKS_COUNTS | TwoByTwo!A:B / A1:B2 (no headings); OR/RR on and off |
| UI-0268 | btm5_12x2 / T2x2Table / screen counts / ratio plots off | RefEdit1_WorksheetData | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — four NumericUpDown counts are source; worksheet selector disabled |
| UI-0269 | btm5_12x2 / T2x2Table / worksheet counts / OR/RR plots on | RefEdit1_WorksheetData | NATIVE_BLOCKS_COUNTS | TwoByTwo!A:B / A1:B2 (no headings); OR/RR on and off |
| UI-0270 | btm5_12x2 / T2x2Table / screen counts / OR/RR plots on | RefEdit1_WorksheetData | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — four NumericUpDown counts are source; worksheet selector disabled |
| UI-0271 | btm5_12x2 / T2x2Table / existing range | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0272 | btm5_12x2 / T2x2Table / new worksheet | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0273 | btm5_12x2 / T2x2Table / new workbook | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0274 | btm5_12x2 / T2x2Table / existing range / chart session | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |

### Ui8Proportions

| Mapping | Ribbon / Tag and mode | Field | Scenario | Whole / bounded control or inactive reason |
|---|---|---|---|---|
| UI-0285 | btm5_4Proportions / Proportions / existing range | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0286 | btm5_4Proportions / Proportions / new worksheet | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0287 | btm5_4Proportions / Proportions / new workbook | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |

### Ui99ExportChart

| Mapping | Ribbon / Tag and mode | Field | Scenario | Whole / bounded control or inactive reason |
|---|---|---|---|---|
| UI-0473 | btn00_5ExportChart / ExportChart / ordinary | (no RefEdit) | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — Utility/settings/help/chart export action; no statistical range acquisition RefEdit |

### Ui9ANOVA2nested

| Mapping | Ribbon / Tag and mode | Field | Scenario | Whole / bounded control or inactive reason |
|---|---|---|---|---|
| UI-0207 | btm3_5TwoWayNested / TwoWayNestedANOVA / ordinary | RefEdit1_Group | NATIVE_PAIRED | Nested!A:A / A1:A13 |
| UI-0208 | btm3_5TwoWayNested / TwoWayNestedANOVA / ordinary | RefEdit2_nested | NATIVE_PAIRED | Nested!B:B / B1:B13 |
| UI-0209 | btm3_5TwoWayNested / TwoWayNestedANOVA / ordinary | RefEdit3_Data | NATIVE_PAIRED | Nested!C:D / C1:D13 |
| UI-0210 | btm3_5TwoWayNested / TwoWayNestedANOVA / existing range | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0211 | btm3_5TwoWayNested / TwoWayNestedANOVA / new worksheet | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0212 | btm3_5TwoWayNested / TwoWayNestedANOVA / new workbook | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0364 | btn10_1PassingBablok / PassingBablokRegression / no subject/group | RefEdit1_Group | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — optional grouping/subject control blank; omitted from acquisition |
| UI-0365 | btn10_1PassingBablok / PassingBablokRegression / no subject/group | RefEdit2_nested | NATIVE_PAIRED | Nested!C:C / C1:C13 |
| UI-0366 | btn10_1PassingBablok / PassingBablokRegression / no subject/group | RefEdit3_Data | NATIVE_PAIRED | Nested!D:D / D1:D13 |
| UI-0367 | btn10_1PassingBablok / PassingBablokRegression / subject/group specified | RefEdit1_Group | NATIVE_PAIRED | Nested!A:A / A1:A13 |
| UI-0368 | btn10_1PassingBablok / PassingBablokRegression / subject/group specified | RefEdit2_nested | NATIVE_PAIRED | Nested!C:C / C1:C13 |
| UI-0369 | btn10_1PassingBablok / PassingBablokRegression / subject/group specified | RefEdit3_Data | NATIVE_PAIRED | Nested!D:D / D1:D13 |
| UI-0370 | btn10_1PassingBablok / PassingBablokRegression / existing range | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0371 | btn10_1PassingBablok / PassingBablokRegression / new worksheet | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0372 | btn10_1PassingBablok / PassingBablokRegression / new workbook | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0388 | btn10_3Bland / BlandAltman / no subject/group | RefEdit1_Group | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — optional grouping/subject control blank; omitted from acquisition |
| UI-0389 | btn10_3Bland / BlandAltman / no subject/group | RefEdit2_nested | NATIVE_PAIRED | Nested!C:C / C1:C13 |
| UI-0390 | btn10_3Bland / BlandAltman / no subject/group | RefEdit3_Data | NATIVE_PAIRED | Nested!D:D / D1:D13 |
| UI-0391 | btn10_3Bland / BlandAltman / subject/group specified | RefEdit1_Group | NATIVE_PAIRED | Nested!A:A / A1:A13 |
| UI-0392 | btn10_3Bland / BlandAltman / subject/group specified | RefEdit2_nested | NATIVE_PAIRED | Nested!C:C / C1:C13 |
| UI-0393 | btn10_3Bland / BlandAltman / subject/group specified | RefEdit3_Data | NATIVE_PAIRED | Nested!D:D / D1:D13 |
| UI-0394 | btn10_3Bland / BlandAltman / existing range | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0395 | btn10_3Bland / BlandAltman / new worksheet | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0396 | btn10_3Bland / BlandAltman / new workbook | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |

### UiGLM

| Mapping | Ribbon / Tag and mode | Field | Scenario | Whole / bounded control or inactive reason |
|---|---|---|---|---|
| UI-0301 | btm7_1LM / MultipleLinearRegressionLM / ordinary | (no RefEdit) | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — No RefEdit; model-derived selectors covered by separate model inventory |
| UI-0302 | btm7_2GLM / GeneralizedLinearModelsGLM / ordinary | (no RefEdit) | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — No RefEdit; model-derived selectors covered by separate model inventory |
| UI-0303 | btm7_3GLM_NB2 / NegativeBinomialRegressionNB2 / ordinary | (no RefEdit) | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — No RefEdit; model-derived selectors covered by separate model inventory |
| UI-0307 | btm7_6ZIP / ZeroInflatedPoissonRegression / ordinary | (no RefEdit) | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — No RefEdit; model-derived selectors covered by separate model inventory |
| UI-0308 | btm7_7MultiLogit / MultinomialLogisticRegression / ordinary | (no RefEdit) | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — No RefEdit; model-derived selectors covered by separate model inventory |
| UI-0309 | btm7_8OrdLogit / OrdinalLogisticRegression / ordinary | (no RefEdit) | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — No RefEdit; model-derived selectors covered by separate model inventory |
| MODEL-0001 | btm7_1LM / MultipleLinearRegressionLM / shipping | lbY | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0002 | btm7_1LM / MultipleLinearRegressionLM / shipping | lbSelectedEffectsList | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0003 | btm7_1LM / MultipleLinearRegressionLM / shipping | lbOffset | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — hidden and unused for LM |
| MODEL-0004 | btm7_1LM / MultipleLinearRegressionLM / shipping | lbWeights | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0005 | btm7_1LM / MultipleLinearRegressionLM / shipping | lbSelectedEffectsListLogistic | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — ZIP tab removed for this mode |
| MODEL-0006 |  / MultipleLinearRegressionLM / new workbook only | (no RefEdit) | NATIVE_MODELS | Existing new-workbook report/diagnostic destination; no destination RefEdit — No destination RefEdit; managed writer/report semantics still regression-sensitive |
| MODEL-0007 |  / MultipleLinearRegressionLM / Populate | lbAllColumns / cbSheetsList | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0008 |  / MultipleLinearRegressionLM / reload | lbAllColumns / cbSheetsList | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0009 | btm7_2GLM / GeneralizedLinearModelsGLM / shipping | lbY | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0010 | btm7_2GLM / GeneralizedLinearModelsGLM / shipping | lbSelectedEffectsList | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0011 | btm7_2GLM / GeneralizedLinearModelsGLM / shipping | lbOffset | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0012 | btm7_2GLM / GeneralizedLinearModelsGLM / shipping | lbWeights | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0013 | btm7_2GLM / GeneralizedLinearModelsGLM / shipping | lbSelectedEffectsListLogistic | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — ZIP tab removed for this mode |
| MODEL-0014 |  / GeneralizedLinearModelsGLM / new workbook only | (no RefEdit) | NATIVE_MODELS | Existing new-workbook report/diagnostic destination; no destination RefEdit — No destination RefEdit; managed writer/report semantics still regression-sensitive |
| MODEL-0015 |  / GeneralizedLinearModelsGLM / Populate | lbAllColumns / cbSheetsList | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0016 |  / GeneralizedLinearModelsGLM / reload | lbAllColumns / cbSheetsList | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0017 | btm7_3GLM_NB2 / NegativeBinomialRegressionNB2 / shipping | lbY | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0018 | btm7_3GLM_NB2 / NegativeBinomialRegressionNB2 / shipping | lbSelectedEffectsList | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0019 | btm7_3GLM_NB2 / NegativeBinomialRegressionNB2 / shipping | lbOffset | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0020 | btm7_3GLM_NB2 / NegativeBinomialRegressionNB2 / shipping | lbWeights | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0021 | btm7_3GLM_NB2 / NegativeBinomialRegressionNB2 / shipping | lbSelectedEffectsListLogistic | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — ZIP tab removed for this mode |
| MODEL-0022 |  / NegativeBinomialRegressionNB2 / new workbook only | (no RefEdit) | NATIVE_MODELS | Existing new-workbook report/diagnostic destination; no destination RefEdit — No destination RefEdit; managed writer/report semantics still regression-sensitive |
| MODEL-0023 |  / NegativeBinomialRegressionNB2 / Populate | lbAllColumns / cbSheetsList | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0024 |  / NegativeBinomialRegressionNB2 / reload | lbAllColumns / cbSheetsList | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0025 | btm7_6ZIP / ZeroInflatedPoissonRegression / shipping | lbY | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0026 | btm7_6ZIP / ZeroInflatedPoissonRegression / shipping | lbSelectedEffectsList | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0027 | btm7_6ZIP / ZeroInflatedPoissonRegression / shipping | lbOffset | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0028 | btm7_6ZIP / ZeroInflatedPoissonRegression / shipping | lbWeights | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — disabled in ZIP constructor |
| MODEL-0029 | btm7_6ZIP / ZeroInflatedPoissonRegression / shipping | lbSelectedEffectsListLogistic | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0030 |  / ZeroInflatedPoissonRegression / new workbook only | (no RefEdit) | NATIVE_MODELS | Existing new-workbook report/diagnostic destination; no destination RefEdit — No destination RefEdit; managed writer/report semantics still regression-sensitive |
| MODEL-0031 |  / ZeroInflatedPoissonRegression / Populate | lbAllColumns / cbSheetsList | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0032 |  / ZeroInflatedPoissonRegression / reload | lbAllColumns / cbSheetsList | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0033 | btm7_7MultiLogit / MultinomialLogisticRegression / shipping | lbY | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0034 | btm7_7MultiLogit / MultinomialLogisticRegression / shipping | lbSelectedEffectsList | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0035 | btm7_7MultiLogit / MultinomialLogisticRegression / shipping | lbOffset | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0036 | btm7_7MultiLogit / MultinomialLogisticRegression / shipping | lbWeights | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0037 | btm7_7MultiLogit / MultinomialLogisticRegression / shipping | lbSelectedEffectsListLogistic | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — ZIP tab removed for this mode |
| MODEL-0038 |  / MultinomialLogisticRegression / new workbook only | (no RefEdit) | NATIVE_MODELS | Existing new-workbook report/diagnostic destination; no destination RefEdit — No destination RefEdit; managed writer/report semantics still regression-sensitive |
| MODEL-0039 |  / MultinomialLogisticRegression / Populate | lbAllColumns / cbSheetsList | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0040 |  / MultinomialLogisticRegression / reload | lbAllColumns / cbSheetsList | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0041 | btm7_8OrdLogit / OrdinalLogisticRegression / shipping | lbY | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0042 | btm7_8OrdLogit / OrdinalLogisticRegression / shipping | lbSelectedEffectsList | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0043 | btm7_8OrdLogit / OrdinalLogisticRegression / shipping | lbOffset | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0044 | btm7_8OrdLogit / OrdinalLogisticRegression / shipping | lbWeights | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0045 | btm7_8OrdLogit / OrdinalLogisticRegression / shipping | lbSelectedEffectsListLogistic | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — ZIP tab removed for this mode |
| MODEL-0046 |  / OrdinalLogisticRegression / new workbook only | (no RefEdit) | NATIVE_MODELS | Existing new-workbook report/diagnostic destination; no destination RefEdit — No destination RefEdit; managed writer/report semantics still regression-sensitive |
| MODEL-0047 |  / OrdinalLogisticRegression / Populate | lbAllColumns / cbSheetsList | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |
| MODEL-0048 |  / OrdinalLogisticRegression / reload | lbAllColumns / cbSheetsList | NATIVE_MODELS | Use Model fixture role table; list selectors generate whole columns internally |

### UiTwoInputRefedits

| Mapping | Ribbon / Tag and mode | Field | Scenario | Whole / bounded control or inactive reason |
|---|---|---|---|---|
| UI-0182 | btm3_1PairedT / PairedSingleSampleTTests / ordinary | RefEdit1 | NATIVE_PAIRED | Paired!B:B / B1:B13 |
| UI-0183 | btm3_1PairedT / PairedSingleSampleTTests / ordinary | RefEdit2 | NATIVE_PAIRED | Paired!C:C / C1:C13 |
| UI-0184 | btm3_1PairedT / PairedSingleSampleTTests / ordinary | RefEditDemingSDx | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — pointwise SD controls active only in Deming known pointwise SD variance mode |
| UI-0185 | btm3_1PairedT / PairedSingleSampleTTests / ordinary | RefEditDemingSDy | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — pointwise SD controls active only in Deming known pointwise SD variance mode |
| UI-0186 | btm3_1PairedT / PairedSingleSampleTTests / existing range | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0187 | btm3_1PairedT / PairedSingleSampleTTests / new worksheet | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0188 | btm3_1PairedT / PairedSingleSampleTTests / new workbook | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0220 | btm4_2Wilcoxon / WilcoxonSignedRankTest / ordinary | RefEdit1 | NATIVE_PAIRED | Paired!B:B / B1:B13 |
| UI-0221 | btm4_2Wilcoxon / WilcoxonSignedRankTest / ordinary | RefEdit2 | NATIVE_PAIRED | Paired!C:C / C1:C13 |
| UI-0222 | btm4_2Wilcoxon / WilcoxonSignedRankTest / ordinary | RefEditDemingSDx | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — pointwise SD controls active only in Deming known pointwise SD variance mode |
| UI-0223 | btm4_2Wilcoxon / WilcoxonSignedRankTest / ordinary | RefEditDemingSDy | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — pointwise SD controls active only in Deming known pointwise SD variance mode |
| UI-0224 | btm4_2Wilcoxon / WilcoxonSignedRankTest / existing range | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0225 | btm4_2Wilcoxon / WilcoxonSignedRankTest / new worksheet | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0226 | btm4_2Wilcoxon / WilcoxonSignedRankTest / new workbook | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0246 | btm4_7Spearman / SpearmanRankCorrelation / ordinary | RefEdit1 | NATIVE_PAIRED | Paired!B:B / B1:B13 |
| UI-0247 | btm4_7Spearman / SpearmanRankCorrelation / ordinary | RefEdit2 | NATIVE_PAIRED | Paired!C:C / C1:C13 |
| UI-0248 | btm4_7Spearman / SpearmanRankCorrelation / ordinary | RefEditDemingSDx | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — pointwise SD controls active only in Deming known pointwise SD variance mode |
| UI-0249 | btm4_7Spearman / SpearmanRankCorrelation / ordinary | RefEditDemingSDy | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — pointwise SD controls active only in Deming known pointwise SD variance mode |
| UI-0250 | btm4_7Spearman / SpearmanRankCorrelation / existing range | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0251 | btm4_7Spearman / SpearmanRankCorrelation / new worksheet | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0252 | btm4_7Spearman / SpearmanRankCorrelation / new workbook | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0253 | btm4_8Kendall / KendallSRankCorrelation / ordinary | RefEdit1 | NATIVE_PAIRED | Paired!B:B / B1:B13 |
| UI-0254 | btm4_8Kendall / KendallSRankCorrelation / ordinary | RefEdit2 | NATIVE_PAIRED | Paired!C:C / C1:C13 |
| UI-0255 | btm4_8Kendall / KendallSRankCorrelation / ordinary | RefEditDemingSDx | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — pointwise SD controls active only in Deming known pointwise SD variance mode |
| UI-0256 | btm4_8Kendall / KendallSRankCorrelation / ordinary | RefEditDemingSDy | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — pointwise SD controls active only in Deming known pointwise SD variance mode |
| UI-0257 | btm4_8Kendall / KendallSRankCorrelation / existing range | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0258 | btm4_8Kendall / KendallSRankCorrelation / new worksheet | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0259 | btm4_8Kendall / KendallSRankCorrelation / new workbook | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0260 | btm4_9TheilSen / TheilSenSimpleRegression / ordinary | RefEdit1 | NATIVE_PAIRED | Paired!B:B / B1:B13 |
| UI-0261 | btm4_9TheilSen / TheilSenSimpleRegression / ordinary | RefEdit2 | NATIVE_PAIRED | Paired!C:C / C1:C13 |
| UI-0262 | btm4_9TheilSen / TheilSenSimpleRegression / ordinary | RefEditDemingSDx | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — pointwise SD controls active only in Deming known pointwise SD variance mode |
| UI-0263 | btm4_9TheilSen / TheilSenSimpleRegression / ordinary | RefEditDemingSDy | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — pointwise SD controls active only in Deming known pointwise SD variance mode |
| UI-0264 | btm4_9TheilSen / TheilSenSimpleRegression / existing range | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0265 | btm4_9TheilSen / TheilSenSimpleRegression / new worksheet | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0266 | btm4_9TheilSen / TheilSenSimpleRegression / new workbook | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0310 | btn8_1Hotteling / HotellingSTSquaredTest / unpaired | RefEdit1 | NATIVE_PAIRED | Multivariate!B:C / B1:C13 |
| UI-0311 | btn8_1Hotteling / HotellingSTSquaredTest / unpaired | RefEdit2 | NATIVE_PAIRED | Multivariate!D:E / D1:E13 |
| UI-0312 | btn8_1Hotteling / HotellingSTSquaredTest / unpaired | RefEditDemingSDx | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — pointwise SD controls active only in Deming known pointwise SD variance mode |
| UI-0313 | btn8_1Hotteling / HotellingSTSquaredTest / unpaired | RefEditDemingSDy | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — pointwise SD controls active only in Deming known pointwise SD variance mode |
| UI-0314 | btn8_1Hotteling / HotellingSTSquaredTest / paired | RefEdit1 | NATIVE_PAIRED | Multivariate!B:C / B1:C13 |
| UI-0315 | btn8_1Hotteling / HotellingSTSquaredTest / paired | RefEdit2 | NATIVE_PAIRED | Multivariate!D:E / D1:E13 |
| UI-0316 | btn8_1Hotteling / HotellingSTSquaredTest / paired | RefEditDemingSDx | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — pointwise SD controls active only in Deming known pointwise SD variance mode |
| UI-0317 | btn8_1Hotteling / HotellingSTSquaredTest / paired | RefEditDemingSDy | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — pointwise SD controls active only in Deming known pointwise SD variance mode |
| UI-0318 | btn8_1Hotteling / HotellingSTSquaredTest / single-reference-row | RefEdit1 | NATIVE_PAIRED | Multivariate!B:C / B1:C13 |
| UI-0319 | btn8_1Hotteling / HotellingSTSquaredTest / single-reference-row | RefEdit2 | NATIVE_PAIRED | Multivariate!D2:E2 (one explicit reference row) |
| UI-0320 | btn8_1Hotteling / HotellingSTSquaredTest / single-reference-row | RefEditDemingSDx | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — pointwise SD controls active only in Deming known pointwise SD variance mode |
| UI-0321 | btn8_1Hotteling / HotellingSTSquaredTest / single-reference-row | RefEditDemingSDy | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — pointwise SD controls active only in Deming known pointwise SD variance mode |
| UI-0322 | btn8_1Hotteling / HotellingSTSquaredTest / existing range | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0323 | btn8_1Hotteling / HotellingSTSquaredTest / new worksheet | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0324 | btn8_1Hotteling / HotellingSTSquaredTest / new workbook | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0373 | btn10_2Deming / DemingRegression / constant lambda | RefEdit1 | NATIVE_PAIRED | Paired!B:B / B1:B13 |
| UI-0374 | btn10_2Deming / DemingRegression / constant lambda | RefEdit2 | NATIVE_PAIRED | Paired!C:C / C1:C13 |
| UI-0375 | btn10_2Deming / DemingRegression / constant lambda | RefEditDemingSDx | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — pointwise SD controls active only in Deming known pointwise SD variance mode |
| UI-0376 | btn10_2Deming / DemingRegression / constant lambda | RefEditDemingSDy | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — pointwise SD controls active only in Deming known pointwise SD variance mode |
| UI-0377 | btn10_2Deming / DemingRegression / constant CV | RefEdit1 | NATIVE_PAIRED | Paired!B:B / B1:B13 |
| UI-0378 | btn10_2Deming / DemingRegression / constant CV | RefEdit2 | NATIVE_PAIRED | Paired!C:C / C1:C13 |
| UI-0379 | btn10_2Deming / DemingRegression / constant CV | RefEditDemingSDx | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — pointwise SD controls active only in Deming known pointwise SD variance mode |
| UI-0380 | btn10_2Deming / DemingRegression / constant CV | RefEditDemingSDy | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — pointwise SD controls active only in Deming known pointwise SD variance mode |
| UI-0381 | btn10_2Deming / DemingRegression / known pointwise SD | RefEdit1 | NATIVE_PAIRED | Paired!B:B / B1:B13 |
| UI-0382 | btn10_2Deming / DemingRegression / known pointwise SD | RefEdit2 | NATIVE_PAIRED | Paired!C:C / C1:C13 |
| UI-0383 | btn10_2Deming / DemingRegression / known pointwise SD | RefEditDemingSDx | NATIVE_PAIRED | Paired!E:E / E1:E13 |
| UI-0384 | btn10_2Deming / DemingRegression / known pointwise SD | RefEditDemingSDy | NATIVE_PAIRED | Paired!F:F / F1:F13 |
| UI-0385 | btn10_2Deming / DemingRegression / existing range | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0386 | btn10_2Deming / DemingRegression / new worksheet | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0387 | btn10_2Deming / DemingRegression / new workbook | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0397 | btn10_4LCCC / LinsCCC / ordinary | RefEdit1 | NATIVE_PAIRED | Paired!B:B / B1:B13 |
| UI-0398 | btn10_4LCCC / LinsCCC / ordinary | RefEdit2 | NATIVE_PAIRED | Paired!C:C / C1:C13 |
| UI-0399 | btn10_4LCCC / LinsCCC / ordinary | RefEditDemingSDx | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — pointwise SD controls active only in Deming known pointwise SD variance mode |
| UI-0400 | btn10_4LCCC / LinsCCC / ordinary | RefEditDemingSDy | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — pointwise SD controls active only in Deming known pointwise SD variance mode |
| UI-0401 | btn10_4LCCC / LinsCCC / existing range | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0402 | btn10_4LCCC / LinsCCC / new worksheet | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0403 | btn10_4LCCC / LinsCCC / new workbook | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0404 | btn10_5Cohen / CohensKappa / header checked | RefEdit1 | NATIVE_PAIRED | Paired!B:B / B1:B13 |
| UI-0405 | btn10_5Cohen / CohensKappa / header checked | RefEdit2 | NATIVE_PAIRED | Paired!C:C / C1:C13 |
| UI-0406 | btn10_5Cohen / CohensKappa / header checked | RefEditDemingSDx | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — pointwise SD controls active only in Deming known pointwise SD variance mode |
| UI-0407 | btn10_5Cohen / CohensKappa / header checked | RefEditDemingSDy | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — pointwise SD controls active only in Deming known pointwise SD variance mode |
| UI-0408 | btn10_5Cohen / CohensKappa / header unchecked | RefEdit1 | NATIVE_PAIRED | Paired!B:B / B1:B13 |
| UI-0409 | btn10_5Cohen / CohensKappa / header unchecked | RefEdit2 | NATIVE_PAIRED | Paired!C:C / C1:C13 |
| UI-0410 | btn10_5Cohen / CohensKappa / header unchecked | RefEditDemingSDx | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — pointwise SD controls active only in Deming known pointwise SD variance mode |
| UI-0411 | btn10_5Cohen / CohensKappa / header unchecked | RefEditDemingSDy | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — pointwise SD controls active only in Deming known pointwise SD variance mode |
| UI-0412 | btn10_5Cohen / CohensKappa / existing range | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0413 | btn10_5Cohen / CohensKappa / new worksheet | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0414 | btn10_5Cohen / CohensKappa / new workbook | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |

### UibyID

| Mapping | Ribbon / Tag and mode | Field | Scenario | Whole / bounded control or inactive reason |
|---|---|---|---|---|
| UI-0001 | btm1_1Normaility / NormalityTests / by-ID / KS off | RefEdit1 | NATIVE_GROUPED | Grouped!A:A / A1:A25 |
| UI-0002 | btm1_1Normaility / NormalityTests / by-ID / KS off | RefEdit2 | NATIVE_GROUPED | Grouped!B:B / B1:B25 |
| UI-0003 | btm1_1Normaility / NormalityTests / by-ID / KS fixed null | RefEdit1 | NATIVE_GROUPED | Grouped!A:A / A1:A25 |
| UI-0004 | btm1_1Normaility / NormalityTests / by-ID / KS fixed null | RefEdit2 | NATIVE_GROUPED | Grouped!B:B / B1:B25 |
| UI-0005 | btm1_1Normaility / NormalityTests / by-ID / KS fitted normal | RefEdit1 | NATIVE_GROUPED | Grouped!A:A / A1:A25 |
| UI-0006 | btm1_1Normaility / NormalityTests / by-ID / KS fitted normal | RefEdit2 | NATIVE_GROUPED | Grouped!B:B / B1:B25 |
| UI-0007 | btm1_1Normaility / NormalityTests / by-column / KS off | RefEdit1 | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — by-column layout uses RefEdit2 selected independent columns; RefEdit1 disabled |
| UI-0008 | btm1_1Normaility / NormalityTests / by-column / KS off | RefEdit2 | NATIVE_GROUPED | Grouped!B:D / B1:D25 |
| UI-0009 | btm1_1Normaility / NormalityTests / by-column / KS fixed null | RefEdit1 | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — by-column layout uses RefEdit2 selected independent columns; RefEdit1 disabled |
| UI-0010 | btm1_1Normaility / NormalityTests / by-column / KS fixed null | RefEdit2 | NATIVE_GROUPED | Grouped!B:D / B1:D25 |
| UI-0011 | btm1_1Normaility / NormalityTests / by-column / KS fitted normal | RefEdit1 | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — by-column layout uses RefEdit2 selected independent columns; RefEdit1 disabled |
| UI-0012 | btm1_1Normaility / NormalityTests / by-column / KS fitted normal | RefEdit2 | NATIVE_GROUPED | Grouped!B:D / B1:D25 |
| UI-0013 | btm1_1Normaility / NormalityTests / existing range | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0014 | btm1_1Normaility / NormalityTests / new worksheet | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0015 | btm1_1Normaility / NormalityTests / new workbook | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0016 | btm1_2Outliers / UnivariateOutliers / by-ID / Grubbs | RefEdit1 | NATIVE_GROUPED | Grouped!A:A / A1:A25 |
| UI-0017 | btm1_2Outliers / UnivariateOutliers / by-ID / Grubbs | RefEdit2 | NATIVE_GROUPED | Grouped!B:B / B1:B25 |
| UI-0018 | btm1_2Outliers / UnivariateOutliers / by-ID / Rosner | RefEdit1 | NATIVE_GROUPED | Grouped!A:A / A1:A25 |
| UI-0019 | btm1_2Outliers / UnivariateOutliers / by-ID / Rosner | RefEdit2 | NATIVE_GROUPED | Grouped!B:B / B1:B25 |
| UI-0020 | btm1_2Outliers / UnivariateOutliers / by-column / Grubbs | RefEdit1 | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — by-column layout uses RefEdit2 selected independent columns; RefEdit1 disabled |
| UI-0021 | btm1_2Outliers / UnivariateOutliers / by-column / Grubbs | RefEdit2 | NATIVE_GROUPED | Grouped!B:D / B1:D25 |
| UI-0022 | btm1_2Outliers / UnivariateOutliers / by-column / Rosner | RefEdit1 | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — by-column layout uses RefEdit2 selected independent columns; RefEdit1 disabled |
| UI-0023 | btm1_2Outliers / UnivariateOutliers / by-column / Rosner | RefEdit2 | NATIVE_GROUPED | Grouped!B:D / B1:D25 |
| UI-0024 | btm1_2Outliers / UnivariateOutliers / existing range | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0025 | btm1_2Outliers / UnivariateOutliers / new worksheet | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0026 | btm1_2Outliers / UnivariateOutliers / new workbook | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0027 | btm1_3HomogeneityVar / HomogeneityOfVariance / by-ID / Cochran off | RefEdit1 | NATIVE_GROUPED | Grouped!A:A / A1:A25 |
| UI-0028 | btm1_3HomogeneityVar / HomogeneityOfVariance / by-ID / Cochran off | RefEdit2 | NATIVE_GROUPED | Grouped!B:B / B1:B25 |
| UI-0029 | btm1_3HomogeneityVar / HomogeneityOfVariance / by-ID / Cochran on | RefEdit1 | NATIVE_GROUPED | Grouped!A:A / A1:A25 |
| UI-0030 | btm1_3HomogeneityVar / HomogeneityOfVariance / by-ID / Cochran on | RefEdit2 | NATIVE_GROUPED | Grouped!B:B / B1:B25 |
| UI-0031 | btm1_3HomogeneityVar / HomogeneityOfVariance / by-column / Cochran off | RefEdit1 | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — by-column layout uses RefEdit2 selected independent columns; RefEdit1 disabled |
| UI-0032 | btm1_3HomogeneityVar / HomogeneityOfVariance / by-column / Cochran off | RefEdit2 | NATIVE_GROUPED | Grouped!B:D / B1:D25 |
| UI-0033 | btm1_3HomogeneityVar / HomogeneityOfVariance / by-column / Cochran on | RefEdit1 | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — by-column layout uses RefEdit2 selected independent columns; RefEdit1 disabled |
| UI-0034 | btm1_3HomogeneityVar / HomogeneityOfVariance / by-column / Cochran on | RefEdit2 | NATIVE_GROUPED | Grouped!B:D / B1:D25 |
| UI-0035 | btm1_3HomogeneityVar / HomogeneityOfVariance / existing range | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0036 | btm1_3HomogeneityVar / HomogeneityOfVariance / new worksheet | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0037 | btm1_3HomogeneityVar / HomogeneityOfVariance / new workbook | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0038 | btm1_4Symmetry / Symmetry / by-ID / ordinary | RefEdit1 | NATIVE_GROUPED | Grouped!A:A / A1:A25 |
| UI-0039 | btm1_4Symmetry / Symmetry / by-ID / ordinary | RefEdit2 | NATIVE_GROUPED | Grouped!B:B / B1:B25 |
| UI-0040 | btm1_4Symmetry / Symmetry / by-column / ordinary | RefEdit1 | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — by-column layout uses RefEdit2 selected independent columns; RefEdit1 disabled |
| UI-0041 | btm1_4Symmetry / Symmetry / by-column / ordinary | RefEdit2 | NATIVE_GROUPED | Grouped!B:D / B1:D25 |
| UI-0042 | btm1_4Symmetry / Symmetry / existing range | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0043 | btm1_4Symmetry / Symmetry / new worksheet | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0044 | btm1_4Symmetry / Symmetry / new workbook | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0045 | btm1_5Desc / DescriptiveStatistics / by-ID / ordinary | RefEdit1 | NATIVE_GROUPED | Grouped!A:A / A1:A25 |
| UI-0046 | btm1_5Desc / DescriptiveStatistics / by-ID / ordinary | RefEdit2 | NATIVE_GROUPED | Grouped!B:B / B1:B25 |
| UI-0047 | btm1_5Desc / DescriptiveStatistics / by-column / ordinary | RefEdit1 | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — by-column layout uses RefEdit2 selected independent columns; RefEdit1 disabled |
| UI-0048 | btm1_5Desc / DescriptiveStatistics / by-column / ordinary | RefEdit2 | NATIVE_GROUPED | Grouped!B:D / B1:D25 |
| UI-0049 | btm1_5Desc / DescriptiveStatistics / existing range | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0050 | btm1_5Desc / DescriptiveStatistics / new worksheet | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0051 | btm1_5Desc / DescriptiveStatistics / new workbook | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0052 | btm2_1Histogram / Histogram / by-ID / ordinary | RefEdit1 | NATIVE_GROUPED | Grouped!A:A / A1:A25 |
| UI-0053 | btm2_1Histogram / Histogram / by-ID / ordinary | RefEdit2 | NATIVE_GROUPED | Grouped!B:B / B1:B25 |
| UI-0054 | btm2_1Histogram / Histogram / by-column / ordinary | RefEdit1 | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — by-column layout uses RefEdit2 selected independent columns; RefEdit1 disabled |
| UI-0055 | btm2_1Histogram / Histogram / by-column / ordinary | RefEdit2 | NATIVE_GROUPED | Grouped!B:D / B1:D25 |
| UI-0056 | btm2_1Histogram / Histogram / existing range | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0057 | btm2_1Histogram / Histogram / new worksheet | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0058 | btm2_1Histogram / Histogram / new workbook | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0059 | btm2_2Box / BoxAndWhiskers / by-ID / ordinary | RefEdit1 | NATIVE_GROUPED | Grouped!A:A / A1:A25 |
| UI-0060 | btm2_2Box / BoxAndWhiskers / by-ID / ordinary | RefEdit2 | NATIVE_GROUPED | Grouped!B:B / B1:B25 |
| UI-0061 | btm2_2Box / BoxAndWhiskers / by-column / ordinary | RefEdit1 | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — by-column layout uses RefEdit2 selected independent columns; RefEdit1 disabled |
| UI-0062 | btm2_2Box / BoxAndWhiskers / by-column / ordinary | RefEdit2 | NATIVE_GROUPED | Grouped!B:D / B1:D25 |
| UI-0063 | btm2_2Box / BoxAndWhiskers / existing range | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0064 | btm2_2Box / BoxAndWhiskers / new worksheet | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0065 | btm2_2Box / BoxAndWhiskers / new workbook | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0066 | btm2_3ROC / ROCCurve / by-ID / ordinary | RefEdit1 | NATIVE_GROUPED | Grouped!A:A / A1:A25 |
| UI-0067 | btm2_3ROC / ROCCurve / by-ID / ordinary | RefEdit2 | NATIVE_GROUPED | Grouped!B:B / B1:B25 |
| UI-0068 | btm2_3ROC / ROCCurve / by-column / ordinary | RefEdit1 | NATIVE_GROUPED | Grouped!B:B / B1:B25 |
| UI-0069 | btm2_3ROC / ROCCurve / by-column / ordinary | RefEdit2 | NATIVE_GROUPED | Grouped!C:C / C1:C25 |
| UI-0070 | btm2_3ROC / ROCCurve / existing range | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0071 | btm2_3ROC / ROCCurve / new worksheet | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0072 | btm2_3ROC / ROCCurve / new workbook | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0080 | btm2_5Normal / NormalPlot / by-ID / ordinary | RefEdit1 | NATIVE_GROUPED | Grouped!A:A / A1:A25 |
| UI-0081 | btm2_5Normal / NormalPlot / by-ID / ordinary | RefEdit2 | NATIVE_GROUPED | Grouped!B:B / B1:B25 |
| UI-0082 | btm2_5Normal / NormalPlot / by-column / ordinary | RefEdit1 | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — by-column layout uses RefEdit2 selected independent columns; RefEdit1 disabled |
| UI-0083 | btm2_5Normal / NormalPlot / by-column / ordinary | RefEdit2 | NATIVE_GROUPED | Grouped!B:D / B1:D25 |
| UI-0084 | btm2_5Normal / NormalPlot / existing range | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0085 | btm2_5Normal / NormalPlot / new worksheet | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0086 | btm2_5Normal / NormalPlot / new workbook | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0116 | btm2_11CatHistogram / CategoricalHistogram / by-ID / ordinary | RefEdit1 | NATIVE_GROUPED | Grouped!A:A / A1:A25 |
| UI-0117 | btm2_11CatHistogram / CategoricalHistogram / by-ID / ordinary | RefEdit2 | NATIVE_GROUPED | Grouped!B:B / B1:B25 |
| UI-0118 | btm2_11CatHistogram / CategoricalHistogram / by-column / ordinary | RefEdit1 | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — by-column layout uses RefEdit2 selected independent columns; RefEdit1 disabled |
| UI-0119 | btm2_11CatHistogram / CategoricalHistogram / by-column / ordinary | RefEdit2 | NATIVE_GROUPED | Grouped!B:D / B1:D25 |
| UI-0120 | btm2_11CatHistogram / CategoricalHistogram / existing range | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0121 | btm2_11CatHistogram / CategoricalHistogram / new worksheet | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0122 | btm2_11CatHistogram / CategoricalHistogram / new workbook | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0123 | btm2_12Violin / ViolinPlot / by-ID / ordinary | RefEdit1 | NATIVE_GROUPED | Grouped!A:A / A1:A25 |
| UI-0124 | btm2_12Violin / ViolinPlot / by-ID / ordinary | RefEdit2 | NATIVE_GROUPED | Grouped!B:B / B1:B25 |
| UI-0125 | btm2_12Violin / ViolinPlot / by-column / ordinary | RefEdit1 | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — by-column layout uses RefEdit2 selected independent columns; RefEdit1 disabled |
| UI-0126 | btm2_12Violin / ViolinPlot / by-column / ordinary | RefEdit2 | NATIVE_GROUPED | Grouped!B:D / B1:D25 |
| UI-0127 | btm2_12Violin / ViolinPlot / existing range | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0128 | btm2_12Violin / ViolinPlot / new worksheet | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0129 | btm2_12Violin / ViolinPlot / new workbook | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0175 | btm2_17CDF / CDFplot / by-ID / ordinary | RefEdit1 | NATIVE_GROUPED | Grouped!A:A / A1:A25 |
| UI-0176 | btm2_17CDF / CDFplot / by-ID / ordinary | RefEdit2 | NATIVE_GROUPED | Grouped!B:B / B1:B25 |
| UI-0177 | btm2_17CDF / CDFplot / by-column / ordinary | RefEdit1 | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — by-column layout uses RefEdit2 selected independent columns; RefEdit1 disabled |
| UI-0178 | btm2_17CDF / CDFplot / by-column / ordinary | RefEdit2 | NATIVE_GROUPED | Grouped!B:D / B1:D25 |
| UI-0179 | btm2_17CDF / CDFplot / existing range | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0180 | btm2_17CDF / CDFplot / new worksheet | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0181 | btm2_17CDF / CDFplot / new workbook | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0189 | btm3_2UnpairedT / UnpairedTTest / by-ID / ordinary | RefEdit1 | NATIVE_GROUPED | Grouped!A:A / A1:A25 |
| UI-0190 | btm3_2UnpairedT / UnpairedTTest / by-ID / ordinary | RefEdit2 | NATIVE_GROUPED | Grouped!B:B / B1:B25 |
| UI-0191 | btm3_2UnpairedT / UnpairedTTest / by-column / ordinary | RefEdit1 | NATIVE_GROUPED | Grouped!B:B / B1:B25 |
| UI-0192 | btm3_2UnpairedT / UnpairedTTest / by-column / ordinary | RefEdit2 | NATIVE_GROUPED | Grouped!C:C / C1:C25 |
| UI-0193 | btm3_2UnpairedT / UnpairedTTest / existing range | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0194 | btm3_2UnpairedT / UnpairedTTest / new worksheet | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0195 | btm3_2UnpairedT / UnpairedTTest / new workbook | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0196 | btm3_3OneWayANOVA / OneWayANOVA / by-ID / pooled / Welch / existing post-hoc flags; all use one acquired grouped sample | RefEdit1 | NATIVE_GROUPED | Grouped!A:A / A1:A25 |
| UI-0197 | btm3_3OneWayANOVA / OneWayANOVA / by-ID / pooled / Welch / existing post-hoc flags; all use one acquired grouped sample | RefEdit2 | NATIVE_GROUPED | Grouped!B:B / B1:B25 |
| UI-0198 | btm3_3OneWayANOVA / OneWayANOVA / by-column / pooled / Welch / existing post-hoc flags; all use one acquired grouped sample | RefEdit1 | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — by-column layout uses RefEdit2 selected independent columns; RefEdit1 disabled |
| UI-0199 | btm3_3OneWayANOVA / OneWayANOVA / by-column / pooled / Welch / existing post-hoc flags; all use one acquired grouped sample | RefEdit2 | NATIVE_GROUPED | Grouped!B:D / B1:D25 |
| UI-0200 | btm3_3OneWayANOVA / OneWayANOVA / existing range | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0201 | btm3_3OneWayANOVA / OneWayANOVA / new worksheet | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0202 | btm3_3OneWayANOVA / OneWayANOVA / new workbook | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0213 | btm4_1MannWhiteny / MannWhitneyTest / by-ID / ordinary | RefEdit1 | NATIVE_GROUPED | Grouped!A:A / A1:A25 |
| UI-0214 | btm4_1MannWhiteny / MannWhitneyTest / by-ID / ordinary | RefEdit2 | NATIVE_GROUPED | Grouped!B:B / B1:B25 |
| UI-0215 | btm4_1MannWhiteny / MannWhitneyTest / by-column / ordinary | RefEdit1 | NATIVE_GROUPED | Grouped!B:B / B1:B25 |
| UI-0216 | btm4_1MannWhiteny / MannWhitneyTest / by-column / ordinary | RefEdit2 | NATIVE_GROUPED | Grouped!C:C / C1:C25 |
| UI-0217 | btm4_1MannWhiteny / MannWhitneyTest / existing range | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0218 | btm4_1MannWhiteny / MannWhitneyTest / new worksheet | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0219 | btm4_1MannWhiteny / MannWhitneyTest / new workbook | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0227 | btm4_3KruskallWalis / KruskalWallisTest / by-ID / ordinary | RefEdit1 | NATIVE_GROUPED | Grouped!A:A / A1:A25 |
| UI-0228 | btm4_3KruskallWalis / KruskalWallisTest / by-ID / ordinary | RefEdit2 | NATIVE_GROUPED | Grouped!B:B / B1:B25 |
| UI-0229 | btm4_3KruskallWalis / KruskalWallisTest / by-column / ordinary | RefEdit1 | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — by-column layout uses RefEdit2 selected independent columns; RefEdit1 disabled |
| UI-0230 | btm4_3KruskallWalis / KruskalWallisTest / by-column / ordinary | RefEdit2 | NATIVE_GROUPED | Grouped!B:D / B1:D25 |
| UI-0231 | btm4_3KruskallWalis / KruskalWallisTest / existing range | RefEditOutput | NATIVE_OUTPUT | Output!J2 / J2 (bounded); invalid J:J |
| UI-0232 | btm4_3KruskallWalis / KruskalWallisTest / new worksheet | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |
| UI-0233 | btm4_3KruskallWalis / KruskalWallisTest / new workbook | RefEditOutput | NATIVE_UNUSED | Do not acquire; exercise stated inactive mode — destination created by selected output mode; unused RefEdit must not be validated |

### Linked model KM/logrank rows (no duplicate native run count)

| Model source row | Method / field | Existing mapping links | Scenario | Status |
|---|---|---|---|---|
| 97 | KaplanMeierPlot / RefEdit1_SurvivalTime | UI-0073 | NATIVE_SURVIVAL | OWNER_PENDING / NOT_RUN |
| 98 | KaplanMeierPlot / RefEdit2_Censor | UI-0074 | NATIVE_SURVIVAL | OWNER_PENDING / NOT_RUN |
| 99 | KaplanMeierPlot / RefEdit3_GroupID | UI-0075 | NATIVE_SURVIVAL | OWNER_PENDING / NOT_RUN |
| 100 | KaplanMeierPlot / RefEdit4_StrataID | UI-0076 | NATIVE_SURVIVAL | OWNER_PENDING / NOT_RUN |
| 101 | KaplanMeierPlot / RefEditOutput | UI-0077, UI-0078, UI-0079 | NATIVE_OUTPUT | OWNER_PENDING / NOT_RUN |
| 102 | KaplanMeierPlot / RefEditOutput | UI-0077, UI-0078, UI-0079 | NATIVE_OUTPUT | OWNER_PENDING / NOT_RUN |
| 103 | KaplanMeierPlot / RefEditOutput | UI-0077, UI-0078, UI-0079 | NATIVE_OUTPUT | OWNER_PENDING / NOT_RUN |
| 104 | LogrankTest / RefEdit1_SurvivalTime | UI-0293 | NATIVE_SURVIVAL | OWNER_PENDING / NOT_RUN |
| 105 | LogrankTest / RefEdit2_Censor | UI-0294 | NATIVE_SURVIVAL | OWNER_PENDING / NOT_RUN |
| 106 | LogrankTest / RefEdit3_GroupID | UI-0295 | NATIVE_SURVIVAL | OWNER_PENDING / NOT_RUN |
| 107 | LogrankTest / RefEdit4_StrataID | UI-0296 | NATIVE_SURVIVAL | OWNER_PENDING / NOT_RUN |
| 108 | LogrankTest / RefEditOutput | UI-0297, UI-0298, UI-0299 | NATIVE_OUTPUT | OWNER_PENDING / NOT_RUN |
| 109 | LogrankTest / RefEditOutput | UI-0297, UI-0298, UI-0299 | NATIVE_OUTPUT | OWNER_PENDING / NOT_RUN |
| 110 | LogrankTest / RefEditOutput | UI-0297, UI-0298, UI-0299 | NATIVE_OUTPUT | OWNER_PENDING / NOT_RUN |
