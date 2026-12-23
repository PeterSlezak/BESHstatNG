# How to select data

## Numeric observations in the Office task pane

Choose **Required**, **None**, or **Auto** for headers. Required headers come from the first row for column and long layouts and the first column for row layouts. Auto may require an explicit choice when the header is ambiguous. Whole-column input is bounded to occupied rows before validation, within the pane's acquisition limits.

The [Non-numeric input cells setting](global-settings.md#non-numeric-input-cells-in-office) controls unexpected cells in numeric observation positions. Blanks follow the existing missing-value rules. A finite numeric value counts, including a numeric formula result, zero or a date-formatted Excel serial. Text resembling a number or a date is still text. A semantic date/time role uses its own date/time policy. Malformed capture, nonfinite numbers and invalid required roles fail validation under every setting.

For example, select only `'Hárok 1'!A8:C13` in One-Way ANOVA with **Groups in columns** and **Required** headers:

| Row | A | B | C |
|---|---|---|---|
| 8 | A | B | C |
| 9 | 1 | 2 | 4 |
| 10 | 2 | 3 | 5 |
| 11 | 2 | 4 | 5 |
| 12 | 3 | 4 | 6 |
| 13 | Excel error `#VALUE!` | numeric 2, formatted `m/d/yyyy` | text `a` |

Ignore and Warn admit 4, 5 and 4 observations, with means 2, 3 and 5 respectively. The classic ANOVA gives (F(2,10) = 11.73076923076923) and (p approx 0.00238380362993459). Warn reports two skipped observation cells, A13 and C13. Error refuses the same two cells. If B13 holds literal date-looking text, Ignore and Warn admit 4, 4 and 4 observations and Error identifies all three invalid cells. A value in C14 lies outside the selection.

Wide groups and separate independent samples retain their own lengths. In long format the category and value are matched by physical worksheet row. Skipping a value never shifts another value to a different category. Category order and required roles follow their existing rules. A group that falls below the analysis minimum still fails validation. The setting does not apply to subject/visit preparation, category labels, required contingency counts, proportion denominators, weights, censoring or model roles.

## Dunnett control selection in one-way ANOVA

[Dunnett comparisons](methods/one-way-anova.md#windows-selection-and-report-04a54)
are off by default. In wide/by-column layout select all groups, including the
control column exactly once. In long/by-ID layout select the existing grouping
and value columns. Enable Dunnett, **Load control choices**, then choose one
admitted identity explicitly; the admitted ordinal distinguishes duplicate or
blank display labels. No initial control is inferred. The importer retains its
existing equality, missing-data and ordering rules. Changing ranges/layout,
labels or admitted values invalidates the choice; reload it before running.
The control is part of the same ANOVA family and pooled residual variance.
Then **Run**: the Windows GUI automatically requests the report and simultaneous
CI chart using the same global alpha. There is no separate plot option. Dunnett
itself starts unchecked. Disabling it or changing either range/layout clears the
chooser; re-enabling does not restore a control. **Load control choices** requires
only input ranges, not an output destination. Failed loads clear previous choices,
show a diagnostic and allow retry without unchecking Dunnett. Loading or choosing
a control never writes cells, computes ANOVA or draws a chart. A successful report
write creates one chart if inference/geometry are available; a chart-only limit
retains the available tables with a diagnostic.

One-way ANOVA accepts bounded cells and whole-column inputs, for example
`'Sheet7'!B:B` for IDs with `'Sheet7'!A:A` for values, or wide `$A:$C`. Whole columns
are bounded by the last occupied cells in the selected columns, without using
unrelated UsedRange formatting. Formula-empty cells extend the read span but
remain missing under existing admission. Paired columns share a row span and
retain worksheet-row pairing; wide columns keep independent sample sizes.
Headers and interior missing/error cells follow the existing importer rules.
The lossless Windows reader retains its 10,000-cell per-range/combined-read
limits; larger occupied spans are diagnosed before reading, without truncation.
Whole-column input syntax is separate from output-anchor syntax. Dunnett's
automatic Windows plot uses the same standard Excel MCP chart as Tukey–Kramer,
with text-labeled status markers (square, circle or diamond) and capped custom horizontal error bars.

BESHStatNG methods read data from the workbook and worksheet selected in the dialog. A later change of the active workbook must not redirect an existing selection. From a user perspective there are two main input patterns:

1. **Select a cell range** using the custom **RefEdit** control (most tests and plots)
2. **Choose variables by column** from listboxes (regression-style workflows)

This page explains both, plus the most common pitfalls (headers, missing values, text in numeric columns).

---

## Whole columns in Windows dialogs

Select a column by clicking its Excel column header, or type `A:A`, `$A:$A`,
`A:B` or `$A:$B` in an input range picker. A qualified example is
`'Joe''s data, run!'!A:B`; Excel doubles an apostrophe inside a quoted sheet
name. When the sheet name is hidden in the picker, its captured sheet still
owns the selection. Select the intended open workbook before choosing data;
reselect a range if its workbook has closed or the dialog says the context changed.
Typing an external reference does not open a workbook.

Whole columns are read only through the last occupied row of the relevant
selected columns. A formula returning `""` still occupies its cell; formatting
alone or a value far below the data in an unrelated column does not extend the
input. Empty and header-only columns still need enough admitted observations
for the chosen method. Explicit bounded selections retain their selected rows,
including trailing blanks. An offset selection ending at the bottom of the
sheet remains explicit and may exceed the size limit.

For example, enter headers `First`, `Second` in A1:B1 and the rows `(10,8)`,
`(blank,6)`, `(20,blank)`, `(30,21)` in A2:B5. Paired input `A:A` and `B:B`
is equivalent to A1:A5 and B1:B5: the complete pairs are worksheet rows 2 and 5,
with first-minus-second differences 2 and 9. Missing values are never removed
from each column separately and then paired. Related ID, outcome, predictor,
weight, offset, time, status and subject roles keep their worksheet rows.
Whole columns in a joined dataset share the required data extent; explicit
bounded roles keep their own intervals and existing method-specific restrictions.

Independent groups keep separate lengths. With A1=`Group A`, A2:A4=`1,2,3`
and B1=`Group B`, B2:B6=`10,20,30,40,50`, select A:B in Group by Column.
This gives sample sizes 3 and 5, as with A1:A4 and B1:B6, rather than truncating
both groups to three observations. Independent two-sample routes retain their
supported separate sheet/workbook contexts. Joined inputs still require the
same owner wherever that method requires it.

Windows shared acquisition uses bounded transfers. For example, if the three
selected Aalen–Johansen columns contain values through row 239, whole columns
and the equivalent rows 1–239 both request 717 cells. With Input set to 716,
the reader takes 238 complete worksheet rows and two cells from row 239.
Row 239 is excluded because its selected roles are incomplete. See
[Cell limits](global-settings.md#cell-limits) for supported routes, warnings and
how to rerun from the original selection. Some legacy input routes retain their
own acquisition constraints. List-based model dialogs derive input ranges from
the selected variables and use the established row-one header conventions.

Output range pickers are separate. Select a cell such as `'Results'!D4` or an
already-supported bounded rectangle anchor. A whole column is not an output
destination. New worksheet/workbook choices do not require the unused output
picker. Existing overwrite confirmation, cancellation and chart placement
options still apply. Owner verification of native selection capture and visible
Excel output is separate from managed software checks.

## Pattern 1 — RefEdit range selection (most methods)

Many dialogs contain one or more *RefEdit* controls. They behave similarly to Excel’s built-in range pickers:

- You can **type** an address (e.g. `Sheet1!A1:B100`)
- Or click the small **collapse/select** button, pick a range in Excel, then return to the dialog

### Tips for RefEdit selection

- **Select a rectangular block** that contains the data you want to analyse.
- If your data includes a **header row**, many tools expect it in the *first row* of the selected range (names are used in outputs). If you don’t have headers, that’s ok.
- Keep your selection **consistent with the method**:
  - *One variable*: a single column
  - *Two groups*: two columns (or one value column + one group-id column, depending on the dialog)
  - *Paired data*: two columns with matched rows
  - *Multi-column repeated measures*: select the whole block of repeated-measure columns

!!! tip "You can include the sheet name"
    The RefEdit control can include the sheet name in the reference (e.g. `'MySheet'!A:B`). This makes the input stable even if you switch sheets.

---

## Pattern 2 — Choose variables by column (regression-style methods)

Methods such as **Cox regression**, **GLM**, **GEE**, and other multi-variable models let you select variables from listboxes instead of selecting a big range.

### How the column list is built

- BESHStatNG scans the **first row (Row 1)** for headers.
- A column is included if it contains at least some **non-missing numeric data** further down the sheet (unless text data are expected e.g. [Multiple Correspondence Analysis](methods/multiple-correspondence-analysis.md)).
- Display names are:
  - `HeaderName | VarA` when the column has a header in Row 1
  - `VarA`, `VarB`, … when the header is missing/empty

You can also pick a different worksheet from a drop-down and click **Reload** to re-scan columns.

### What happens when you click Run

Internally, the dialog builds an Excel reference from your selected columns (e.g. `Sheet!A:A, Sheet!C:C, ...`) and imports the data for analysis.

---

## Headers, missing values, and text in numeric columns

### Missing values

When importing data, BESHStatNG treats these as **missing**:

- empty cells
- Excel errors (e.g. `#N/A`, `#VALUE!`)
- (in numeric columns) text values that cannot be converted to numbers

Most analyses **remove whole rows** that contain missing values in any required column.

!!! note "Some tools may allow missing values"
    Certain workflows can allow missing values (treated as `NaN`) for specific analyses e.g. [Skilling's Mack test](methods/skillings-mack-test.md). In such case, a *Allow missing values* flag is used internally, and BESHStatNG will keep rows and mark missing cells as missing rather than dropping the row.

### Text in numeric columns

If a column is intended to be numeric but contains text, BESHStatNG will typically treat those cells as missing (or reject the row), depending on the dialog.

**Best practice:** keep numeric input columns clean (numbers only) and use a separate column for group IDs or labels.

---

## Common “gotchas” (quick fixes)

- **Nothing happens / zero valid data**: check that your selected range actually contains numbers (not empty cells or text).
- **Wrong variables in the list**: make sure Row 1 contains your headers and your data starts below it.
- **Unexpected row deletions**: look for blank cells or `#N/A` in any selected column.
- **You changed sheet data**: click **Reload** in regression dialogs to refresh the variable list.

If you still get stuck, see **Logs and error messages** in [Getting started](getting-started.md).


### Violin summary connecting lines

For [Violin Plot](methods/violin-plot.md#connect-means-connect-minima-connect-maxima),
**Connect means**, **Connect minima** and **Connect maxima** are independent and
initially cleared for both Group by ID and Group by Column. Lines follow displayed
group order; omitted empty groups add no category slot. A single displayed group
has no connecting line. Try the [long and wide three-group example](methods/violin-plot.md#three-group-connecting-lines).

### Friedman complete blocks and rank summaries

[Friedman](methods/friedman-test.md#worked-example-ties-and-an-excluded-block)
ranks treatments within each row, retaining complete blocks only. **Mean Rank**
and **Sum Rank** use the same reported Number of blocks. A blank in one treatment
excludes that entire block from both summaries. The downloadable tied and missing
examples show fractional sums and preserve the treatment labels and order.

The separate [Friedman–Nemenyi worked example](methods/friedman-test.md#four-treatment-worked-example)
uses four matched treatments and two alpha settings. Nemenyi requires at least
two admitted complete blocks and three treatments; it uses exactly the same
within-row average ranks and excludes the same incomplete blocks. Its adjusted
p-values and CD decisions are reported separately from Conover/Dunn.

On Friedman's Options tab, **Critical-difference diagram** and **Mean-rank
plot** are independent and initially unchecked. They use the same admitted
blocks and Nemenyi result as the table, with ordinal-qualified labels and
ascending numeric ranks. See the [worked groups and portable schematics](methods/friedman-test.md#worked-diagram-groups).
The CD ruler is a comparison guide, not a confidence interval; overlapping
bars mean all members are pairwise not rejected, not equivalent. Missing blocks
are excluded before either table or plot is prepared. An unavailable chart adds
a diagnostic while retaining existing results and optional box output.

The post-acceptance 04A.52 visual follow-up uses publication-style plots with
left labels and filled points. Mean-rank rows include `mean rank ± CD/2`
**visual CD spans**, not confidence intervals. Their overlap does not override
the table; overlapping maximal non-rejection groups remain separate, not
equivalent or transitive. Both options stay initially unchecked, independently
selectable, and use the same complete blocks and stored Nemenyi result.

### Hsu MCB best direction

In [one-way ANOVA](methods/one-way-anova.md#hsu-multiple-comparisons-with-the-best-mcb),
**Hsu MCB** starts off. Select long/by-ID or wide/by-column data, enable it,
and choose Highest mean is best (visible default) or Lowest mean is best.
There is no selected control for MCB: each admitted group is compared with the
best of its other groups. Blank/duplicate display labels retain separate stable
identities; ties do not select an arbitrary winner. Dunnett remains independent
and still needs its explicitly loaded control. Whole-column/bounded inputs share
admission, headers, missing rows and the existing finite acquisition limits.

Hsu MCB automatically requests the **standard Excel MCP bound chart** on a
successful available Windows Run, with the same circles, capped horizontal
errors, point labels and zero reference as Tukey/Dunnett. Its constrained bounds
all include zero; candidate status is not ordinary interval-excludes-zero
significance. Chart-only unavailability retains tables. Common's programmatic
plot flag stays optional/default false. Native Excel, browser/WASM, Mac/Online
and Release remain NOT_RUN. The Help SVG is a portable illustration.


### Mann–Whitney automatic comparative histogram

By-column and by-ID input, whole/bounded columns, independent sample counts and the existing physical-row/10,000-cell budget are unchanged. After successful MW GUI output, the existing **Comparative histogram vertical** is requested automatically with **Freedman–Diaconis** binning of the original admitted measurements. There is no histogram checkbox. Both groups use common bins and separate within-group percentages, group 1 up/group 2 down. Duplicate/empty names remain separate via sample suffixes; box and numerical report labels are unchanged. There is no worksheet reread or pooled-rank chart. The existing guard/consent/write/box/chart boundary and 24-point placement remain. Chart-only unavailability or failure retains valid numerical output. See the [worked raw-data comparison and owner retest](methods/mann-whitney-test.md#automatic-comparative-histogram-04a59-owner-v6). Native v6 retest is pending; MayRunNative=False.

### Cochran C equal replication

Enable **Cochran C / variance outlier** (default off) in standalone Homogeneity of Variance or independent one-way ANOVA; the variance point chart is automatic when inference/geometry and successful output permit it. No control or separate plot selector is needed. Wide/by-column and long/by-ID, bounded or full columns use the existing shared admission/physical-row importer and selected-column occupancy/10,000-cell transport limit. Every admitted group must have the same n≥2 after existing header/missing/nonfinite handling; unequal n is diagnosed rather than averaged or silently filtered. Blank/duplicate display labels retain distinct admitted identities. See [GEAR.DAT long/wide downloads](methods/homogeneity-of-variance.md#nist-geardat-worked-reference). Standalone uses the existing global/default alpha; ANOVA uses its captured alpha. It does not activate for repeated measures/Kruskal–Wallis.


For two-sample MW wide input, each RefEdit retains its selected worksheet/workbook; the two samples are read independently with their own bounds. Long MW group/value columns remain paired on the same worksheet. Selected-column occupancy is found before payload acquisition; both wide rectangles must fit the unchanged combined transport budget. This does not alter the ordinary grouped ANOVA/Dunnett/Hsu acquisition path.


### Paired t-test difference plot input

Select the two paired inputs in their intended subtraction order, on the same workbook/worksheet and aligned physical rows. Both bounded selections and whole-column selections use the existing selected-column occupancy resolver before reading values; the unchanged10,000-cell combined transport budget applies. Headers, numeric coercion and incomplete-pair exclusion retain the existing paired policy. Missing values exclude both members together; selections from different owners or sheets are rejected rather than joined by ordinal. The optional default-off difference box uses the exact admitted first-minus-second vector, including true source rows when acquisition supplies them. See the [worked missing-pair example](methods/paired-t-tests.md#box-and-whiskers-plot-of-differences).


### Histogram raw bin selection

Ordinary and categorical Histogram tabs each have an independent default-On **Pretty bin boundaries** option. Off changes the bin partition after the existing admission step, not selected source ownership or missing-value rules. Categorical raw bins pool the admitted measurements across groups before classification. Long group/value rows remain aligned; wide groups may have unequal admitted sizes. Whole-column input must be bounded by selected-column occupancy before payload reads and stays within the existing transport budget. Raw bins have a separate10,000-bin resource ceiling; this is not permission to increase input-cell budgets. See [raw histogram conventions and worked tables](methods/histogram.md#pretty-bin-boundaries-and-raw-rules).


### Categorical counts and aligned pairs

Count-table axis labels and count cells have separate roles. Missing counts refuse unless missing-as-zero is explicitly selected; an observed zero is already a valid count. Aligned raw pairs instead admit or skip whole records under the explicit missing policy, preserve typed levels and first admitted appearance order, and retain aggregate contributors. Physical gaps remain gaps; unknown physical coordinates remain zero. These Common preparation APIs do not add a public Office method or infer a second role from the single categorical builder. See the [implementation notes](implementation-notes.md) for worked counts, denominators, contrast direction and the actual read-only boundary.

### Selecting agreement measurements

Select reference measurements as X and test measurements as Y. A missing or ignored measurement excludes its whole pair when the explicit missing policy permits exclusion. Separate worksheet areas must share verified row identity. Rows outside the physical intersection cannot supply a pair. With direct arrays, order identifies each pair and worksheet origins are unknown. Subject, group and pointwise SD columns have their own roles and must refer to the same original observations.

Windows uses the selected header option, including when a header contains a number. The agreement capture keeps the original worksheet positions and the importer’s evaluated values wherever both are available. An origin or excluded cell that the importer did not retain remains unknown.

One-way ICC retains within-subject gaps and allows different measurement counts across subjects. A two-way ICC requires complete subject rows at the same raters. Kappa takes two aligned categorical ratings over a shared set of levels. The original cell types remain available even where the existing kappa owner normalizes two values to the same key.

In the Office capture, **Ignore** omits unexpected numeric observations, **Warn** also reports omissions and **Error** refuses preparation. Date-formatted numeric serials remain numeric. The preference does not reinterpret rater or subject labels or SD parameters. Deming, Bland–Altman, weighted kappa and Lin CCC retain the original worksheet rows and require explicit consent after destination inspection. Weighted kappa keeps typed ratings through category normalization. Lin CCC uses finite numeric observations. See [the implementation notes](implementation-notes.md#agreement-input-and-result-foundation).
