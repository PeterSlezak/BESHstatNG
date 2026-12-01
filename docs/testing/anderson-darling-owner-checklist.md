# Anderson-Darling owner Excel checklist

**Every check below is OWNER_PENDING / NOT_RUN.** Codex has not started Excel, COM, RefEdit, a debugger or an Office/browser host. This checklist is for separate owner execution with disposable synthetic workbooks after software review; it does not release any native/release gate. Keep production/private data out of the workbook and evidence.

## Fixture and short smoke set

Create a new workbook and a sheet named `AD owner's data`. Put these headers in A1:C1: `Ordinary`, `Tied`, `Outside calibration`. Enter the 20 values below in A2:A21. Enter `1,1,2,2,3,3,4,4` in B2:B9. Enter `0,0,0,0,0,0,0,100` in C2:C9. Leave the remaining cells blank.

```text
-1.2
-0.7
-0.3
0
0.15
0.32
0.5
0.9
1.1
1.3
-0.1
0.22
0.45
-0.55
0.78
1.05
-0.95
0.6
-0.4
0.12
```

These are synthetic regression fixtures, not the book's hypothetical Example E4.8.2 observations. Expected ordinary raw A2 is approximately .127017747738285; the displayed adjusted statistic is .132495388109499 and approximate p is .980994043178381. Tied adjusted statistic is approximately .392330564611296 with p .377759850562804 and a continuous-reference/rounding warning. The outlier sample's valid adjusted statistic is approximately 2.71219767015809. Its existing p cell must contain **“Beyond the approximate 0.005 critical value”**, calibration-unavailable/no-decision text and the ties/rounding qualification. It must not contain a numeric p, a p < .005 bound, a fabricated rejection or an AD significance highlight.

| Check | Owner action | Expected visible result | Status |
|---|---|---|---|
| Ordinary dialog | BESH Stat NG > Analyse > Assumptions > Normality Tests; Group by Column; select `'AD owner''s data'!A1:A21`; leave KS/descriptive/box off; output New Worksheet; Compute | Nine body rows; AD adjusted statistic and approximate upper-tail p equal the ordinary expectations. Numeric p uses existing formatting/highlighting. Shapiro/DA output is unchanged. | OWNER_PENDING / NOT_RUN |
| Whole-column equivalence | Repeat using mouse column-header selection A:A, then typed `$A:$A` with that sheet captured. Compare with the bounded run. | Same admitted 20 values, statistic, numeric p and non-AD result cells. Selection provenance may differ. No million-row read, lost header or unrelated-sheet data. | OWNER_PENDING / NOT_RUN |
| Actual UDF | In G2 enter `=BESH.ASM.ANDERSON_DARLING(A2:A21)` | Existing G2:H4 spill. H3 is numeric adjusted statistic .132495388109499; H4 is numeric p .980994043178381. Labels identify adjusted statistic and approximate upper-tail p. | OWNER_PENDING / NOT_RUN |
| Ties and unavailable | Repeat dialog/UDF for B and C, excluding headers in UDF references. | B retains numeric p and visible qualification in its dialog group heading/UDF p label. C retains numeric statistic and the new critical-value/calibration-unavailable text with ties qualification in its p cell and group heading, with no AD decision. | OWNER_PENDING / NOT_RUN |

For a separate **all-distinct** beyond-domain check, paste the `value17` column of the frozen [heavy-tail synthetic fixture](../../BESHStat.Core.Tests/TestData/AndersonDarling/heavy_cauchy20.csv) into D2:D21 with header `Distinct tail` in D1. All 20 values are distinct; adjusted statistic is approximately **1.757785339564077**. Both dialog and actual UDF must retain that statistic and display the beyond-critical/calibration-unavailable text with no numeric p or tie warning. This fixture is independent of the tied outlier case above.

The comparison uses the certified returned statistic before display rounding. Exact z=1.159 is still in-domain and has approximate p .00500135714989244, which exceeds alpha .005; the next larger binary64 z is outside and has unavailable p. The exact policy-boundary/adjacent-value checks are managed tests, not a claim that the owner can type a rounded displayed statistic as an input observation. Constants, short samples, nonfinite/invalid input and uncertified statistics must never show a beyond-critical status.

## Correction smoke: selected KS and destination ownership

The owner reported the pre-correction native failure on 1 December 2026 at 16:24:37 local time: Group by Column, `'Sheet9'!$G:$G`, header `result`, fitted-normal KS with B=9999, descriptive and box enabled, New Worksheet or New Workbook, disabled/blank Output Range. The correction checks below remain **OWNER_PENDING / NOT_RUN**; this report is not a corrected native PASS or acceptance of the earlier review exceptions.

Use a disposable source workbook named `ADSource.xlsx`. Add `Sheet9`, put `result` in G1 and copy the ordinary 20 values above into G2:G21. Keep a second disposable workbook, `OutputSentinel.xlsx`, with a `Targets` sheet and visibly different sentinel data. Record each actual created workbook/sheet and chart identity. The selected data workbook must remain the source even when the sentinel workbook/sheet is active later.

| Check | Exact owner action | Expected destination and visible behavior | Status |
|---|---|---|---|
| KS new sheet, owner pattern | Normality Tests > Group by Column; select `'Sheet9'!$G:$G`; check Full Descriptive Statistics, Box and Whiskers Plot and Include KS; choose Normality: mean and SD estimated, Monte Carlo B=9999, alpha .05; Output New Worksheet with disabled blank Output Range; Compute. Compare a repeat using `'Sheet9'!$G$1:$G$21`. | A new sheet is created in captured `ADSource.xlsx`, not the later active sentinel book. No output-range validation error. Same admitted 20 values, AD numbers, KS fit/settings/results and optional outputs as the bounded selection. One eligible KS ECDF/reference chart uses the existing chart-first order and final placement. | OWNER_PENDING / NOT_RUN |
| KS new workbook, retained invalid field | Before Compute, use Output Range to leave `J:J` or invalid text in the field, then switch to New Workbook so the field is disabled. Repeat the fitted B=9999/descriptive/box pattern above. | The disabled field is ignored; the new workbook is created only during guarded output. There is no requirement for an existing destination workbook or sheet and no fallback into the sentinel workbook. Numeric output, admitted rows, chart specs and optional outputs match the new-sheet run. | OWNER_PENDING / NOT_RUN |
| KS off control | Repeat the ordinary fixture with Include KS off, both optional outputs on, and New Worksheet, then New Workbook. | Existing KS-off behavior remains valid; no KS chart/table is added. AD numbers/status and non-AD output agree with their corresponding KS-selected legacy rows. | OWNER_PENDING / NOT_RUN |
| Faster fitted and explicit output | Include KS on, fitted B=1999, both optional outputs off; select Output Range using captured `Targets!J2`. Repeat with an existing supported bounded rectangle such as `Targets!J2:L40`. | The actual selected output owner receives the existing anchored output; no new workbook/sheet is created. The faster preset is preserved, not silently switched. Statistical values and plot geometry do not depend on destination. | OWNER_PENDING / NOT_RUN |
| Fixed normal and mixed supplements | Include KS on, Fixed normal mean 0 / SD 1; run New Workbook with descriptive on/box off, then New Worksheet with descriptive off/box on. Leave the disabled output field blank or with retained `J:J`. | Both destinations work without consulting the disabled field. AD results stay unchanged; fixed-reference KS remains distinct from fitted Monte Carlo. Existing supplement and chart placement is retained. | OWNER_PENDING / NOT_RUN |
| Strict active output | With Output Range selected, try `J:J`, invalid text, unsupported discontiguous output and a closed/stale selected output owner. Then select valid J2 from the intended owner and retry. | Invalid active output is rejected normally before report/chart writes or destination creation. It is never treated as J1. Retry captures the new valid owner/address; no cached destination or pre-existing chart is reused/deleted. | OWNER_PENDING / NOT_RUN |

For disabled **stale-owner** checks, first capture a valid output range from `OutputSentinel.xlsx`, switch to New Worksheet or New Workbook, then close that former output workbook while keeping `ADSource.xlsx` valid. The disabled owner's closure must not become a destination dependency. New Worksheet still belongs to the captured data workbook; New Workbook does not resolve an old output owner. Conversely, closing the captured input workbook must invalidate the run before output. Record the actual native steps and any UI restrictions; do not record an unexecuted case as PASS.

Repeat a mode-switch/retry sequence: invalid Output Range -> New Worksheet -> New Workbook -> newly selected valid Output Range. Change actual selected source/mode or explicit output owner during a permitted pending operation, cancel before output, decline overwrite for an occupied explicit range, and simulate an unavailable target by closing it. The form must reject stale/cancelled contexts or report creation/write failure without false numeric success, orphan guards or extra owned charts. Retry must use fresh capture. Preserve all pre-existing charts. KS chart-first remains consent -> create owned ECDF/reference chart -> write report/optional box -> move that same chart; no recreation/rebind workaround is expected.

### Shared path and layout mapping

For each row below, exercise **New Worksheet, New Workbook and valid Output Range J2**, plus active invalid J:J and disabled blank/invalid/stale output cases. These are grouped checks, not permission to multiply every option into a giant Cartesian run. Keep each method's inference, admission, output order and existing plot unchanged.

| Shared route | Synthetic selection and activation | Destination comparison | Status |
|---|---|---|---|
| Normality with KS | Use the ordinary/tied/outside columns A:C; Group by Column; A:C versus A1:C21. For Group by ID, use `Long data` F1=`GroupID`, G1=`Value`, 20 ordinary then 8 tied observations in rows 2:29; F:F/G:G versus F1:F29/G1:G29. Use representative fitted B=1999/B=9999 and fixed-normal modes as above. | Independent group sizes 20/8/8 and aligned ID group rows stay exact. AD/KS values, fit/settings, source identities and chart specs agree across destinations; unavailable groups do not erase valid groups. | OWNER_PENDING / NOT_RUN |
| Automatic Mann–Whitney | Open [Mann–Whitney Test](../../BESHStatNG_Help_MkDocs/docs/methods/mann-whitney-test.md), Group by Column. Select ordinary column A (20 values) in the first input RefEdit (`A:A` or `A1:A21`) and tied column B (8 values) in the second/data RefEdit (`B:B` or `B1:B9`); each field takes one sample column. No histogram checkbox is added. | The same two independent samples and ordinary raw-data FD comparative histogram appear in the intended target. New Worksheet follows the second/data field's selected workbook. Existing MW chart-first creation/placement remains; longer groups are not truncated. | OWNER_PENDING / NOT_RUN |
| Selected homogeneity Cochran C | Open [Homogeneity of Variance](../../BESHStatNG_Help_MkDocs/docs/methods/homogeneity-of-variance.md); create adjacent E/F with 20 ordinary values and twice those values, select E:F or E1:F21 and enable Cochran C / variance outlier. Also repeat with Cochran C off as the inactive-path control. | Equal-replication data, numerical tables and automatic variance point plot are unchanged across destinations. No Cochran variance plot appears with Cochran C off; any separately requested box output retains its existing behavior. Preserve existing Cochran C lifecycle/order. | OWNER_PENDING / NOT_RUN |
| Automatic Grubbs | Open [Univariate Outliers](../../BESHStatNG_Help_MkDocs/docs/methods/univariate-outliers.md); select C:C or C1:C9 and Grubbs Test (single outlier). Also select Rosner as the existing inactive Grubbs-path control. | The same admitted rows, stored Grubbs critical result/source identities and original-measurement/ordinal plot reach the chosen target. Preserve existing lifecycle/order and no extra Grubbs chart in the inactive path. | OWNER_PENDING / NOT_RUN |

## Group, mode and output checks

Run the same dialog with A1:C21, then A:C, using Group by Column. The admitted sizes remain 20/8/8 independently; B/C blank tails add no observations. The ordinary group must retain its numeric result when C calibration is unavailable. Check that the warning is readable in the actual worksheet projection, not merely a diagnostic log.

Repeat with KS enabled in **Fixed normal**, mean 0 and SD 1. AD results and warnings must agree with KS off. KS retains its separate interpretation, limits and output. Repeat the ordinary and tied groups with Full Descriptive Statistics and Box and Whiskers Plot selected. Their admitted data and AD numbers remain unchanged; inspect the expected existing report/plot placement. If a separate existing constant-plus-descriptive failure is encountered, record it distinctly instead of attributing it to AD calibration.

For Group by ID, place two columns `GroupID` and `Value` with 20 ordinary rows followed by 8 tied rows, labeling each group. Select the corresponding ID and value fields with equal physical row spans. Compare group results and visible ties qualification with the by-column runs. Repeat using captured whole columns and explicit bounded ranges. Do not compact a role separately or treat unequal column groups as paired observations.

Exercise Output Range using one free cell (for example J2), New Worksheet and New Workbook. A whole-column output destination must receive the established validation before output. Decline overwrite consent, cancel the form, and retry with a free destination: cancellation/decline creates no report or extra chart and deletes no pre-existing chart. Where KS/box charts are requested, confirm the existing owned chart is created first and then placed with its report; AD restoration adds no chart or output mode.

## Identity, invalid data and decisions

Keep the apostrophe sheet name and repeat the typed qualified selection with correct quote escaping. Create another open disposable workbook with the same sheet name and deliberately different values. Select the original range, switch active workbook/sheet, then Compute. The selected owner must still supply the data or the form must reject stale/mismatched context clearly; it must not read the sentinel workbook. This repeats the existing input-owner contract and does not establish a new acquisition policy.

Test a constant eight-value column, a seven-value column, an empty/header-only column and an inappropriate multi-column UDF input. Constants and insufficient admitted AD data have no fitted-normal inference; the UDF retains #NUM! for invalid statistics and #VALUE! for wrong shape. Do not mistake the shared importer's two-value gate for AD's eight-value minimum. Error/text/header handling must match the existing input route. Keep each group separate so unavailable AD results do not erase a valid group's output.

Inspect p formatting and highlight behavior at the configured alpha using ordinary/tied samples and additional synthetic samples close to .01/.05/.10 if desired. Qualified numeric p uses the existing decision convention. Unavailable p gives no decision, and the published joins (especially .600) have a documented small discontinuity rather than a smoothed fit. A displayed p rounded near one is not an exact probability of one.

## Visual Studio and evidence recording

Open the root and standalone Visual Studio solutions separately in installed VS2026. Use Debug/NoRestore and the documented private-config/packaging/signing/postbuild exclusions, without changing compilation inputs. Confirm affected Core/Common netstandard2.0, Windows/legacy net48 and existing modern test projects are visible and their AD tests discoverable. Do not press F5 or launch Excel. Interactive solution-open/build/discovery remains OWNER_PENDING / NOT_RUN until the owner records it; managed command-line receipts cover only the recorded command-line operations.

For each action record workbook/sheet, exact field selections and mode/options, actual visible statistic/p/labels/warnings, output destination, formatting, chart count/placement and any consent/cancellation outcome. Save a small owner-created screenshot only after execution; no fabricated screenshots accompany the software delivery. See the [scientific and projection policy](../architecture/fitted-normal-anderson-darling.md) and [public normality instructions](../../BESHStatNG_Help_MkDocs/docs/methods/normality-tests.md).
