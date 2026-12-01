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

These are synthetic regression fixtures, not the book's hypothetical Example E4.8.2 observations. Expected ordinary raw A2 is approximately .127017747738285; the displayed adjusted statistic is .132495388109499 and approximate p is .980994043178381. Tied adjusted statistic is approximately .392330564611296 with p .377759850562804 and a continuous-reference/rounding warning. The outlier sample's valid adjusted statistic is approximately 2.7122 and its p is explicitly unavailable because it exceeds 1.159; no AD significance highlight/decision should be fabricated.

| Check | Owner action | Expected visible result | Status |
|---|---|---|---|
| Ordinary dialog | BESH Stat NG > Analyse > Assumptions > Normality Tests; Group by Column; select `'AD owner''s data'!A1:A21`; leave KS/descriptive/box off; output New Worksheet; Compute | Nine body rows; AD adjusted statistic and approximate upper-tail p equal the ordinary expectations. Numeric p uses existing formatting/highlighting. Shapiro/DA output is unchanged. | OWNER_PENDING / NOT_RUN |
| Whole-column equivalence | Repeat using mouse column-header selection A:A, then typed `$A:$A` with that sheet captured. Compare with the bounded run. | Same admitted 20 values, statistic, numeric p and non-AD result cells. Selection provenance may differ. No million-row read, lost header or unrelated-sheet data. | OWNER_PENDING / NOT_RUN |
| Actual UDF | In G2 enter `=BESH.ASM.ANDERSON_DARLING(A2:A21)` | Existing G2:H4 spill. H3 is numeric adjusted statistic .132495388109499; H4 is numeric p .980994043178381. Labels identify adjusted statistic and approximate upper-tail p. | OWNER_PENDING / NOT_RUN |
| Ties and unavailable | Repeat dialog/UDF for B and C, excluding headers in UDF references. | B retains numeric p and visible qualification in its dialog group heading/UDF p label. C retains numeric statistic and p-unavailable text, with no AD decision. | OWNER_PENDING / NOT_RUN |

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
