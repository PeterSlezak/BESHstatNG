# Fitted-normal Anderson-Darling inference

The Core `assumptions.AndersonDarlingTEST` is the scientific source for Windows Normality (including its optional KS report path) and `BESH.ASM.ANDERSON_DARLING`. Common projects its result and AD-specific availability/qualification into the existing tables. The Windows adapter/writer retains the existing admission, formatting, output and chart lifecycle. No separate host calibration or new Excel export is introduced.

## Statistic and numerical boundary

The admitted Core sample is finite, nonconstant and has 8 through 8192 observations. Fit the sample mean and sample SD (variance divisor n-1), sort a copy, and evaluate Eq. (4.2) with direct log Phi(t) and log Phi(-t). Return modified z=A2*(1+.75/n+2.25/n^2) in `TestStatistics1`; `Pvalue` is the approximate upper-tail probability when available. Arrays, signed-zero bits and source rows must not be mutated.

The existing bounded statistic calculation and its certified absolute-error requirement, approximately (1+z)/1e10, remain the standard. The ordinary exact-normalization path retains its statistic bits. An AD-only bounded interval-normalization fallback encloses discarded normalized bits at resolution 2^-256 for finite mixed-exponent spreads that exceeded the exact fixed-point normalization domain. It uses the same interval/error acceptance and bounded work, not a changed general normal CDF. Such samples may now obtain a certified statistic where the old path returned NaN; calibration still requires the separate z domain below. Failure to certify a statistic is explicit unavailability. Scientific accuracy and polynomial roundoff are separate from approximate null-distribution calibration.

## Approximate calibration and domain

Use the four literal Case 3 Table 4.9 formulas and historical equality conventions, with natural logs and q=1-p:

| Domain | Expression |
|---|---|
| 0 <= z < .200 | log(q)=-13.436+101.14*z-223.73*z^2 |
| .200 <= z < .340 | log(q)=-8.318+42.796*z-59.938*z^2 |
| .340 <= z < .600 | log(p)=.9177-4.279*z-1.38*z^2 |
| .600 <= z <= 1.159 | log(p)=1.2937-5.709*z+.0186*z^2 |

The log-q complement must avoid cancellation; exponentiation is checked for finite representable output. No clamping, p floor, smoothing or extra finite-sample adjustment is permitted. The supported software domain is [0,1.159], conservatively tied to the largest Table 4.7 critical point (nominal upper p=.005; polynomial p=.00500135714989244). Table 4.9 does not print that upper cutoff. It is not evidence that the polynomial accurately calibrates arbitrarily small tails. Outside this domain retain a certified statistic with NaN p and explicit calibration-unavailable text, with no significance decision. No underflow occurs within this supported ordinary domain; unsupported extrapolation is not presented as zero or as a bound.

For a finite certified returned z strictly greater than 1.159, the Core special information begins `Beyond the approximate 0.005 critical value` and retains the calibration-unavailable/no-decision semantics. This is a comparison of the returned Double with the rounded Table 4.7 point, before display rounding. It is not a rigorous probability bound, a computed p of .005, a p floor or a new decision flag. Exact z=1.159 remains numeric; missing, negative, nonfinite or uncertified statistics do not acquire a beyond-critical classification. Probability-arithmetic failure within the valid domain retains its separate numerical diagnostic. The calibration formulas, branch endpoints, statistic certification and work bound are unchanged.

The published joins are not globally monotone. At .600 the left limiting p is about .11689257 and the selected right branch gives .11943249. Equality at .200/.340/.600 follows the historical BESHStat function; the book table uses strict interior intervals. Independent branch tests include both neighboring binary64 values and explicit sided references. End-to-end error comparisons propagate the certified statistic uncertainty within each branch and distinguish a join crossing from probability-evaluation roundoff. Same-z reference checks use absolute p error <=5e-15 near one and relative error <=2e-12 for normal-range small p; these numerical budgets do not certify the underlying fit's calibration error.

## Projection and warnings

Normality retains nine body rows, the group columns and AD statistic/p rows (zero-based body 7/8). Both KS-off and KS-selected routes use `Adjusted AD statistic` and `Approximate upper-tail p-value`. Valid numbers remain Doubles with existing p formatting/highlighting and alpha conventions; Shapiro-Wilk, D'Agostino-Pearson and KS policies remain separate. Per-group unavailable results do not erase other groups. Tied nonconstant admitted values retain a nominal continuous-reference p within the domain and a warning rendered in the existing group heading. Out-of-domain ties retain the same rounding/discreteness qualification with unavailable p, including both calibration-unavailable and ties diagnostic semantics. No jitter or duplicate deletion is performed. Textual critical-value information is never parsed as a numerical inference and never marks unavailable p significant.

The UDF retains its single data argument, registration and 3x2 spill: title row, numeric statistic row, p row. Numeric p remains numeric; in-domain tied data qualify its existing label. Calibration-only failure retains a numeric statistic and p-unavailable text; a valid above-domain statistic puts the critical-value information and any ties qualification in that existing p cell. Raw AD projection and p-cell coordinates/formatting metadata remain unchanged. Invalid statistics map to established #NUM!, wrong shape to #VALUE!. The single-column input gate of two observations does not override the Core minimum of eight. Nonnumeric/header ingestion remains the shipping importer's policy; Core does not silently filter nonfinite input.

## Shared optional-chart destination capture

The owner reported a native pre-correction failure in KS-selected Normality with New Worksheet or New Workbook, both with a disabled blank output RefEdit. The source cause was eager `OutputAddress()` evaluation inside `UibyID.CaptureOptionalChartInput`, before the selected destination mode was applied. KS-off used a different writer entry and did not expose that eager call. This is owner-observed reproduction evidence, not Codex native execution or a corrected native PASS.

The shared guarded capture used by KS-selected Normality, automatic Mann–Whitney, homogeneity Cochran C and Grubbs captures the destination mode first and clears cached address/workbook/worksheet state per run and on cleanup/failure. New Workbook ignores the disabled output control and requires no separate existing destination owner; creation occurs only in the existing guarded output phase. New Worksheet also ignores that control and uses the workbook captured by the data field (`RefEdit2`), consistent with the nonoptional writer. Independent first/second source ownership semantics remain unchanged; the destination follows the existing data-field convention, not a guessed group owner or later `ActiveWorkbook`. That source workbook is validated before sheet creation; the actual created target is then bound and watched.

Output Range alone resolves the selected output control and owner, retains its concrete bounded address, and validates its workbook/worksheet identity. Reuse that validated address rather than evaluating a disabled field or substituting active context. Whole-column/full-height, unsupported multi-area, invalid and stale output selections remain rejected by the strict output contract. Mode-aware stamps and generation checks ignore disabled destination contents while retaining actual mode/source/explicit-target invalidation, disposal and cancellation checks. Each retry captures a fresh destination. Input acquisition and its limits are unchanged.

Destination capture creates no workbook, sheet, chart or report. Output dispatch, overwrite consent, failures and owned-object cleanup retain the existing workflow: KS and MW keep chart-first creation and movement of the same owned charts; Cochran C and Grubbs keep their existing lifecycle/order. No chart recreation/rebinding, speculative redraw or new output transaction layer is introduced. Managed capture seams/source linkage and the owner-native checklist remain separate evidence tiers.

## Authority and evidence boundary

Stephens, Chapter 4 in D'Agostino & Stephens (eds.), *Goodness-of-Fit Techniques* (Marcel Dekker, 1986), ISBN 0-8247-8705-6: Eq. (4.2), printed p.101; Case 3 and Table 4.7, pp.122-124; Section 4.8.2, Tables 4.8/4.9 and Example E4.8.2, pp.126-128. The authenticated local edition has a +28 PDF-page offset here. Table 4.8 supplies raw-A2 percentage-point fits, while Table 4.9 consumes the modified statistic. Example E4.8.2 supplies only a hypothetical n=20/raw A2=.435 summary; it supplies no observation array. Rounding modified z to .454 gives p=.269980355510291.

The authenticated historical `codex/04A-01` function confirms the four fits and equality branches; its input mutation and naive CDF complement are historical behavior, not requirements. Frozen historical hashes, old tests and dispositions remain intact. New reference scripts separate high-precision mathematical statistics, same-z polynomial evaluation and approximate calibration support. Existing assertions of universal p unavailability may prospectively disagree and must be reported, not retired here.

Managed seams and source wiring prove software behavior without proving native Excel event capture, COM Find/value reads, actual chart rendering or immediate visibility. See the [owner checklist](../testing/anderson-darling-owner-checklist.md). Every native scenario remains OWNER_PENDING / NOT_RUN; existing release and native gates are unchanged.
