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

The published joins are not globally monotone. At .600 the left limiting p is about .11689257 and the selected right branch gives .11943249. Equality at .200/.340/.600 follows the historical BESHStat function; the book table uses strict interior intervals. Independent branch tests include both neighboring binary64 values and explicit sided references. End-to-end error comparisons propagate the certified statistic uncertainty within each branch and distinguish a join crossing from probability-evaluation roundoff. Same-z reference checks use absolute p error <=5e-15 near one and relative error <=2e-12 for normal-range small p; these numerical budgets do not certify the underlying fit's calibration error.

## Projection and warnings

Normality retains nine body rows, the group columns and AD statistic/p rows (zero-based body 7/8). Both KS-off and KS-selected routes use `Adjusted AD statistic` and `Approximate upper-tail p-value`. Valid numbers remain Doubles with existing p formatting/highlighting and alpha conventions; Shapiro-Wilk, D'Agostino-Pearson and KS policies remain separate. Per-group unavailable results do not erase other groups. Tied nonconstant admitted values retain a nominal continuous-reference p and a warning rendered in the existing group heading. No jitter or duplicate deletion is performed.

The UDF retains its single data argument, registration and 3x2 spill: title row, numeric statistic row, p row. Numeric p remains numeric; tied data qualify its existing label. Calibration-only failure retains a numeric statistic and p-unavailable text. Invalid statistics map to established #NUM!, wrong shape to #VALUE!. The single-column input gate of two observations does not override the Core minimum of eight. Nonnumeric/header ingestion remains the shipping importer's policy; Core does not silently filter nonfinite input.

## Authority and evidence boundary

Stephens, Chapter 4 in D'Agostino & Stephens (eds.), *Goodness-of-Fit Techniques* (Marcel Dekker, 1986), ISBN 0-8247-8705-6: Eq. (4.2), printed p.101; Case 3 and Table 4.7, pp.122-124; Section 4.8.2, Tables 4.8/4.9 and Example E4.8.2, pp.126-128. The authenticated local edition has a +28 PDF-page offset here. Table 4.8 supplies raw-A2 percentage-point fits, while Table 4.9 consumes the modified statistic. Example E4.8.2 supplies only a hypothetical n=20/raw A2=.435 summary; it supplies no observation array. Rounding modified z to .454 gives p=.269980355510291.

The authenticated historical `codex/04A-01` function confirms the four fits and equality branches; its input mutation and naive CDF complement are historical behavior, not requirements. Frozen historical hashes, old tests and dispositions remain intact. New reference scripts separate high-precision mathematical statistics, same-z polynomial evaluation and approximate calibration support. Existing assertions of universal p unavailability may prospectively disagree and must be reported, not retired here.

Managed seams and source wiring prove software behavior without proving native Excel event capture, COM Find/value reads, actual chart rendering or immediate visibility. See the [owner checklist](../testing/anderson-darling-owner-checklist.md). Every native scenario remains OWNER_PENDING / NOT_RUN; existing release and native gates are unchanged.
