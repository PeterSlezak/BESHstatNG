# Noncompartmental analysis (NCA)

[Slovenský návod](pk-nca-sk.md)

Open **PK/PD → Noncompartmental analysis (NCA)** in BESHStatNG for Windows or in the Office development pane. Use the same worksheet selection and settings to compare results between hosts. The report describes the observed exposure and, when supported, the extrapolated terminal exposure from a single dose.

## Select and validate inputs

1. Select one contiguous rectangle. Assign its time and concentration columns by their positions within the selection. The headings checkbox starts cleared. Select it only when the first row contains headings. The report records that choice and uses the original worksheet row numbers.
2. Enter actual sample times and, if applicable, the dose time in the same time unit. Analysis uses elapsed time from the dose. Enter dose and units. For a finite constant infusion, enter duration or rate, in the chosen time and dose units. When both are present the rate multiplied by duration must agree with the total dose.
3. For long data, choose keyed mode and assign the subject column. Every data row needs a subject and an identifier in each assigned period, treatment or analyte column. If validation identifies a blank or invalid key, correct the indicated worksheet cell or remove the assignment if you do not use that grouping dimension. Sequence and dose event are retained. For keyed regimens, assign dose, dose time, duration or rate columns. Repeated entries must agree within a profile. Different types of ID remain distinct. The single-dose design allows one event per profile.
4. Choose **Validate inputs**. Review the keys, source rows, normalized quantities and eligibility before running. Validate again after edits. An input limit that gives an incomplete capture blocks analysis.

Numbers must be finite worksheet numbers. Concentration zero is retained. Negative, blank, nonnumeric, native error and positive concentrations below the selected quantification threshold are recorded separately. An excluded concentration with a known postdose time breaks integration and terminal continuity. A missing or invalid time makes its profile ineligible. Predose rows remain in the audit. Postdose times are sorted per profile, and duplicates are refused. The earliest measured peak determines Tmax, with the latest tied peak used for terminal eligibility. Clast and Tlast identify the last positive usable measurement.

## Choose calculation options

- **Origin.** A valid measurement at the dose time has a worksheet row. Extravascular and infusion profiles may use a constructed zero when eligible. In an IV bolus profile with no measurement at zero, choose supplied C0, back-extrapolation from an eligible early declining pair, or the first positive sample rule. The origin report explains a refusal. Constructed points have no worksheet row and cannot enter terminal regression.
- **Integration.** Linear uses trapezoids of concentration and time multiplied by concentration. Log-linear integrates an exponential between positive concentrations. Linear-up/log-down uses that exponential only for falling positive endpoints. Eligible zero endpoints use a linear fallback, shown in the interval audit.
- **Partial interval or cutoff.** Specify bounds in the selected time unit relative to dose. Boundary calculations follow the segment’s method. The cutoff restricts observed endpoints and terminal candidates and adds separate cutoff exposure when the boundary is supported. Comparisons at a boundary allow for numerical rounding in subtraction and unit conversion. The report retains the original times and worksheet rows. A requested cutoff requires a complete source capture.
- **Terminal fit.** Automatic selection compares eligible trailing windows of at least three distinct positive samples. The negative log-concentration slope must be distinguishable from zero after accounting for rounding in the worksheet times, the elapsed-time conversion and the fit. If no eligible window qualifies, observed exposure remains available and terminal estimates are unavailable. Among scores within 10⁻¹² of the best adjusted R², the longest wins. Mark manual terminal rows with Boolean TRUE or 1 in an assigned column. An invalid selection produces an unavailable fit. EV requires rows strictly after the latest peak. Bolus can include the latest peak. Infusion requires rows strictly after the end and strictly after the latest peak. Rows taken during infusion or at its end remain in the observed exposure.

## Read and publish the report

**Run analysis** opens a preview. The summary starts with one row per profile, including invalid profiles. An empty endpoint has a status. A numeric zero remains numeric. See the other tables for units, original values, included rows, excluded observations, interval contributions and candidate fits.

Observed-last extrapolation starts at measured Clast. Fitted-last extrapolation uses the fitted concentration at the same time. Each branch adds its own exponential tail and reports its own extrapolated fractions. EV clearance and terminal volume are apparent quantities CL/F and Vz/F because bioavailability F is unknown. IV quantities are absolute. For infusion, the report subtracts half the duration from AUMC∞/AUC∞ to obtain the adjusted MRT. Vss uses this adjusted residence time, whereas Vz uses λz.

Choose a worksheet destination and publish from the retained report. Review the output preview for any truncation. If the source changes, validate and run again before publishing.

## Worked examples

Import each CSV at **A1** with its headings and select the headings checkbox. Use **h**, **mg/L** and **mg**. The download contains original example data.

| Download | Range and options | Independent expected checks |
|---|---|---|
| [Extravascular with lag](../assets/data/pk-nca/ev-lag.csv) | A1:B8, dose 40, EV, linear, automatic | Cmax 8 mg/L at 2 h. Last positive 0.5 mg/L at 6 h. Linear interval sums give AUCt 15.25 mg·h/L and AUMCt 42.5 mg·h²/L. The observed lag bracket is 1–2 h. |
| [IV bolus](../assets/data/pk-nca/iv-bolus.csv) | A1:B6, dose 160, IV bolus, log-linear, automatic, partial 1–2 h | Measured C0 of 16 mg/L. With k = ln 2 per hour, partial AUC is 4/k, AUC∞ is 16/k and both tail estimates coincide. Vz and Vss are 10 L. |
| [Constant IV infusion](../assets/data/pk-nca/iv-infusion.csv) | A1:B7, dose 80, infusion duration 1 h, linear-up/log-down, automatic | Cmax 8 mg/L at 1 h. The fit starts after the end. AUC∞ is 4 + 8/k and AUMC∞ is 4 + 8(1/k + 1/k²). Subtract 0.5 h from their ratio for adjusted MRT. |
| [Interleaved profiles](../assets/data/pk-nca/interleaved.csv) | A1:F14, EV, linear, keyed, time column 5, concentration 6, roles 1–4 in header order, dose 40 | Profiles A, B and C retain first-appearance order. A gives AUCt 7.625 mg·h/L (2 + 3 + 1.5 + 0.75 + 0.375) and λz = ln 2/h. B has AUCt 4.5 mg·h/L and an unavailable terminal fit. C reports a duplicate time and unavailable endpoints. |

The examples illustrate software calculations for single-dose profiles.
