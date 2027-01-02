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

## Worksheet functions

Use the [pharmacokinetics function reference](../udf/pharmacokinetics.md) for all 22 names and arguments. These functions run from an Excel cell with either the Windows add-in or the Office development add-in. The task pane can stay closed. Use one provider at a time. Function names and option tokens are the same in English and Slovak. The examples use commas between arguments. Use semicolons instead if your Excel list separator requires them, including when you skip optional positions.

### Inputs and defaults

- Pass aligned, single-column time and concentration arrays without headings. Times are numeric and relative to dose time zero. Keep each concentration and mask mark aligned with its time. BESHStatNG sorts the paired rows. Repeated postdose times are invalid.
- Scalars use `(time, conc, [route], [integration], [term], [Tinf])`. Only `CL`, `Vd`, `CL_pre` and `Vd_pre` require dose in the third position, ahead of the four options. Scalar units are hours, mg/L and mg.
- Routes are `"EV"` (default), `"BOLUS"` and `"INFUSION"`. The integration default is `"LINEAR"`. Other choices are `"LOG-LINEAR"` and `"LINEAR-UP/LOG-DOWN"`. An infusion requires a positive duration. With the scalar bolus calls, provide a positive measurement at time zero for origin-dependent endpoints.
- Omit the terminal argument or use `"AUTO"` for automatic fitting. For a manual fit, pass a column of Boolean marks or numeric zeros and ones. All rows need a mark. A zero or FALSE leaves a row out of the fit. Use a one or TRUE to request a row. A legacy count such as `4` cannot be used as a mask.
- A zero concentration is a measured number. An empty concentration cell with a known time creates a gap in its profile. Integration does not bridge the gap. A blank time, a text concentration (including numeric-looking text or an empty text string) or a malformed mark is invalid where the host distinguishes those values. Native precedent errors propagate where Excel exposes the input and permits that error as a function result.

### Profile handles and endpoint tables

```text
BESH.PK.NCA(time, conc, dose, route, [timeUnit], [concUnit], [doseUnit],
            [integration], [terminalMask], [infusionDuration], [ivOrigin],
            [suppliedC0], [lloq], [cutoff], [partialStart], [partialEnd])
BESH.PK.PARAMS(handle)
```

Set dose and route explicitly. `NCA` defaults to h, mg/L and mg. Supported time units are h, min, s and d. Concentration units are mg/L, ug/mL, ng/mL, g/L and ug/L. Dose units are mg, g and ug. The result uses normalized units h, mg/L and mg and their combinations. Enter the infusion duration, cutoff and both partial bounds in the stated time unit. Enter supplied C0 and the lower limit of quantification (`lloq`) in the stated concentration unit. Cutoff and partial bounds are elapsed times. Enter both partial bounds when using either.

Bolus origin defaults to `"MEASURED"`. When the time-zero measurement is absent, choose `"SUPPLIED"` with a positive C0, `"BACK-EXTRAPOLATE"` or `"FIRST-SAMPLE"`. The latter two choices use the applicable eligible observations. A constructed C0 cannot replace a measured time-zero observation. EV and infusion follow the standard origin rules.

A measured zero at the IV bolus dose time remains in the audit but cannot anchor exposure from dose time. `NCA` and scalars that depend on that exposure return `#NUM!`. Peak, last sample and terminal decline results remain available when estimable. A supported partial interval after dose time can still be evaluated in the analysis report.

`NCA` returns an opaque handle for the evaluated profile. Reference the cell in `PARAMS` to see a table headed **Endpoint | Value | Unit | Status | Tail** without fitting again. Values retain full precision. The tail column distinguishes observed-last and fitted-last results. Unavailable numbers have visually empty cells, which may contain empty text, and a reason in **Status**. A measured zero stays numeric. Endpoint names, units and status codes are invariant. Vd is terminal volume Vz. EV clearance and terminal volume are labeled CL/F and Vz/F because bioavailability is unknown. Vss applies to supported IV results. `MRTt` is the observed moment ratio. The infinite MRT values for an infusion subtract half the duration.

Changing a precedent recalculates the producer and its linked table. A handle pasted as a value stays fixed and belongs to the producing workbook session. To check a copied handle, re-enter the `PARAMS` formula that refers to the copy and wait for its result. If the handle expires, the add-in restarts or the workbook reopens, recalculate the `NCA` cell and keep `PARAMS` linked to that cell. In Windows, a cancelled workbook close also invalidates the old handle. After Excel returns to the still-open workbook and finishes the close check, re-enter the producer with F2 then Enter. If the producer still returns `#N/A`, switch to another workbook and back to request a fresh check, then re-enter the producer. If Excel displays `#SPILL!`, move the obstruction or move the `PARAMS` formula to an empty area.

| Result | Meaning |
|---|---|
| `#VALUE!` | Invalid shape or type, unknown unit or option, malformed mask or an incompatible handle. |
| `#NUM!` | Invalid numeric domain, dose, duration or bounds, or a numeric overflow or resource limit. |
| `#N/A` | Unavailable endpoint or an expired, evicted or foreign handle. A valid observed profile can still give an NCA handle when its terminal decline is unresolved. |
| `#SPILL!` | Excel could not place the result array. |

### Worked worksheet examples

Import each CSV separately at **A1** with headings. Use data rows only in formulas. Each example uses the cell addresses shown.

**Linear EV and recalculation.** Import [EV with lag](../assets/data/pk-nca/ev-lag.csv). Put 0 in C2:C4 and 1 in C5:C8 to request the four postpeak observations. Enter these formulas.

```excel
=BESH.PK.AUCt(A2:A8,B2:B8)
=BESH.PK.Lambdaz(A2:A8,B2:B8,"EV","LINEAR",C2:C8)
=BESH.PK.CL(A2:A8,B2:B8,40,"EV","LINEAR",C2:C8)
```

The first result is 15.25 mg·h/L. The terminal rate is ln(2) per hour. Change B8 from 0.5 to 0.25. AUCt updates to 15.125 mg·h/L. Restore B8 before using this example again.

**Bolus and a linked table.** Import [IV bolus](../assets/data/pk-nca/iv-bolus.csv). Type 160 in D2 and the following formulas in E2 and G2, respectively. Leave the spill area starting at G2 clear. To use a manual fit, put TRUE or 1 in each of C2:C6 and replace the omitted argument after `"LOG-LINEAR"` with `C2:C6`.

```excel
=BESH.PK.NCA(A2:A6,B2:B6,D2,"BOLUS","h","mg/L","mg","LOG-LINEAR",,,"MEASURED",,,,1,2)
=BESH.PK.PARAMS(E2)
```

With k = ln(2), Tmax is numeric 0, AUCt is 15/k, AUMCt is 15/k² − 4/k, and AUC∞ is 16/k. The 1–2 h partial AUC is 4/k. Both tail estimates coincide, with MRT∞ = 1/k and Vz = Vss = 10 L. A scalar `=BESH.PK.AUCt(A2:A6,B2:B6,"BOLUS")` uses linear integration and returns 22.5 mg·h/L.

**Finite infusion.** Import [IV infusion](../assets/data/pk-nca/iv-infusion.csv). Enter `=BESH.PK.MRTi(A2:A7,B2:B7,"INFUSION","LINEAR-UP/LOG-DOWN",,1)`. The 1 h infusion gives observed AUC∞ = 4 + 8/k and AUMC∞ = 4 + 8(1/k + 1/k²). MRTi is their moment ratio minus 0.5 h.

**Unavailable terminal decline.** Import [EV with unresolved terminal decline](../assets/data/pk-nca/ev-unresolved.csv). Put 0 in C2:C3 and 1 in C4:C6. Use `=BESH.PK.NCA(A2:A6,B2:B6,40,"EV",,,,"LINEAR",C2:C6)` in E2 and `=BESH.PK.PARAMS(E2)` in G2. AUCt is 1.25 mg·h/L and AUMCt is 0.21 mg·h²/L. The terminal status is `unresolved-terminal-decline`. The table leaves infinite tails visually empty. `=BESH.PK.AUCi(A2:A6,B2:B6,"EV","LINEAR",C2:C6)` returns `#N/A`.

### Migration from the legacy PKSolver worksheet examples

Figure 5 on page 312 illustrates a particular EV worksheet with 14 time rows and a terminal count of four. It uses two ranges (A2:A15 and B2:B15), refers to the count in B20 and places B20 ahead of the dose in B17 for the clearance and volume examples. To request those same four times in BESHStatNG, put 0 in C2:C11 and 1 in C12:C15. For example, the BESHStatNG call is `=BESH.PK.CL(A2:A15,B2:B15,B17,"EV","LINEAR",C2:C15)`. These patterns describe the paper's examples. The complete legacy signatures, defaults, coercion and error handling are unknown. [Zhang et al., Figure 5](https://doi.org/10.1016/j.cmpb.2010.01.007)

In this table `T,C` are the original time and concentration range positions, `n` is the legacy terminal count, and `d` is the dose. `P` is the BESHStatNG signature `(time, conc, [route], [integration], [term], [Tinf])`. `D` is `(time, conc, dose, [route], [integration], [term], [Tinf])`. All 20 BESHStatNG rows default to EV, LINEAR, automatic terminal selection and hours, mg/L and mg. The working examples below use the original **IV bolus** download, time and concentration in A2:B6, five 1 marks in C2:C6 and dose 160 in D2.

| Legacy example pattern | BESHStatNG signature | Calculation or migration detail | Working formula |
|---|---|---|---|
| `PK_Cmax(T,C)` | `BESH.PK.Cmax` · P | Measured maximum. | `=BESH.PK.Cmax(A2:A6,B2:B6,"BOLUS")` |
| `PK_Tmax(T,C)` | `BESH.PK.Tmax` · P | Earliest time at the measured maximum. | `=BESH.PK.Tmax(A2:A6,B2:B6,"BOLUS")` |
| `PK_Clast(T,C)` | `BESH.PK.Clast` · P | Last quantifiable measured concentration. | `=BESH.PK.Clast(A2:A6,B2:B6,"BOLUS")` |
| `PK_Tlast(T,C)` | `BESH.PK.Tlast` · P | Time of the last quantifiable sample. | `=BESH.PK.Tlast(A2:A6,B2:B6,"BOLUS")` |
| `PK_AUCt(T,C)` | `BESH.PK.AUCt` · P | Observed exposure. Linear is the default. | `=BESH.PK.AUCt(A2:A6,B2:B6,"BOLUS")` |
| `PK_AUMCt(T,C)` | `BESH.PK.AUMCt` · P | Observed first moment. Linear is the default. | `=BESH.PK.AUMCt(A2:A6,B2:B6,"BOLUS")` |
| `PK_MRTt(T,C)` | `BESH.PK.MRTt` · P | Observed AUMCt/AUCt. | `=BESH.PK.MRTt(A2:A6,B2:B6,"BOLUS")` |
| `PK_Lambdaz(T,C,n)` | `BESH.PK.Lambdaz` · P | Use a row mask for the illustrated count. | `=BESH.PK.Lambdaz(A2:A6,B2:B6,"BOLUS","LOG-LINEAR",C2:C6)` |
| `PK_Thalf(T,C,n)` | `BESH.PK.Thalf` · P | Uses qualified λz. | `=BESH.PK.Thalf(A2:A6,B2:B6,"BOLUS","LOG-LINEAR",C2:C6)` |
| `PK_AUCi(T,C,n)` | `BESH.PK.AUCi` · P | Tail starts at measured Clast. | `=BESH.PK.AUCi(A2:A6,B2:B6,"BOLUS","LOG-LINEAR",C2:C6)` |
| `PK_AUMCi(T,C,n)` | `BESH.PK.AUMCi` · P | Tail moment uses measured Clast. | `=BESH.PK.AUMCi(A2:A6,B2:B6,"BOLUS","LOG-LINEAR",C2:C6)` |
| `PK_MRTi(T,C,n)` | `BESH.PK.MRTi` · P | Measured Clast tail. Infusion adjusts MRT by half the duration. | `=BESH.PK.MRTi(A2:A6,B2:B6,"BOLUS","LOG-LINEAR",C2:C6)` |
| `PK_CL(T,C,n,d)` | `BESH.PK.CL` · D | Dose third and mask later. EV returns CL/F. | `=BESH.PK.CL(A2:A6,B2:B6,D2,"BOLUS","LOG-LINEAR",C2:C6)` |
| `PK_Vd(T,C,n,d)` | `BESH.PK.Vd` · D | Dose third and mask later. Terminal Vz or EV Vz/F. | `=BESH.PK.Vd(A2:A6,B2:B6,D2,"BOLUS","LOG-LINEAR",C2:C6)` |
| `PK_Clast_pre(T,C,n)` | `BESH.PK.Clast_pre` · P | Fitted concentration at the same Tlast. | `=BESH.PK.Clast_pre(A2:A6,B2:B6,"BOLUS","LOG-LINEAR",C2:C6)` |
| `PK_AUCi_pre(T,C,n)` | `BESH.PK.AUCi_pre` · P | Extrapolated exposure from fitted Clast. | `=BESH.PK.AUCi_pre(A2:A6,B2:B6,"BOLUS","LOG-LINEAR",C2:C6)` |
| `PK_AUMCi_pre(T,C,n)` | `BESH.PK.AUMCi_pre` · P | Extrapolated first moment from fitted Clast. | `=BESH.PK.AUMCi_pre(A2:A6,B2:B6,"BOLUS","LOG-LINEAR",C2:C6)` |
| `PK_MRTi_pre(T,C,n)` | `BESH.PK.MRTi_pre` · P | Fitted Clast tail with infusion correction. | `=BESH.PK.MRTi_pre(A2:A6,B2:B6,"BOLUS","LOG-LINEAR",C2:C6)` |
| `PK_CL_pre(T,C,n,d)` | `BESH.PK.CL_pre` · D | Dose third and mask later. Fitted-tail clearance. | `=BESH.PK.CL_pre(A2:A6,B2:B6,D2,"BOLUS","LOG-LINEAR",C2:C6)` |
| `PK_Vd_pre(T,C,n,d)` | `BESH.PK.Vd_pre` · D | Dose third and mask later. Fitted-tail terminal volume. | `=BESH.PK.Vd_pre(A2:A6,B2:B6,D2,"BOLUS","LOG-LINEAR",C2:C6)` |
