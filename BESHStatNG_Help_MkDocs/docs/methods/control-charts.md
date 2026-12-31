# Control Charts

**Windows data and point identity.** Required active columns determine the imported row interval: data start at worksheet row 2 when any required column has a header, otherwise row 1; optional labels and sequence columns do not extend that interval. Wide subgroups, individuals and aggregated counts use one chart point per imported row. Stacked observations trim subgroup IDs, keep case-sensitive first-appearance order and combine repeated IDs even when their rows are interleaved. All source worksheet rows remain attached to the corresponding group. Stage and exclusion grid numbers refer to these logical chart points, starting at 1, rather than physical worksheet rows. Missing-value handling does not renumber the original point identities.

**Stages, exclusions and rules.** Imported rows within one stacked point must agree on stage and phase. Unlike subgroup IDs, a stage ID cannot recur in separate blocks (stage uniqueness ignores case). Imported exclusions use any flagged source row for a point, while distinct nonblank reasons from all its source rows are retained. Estimation-only, rules-only and combined scopes remain separate. Phase II uses the selected historical parameters or its preceding Phase I reference as configured. CUSUM, EWMA and moving-average requests use no Shewhart preset. Their intrinsic signals still use the selected sequence-gap behavior. Specification and target lines remain separate from control-limit estimation.

**Panel alignment and markers.** Composite charts share the ordered sample axis. A sample unavailable in one panel leaves a gap in that panel; it does not shift the other panel. When sequence values are selected, available numeric sequence values are used as categories and other points retain their sample labels. Signal markers identify the calculated marked points; a rule occurrence can involve additional contributing points. Signal labels retain the reported rule-number order, and exclusion labels use the recorded reason or `Excluded`. Stage markers identify changes in stage ID, ignoring case. The connected traces break between phases and stages, including phase changes within the same stage ID. The Windows chart uses the same blank separator position in both panels. The Office pane uses the same numerical X bounds in both panels. Reference lines retain their pointwise limits, including changing sample sizes or exposure.

**Includes:** Individuals, moving-range, I–MR, X-bar, R, S, X-bar–R, X-bar–S, p, np, c, u, CUSUM, EWMA, and moving-average charts; Phase I and Phase II stages; historical or stage-specific limits; wide and stacked subgroup layouts; exact probability limits for attribute charts; special-cause rule presets and custom rules; explicit exclusions; specification and target lines; detailed chart data, signals, settings, and audit output.  
**Purpose:** Monitor an ordered process over time, distinguish common-cause variation from evidence of special causes, and preserve an auditable record of the data, limits, stages, exclusions, and signal rules used.

---

## Office development pane

Open **Control Charts** and select a complete range with the intended measurement order. Use column positions starting at 1 within the selected range. A wide subgroup has one row with multiple measurement columns. Stacked input needs one measurement column and one subgroup ID column. Aggregated attribute charts use a count and, where required, a sample size or exposure. Sequence values can supply numeric horizontal coordinates when they are complete and strictly increasing. The calculation uses the acquisition order.

Use the stage and phase columns or enter the last Phase I point. With **Defined by stage**, enter consecutive point ranges and choose how each stage obtains limits. You can estimate from the stage, freeze a reference stage's limits or supply the historical parameters for that stage ID. The pane refuses incomplete selections before fitting. The report can include chart panels, signal occurrences and audit rows. Review the report and the available chart format when choosing the worksheet destination.

### Point-specific exclusions

Assign **Point exclusion scope column** and enter `estimation`, `rules` or `both`. An explicit scope excludes the point even if there is no indicator column. With a blank scope, a true or `1` indicator uses **Default exclusion scope**. A blank indicator does not exclude a point by itself. A reason column is optional.

In stacked input, give the subgroup one explicit scope or repeat the same scope on its rows. Its explicit scope takes precedence over any true indicator on the subgroup. A false or `0` indicator anywhere in that subgroup conflicts with an explicit scope. Different explicit scopes in one subgroup also conflict. Validation reports the worksheet row and column of conflicting or invalid input. When every scope is blank, the original any-true indicator rule applies. A point's distinct reasons come from all its source rows.

An estimation-only point can still signal. A rules-only point contributes to Phase I parameter estimation and capability when otherwise eligible. Both-scope points are excluded from estimation and signal evaluation. Inspect the exclusion markers and **Resolved point exclusions** for the selected scope, source rows, stage, phase and reason.

### Mixed-scope X-bar–R example

Enter the headers and five rows in `A1:E6`. Select X-bar–R with columns 1 and 2 as measurements, 3 as scope, 4 as reason and 5 as phase. Keep the default Phase I estimation, three-sigma limits and Rule 1.

| First reading | Second reading | Scope | Reason | Phase |
|---:|---:|---|---|---|
| 0 | 2 | | | I |
| 20 | 22 | estimation | Sensor A | I |
| 2 | 4 | rules | Calibration | I |
| -20 | -18 | both | Shutdown | I |
| 9 | 11 | | | II |

Points 1 and 3 set the X-bar center to 2 and the R center to 2. At subgroup size 2, the frozen X-bar limits are (2\pm6/(1.128\sqrt{2})). Points 2 and 5 signal on X-bar. The exclusion layer marks points 2–4 at their measured values. At point 2 a cross appears over the signal diamond. The ordinary observation trace leaves the excluded positions blank. If you enter specification limits −5 and 10 and request capability, four eligible measurements contribute, with mean 2. To check stacked input, put the two readings for each subgroup on separate rows with a shared subgroup ID. Enter the scope once per subgroup and verify that both physical rows appear in the audit.

For supported variable and attribute charts, **Include Phase I capability** uses eligible observations from Phase I. On continuous charts, supply one or both specification limits and choose normal or percentile-based capability. On attribute charts, verify the rate, exposure and yield basis. The sequential chart and standalone moving-range options focus on monitoring statistics.

!!! note "Slovensky · súkromný vývojový panel Office"
    Pre rozsah vylúčenia zadajte `odhad`, `pravidlá` alebo `oboje`. Prázdny rozsah použije príznak a predvolený rozsah. Jeden výslovný rozsah platí pre celú podskupinu. Rozdielne rozsahy alebo záporný príznak pri výslovnom rozsahu vyvolajú chybu s riadkom a stĺpcom hárka. V príklade prispievajú k odhadu body 1 a 3, signály sa objavia v bodoch 2 a 5 a tabuľka spôsobilosti obsahuje štyri merania.

## Overview

A **control chart** plots an ordered process statistic together with a centre line and statistically calculated control limits. Its main purpose is to identify changes that are unlikely to be explained by the process's established common-cause variation alone.

BESHStatNG separates two related tasks:

- **Phase I — establish the model:** use an appropriate baseline period to estimate the process centre and variation, after investigating known special causes;
- **Phase II — monitor the process:** compare later observations with limits frozen from a Phase I reference stage or supplied historical parameters.

The dialog supports variable measurements, counts, rational subgroups, individual sequences, and time-weighted charts. It can also define several contiguous process stages, reuse limits from an earlier reference stage, exclude identified observations from estimation and/or rule evaluation, and report every choice in a new output workbook.

!!! important "Control limits are not specification limits"
    Control limits describe expected process behaviour under the fitted statistical model. Specification limits describe external requirements or tolerances. A stable process can fail specifications, and an unstable process can temporarily remain within specifications. BESHStatNG reports specification values separately and never uses them to calculate control limits.

---

## Choosing a chart

### Shewhart charts for variables

Use these charts for quantitative measurements such as temperature, pressure, concentration, weight, or dimension.

| Chart | Data structure | What it monitors | Typical use |
|---|---|---|---|
| **Individuals** | One ordered measurement per point | Process location | Only one observation is available at each time |
| **Moving Range** | One ordered measurement per point | Short-term variation between consecutive observations | Companion dispersion chart for individual data |
| **Individuals–Moving Range** | One ordered measurement per point | Location and short-term variation in two aligned panels | Standard choice for individual observations |
| **X-bar** | Rational subgroups | Subgroup means | Monitor process location when repeated measurements are collected under similar conditions |
| **Range** | Rational subgroups | Within-subgroup range | Simple dispersion monitoring, especially for small subgroups |
| **Standard Deviation** | Rational subgroups | Within-subgroup standard deviation | Dispersion monitoring when the subgroup standard deviation is preferred |
| **X-bar–R** | Rational subgroups | Subgroup mean and range in two aligned panels | Common location-and-dispersion chart for smaller subgroups |
| **X-bar–S** | Rational subgroups | Subgroup mean and standard deviation in two aligned panels | Common location-and-dispersion chart for moderate or larger subgroups |

The observations inside a rational subgroup should be produced close together under comparable conditions. The subgroup should represent short-term common-cause variation, not an arbitrary collection assembled only to obtain a desired sample size.

### Shewhart charts for attributes

Use these charts for counts of nonconforming items or defects.

| Chart | Plotted statistic | Required columns | Sample size or opportunity |
|---|---|---|---|
| **p** | Proportion nonconforming, \(d_i/n_i\) | Nonconforming count and sample size | May vary between samples |
| **np** | Number nonconforming, \(d_i\) | Nonconforming count and sample size | Must be constant |
| **c** | Number of defects, \(c_i\) | Defect count | Inspection area/opportunity is assumed constant |
| **u** | Defects per unit, \(c_i/e_i\) | Defect count and exposure/opportunities | May vary between samples |

An item is **nonconforming** when it fails as a unit; an item may contain more than one **defect**. Choose p/np for nonconforming items and c/u for defect counts.

### Time-weighted charts

Use these charts with one ordered numeric sequence when smaller sustained shifts are more important than isolated large shifts.

| Chart | What it accumulates | Main design settings |
|---|---|---|
| **CUSUM** | Standardized positive and negative cumulative sums | Reference value \(k\), decision interval \(h\), and optional head start |
| **EWMA** | Exponentially weighted mean of current and previous observations | Smoothing constant \(\lambda\) and optional steady-state limits |
| **Moving Average** | Arithmetic mean of the latest observations | Window span |

Time-weighted charts report their own intrinsic decision-limit signals. The Shewhart rule presets are therefore disabled for these charts.

---

## Example dataset

Download the data used in the dialog screenshots and worked examples:

- [115controlcharts.csv](../assets/data/115controlcharts/115controlcharts.csv)

The file contains **60 ordered samples**:

- points 1–30 form a stable **Baseline** stage in Phase I;
- points 31–60 form a shifted **Monitoring** stage in Phase II;
- point 18 is marked as a known temporary setup adjustment;
- alternative columns include a missing individual value at point 24 and a missing fifth subgroup measurement at point 25, so the missing-value options can be tested safely without changing the main examples.

Important columns are:

| Column(s) | Contents | Example use |
|---|---|---|
| `Point`, `Sample_Label`, `Sequence` | Point number, display label, and order | Optional chart metadata |
| `Stage`, `Phase` | Baseline/Monitoring and Phase I/II assignments | Build stages from worksheet columns |
| `Exclude`, `Exclusion_Reason` | Exclusion indicator and explanation | Exclude point 18 from estimation and rules |
| `Individual_Value` | One measurement per sample | EWMA and other individual charts |
| `Individual_Value_Missing` | Individual series with one blank | Test missing-value handling |
| `Subgroup_ID`, `Stacked_Value` | Long-format subgroup data | Stacked subgroup layout |
| `Measure_1` to `Measure_5` | Five measurements per sample | Wide subgroup layout |
| `Measure_5_With_Missing` | Alternative fifth measurement with one blank | Test subgroup missing-value handling |
| `Nonconforming_Count` | Number of nonconforming items | p or np chart count |
| `Sample_Size` | Varying sample size | p chart denominator |
| `Sample_Size_Constant` | Constant sample size | np chart denominator |
| `Exposure` | Varying inspection exposure/opportunities | u chart denominator |

The three supplied result workbooks can be downloaded here:

- [115controlcharts_output1.xlsx](../assets/data/115controlcharts/115controlcharts_output1.xlsx) — X-bar–R example
- [115controlcharts_output2.xlsx](../assets/data/115controlcharts/115controlcharts_output2.xlsx) — EWMA example
- [115controlcharts_output3.xlsx](../assets/data/115controlcharts/115controlcharts_output3.xlsx) — p-chart example

---

## Worked example 1: X-bar–R chart

This example monitors the location and dispersion of five measurements collected within every sample.

### Chart and Data

![Control Charts – X-bar–R data assignments](../assets/images/115controlcharts/115controlcharts_chartdata1.png)

Use:

| Setting | Value |
|---|---|
| Chart family | **Shewhart — Variables** |
| Chart type | **X-bar–R** |
| Data layout | **Subgroups across rows** |
| Measurements/values | `Measure_1` through `Measure_5` |
| Sample label | `Sample_Label` |
| Sequence/date/time | `Sequence` |

Each worksheet row becomes one chart point with subgroup size \(n=5\).

### Parameters and Limits

![Control Charts – X-bar–R parameter and limit settings](../assets/images/115controlcharts/115controlcharts_parameterslimits1.png)

Use the settings shown in the screenshot:

| Setting | Value |
|---|---|
| Missing value policy | **Reject** |
| Parameter source | **Estimate from Phase I** |
| Sigma multiplier | `3.00` |
| Within-process sigma estimator | **Automatic** |
| Moving-range length | `2` |
| Use bias correction | Selected |
| Natural-limit handling | **Clip to feasible range** |

For X-bar–R, **Automatic** selects the average-range estimator with the appropriate \(d_2\) bias correction.

### Phases and Exclusions

![Control Charts – X-bar–R stages and exclusion](../assets/images/115controlcharts/115controlcharts_phasesexclusions1.png)

Select `Stage`, `Phase`, `Exclude`, and `Exclusion_Reason` as the optional source columns, then click **Build stages from columns** and **Build exclusions from columns**. The resulting definitions are:

| Stage | Points | Phase | Limits |
|---|---:|---|---|
| Baseline | 1–30 | Phase I | Estimate from stage data |
| Monitoring | 31–60 | Phase II | Use reference stage: Baseline |

Point 18 is excluded from **parameter estimation and rules** because it represents a known temporary setup adjustment. It remains in the chart and audit output.

### Signal Rules

![Control Charts – Nelson rules for the X-bar–R chart](../assets/images/115controlcharts/115controlcharts_signalrules1.png)

Use:

| Setting | Value |
|---|---|
| Rule preset | **Nelson rules 1–8** |
| Evaluate in phases | **All** |
| Missing/excluded point behavior | **Break sequence** |
| Points to mark | **Terminal point only** |

The Nelson location rules apply to the X-bar panel. Rule 1 also applies to the range panel, but the location-oriented run and zone rules do not automatically apply to dispersion panels.

### Output and Appearance

![Control Charts – X-bar–R output and chart appearance](../assets/images/115controlcharts/115controlcharts_outputappearance1.png)

Keep all five outputs selected and enter the chart title **X-bar–R Chart – Process Monitoring**. The example uses zone lines, signal labels, limit labels, excluded points, and stage boundaries.

### Expected results

The output workbook should report:

| Result | Expected value |
|---|---:|
| Phase I subgroups used to estimate the X-bar model | 29 |
| Estimated process mean | 50.01124 |
| Estimated within-process sigma | 0.22830 |
| X-bar signalled points | 30 |
| Range signalled points | 0 |
| Total Nelson-rule occurrences | 106 |
| Warnings | 0 |

All 30 Phase II subgroup means are above the frozen baseline limits. Point 42 is the largest shift. The range panel remains stable, indicating that this example was constructed mainly as a location shift rather than an increase in within-subgroup dispersion.

The **106 occurrences** are not 106 distinct bad samples. Several Nelson rules can signal at the same terminal point, and overlapping windows generate separate occurrences. The summary therefore also reports **30 signalled panel points**.

---

## Worked example 2: EWMA chart

This example uses the individual measurement series to demonstrate detection of a sustained upward shift.

### Chart and Data

![Control Charts – EWMA data assignments](../assets/images/115controlcharts/115controlcharts_chartdata2.png)

| Setting | Value |
|---|---|
| Chart family | **Time-weighted** |
| Chart type | **EWMA** |
| Data layout | **Individual sequence** |
| Measurements/values | `Individual_Value` |
| Sample label | `Sample_Label` |
| Sequence/date/time | `Sequence` |

### Parameters and Limits

![Control Charts – EWMA parameter settings](../assets/images/115controlcharts/115controlcharts_parameterslimits2.png)

Use the general settings from example 1, change **EWMA lambda** to `0.15`, and leave **Use steady-state limits** cleared. The limits therefore widen during startup and approach their steady-state values gradually.

With \(\lambda=0.15\), each new observation receives 15% of the current EWMA weight. Smaller values of \(\lambda\) provide more smoothing and usually improve sensitivity to smaller persistent shifts, but react more slowly to isolated changes.

### Phases and Exclusions

![Control Charts – EWMA stages and exclusion](../assets/images/115controlcharts/115controlcharts_phasesexclusions2.png)

Use the same Baseline and Monitoring stages and the same point-18 exclusion as in example 1.

### Signal Rules

![Control Charts – intrinsic EWMA signal settings](../assets/images/115controlcharts/115controlcharts_signalrules2.png)

The rule preset is automatically set to **None** because EWMA uses its own control-limit signal. Keep **Break sequence** as the missing/excluded point behaviour. At a rule-excluded point, this setting resets the recursion before the next eligible point; **Skip point and continue** would retain the pre-exclusion EWMA state.

### Output and Appearance

![Control Charts – EWMA output and chart appearance](../assets/images/115controlcharts/115controlcharts_outputappearance2.png)

Enter the title **EWMA Chart – Detection of a Sustained Mean Shift** and keep all outputs selected.

### Expected results

| Result | Expected value |
|---|---:|
| Phase I observations used to estimate the mean | 29 |
| Estimated process mean | 50.01276 |
| Estimated within-process sigma | 0.18650 |
| EWMA lambda | 0.15 |
| First Phase II signal | Point 34 (`S34`) |
| Signalled points | 27 |
| Warnings | 0 |

The first three Phase II EWMAs remain inside their startup limits. The accumulated evidence becomes sufficient at point 34, after which points 34–60 remain above the upper limit. This illustrates why EWMA can detect a sustained shift without applying supplementary Shewhart run rules.

Point 18 has the largest isolated Phase I measurement, but it is explicitly excluded from estimation and signal evaluation. It remains visible as an excluded point and is recorded in **Settings and Audit**.

---

## Worked example 3: p chart with varying sample size

This example monitors the proportion of nonconforming items when the number inspected changes between samples.

### Chart and Data

![Control Charts – p-chart count and sample-size assignments](../assets/images/115controlcharts/115controlcharts_chartdata3.png)

| Setting | Value |
|---|---|
| Chart family | **Shewhart — Attributes** |
| Chart type | **p** |
| Data layout | **Aggregated counts** |
| Count | `Nonconforming_Count` |
| Sample size | `Sample_Size` |
| Sample label | `Sample_Label` |
| Sequence/date/time | `Sequence` |

### Parameters and Limits

![Control Charts – exact probability limits for the p chart](../assets/images/115controlcharts/115controlcharts_parameterslimits3.png)

Use:

| Setting | Value |
|---|---|
| Missing value policy | **Reject** |
| Parameter source | **Estimate from Phase I** |
| Control-limit method | **Exact probability limits** |
| Sigma multiplier | `3.00` |
| Natural-limit handling | **Clip to feasible range** |

The sigma multiplier determines the two-tailed probability coverage, but the displayed limits are binomial quantiles. They therefore change in discrete steps and need not equal \(\bar p\pm3\sqrt{\bar p(1-\bar p)/n_i}\). One- and two-sigma zone lines are omitted for exact discrete limits.

### Phases and Exclusions

![Control Charts – p-chart stages with no exclusions](../assets/images/115controlcharts/115controlcharts_phasesexclusions3.png)

Build the two stages from `Stage` and `Phase`. Do not select an exclusion indicator or reason column for this example. The Phase II Monitoring stage uses the Baseline stage as its reference.

### Signal Rules

![Control Charts – Rule 1 for the p chart](../assets/images/115controlcharts/115controlcharts_signalrules3.png)

Select **Rule 1 only**, evaluate it in **All** phases, use **Break sequence**, and mark the **Terminal point only**.

### Expected results

| Result | Expected value |
|---|---:|
| Phase I samples used | 30 |
| Pooled baseline proportion, \(\bar p\) | 0.0213618 |
| Signalled points | 2 |
| Signal points | 42 (`S42`) and 57 (`S57`) |
| Warnings | 0 |

At point 42, 12 of 96 items are nonconforming, giving \(p_{42}=0.125\). At point 57, 12 of 112 are nonconforming, giving \(p_{57}=0.10714\). Both exceed their sample-specific exact upper limits.

The upper limit varies because the sample sizes vary. For example, smaller samples generally have wider proportion limits. This is expected and should not be mistaken for a changing process target.

---

## Small examples for checking the chart data

Set up the following data in `A1:D5`. For X-bar–R use the three measurement columns, `Group` as the label, and the worksheet row order. Use traditional three-sigma limits, the average-range estimator with bias correction, and Rule 1. Fit Phase I with the first three groups and monitor group D in Phase II using the Phase I limits.

| Group | M1 | M2 | M3 |
|---|---:|---:|---:|
| A | 1 | 2 | 3 |
| B | 2 | 3 | 4 |
| C | 3 | 4 | 5 |
| D | 9 | 10 | 11 |

The ordered subgroup means are 2, 3, 4 and 10. The ranges are all 2. Phase I has a grand mean of 3 and an average range of 2. At subgroup size three, the conventional range constants give X-bar limits of 0.953868 and 5.046132, and range limits of 0 and 5.147076. Group D signals in the X-bar panel alone. Replacing the D measurements with 19, 20 and 21 leaves the fitted limits unchanged. To check stacked input, put one reading per row in a `Measurement` column, repeating its `Group` ID on all three source rows. Both layouts give the same chart statistics. The audit identifies each contributing worksheet row for the layout used.

For a p chart use two rows with `Defective` and `Inspected` counts of (1, 10) and (3, 30). Select traditional three-sigma limits with natural clipping. The pooled center is 4/40 = 0.10. The lower limits clip to zero. The upper limits are 0.384605 and 0.264317 because the two sample sizes differ. With exact probability limits at the same three-sigma coverage, the binomial upper quantile is 5 counts for 10 units and 9 counts for 30 units, giving displayed upper limits of 0.50 and 0.30. Then change the defective counts to 2 and 2. The pooled center remains 0.10, while the simple mean of the two proportions becomes 0.133333. Each row counts defective units. For counts of multiple defects per unit, use the appropriate c or u chart with the applicable exposure.

For a check of the time-weighted states, enter individual readings 2, 4 and 0 in `A2:A4` with a header in `A1`. Use historical center 0 and sigma 1. With EWMA smoothing 0.5, the states are 1, 2.5 and 1.25. For the two-sided tabular CUSUM, use the reference value 0.5, decision interval 5 and head start 0. The upper states are 1.5, 5 and 4.5. The lower states are all zero. Equality at 5 does not signal. For moving average, use span 2 and startup limits. The states are 2, 3 and 2. Full-window mode leaves the first position without a statistic.

!!! note "Slovensky · kontrola výsledku"
    Pre spojený graf X̄–R použite prvé tri podskupiny na odhad vo fáze I a štvrtú na monitorovanie vo fáze II. Kontrolné medze pre priemer sú približne 0,953868 a 5,046132, pre rozpätie 0 a 5,147076. Vo fáze II signalizuje iba priemer. V p-grafe s rôznymi veľkosťami vzoriek skontrolujte spoločný stred 0,10 a meniace sa horné medze. Pri EWMA s váhou 0,5 a historickým stredom 0 sú postupné hodnoty 1, 2,5 a 1,25.

## Capability and specification limits

Process capability compares eligible measurements with engineering specification limits. Report the population included in the calculation and assess its stability using the control chart. The control limits describe process variation. The specification limits and target are supplied engineering requirements.

For a normal two-sided capability check with lower and upper specifications 4 and 16, mean 11, within-process sigma 2 and overall sigma 2.5, the expected `Cp` is 1 and `Cpk` is 0.833333. `Pp` is 0.8 and `Ppk` is 0.666667. The upper specification is nearer the mean. `Cp` and `Cpk` use within-process sigma, while `Pp` and `Ppk` use overall sigma. With a single specification, `Cpk` and `Ppk` take their applicable side. `Cp` and `Pp` require both limits, and `Cpm` also requires a target. Too few eligible readings and zero variation can make indices unavailable. Displaying specification lines in the Windows Control Charts dialog leaves the fitted chart and its signal evaluation unchanged.

For a small worksheet capability example, place three Phase I subgroups of `(9, 11, 13)` in `A2:C4` with measurement headers in `A1:C1`. Use pooled within-subgroup standard deviation, turn bias correction off, and use the normal capability method with lower specification 4, upper specification 16 and target 10. The mean is 11, within sigma is 2 and overall sample sigma is √3. Expect `Cp = 1`, `Cpk = 0.833333`, `Pp = 1.154701`, `Ppk = 0.962250` and `Cpm = 1`. The repeated subgroups are for checking arithmetic. Use representative data for a process decision.

!!! note "Slovensky · spôsobilosť procesu"
    Tolerančné medze a cieľ určujú technické požiadavky. Kontrolné medze opisujú variabilitu procesu. Pri hodnotách z príkladu vychádza `Cp` 1, `Cpk` 0,833333, `Pp` 0,8 a `Ppk` 0,666667. Pred interpretáciou skontrolujte vyhodnotený súbor údajov a použitý odhad variability.

## Required data layouts

### Individual sequence

Use one numeric measurement column, with one ordered observation per worksheet row. This layout is required for Individuals, Moving Range, I–MR, CUSUM, EWMA, and Moving Average charts.

Optional sample-label and numeric sequence/date/time columns must be aligned row by row. Excel dates are accepted through their numeric date serials.

### Subgroups across rows

Use one worksheet row per rational subgroup and two or more measurement columns:

| Sample | Measure 1 | Measure 2 | Measure 3 |
|---|---:|---:|---:|
| S01 | 10.1 | 10.3 | 10.2 |
| S02 | 9.9 | 10.0 | 10.1 |

The selected measurement columns form the subgroup. The sample label and sequence value, when supplied, are taken from the same row.

### Stacked observations

Use one numeric value column and one subgroup-ID column:

| Subgroup ID | Value |
|---|---:|
| G01 | 10.1 |
| G01 | 10.3 |
| G01 | 10.2 |
| G02 | 9.9 |
| G02 | 10.0 |

Rows with the same subgroup ID are combined into one chart point. Subgroup IDs are kept in first-appearance order. Stage, phase, label, and sequence metadata must be consistent within a subgroup when they are imported from columns.

### Aggregated counts

Use one row per chart point:

| Chart | Required values |
|---|---|
| p | Integer nonconforming count and positive integer sample size; count must not exceed sample size |
| np | Same as p, but sample size must be constant |
| c | Nonnegative integer defect count |
| u | Nonnegative integer defect count and positive exposure/opportunities |

Missing required attribute values can be rejected or the complete chart point can be omitted. **Use available measurements** has the same practical effect as omitting a point for aggregated counts because a count and its required denominator cannot be partially reconstructed.

---

## Dialog reference

### Chart and Data tab

Choose the chart family, chart type, and compatible data layout first. The available assignment roles change automatically.

- **Measurements/values:** one column for individual/time-weighted charts; two or more columns for wide subgroups; one value column for stacked subgroups.
- **Subgroup ID:** required only for stacked subgroup data.
- **Count:** required for p, np, c, and u charts.
- **Sample size:** required for p and np charts.
- **Exposure/opportunities:** required for u charts.
- **Sample label:** optional display label for each chart point.
- **Sequence/date/time:** optional numeric order value and optional horizontal-axis value.

The first used row is treated as a heading when the selected worksheet column has a header. Required role columns determine the last imported row; keep all optional columns aligned with those rows.

### Parameters and Limits tab

#### Missing value policy

| Option | Behaviour |
|---|---|
| **Reject** | Stop when a required value is missing |
| **Omit complete point/subgroup** | Retain an audit warning but do not construct that chart point |
| **Use available measurements** | For a subgroup, calculate from the nonmissing measurements and retain the effective subgroup size; chart-specific minimum sizes still apply |

For an individual series, a missing observation cannot be partially used and is omitted under either non-reject option. Missing or omitted points can also break signal-rule and time-weighted sequences, depending on the selected gap behaviour.

#### Parameter source

| Source | Use |
|---|---|
| **Estimate from Phase I** | Estimate parameters from eligible Phase I observations or subgroups |
| **Use historical parameters** | Supply previously established process parameters in the historical-parameter grid |
| **Defined by stage** | Use each stage's selected limit mode: estimate, reference another stage, or use historical parameters |

Historical rows can apply to all stages or to a named stage. Supply the fields relevant to the selected chart:

- process mean and process sigma for variables and time-weighted charts;
- nonconforming proportion for p and np charts;
- mean defect count for a c chart;
- mean defect rate for a u chart.

#### Control-limit method

- **Traditional sigma limits** are available for all charts in this dialog.
- **Exact probability limits** are available only for p, np, c, and u charts and use binomial or Poisson quantiles with probability coverage implied by the sigma multiplier.

#### Within-process sigma estimator

| Data type | Compatible estimators | Automatic choice |
|---|---|---|
| Individual and time-weighted | Moving range, median moving range, sample standard deviation, median absolute deviation | Moving range |
| Rational subgroups | Average range, average standard deviation, pooled standard deviation | Average range, except S and X-bar–S use average standard deviation |

**Moving-range length** applies to moving-range-based estimation and the displayed Moving Range panel. Supported lengths are 2–25. **Use bias correction** applies the appropriate normal-theory correction, such as \(d_2\), \(c_4\), or the normal MAD constant.

#### Natural-limit handling

**Clip to feasible range** prevents impossible lower limits below zero for counts, rates, ranges, and standard deviations, and constrains p-chart limits to 0–1 and np limits to 0–\(n\). **Retain calculated limits** leaves the unmodified sigma limits visible for diagnostic or methodological reasons. Exact probability limits are naturally discrete and feasible.

#### Time-weighted parameters

- **EWMA lambda:** \(0<\lambda\le1\); smaller values smooth more strongly.
- **CUSUM reference value k:** slack or allowance in process-sigma units.
- **CUSUM decision interval h:** signal threshold in process-sigma units.
- **Head start:** initial CUSUM state; it must be smaller than \(h\).
- **Moving-average span:** number of consecutive observations in the rolling window.
- **Use steady-state limits:** available for EWMA; otherwise startup limits are time-varying.

### Phases and Exclusions tab

#### Optional source columns

Select stage, phase, exclusion indicator, and exclusion-reason columns and use the build buttons to populate the editable grids. Accepted exclusion indicators include nonzero numbers, `Yes`, `True`, `Y`, `X`, `Exclude`, and `Excluded`; blank, zero, `No`, `False`, `N`, `Include`, and `Included` are treated as not excluded.

#### Quick phase setup

- **All observations are Phase I:** fit limits from the complete eligible sequence.
- **Phase I followed by Phase II:** specify the final Phase I point; Phase II automatically references the Phase I stage unless historical parameters are selected.

#### Stage limit modes

| Limit mode | Meaning |
|---|---|
| **Estimate from stage data** | Estimate the centre and variation from eligible points in that stage |
| **Use reference stage** | Reuse the frozen model from the named stage |
| **Use historical parameters** | Use the historical values supplied for that stage or the default historical row |

Stage ranges use one-based chart-point numbers in the dialog. They must not overlap, and a reference stage cannot refer to itself or form a cycle.

#### Exclusions

An exclusion can affect:

- **Parameter estimation** only;
- **Rule evaluation** only;
- **Parameter estimation and rules**.

Exclusions do not delete observations from the result. The point remains available for plotting, source-row tracing, and audit reporting. Exclude a point only when there is a documented process reason; do not remove a point merely because it crossed a control limit.

### Signal Rules tab

Available presets are:

- **None**;
- **Rule 1 only** — one point beyond three standard errors;
- **Western Electric rules 1–4**;
- **Nelson rules 1–8**;
- **Paper/Montgomery eight rules**;
- **Custom**.

Use **Copy to custom** to start from a preset and then edit rule pattern, window, required points, sigma threshold, side, and applicable panel scope.

Rules are evaluated only on compatible panels. The standard location and attribute sequence rules do not automatically apply to R or S dispersion panels. Rule 1 applies to all Shewhart panels. CUSUM, EWMA, and Moving Average use intrinsic decision-limit signals instead of a preset.

Sequence options control:

- whether rules are evaluated in Phase I, Phase II, both, or neither;
- whether a missing or rule-excluded point **breaks the sequence** or is **skipped while continuing**;
- whether only the terminal point or the entire contributing pattern is marked.

!!! caution "Multiple rules increase signal frequency"
    Applying several overlapping rules increases the chance of at least one signal even when the process is stable. Select rules deliberately, document the preset, and interpret the number of distinct signalled points separately from the number of rule occurrences.

### Output and Appearance tab

#### Output sheets

Select one or more of:

- **SPC Summary**;
- **Control Charts**;
- **Chart Data**;
- **Signals**;
- **Settings and Audit**.

All five are selected in the worked examples. Clicking **Compute** creates a new Excel workbook containing only the selected outputs.

#### Titles and axes

You can supply a chart title, a value-axis title, and a horizontal-axis title. If **Use sequence/date values on horizontal axis** is cleared, sample labels are used when available and point numbers otherwise. Tick-label orientation can be 0°, 45°, or 90°.

For a multi-panel chart, **Show horizontal axis on every panel** repeats the category labels and title; otherwise they appear on the final panel only. The number-format box accepts an Excel number-format code such as `0.####`.

#### Chart display

The dialog can show or hide the legend, major gridlines, point labels, signal labels, exclusion labels, control-limit labels, excluded points, and stage boundaries. One- and two-sigma zones can be shown as lines or shaded bands and can optionally appear in the legend.

#### Specifications

Specification and target lines are available on location-scale charts where the plotted value has the same units as the specification: Individuals, I–MR Individuals panel, X-bar, X-bar–R, X-bar–S, EWMA, and Moving Average. They are display/reference values only and do not change estimation, control limits, or signal evaluation.

#### Dimensions

The defaults are chart width `760`, panel height `300`, and panel spacing `18`. Composite charts create one aligned Excel chart per panel.

---

## Calculations

### General sigma limits

For a plotted statistic with centre \(\theta\), point-specific standard error \(SE_i\), and sigma multiplier \(K\), BESHStatNG calculates

$$
LCL_i=\theta-KSE_i,
\qquad
UCL_i=\theta+KSE_i.
$$

When \(K\ge1\) or \(K\ge2\), the corresponding one- and two-sigma zone boundaries are also retained for plotting and rules.

#### Variables charts

Let \(\mu\) and \(\sigma\) denote the fitted process mean and within-process standard deviation.

| Panel | Statistic | Centre | Standard error used for limits |
|---|---|---|---|
| Individuals | \(X_i\) | \(\mu\) | \(\sigma\) |
| X-bar | \(\bar X_i\) | \(\mu\) | \(\sigma/\sqrt{n_i}\) |
| Moving Range or R | \(R_i\) | \(d_2(n_i)\sigma\) | \(d_3(n_i)\sigma\) |
| S | \(S_i\) | \(c_4(n_i)\sigma\) | \(\sigma\sqrt{1-c_4(n_i)^2}\) |

For subgroup charts, the fitted process mean is weighted by the number of measurements in each eligible subgroup. This matters when subgroup sizes differ because of the original design or **Use available measurements**.

#### Attribute charts

The baseline centres are estimated by pooling eligible Phase I data:

$$
\bar p=\frac{\sum_i d_i}{\sum_i n_i},
\qquad
\bar c=\frac{\sum_i c_i}{m},
\qquad
\bar u=\frac{\sum_i c_i}{\sum_i e_i}.
$$

Traditional sigma-limit standard errors are:

$$
SE(p_i)=\sqrt{\frac{\bar p(1-\bar p)}{n_i}},
$$

$$
SE(np_i)=\sqrt{n\bar p(1-\bar p)},
\qquad
SE(c_i)=\sqrt{\bar c},
\qquad
SE(u_i)=\sqrt{\frac{\bar u}{e_i}}.
$$

For exact probability limits, the one-tail probability is

$$
\alpha_{tail}=1-\Phi(K).
$$

BESHStatNG uses binomial quantiles for p and np charts and Poisson quantiles for c and u charts. For a u chart, the Poisson mean at point \(i\) is \(\bar u e_i\), and the count quantiles are divided by \(e_i\).

#### EWMA

With \(Z_0=\mu\),

$$
Z_t=\lambda X_t+(1-\lambda)Z_{t-1}.
$$

For dynamic startup limits,

$$
SE(Z_t)=\sigma\sqrt{\frac{\lambda}{2-\lambda}
\left[1-(1-\lambda)^{2t}\right]}.
$$

Steady-state limits omit the term in square brackets.

#### CUSUM

For standardized observation \(z_t=(X_t-\mu)/\sigma\), reference value \(k\), and starting values equal to the head start:

$$
C_t^+=\max(0,C_{t-1}^+ + z_t-k),
$$

$$
C_t^-=\max(0,C_{t-1}^- - z_t-k).
$$

BESHStatNG plots the upper value above zero and the lower value as \(-C_t^-\). A signal occurs when \(C_t^+>h\) or \(-C_t^-<-h\).

#### Moving Average

For span \(w\), the statistic is the mean of the latest available observations in the current stage:

$$
MA_t=\frac{1}{m_t}\sum_{j=t-m_t+1}^{t}X_j,
\qquad
SE(MA_t)=\frac{\sigma}{\sqrt{m_t}},
$$

where \(m_t=\min(t,w)\) after a stage or sequence reset. The ribbon workflow therefore uses dynamic startup windows.

---

## Understanding the output workbook

### SPC Summary

Reports the chart type, family, layout, input and panel counts, selected rule preset, process status, execution audit, panel summaries, fitted parameter estimates, and warnings. **Signal occurrences** can exceed **signalled points** because several rules and overlapping windows can involve the same point.

### Control Charts

Contains standard embedded Excel charts. Composite analyses such as I–MR, X-bar–R, X-bar–S, and CUSUM produce aligned panels. The charts can be moved, resized, formatted, copied, or exported. See [Export Chart](../export-chart.md).

### Chart Data

Provides one row per panel and chart point, including source worksheet rows, labels, stage and phase, plotted value, centre line, standard error, standardized value, control and zone limits, effective sample size, estimation/rule eligibility, exclusion details, rule numbers, and signal status.

### Signals

Provides one row per rule occurrence, including the terminal point, contributing and marked points, rule code, side, window, value, standardized value, and an explanatory message. It also reproduces the selected rule definitions.

### Settings and Audit

Records the complete request, stage definitions, reference limits, exclusions and reasons, historical parameters, specification values, input counts, timestamps, execution time, and warnings. Use this sheet when reproducing or reviewing an analysis.

---

## Interpretation workflow

1. **Confirm the chart and data structure.** Check whether the observations are individuals, rational subgroups, nonconforming items, defects, or an ordered series intended for time weighting.
2. **Review the Phase I baseline.** Confirm that it represents a process state appropriate for estimating future monitoring limits.
3. **Review dispersion before location.** For I–MR, X-bar–R, and X-bar–S charts, an unstable dispersion panel can undermine the interpretation of the location limits.
4. **Investigate signals in process context.** Use labels, source rows, stage boundaries, and the Signals sheet to connect a statistical pattern to changes in material, equipment, method, environment, measurement, or personnel.
5. **Document justified exclusions.** If a known assignable cause should not define the common-cause model, record the reason and rerun the analysis. Do not exclude unexplained signals simply to obtain narrower or quieter limits.
6. **Freeze the monitoring model.** Phase II limits should come from an accepted Phase I reference stage or established historical parameters, not be continuously re-estimated from the monitoring data.
7. **Use specifications separately.** Assess process capability only after statistical stability has been considered; specification lines alone do not diagnose stability.

!!! note
    A signal indicates evidence against the fitted in-control model under the selected rule set. It does not identify the physical cause, prove that a product is defective, or quantify the practical importance of the change.

---

## Assumptions and practical considerations

- Chart points must be in meaningful process order.
- Measurements should be obtained with a stable measurement system.
- Rational subgroups should capture short-term variation and remain comparable over time.
- Classical variable-chart constants and bias corrections are based on an approximately normal within-process model; strong skewness or heavy tails can change false-signal behaviour.
- Attribute-chart binomial assumptions require meaningful inspected-item counts; Poisson defect charts assume the opportunity definition is comparable and the fitted rate is appropriate.
- Serial correlation, seasonality, drift, or autocorrelated sampling can produce signals even without a discrete assignable cause.
- Exact discrete limits generally do not have exactly the nominal continuous-normal tail probability because counts are discrete.
- Selecting several supplementary rules raises the overall false-signal probability.
- Missing-value omissions and exclusions can change both parameter estimates and the continuity of rule or time-weighted sequences.
- A process can change within a stage. Stage definitions should reflect known operational periods, not be chosen after inspecting the chart solely to improve its appearance.

---

## Steps in the add-in

1. In Excel, select **BESH Stat NG → Analyse → Statistical Process Control → Control Charts**.
2. On **Chart and Data**, choose the chart family, chart type, and data layout.
3. Assign the required worksheet columns and optional label/sequence columns.
4. On **Parameters and Limits**, choose the missing-value policy, parameter source, limit method, sigma estimator, and any time-weighted settings.
5. On **Phases and Exclusions**, apply a quick Phase I/II setup or build stages and exclusions from worksheet columns; review the generated grids.
6. On **Signal Rules**, choose a preset or define custom rules and sequence behaviour.
7. On **Output and Appearance**, choose output sheets and chart display settings.
8. Click **Compute**. BESHStatNG creates a new workbook containing the selected outputs.

---

## References

- Montgomery, D. C. (2019). Introduction to Statistical Quality Control (8th ed.). Wiley.
- Wheeler, D. J., & Chambers, D. S. (2010). Understanding Statistical Process Control (3rd ed.). SPC Press.
- Nelson, L. S. (1984). The Shewhart control chart—Tests for special causes. Journal of Quality Technology, 16(4), 237–239. <https://doi.org/10.1080/00224065.1984.11978921>
- Lucas, J. M., & Saccucci, M. S. (1990). Exponentially weighted moving average control schemes: Properties and enhancements. Technometrics, 32(1), 1–12. <https://doi.org/10.1080/00401706.1990.10484583>
- NIST/SEMATECH. e-Handbook of Statistical Methods, Section 6.3: Univariate and Multivariate Control Charts. Online handbook - <https://www.itl.nist.gov/div898/handbook/pmc/section3/pmc3.htm>

## Related methods

- [Multivariate Control Charts](multivariate-control-charts.md) — monitor several correlated measurements jointly.
- [Descriptive Statistics](descriptive-statistics.md) — summarize a variable before defining a monitoring strategy.
- [Normal Plot](normal-plot.md) — examine distributional form for variable-chart planning.
- [Export Chart](../export-chart.md) — export the generated Excel charts as high-resolution images.

## Windows column selection — Measurements and optional labels/sequence

Required selected measurement/count/sample-size/exposure/subgroup columns determine the data extent. Labels and sequence columns are read only for that interval and do not create extra observations. For row-1 headers and required data through row 7, input uses rows 2–7 under the selected header convention. Preview operations and Compute have separate local acquisition budgets.

See [whole-column selection, headers, size limits and output anchors](../data-selection.md#whole-columns-in-windows-dialogs).

## Chart meaning and access

Descriptions distinguish center/control limits, optional specification limits/target, stored rule signals and excluded points. R labels, when enabled, identify stored rule numbers. Control limits and specification limits are not ordinary confidence intervals. Requested semantic annotation failures propagate through the current run’s owned-chart rollback. See [chart descriptions and host limits](../implementation-notes.md#chart-descriptions-and-host-limits).
