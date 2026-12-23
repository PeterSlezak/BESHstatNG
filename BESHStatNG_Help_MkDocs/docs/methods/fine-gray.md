# Fine–Gray subdistribution-hazard regression

Review [Cell limits](../global-settings.md#cell-limits) before computing or writing worksheet results. Training truncation can change the fitted model and the observed cohort. Output clipping can interrupt a coefficient, covariance or prediction table. Use the complete report for interpreting such a table.

The corrected portable first-event point fit is accepted. The Windows and Office tabular extension remains under software-owner review in 07.10. Eligible fits include coefficient standard errors, Wald tests and confidence intervals using the estimated-censoring sandwich convention. Baseline and prediction uncertainty remain unavailable.

## Run the analysis

- In Windows, open **Survival Analysis → Fine–Gray Regression**. On **Select Variables**, choose the worksheet and assign time, **Event status**, and predictors. On **Build Model**, add the numeric and categorical main effects. On **Fine–Gray**, confirm one censor and one target cause, and set headers, missing-row policy and time units. Optionally select an ID column, a censoring group and explicit factor references. Use **Fit** to write the completed tables to a new worksheet. The shared **Interrupt** button cancels pending computation.
- In Office, select **Analyse → Survival Analysis → Fine–Gray regression**, choose one rectangular training range and validate it to load its columns. Assign time, event status, predictors and any subject or censoring group. Select categorical predictors and set any reference overrides. Discover or enter every event code, confirm the censor and choose one target cause. Run, then inspect and confirm the output destination.

For profile predictions, select a separate range whose first column contains unique nonblank text IDs. Include headers matching the original predictor names. Use space-separated finite nonnegative horizons, or leave horizons blank to use all target event times. Predictions stay blank past observed follow-up. Omit the range to request a fit without profiles. A censoring group estimates a separate censoring distribution while retaining a common baseline and coefficient vector.

Numeric Wald and Gray p-values follow the global display settings. Highlighting uses one minus the confidence level selected for the run. A cell limit can retain only part of the selected training data or leave the request without complete comparison data or profiles. Review the truncation warning before running the fit. An output limit extracts cells from the completed report. Expand it to recover the full coefficient covariance matrix, baseline, predictions or comparison tables. See [Global Settings](../global-settings.md#cell-limits).

In the Office pane, approve **Analyze retained data** if the Input limit cuts the selection. For a fitted model with 400 profiles at 100 horizons, the prediction table contains 200,005 value positions including its header. Output can cut the worksheet extract while the pane retains the full prediction table. Raise Output and choose **Write results** again to publish the complete report from the same fit.

Set **Headers** before choosing variables. Windows discovery includes text-only event codes, subject IDs, censoring groups and categorical predictors. Time and continuous predictors still require numeric cells. After **Reload** or a change of header mode, review the columns and select the roles again. Rediscover event status and confirm the censor and target when the source or code type changes. Review any previously selected subject or censoring group. For an explicit Windows factor reference, enter the predictor’s worksheet column letter and the reference value on **Fine–Gray**. Leave **Numeric** clear for text.

## What the model estimates

Choose one failure cause. The model describes how fixed baseline covariates relate to its subdistribution hazard. The subdistribution hazard ratio (sHR) is the exponential of a coefficient. It is measured per unit of a continuous predictor or relative to the selected factor reference. A subdistribution hazard ratio does not itself give the ratio of two risks, a cause-specific hazard ratio or a causal effect. Use predictions at a stated time to compare model-based cumulative incidence for specified profiles.

One row represents an independent subject and supplies a finite nonnegative follow-up time and a mutually exclusive first-event status. Right censoring is an explicitly mapped status. The complete censor and cause dictionary accepts either exact safe integer codes or nonblank typed text codes. Text identity is ordinal and case-sensitive. Numeric zero can identify an event when another code identifies censoring. Unknown codes, duplicate subject records and malformed selected values are rejected. Rows excluded by the missing-field policy are excluded jointly from covariate fitting and the censoring distributions.

The model supports additive fixed baseline predictors and treatment-coded factors. An explicit factor reference must be present in the fitted cohort. When omitted, the smallest retained numeric code is the reference. Text factor codes follow first retained appearance. Prediction profiles use the frozen design, including its factor reference and coefficient order. Continuous predictors and prediction profiles use finite numeric cells. Unsupported designs include delayed entry, interval observations, repeated events, case weights, time-dependent effects, clustered inference and stratified baseline hazards.

## Risk sets and interpretation

At each exact time with target failures, all subjects still observed at that time are included at unit weight. A prior competing failure remains with weight G(t−)/G(T−), where T is its observed event time and G is the censoring survival for its group. Earlier target failures and censors contribute zero. A tied target block uses one denominator. Censors and all failures at the same time share the pre-time risk set when calculating the censoring product. Genuine time zero and distinct adjacent times are retained.

The method assumes independent subjects, independent censoring within modeled censoring groups, adequate follow-up, proportional subdistribution hazards and appropriate covariates. Different censoring patterns may require explicitly separate censoring groups. These groups share coefficients and a baseline. A prior competitor requiring positive censor survival beyond its group's observed support prevents fitting. A documented zero censor survival gives zero weight.

The baseline table gives the denominator, target and ordinary at-risk counts, hazard jumps and cumulative subdistribution hazard at the zero covariate design. Profile predictions are right-continuous and use the updated baseline at each event time, including time zero. Predictions are zero before the first target failure. Horizons past the last observation are unavailable. The probability model is conditional on the specified covariates. Separate cause fits do not constrain their predictions to sum to one.

A [Cox cause-specific analysis](cox-regression.md) removes prior competing failures from its risk sets and estimates a different hazard. An [Aalen–Johansen curve](aalen-johansen.md) gives descriptive cumulative incidence for the admitted sample without modeling individual covariate profiles. Its curve uses the full observed event process.

## Coefficient inference and observed comparisons

**Pooled (default)** uses one censoring distribution. Selecting a censoring group column estimates censoring separately within its levels while retaining a common baseline and coefficient vector. This role is independent of the comparison group and the model predictors.

On Windows, set the **Coefficient confidence level (%)** on **CIF and inference**. Office accepts the corresponding coefficient interval alpha, so alpha 0.05 gives 95% confidence. The candidate uses the cmprsk 2.2-12 estimated-censoring sandwich convention in qualified scopes. It combines independent-subject estimating-equation residuals and a censoring hazard adjustment. This convention can differ from differentiating the complete product-limit estimator with respect to case mass. For separate censoring groups where the censoring adjustment can affect the fit, the candidate withholds inference and retains the point results. The output gives the covariance in original design units, the standard error of beta, the two-sided Wald probability, and limits on the beta and exponentiated sHR scales. Wald probabilities and intervals are asymptotic and can be unreliable with few subjects or target events.

Select **Gray’s test** and choose a **Comparison group for Gray’s test and observed CIF** to compare independent groups without regression adjustment or censoring-group stratification. The test uses the selected cause and the observed events in the retained regression cohort. Every retained row needs a valid comparison group. The comparison column may also be a predictor or the censoring group.

On Windows, **Observed CIF by group** uses empirical Aalen–Johansen curves and can run without the test. The pooled observed choice shows one curve for the retained cohort. **Fine–Gray predicted CIF by profile** uses the existing fit and the supplied profile rows. Both chart options produce editable step charts on the output worksheet. Charts use the full event grid and end at each curve’s observed support. Tables can use a sparser grid. Charts carry no uncertainty bands. Office provides the tables and the Gray comparison. Native Excel CIF charts require the Windows Excel-DNA add-in.

## Six-subject worked control

Paste this data as four columns. Status `0` is censoring, `1` is the target and `2` is the competing cause. Here the censoring distribution is pooled and the model has one fixed numeric covariate `x`.

```text
ID	Time	Status	x
A	1	2	1
B	2	0	0
C	3	1	0
D	3	1	1
E	4	1	0
F	4	1	1
```

For a text-coded version, enter `censored`, `target` and `other` in place of codes 0, 1 and 2. Replace `x = 0` with `Control` and `x = 1` with `Treated`. Select a categorical main effect and use `Control` as its reference. Give the profile columns the headings `Profile` and `x` and use the same factor values.

Subject A remains in both target blocks. The censor at time 2 is one of five ordinary subjects at risk, giving A weight 4/5 thereafter. If `r = exp(β)`, the denominators are `2 + (14/5)r` and `1 + (9/5)r`. The combined score equation gives `63r² = 25`.

| Result | Value |
| --- | ---: |
| β | −0.4621294507616660 |
| sHR | 0.6299407883487120 |
| Baseline jump at 3 | 0.5313730334031141 |
| Baseline jump at 4 | 0.9372539331937718 |
| Cumulative baseline at 4 | 1.4686269665968859 |
| CIF at 4, x = 0 | 0.7697586026125159 |
| CIF at 4, x = 1 | 0.6035272747809773 |

Paste the training data at FineGray_Data!A1. Select **Headers**, enter **days**, choose **Pooled (default)** and assign column A to Subject ID, B to follow-up time, and C to Event status. In **Build Model**, select column D as the numeric main effect and click **Add**. Use the physical column letter to distinguish D from the other x headings at H and O.

Paste the two profile rows at G1 and select G1:H3. Leave horizons blank to report days 3 and 4. Repeat with 2 3 4 5. Day 2 is zero, and day 5 is blank because it is beyond follow-up. Paste the expected results at L1 to reproduce the unrelated worksheet block through row 30. Select column D as the Gray comparison group while keeping pooled censoring and the same model. Gray’s test gives χ² = 0.477469412115786, 1 df, and p = 0.489570810389151. That p-value pertains to observed group CIFs. The Wald p-value for the numeric predictor is 0.433755740249734.

- [Training CSV](../assets/data/fine-gray-extension-hand-data.csv), [profile CSV](../assets/data/fine-gray-extension-hand-profiles.csv) and [expected results CSV](../assets/data/fine-gray-extension-hand-expected.csv).
- [180-subject worked CSV](../assets/data/fine-gray-extension-worked-data.csv) and [expected results CSV](../assets/data/fine-gray-extension-worked-expected.csv). Use x and z as numeric main effects and group for the Gray comparison. Status 1 is the target and statuses 2 and 3 are distinct competing causes. The expected results also include a fit with group-specific censoring.
- [Extension R reference](../assets/data/fine-gray-extension-reference.R) and [independent Python calculations](../assets/data/fine-gray-extension-reference.py). The R script uses cmprsk and survival. The Python script uses NumPy and SciPy and reads the reference tables written by R.

The optimizer centers and scales predictors by their observed variation. Coefficients and hazard ratios are reported in the supplied units. If both the training and profile values are increased by 200, the coefficient, sHR and matched CIFs stay the same. The zero-design cumulative hazard at time 4 becomes about 2.0275220056761980 × 10⁴⁰, because zero now denotes a different profile. Extreme changes of origin can put the required zero-design baseline outside the numeric range. Such a fit returns a diagnostic. The downloads also calculate the +200 control.

For this example the cause-specific Cox coefficient with Breslow ties is zero, because its risk sets omit A and are balanced by exposure at both target times. The descriptive Aalen–Johansen target incidence at time 4 is 5/6 for this six-subject sample. The hand data check the point equation and are too small to characterize the precision of a fitted model.

- [Download the R example](../assets/data/fine-gray-worked.R) (requires `cmprsk` and `survival`).
- [Download the Python example](../assets/data/fine-gray-worked.py) (standard library).

The tables include the retained and excluded cases, status legend, censoring groups, factor references, numerical diagnostics, coefficients and sHRs, full target-time baseline and requested profile CIFs. Refused fits return diagnostics without fitted tables. Examples of refusals include no target failures, incompatible data, unresolved positive censoring tails, constants or rank loss, monotone likelihood and iteration exhaustion. A pseudo-likelihood value is a fit diagnostic.

## References

- Fine JP, Gray RJ. A proportional hazards model for the subdistribution of a competing risk. *Journal of the American Statistical Association*. 1999;94:496–509. [Article](https://doi.org/10.1080/01621459.1999.10474144)
- [CRAN cmprsk package reference](https://cran.r-project.org/web/packages/cmprsk/cmprsk.pdf)
