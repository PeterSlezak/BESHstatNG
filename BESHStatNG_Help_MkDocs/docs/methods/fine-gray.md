# Fine–Gray subdistribution-hazard regression

The corrected portable first-event regression is accepted. Its Windows and Office tabular workflows are under software-owner review in 07.10. Coefficient standard errors, Wald tests and confidence limits are unsupported. Baseline and prediction uncertainty are also unavailable.

## Run the analysis

- In Windows, open **Survival Analysis → Fine–Gray Regression**. On **Select Variables**, choose the worksheet and assign time, **Event status**, and predictors. On **Build Model**, add the numeric and categorical main effects. On **Fine–Gray**, confirm one censor and one target cause, and set headers, missing-row policy and time units. Optionally select an ID column, a censoring group and explicit factor references. Use **Fit** to write the completed tables to a new worksheet. The shared **Interrupt** button cancels pending computation.
- In Office, select **Analyse → Survival Analysis → Fine–Gray regression**, choose one rectangular training range and validate it to load its columns. Assign time, event status, predictors and any subject or censoring group. Select categorical predictors and set any reference overrides. Discover or enter every event code, confirm the censor and choose one target cause. Run, then inspect and confirm the output destination.

For profile predictions, select a separate range whose first column contains unique nonblank text IDs. Include headers matching the original predictor names. Use space-separated finite nonnegative horizons, or leave horizons blank to use all target event times. Predictions stay blank past observed follow-up. Omit the range to request a fit without profiles. A censoring group estimates a separate censoring distribution while retaining a common baseline and coefficient vector.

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

The optimizer centers and scales predictors by their observed variation. Coefficients and hazard ratios are reported in the supplied units. If both the training and profile values are increased by 200, the coefficient, sHR and matched CIFs stay the same. The zero-design cumulative hazard at time 4 becomes about 2.0275220056761980 × 10⁴⁰, because zero now denotes a different profile. Extreme changes of origin can put the required zero-design baseline outside the numeric range. Such a fit returns a diagnostic. The downloads also calculate the +200 control.

For this example the cause-specific Cox coefficient with Breslow ties is zero, because its risk sets omit A and are balanced by exposure at both target times. The descriptive Aalen–Johansen target incidence at time 4 is 5/6 for this six-subject sample. The hand data check the point equation and are too small to characterize the precision of a fitted model.

- [Download the R example](../assets/data/fine-gray-worked.R) (requires `cmprsk` and `survival`).
- [Download the Python example](../assets/data/fine-gray-worked.py) (standard library).

The tables include the retained and excluded cases, status legend, censoring groups, factor references, numerical diagnostics, coefficients and sHRs, full target-time baseline and requested profile CIFs. Refused fits return diagnostics without fitted tables. Examples of refusals include no target failures, incompatible data, unresolved positive censoring tails, constants or rank loss, monotone likelihood and iteration exhaustion. A pseudo-likelihood value is a fit diagnostic.

## References

- Fine JP, Gray RJ. A proportional hazards model for the subdistribution of a competing risk. *Journal of the American Statistical Association*. 1999;94:496–509. [Article](https://doi.org/10.1080/01621459.1999.10474144)
- [CRAN cmprsk package reference](https://cran.r-project.org/web/packages/cmprsk/cmprsk.pdf)
