# Mixed Models for Repeated Measures (MMRM)

**Includes:** Gaussian marginal repeated-measures model, subject-level residual covariance structures, ML and REML fitting, large-sample / residual-DF / between-within / Satterthwaite / Kenward-Roger inference, LS-means, treatment contrasts, change from baseline, difference in change, fitted values, residuals, covariance matrices, convergence diagnostics, and worksheet functions.  
**Purpose:** Fit a modern marginal model for continuous longitudinal outcomes where the mean model is specified through fixed effects and the within-subject correlation is modeled directly.

---

## Office workflow

Open **Analyse → Regression → Mixed model for repeated measures (MMRM)** in the
Office development add-in. Use one worksheet row per subject and visit, with a
continuous outcome and separate subject and visit columns. Select fixed effects
in the model builder. The visit role defines the covariance index. Add the same
column to the fixed effects when you want a visit slope or categorical visit
means. Categorical effects use the selected reference level.

Use a numeric visit column for the covariance index. The engine sorts distinct
numeric visits across the retained data. AR(1) and Toeplitz use differences in
positions on that shared grid. A subject at visits 1 and 3 uses lag 2 when
visit 2 occurs in the retained dataset. If the entire dataset has only visits 1
and 3, those visits occupy adjacent positions. The report keeps the actual visit
values. An incomplete subject contributes its usable observations.

The initial fit uses an unstructured residual covariance, REML, Kenward–Roger
inference and the existing average-information optimizer. Selecting ML with
Kenward–Roger changes the effective fit to REML. The editor and report show
the effective settings. Choose another inference method to fit by ML. The
five inference choices are large-sample normal, residual DF, between-within
DF, Satterthwaite and Kenward–Roger.

The shared Identity/Kenward–Roger calculation requires more than four
residual degrees of freedom, at most eight fixed coefficients and at most
10,008 observations. For other structures the fit may return a covariance
adjustment without finite denominator degrees of freedom. Office holds
worksheet output when the requested coefficient inference is unavailable and
retains the available estimates for inspection.

The report distinguishes the within-subject residual covariance from the
covariance of fitted coefficients and any inferential adjustment. Estimated
means describe the model predictions for the displayed observed design or
reference grid. Available Kenward–Roger term F tests select groups of expanded fixed-effect
coefficients. In a treatment-by-visit model, the treatment main-effect test
uses the reference visit. An equal-weight treatment comparison across visits
uses a different hypothesis.

### Post-estimation

Open the advanced post-estimation controls to request overall visit means,
group means within visit, changes from baseline, group differences by visit,
or differences in change. Select the categorical fixed predictor that defines
the groups. Group comparison modes include none, all pairs, each group versus
control, and one selected comparison. Choose a retained baseline visit and,
when applicable, the control and comparison levels. Each row gives the
resolved subtraction order. Individual results use the selected direction,
including higher minus lower in fitted order or the chosen order relative to
control. The fixed-effect coding reference and the comparison control are
separate settings.

Let \(L(g,v)\) be the fitted design row averaged for group \(g\) at visit \(v\).
For group A minus group C, the visit difference uses \(L(A,v)-L(C,v)\).
The change for group A uses \(L(A,v)-L(A,b)\) at baseline \(b\). Their
difference in change uses \([L(A,v)-L(A,b)]-[L(C,v)-L(C,b)]\). The full contrast
and fitted covariance determine its variance, including cross-covariances.
Reversing the contrast negates the estimate and statistic and reflects the
confidence limits. It preserves the standard error, df and two-sided p-value.

**Observed design** averages retained rows separately within each profile.
**Reference grid** uses a common distribution of nuisance class cells across
the retained observations. Equal weights give each occupied nuisance cell
the same weight. Observed weights use the retained frequency of each joint
cell. Set continuous covariates to their retained means or to zero. A missing
observed profile has no observed-design mean. A supported reference-grid
prediction can exist for the same profile when its design row is estimable.
Changes require both the requested visit and its selected baseline. Blank
fields indicate unavailable quantities.

Each requested comparison table defines a separate adjustment family. Group
differences cover the selected pairs across visits. Changes and differences
in change cover the other visits and include eligible groups or
pairs for that table. Only available valid raw p-values enter the adjustment.
Choose None, Bonferroni, Holm, or Šidák. The report gives the family size and
raw and adjusted p-values. Confidence intervals are pointwise and unadjusted.
Between-within comparisons retain estimates when no validated contrast
denominator is available. The analysis holds writes when the requested fit
inference is unavailable and the existing model safety rules require a hold.
With REML and incomplete visits, advanced tables can show Kenward–Roger and
Satterthwaite inference with unstructured covariance, and Satterthwaite
inference with homogeneous AR(1). The analysis checks the fitted covariance
information and the degrees of freedom for the requested comparison. When
inference is unavailable, the table can still show the estimate and
model-based variance. Review visit coverage and covariance diagnostics, or
run again with an appropriate ordinary inference method.

With ML and incomplete visits, advanced Satterthwaite tables for those two
covariance structures show estimates and model-based variance. Select REML
and run again to request the tests and intervals. When you select Kenward–Roger
with ML, Office announces the effective REML fit. Complete panels continue to
use their existing method rules.

A positive probability can be too small to represent. Affected comparisons
show the reason and leave tests and intervals blank. They do not enter the
multiplicity calculation. The fit retains its supported estimates and
other available inference. The REML homogeneous AR(1) Satterthwaite
coefficient table also leaves affected tests and intervals blank.

Use **Post-fit result** to view and select a computed table. Browsing and
changing the worksheet destination reuse the completed fit and preserve the
original adjustment. Apply changes to the grid, baseline, family or inference
with an explicit new Run. The editor bounds the comparison request to 96
directed rows. Reduce the requested scope when prompted. Observation tables
retain the original worksheet row numbers.

The shared Kenward–Roger method supplies its own contrast denominator df.
The original incomplete treatment-by-visit comparison reported about
74.91656 df in the observed design. At the same fitted covariance, R mmrm
gave 74.91959. The original owner qualification recorded this difference
against a 0.0005 tolerance. With refined observed information, the shared
engine gives about 74.91962 df for that control and about 74.92651 on the
reference grid. The model estimates and the original tolerance are preserved.

Choose **Write** to inspect the exact worksheet destination and give consent.
Changing only the destination keeps the fit and requires a fresh inspection.
If the model fails or required output is unsafe, Office disables writing.

### Worked controls

For the first control, use an intercept, numeric Visit, Identity covariance,
ML and large-sample normal inference. The intercept and Visit coefficients are
1 and 2. The residual sum of squares is 0.12, the ML residual variance is 0.02,
and the fitted log likelihood is approximately 3.222437817. The model-based
standard errors are about 0.081649658 and 0.115470054. REML gives variance 0.03.

| Subject | Visit | Y |
|---|---:|---:|
| S1 | 0 | 1.1 |
| S1 | 1 | 2.9 |
| S2 | 0 | 0.8 |
| S2 | 1 | 3.2 |
| S3 | 0 | 1.1 |
| S3 | 1 | 2.9 |

For the second control, select Subject and numeric Visit as the covariance
roles. Set Y as response and add Visit as a categorical fixed predictor with
reference 0. Keep the intercept, select Unstructured, REML and **Residual DF**,
and enable estimated means. Run the fit. Under **Post-fit result**, choose
Visit 1 minus Visit 0. The two visit means are 3 and 5, with a change of 2.
The residual cross-product matrix has diagonal 10 and 18 and off-diagonal
12. Divide it by 3 for REML and by 4 for ML. The REML model-based variance of
the change is 1/3 and the residual denominator df is 6. Switch the comparison
to Visit 0 minus Visit 1 to inspect the reversed direction in the same fit.
Choose **Write**, inspect the destination and confirm.

| Subject | Visit | Y |
|---|---:|---:|
| S1 | 0 | 1 |
| S1 | 1 | 2 |
| S2 | 0 | 2 |
| S2 | 1 | 5 |
| S3 | 0 | 4 |
| S3 | 1 | 5 |
| S4 | 0 | 5 |
| S4 | 1 | 8 |

The [base R example](../assets/data/mmrm-worked.R) and
[Python example](../assets/data/mmrm-worked.py) calculate both controls
directly from the observations.
The [post-fit R control](../assets/data/post-fit-worked.R) and
[post-fit Python control](../assets/data/post-fit-worked.py) also calculate the
directed confidence intervals and p-values.

#### Two arms and two visits

Paste these tab-separated rows at A1 with headers. Assign Y as response, ID as
subject and Visit as repeated axis. Fit an intercept with categorical Arm,
categorical Visit and their interaction. Use Control and visit 0 as coding
references, Unstructured covariance, REML, Residual DF, and alpha .05. Select
Arm as the group, visit 0 as baseline and Control as the comparison control.
Request group means, change, group differences and difference in change. Start
with no p-value adjustment.

```text
ID	Arm	Visit	Y
C1	Control	0	1
C1	Control	1	2
C2	Control	0	2
C2	Control	1	5
C3	Control	0	4
C3	Control	1	5
C4	Control	0	5
C4	Control	1	8
A1	Active	0	2
A1	Active	1	5
A2	Active	0	3
A2	Active	1	8
A3	Active	0	5
A3	Active	1	8
A4	Active	0	6
A4	Active	1	11
```

Control has visit means 3 and 5, and Active has means 4 and 8. Active minus
Control is 1 at visit 0 and 3 at visit 1. The changes from baseline are 2 and
4. The difference in change is 2 with REML variance 2/3, standard error
\(\sqrt{2/3}\), and 12 residual degrees of freedom. Reversing the group order
changes the estimate to −2. ML gives a difference-in-change variance of 1/2.
For the four-value adjustment example in the downloads, raw p-values .040,
.010, .030 and .002 give Bonferroni .160, .040, .120 and .008, and Holm .060,
.030, .060 and .008.

The [advanced R example](../assets/data/mmrm-advanced-worked.R) and
[advanced Python example](../assets/data/mmrm-advanced-worked.py) calculate
the covariance, contrast estimates, pointwise inference and adjustments.

To exercise the incomplete-visit path, copy the advanced example and remove
one subject's follow-up row while preserving both visits in the rest of the
sample. Run with REML, Unstructured and Satterthwaite. Inspect the retained
subject count, the model-based variance and the denominator df in the change
table. Change the fit method to ML and re-run the incomplete panel to see
the estimate-only result. An unavailable comparison gives its reason in the same row. The
downloaded examples continue to provide the complete-panel Residual DF
reference.

## Windows workflow notes

Kenward-Roger inference requires REML. In the ribbon dialog, selecting Kenward-Roger with ML switches the effective fit to REML, updates the fit selection where possible and displays an information message. Satterthwaite, residual-DF and large-sample normal inference remain distinct choices.

Worksheet acquisition and missing-row filtering remain in Windows. Retained source-row identities accompany the fitted subject blocks; within-subject sorting is a computation order, not a replacement for worksheet row numbers. MMRM sorts within subject by visit. Observed-design estimated means and reference-grid LS-means use different specifications; weighting, covariate references, baseline, control and contrast direction must match when comparing results.

The **Data** sheet keeps retained observations in acquisition order, with their physical source **Row ID** values, including gaps left by screened-out worksheet rows. Each fitted value and selected residual is joined to that identity beside the original response, expanded fixed design, subject and visit. If row or column identities cannot be verified, output is rejected with a diagnostic before a result workbook is created. An unavailable fitted or selected residual vector leaves that column absent and records a diagnostic.

This row-association correction preserves the fitted model, solver, covariance and inference definitions. Its verification is managed; native Excel retesting of this correction and a matching loaded XLL remain **NOT_RUN**. Existing covariance/root-precision and reference limitations remain subject to their separate scientific review.

## Overview

A **mixed model for repeated measures (MMRM)** is a likelihood-based model for continuous outcomes measured repeatedly on the same subject. It is widely used in clinical trials, biomedical studies, and other longitudinal analyses where the main questions are usually visit-specific adjusted means, treatment differences, changes from baseline, or differences in change from baseline.

MMRM has two main parts:

1. a **fixed-effect mean model**, which describes the expected response using variables such as treatment group, visit, baseline value, sex, race, region, stratification factors, and treatment-by-visit interaction;
2. a **within-subject covariance model**, which describes how repeated measurements from the same subject are correlated.

For subject \(i\), the model can be written as:

\[
y_i = X_i\beta + \varepsilon_i,
\qquad
\varepsilon_i \sim N\{0, R_i(\theta)\},
\]

where \(y_i\) is the vector of observed responses for that subject, \(X_i\) is the fixed-effect design matrix, \(\beta\) is the vector of fixed-effect coefficients, and \(R_i(\theta)\) is the selected within-subject covariance matrix.

The user-facing BESH Stat NG MMRM workflow does **not** require users to specify random effects. The method focuses on the repeated-measures marginal model and the covariance pattern among repeated observations.

!!! tip "Practical interpretation"
    Use MMRM when you want to compare adjusted group means over time while accounting for the fact that repeated measurements from the same subject are correlated and may be incomplete.

---

## Why MMRM is important

MMRM is one of the standard approaches for continuous longitudinal endpoints, especially in confirmatory clinical-trial settings. It is useful because it combines a familiar regression-style fixed-effect model with a realistic model for within-subject correlation.

Key practical advantages are:

- **uses all retained observed responses** instead of requiring every subject to have every visit;
- **models within-subject correlation directly**, avoiding the independence assumption of ordinary linear regression;
- **supports flexible visit-specific treatment effects** through treatment-by-visit interactions;
- **provides adjusted marginal estimates**, such as LS-means and treatment differences at each visit;
- **supports small-sample denominator degrees-of-freedom methods**, including Satterthwaite and Kenward-Roger;
- **matches common clinical-reporting workflows**, including change from baseline and difference in change from baseline.

MMRM is therefore more than a technical mixed-model option. It is a practical analysis framework for answering longitudinal questions such as:

- What is the adjusted mean response in each treatment group at each visit?
- What is the treatment difference at the primary visit?
- How much did each group change from baseline?
- Is the treatment effect consistent or different across visits?
- Are conclusions robust to the selected covariance structure?

---

## When to use MMRM

MMRM is usually appropriate when all of the following are true:

| Requirement | Meaning |
|---|---|
| Continuous outcome | The response is approximately continuous, such as FEV1, biomarker concentration, clinical score, or laboratory value. |
| Repeated measurements | Each subject can contribute multiple rows, usually one row per scheduled visit or time point. |
| Subject-level correlation | Measurements from the same subject are expected to be correlated. |
| Fixed-effect scientific question | The main targets are adjusted means, treatment differences, or visit-specific contrasts rather than subject-specific random-effect estimates. |
| Missing visits may occur | Some subjects may miss visits or discontinue, but retained observed responses should still contribute to the likelihood. |

MMRM is not limited to clinical trials, but the clinical-trial use case is the most common. The typical model includes treatment, visit, treatment-by-visit interaction, baseline value, and important stratification or prognostic factors.

!!! warning "Missing data assumption"
    Standard likelihood-based MMRM uses the observed data under assumptions commonly summarized as missing at random, conditional on the variables included in the model. This is an analysis assumption, not a guarantee created by the software. Sensitivity analyses may still be needed in regulated or high-stakes analyses.

---

## When not to use MMRM

MMRM is not the best choice for every repeated-measures problem.

Consider another method when:

- the outcome is binary, count, ordinal, or time-to-event rather than continuous;
- the scientific target is subject-specific random effects or individual trajectories;
- there are many irregular observation times and a parametric time trend or random-slope model is the main interest;
- the number of visits is large relative to the amount of data and an unstructured covariance matrix cannot be estimated reliably;
- the analysis requires a non-Gaussian marginal model, where [Generalized Estimating Equations (GEE)](generalized-estimating-equations-gee.md) or another generalized model may be more appropriate.

For normally distributed repeated outcomes, MMRM is often preferable to a simple repeated-measures ANOVA because it handles incomplete repeated measurements more naturally and allows more flexible covariance structures.

---

## BESH Stat NG workflow

In Excel ribbon:

**BESH Stat NG → Analyse → Regression → Mixed Models for Repeated Measures (MMRM)**

![MMRM select variables](../assets/images/037mmrm/037mmrm_input.png)

A typical ribbon analysis has this workflow:

1. Arrange the dataset in **long format**, with one row per subject and visit.
2. Select the continuous response variable.
3. Select the subject ID variable.
4. Select the visit or within-subject ordering variable.
5. Build the fixed-effect model using continuous predictors, categorical factors, and interactions.
6. Choose the covariance structure, estimation method, and inference method.
7. Request LS-means, contrasts, fitted values, residuals, and other output as needed.
8. Review convergence, covariance estimates, fixed effects, LS-means, contrasts, and residual diagnostics.

The full step-by-step guide is available in [Excel ribbon workflow](mmrm/user-interface.md).

---

## Example used throughout the MMRM documentation

The MMRM pages use the FEV1 example dataset included with this help project:

- [037mmrm_fev_data.csv](../assets/data/037mmrm/037mmrm_fev_data.csv)
- [037mmrm_fev_results.xlsx](../assets/data/037mmrm/037mmrm_fev_results.xlsx)

The dataset is in long format. The response is `FEV1`, the subject identifier is `USUBJID`, the scheduled visit is represented by `AVISIT` and `VISITN`, and the main grouping variable is `ARMCD`.

The example model is a treatment-by-visit MMRM with additional categorical factors:

\[
\text{FEV1} \sim \text{RACE} + \text{SEX} + \text{ARMCD} \times \text{AVISIT}.
\]

The repeated measurements are grouped by `USUBJID`, ordered by visit, and modeled with an **unstructured** within-subject covariance matrix in the supplied result workbook.

This example is used to illustrate data shape, dialog setup, model specification, LS-means, treatment contrasts, change-from-baseline summaries, covariance output, fit statistics, and reproducibility checks.

---

## Recommended starting settings

The best settings depend on the study protocol and analysis objective, but the following combination is a common starting point for a planned clinical-trial-style MMRM:

| Setting | Common starting choice | Why |
|---|---|---|
| Estimation method | REML | Standard choice for covariance estimation and small-sample fixed-effect inference. |
| Inference method | Kenward-Roger or Satterthwaite | Adjusts fixed-effect standard errors and/or denominator degrees of freedom. |
| Covariance structure | Unstructured | Most flexible when the number of visits and sample size support it. |
| Fixed effects | Treatment, visit, treatment × visit, baseline, important stratification factors | Directly supports visit-specific treatment comparisons. |
| Primary output | LS-means and contrasts by visit | Gives adjusted group means and treatment differences in an interpretable form. |

If the unstructured covariance does not converge or is not supported by the data, consider a simpler covariance structure such as heterogeneous compound symmetry, compound symmetry, heterogeneous AR(1), AR(1), Toeplitz, heterogeneous Toeplitz, or diagonal heterogeneous covariance. See [Options and output reference](mmrm/options-and-output.md) for details.

---

## Main outputs

The MMRM output workbook is designed to support both practical interpretation and statistical review.

| Output area | What it tells you |
|---|---|
| Model information | Which variables, estimation method, inference method, covariance structure, and data counts were used. |
| Fixed effects | Estimated model coefficients, standard errors, test statistics, confidence intervals, and p-values. |
| Type III tests | Term-level tests for fixed effects such as treatment, visit, and treatment-by-visit interaction. |
| Covariance parameters | Estimated variances, covariances, correlations, and covariance-structure parameters. |
| LS-means | Adjusted marginal means for selected visits and groups. |
| Contrasts | Group differences, visit-specific differences, change from baseline, and difference in change. |
| Fit statistics | Log-likelihood, information criteria, and related model-fit summaries. |
| Convergence diagnostics | Whether the optimizer reached a stable solution and whether warnings require attention. |
| Fitted values and residuals | Row-level predictions and residuals for diagnostics and export. |

**Fitted marginal** is \(X\hat\beta\), and **Residual** is the raw marginal residual \(y-X\hat\beta\). This MMRM workflow has no user-specified G-side random effects; these columns do not add subject-specific BLUP predictions. Matching row identities does not establish convergence or resolve an outstanding covariance/reference discrepancy.

For detailed interpretation of every output block, see [Options and output reference](mmrm/options-and-output.md). For estimand-focused interpretation, see [LS-means, contrasts, and estimands](mmrm/lsmeans-and-contrasts.md).

---

## Worksheet-function workflow

Users who prefer reproducible worksheet formulas can use the `BESH.REGR.MMRM_*` function family. The usual pattern is:

1. fit the model and return a reusable handle;
2. extract coefficient, Type III, covariance, fit-statistic, LS-mean, contrast, fitted-value, or residual tables from that handle;
3. optionally define custom linear estimates through the LS-mean estimate function.

The full method-oriented worksheet guide is in [Worksheet functions](mmrm/worksheet-functions.md). The generated syntax reference starts at [BESH.REGR.MMRM_FIT](../udf/regression-models.md#beshregrmmrm_fit).

The **Row** column returned by `BESH.REGR.MMRM_FITTED` and `BESH.REGR.MMRM_RESID` remains the one-based position among retained valid fit rows (`1..n`). It is distinct from the physical source **Row ID** shown on the ribbon output's Data sheet; worksheet-function labels and shapes are unchanged.

---

## How this documentation is organized

The MMRM documentation is split into focused pages so that practical users can work through examples while expert users can inspect the model mathematics and implementation rationale.

| Page | Audience | Use it for |
|---|---|---|
| [Concepts and use cases](mmrm/concepts-and-use-cases.md) | All users | Understanding what MMRM is, when it is useful, and how the data should be arranged. |
| [Model and mathematics](mmrm/model-and-mathematics.md) | Statistical users | Formal model definition, likelihood, REML, covariance structures, hypothesis tests, and degrees-of-freedom methods. |
| [Excel ribbon workflow](mmrm/user-interface.md) | Practical users | Running MMRM from the dialog and understanding the main workflow. |
| [Options and output reference](mmrm/options-and-output.md) | All users | Choosing options and interpreting output tables, warnings, and diagnostics. |
| [LS-means, contrasts, and estimands](mmrm/lsmeans-and-contrasts.md) | Trial and applied users | Interpreting adjusted means, treatment differences, change from baseline, and custom estimands. |
| [Worksheet functions](mmrm/worksheet-functions.md) | Excel power users | Building reproducible MMRM analyses with worksheet formulas. |
| [Implementation details](mmrm/implementation-details.md) | Advanced users | Understanding numerical design choices, safeguards, and reproducibility logic. |
| [Comparison with other software](mmrm/software-comparison.md) | Validation users | Aligning BESH Stat NG output with SAS, R `mmrm`, and other software. |
| [Examples and interpretation](mmrm/examples.md) | Practical users | Worked examples and interpretation templates. |

Recommended reading paths:

- **New practical users:** start with [Concepts and use cases](mmrm/concepts-and-use-cases.md), then [Excel ribbon workflow](mmrm/user-interface.md), then [Examples and interpretation](mmrm/examples.md).
- **Statisticians and reviewers:** read [Model and mathematics](mmrm/model-and-mathematics.md), [Options and output reference](mmrm/options-and-output.md), and [LS-means, contrasts, and estimands](mmrm/lsmeans-and-contrasts.md).
- **Validation and reproducibility users:** read [Implementation details](mmrm/implementation-details.md) and [Comparison with other software](mmrm/software-comparison.md).
- **Worksheet users:** read [Worksheet functions](mmrm/worksheet-functions.md) and the generated [Regression Models UDF reference](../udf/regression-models.md#beshregrmmrm_fit).

---

## Relationship to related methods

| Method | Main target | How it differs from MMRM |
|---|---|---|
| Ordinary linear regression | Independent continuous outcomes | Does not model within-subject correlation. |
| Repeated-measures ANOVA | Balanced repeated continuous outcomes | Usually less flexible for missing visits and covariance structures. |
| [GEE](generalized-estimating-equations-gee.md) | Marginal mean models for correlated data | Handles several outcome families and uses working correlation; MMRM is likelihood-based Gaussian repeated-measures modeling. |
| [GLM](generalized-linear-models-glm.md) | Independent non-normal or normal outcomes | Does not handle subject-level repeated-measures correlation in the same way. |
| Random-effects LMM | Subject-specific random effects and trajectories | MMRM in this release exposes a marginal repeated-measures workflow without user-specified random effects. |

---

## Before reporting an MMRM result

Before using MMRM output in a report, check that:

- the data are in long format with a valid subject ID and visit variable;
- the response is continuous and measured on a comparable scale across visits;
- categorical variables have the intended reference levels;
- the fixed-effect model matches the study objective or analysis plan;
- the covariance structure converged and is appropriate for the number of visits and amount of data;
- the chosen denominator degrees-of-freedom method is appropriate for the analysis;
- LS-means and contrasts are defined in the intended direction;
- missing data assumptions and sensitivity analyses have been considered;
- warnings and convergence diagnostics have been reviewed.

---

## See also

- [Concepts and use cases](mmrm/concepts-and-use-cases.md)
- [Model and mathematics](mmrm/model-and-mathematics.md)
- [Excel ribbon workflow](mmrm/user-interface.md)
- [Options and output reference](mmrm/options-and-output.md)
- [LS-means, contrasts, and estimands](mmrm/lsmeans-and-contrasts.md)
- [Worksheet functions](mmrm/worksheet-functions.md)
- [Regression formula syntax](../udf/regression-formula-syntax.md)
- [Regression Models UDF reference](../udf/regression-models.md#beshregrmmrm_fit)

## Windows column selection — Subject, visit, response and design roles

Subject/visit, response and design columns are acquired on common original worksheet coordinates. With headers in row 1 and selected values through row 7, whole-column acquisition uses the corresponding bounded coordinates. Missing visits remain missing; observations are not compacted separately before joining.

See [whole-column selection, headers, size limits and output anchors](../data-selection.md#whole-columns-in-windows-dialogs). Native Excel selection/placement remains an owner check.

## Scientific reconciliation and fit lifecycle

TOEP is homogeneous Toeplitz residual covariance: a common variance and covariance by ordinal visit lag. Internal parameter tables use log variance and transformed partial correlations; natural covariance/correlation matrices use user-scale visit axes. A numeric visit trend differs from categorical visit effects. REML criterion is `log|V| + log|X'V^-1 X| + Q + (n-p)log(2*pi)` and log likelihood is minus half that quantity. Reported Q/df is diagnostic and does not rescale fitted covariance again. Existing REML IC diagnostics count covariance parameters; ML additionally counts fixed effects. Compare changed fixed-effect specifications using ML.

Large-sample normal inference uses fitted GLS covariance and normal z/p/CI, without silently adding residual, Satterthwaite or Kenward–Roger df corrections. Confidence level changes interval endpoints, not fitted estimates/covariance/p-values. Match effective controls before comparing routes: the historical toy/Common request uses all tolerances 1e-6, while the worksheet engine's existing defaults are epsilon 1e-8, step 1e-7 and function 1e-9. A converged objective-change status is not a certificate of a stationary covariance root. For the authenticated toy design, lag2 covariance .03306224046225617 versus independently optimized .033060456110541 exceeds the retained 1e-6 natural-variance budget; the original assertions remain open. No optimizer or tolerance is changed.

Fitted/residual output now recognizes both zero-based and one-based contiguous positional row identities, including reversed permutations. Default worksheet arrays therefore follow retained input order even when computation uses subject/visit blocks. Arbitrary sparse physical source IDs retain the legacy block-order fallback; Common carries explicit mapping sidecars. This correction does not certify every GUI writer using gapped IDs. The source-established GUI alignment risk requires separate reproduction/owner disposition. Keep physical source IDs distinct from worksheet extractors' retained-row labels. Returned row arrays and copied outputs retain their existing ownership contract.
