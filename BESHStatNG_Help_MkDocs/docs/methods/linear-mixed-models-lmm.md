# Linear Mixed Models (LMM)

**Includes:** Gaussian linear mixed models, fixed and random effects, ML and REML fitting, normal, residual-df and Kenward–Roger fixed-effect inference, covariance parameters, fitted values, residuals, subject-level random effects, and convergence diagnostics. Windows also has additional covariance structures, random slopes and worksheet functions.

**Purpose:** Fit likelihood-based models for continuous outcomes when observations are grouped, clustered, or repeatedly measured and the analysis needs both population-level effects and subject- or cluster-specific random variation.

---

## Office add-in availability

In the Office add-in, open **Analyse → Regression → Linear mixed model (LMM)**. The editor starts with a subject random intercept and Identity residuals. You can add random slopes and compare two deliberately fitted models on the same captured observations. The Windows Excel-DNA ribbon and worksheet functions provide the visit-indexed residual structures described below.

The linked dialog screenshots are historical Windows images; they were not recaptured or native-verified for the shared workflow extraction.

## Windows workflow notes

Kenward–Roger inference requires REML. In the Windows ribbon dialog, selecting Kenward–Roger with ML switches the effective fit to REML, updates the fit selection where possible and displays an information message. The Windows dialog still lists Satterthwaite. The current LMM engine resolves that request to Wald normal. The worksheet path also accepts between-within as an input token and resolves it to Wald normal for LMM.

Worksheet acquisition and missing-row filtering remain in Windows. Retained source-row identities accompany the fitted subject blocks; within-subject sorting is a computation order, not a replacement for worksheet row numbers. LMM sorts within subject by visit when a visit variable is supplied. Random-intercept and random-intercept-plus-slope choices have dimensional restrictions; authoring multiple or interacting random effects can promote the selected simple structure to VC/Diag.

The **Data** sheet keeps retained observations in acquisition order, with their physical source **Row ID** values, including gaps left by screened-out worksheet rows. Each fitted value and selected residual is joined to that identity beside the original response, expanded designs, subject and optional visit. If row or column identities cannot be verified, output is rejected with a diagnostic before a result workbook is created. An unavailable fitted or selected residual vector leaves that column absent and records a diagnostic.

This row-association correction preserves the fitted model, solver, covariance and inference definitions. Its verification is managed; native Excel retesting of this correction and a matching loaded XLL remain **NOT_RUN**.

## Overview

A **linear mixed model (LMM)** extends ordinary linear regression by adding random effects. Fixed effects describe the average relationship between the response and predictors in the population. Random effects describe how subjects, clusters, batches, sites, or other grouping units deviate from that population average.

LMMs are useful when observations are not independent. Common examples include repeated measurements within subjects, students within schools, patients within centers, samples within laboratory batches, and longitudinal outcomes where different subjects may have different baseline levels or slopes over time.

In BESH Stat NG, the LMM workflow is designed for **continuous Gaussian outcomes**. The model can include fixed effects, categorical factors, polynomials, interactions, random intercepts, random slopes, multiple random effects, random-effect interactions, a selected **G-side** covariance structure for random effects, and an optional **R-side** residual covariance structure for within-subject residual correlation.

---

## Typical model

A Gaussian LMM can be written as:

\[
y_i = X_i\beta + Z_i b_i + \varepsilon_i,
\]

where:

- \(y_i\) is the response vector for subject, cluster, or unit \(i\);
- \(X_i\beta\) is the fixed-effect part of the model;
- \(Z_i b_i\) is the random-effect part of the model;
- \(b_i\) contains subject- or cluster-specific random effects;
- \(\varepsilon_i\) contains residual errors.

The random effects have covariance matrix \(G\), and residuals have covariance matrix \(R_i\). After random effects are integrated out, the marginal covariance for unit \(i\) is:

\[
V_i = Z_iGZ_i^\top + R_i.
\]

The **G-side** structure controls the covariance among random effects such as random intercepts and random slopes. The **R-side** structure controls residual covariance after the random effects have been included.

---

## What questions can LMM answer?

LMM is most useful when the analysis needs to answer questions such as:

- What is the average effect of time, treatment, dose, or another predictor after accounting for repeated or clustered observations?
- Do subjects or clusters differ mainly in their baseline levels?
- Do subjects or clusters also differ in slopes over time or in response to another continuous predictor?
- How large is the between-subject, between-cluster, between-site, or between-batch variation?
- Does a fixed effect remain important after modeling subject-specific or cluster-specific variability?
- Are fitted values and residuals reasonable after accounting for random effects?

The method is especially useful when the analysis target includes both **population-average fixed effects** and **subject- or cluster-specific random variation**.

---

## Data layout

LMM data should usually be arranged in **long format**: one worksheet row per observation. A subject or cluster with multiple observations contributes multiple rows.

A typical dataset contains:

| Column type | Example | Required? | Notes |
|---|---|---:|---|
| Response | `Reaction`, `FEV1`, `Score` | Yes | Continuous numeric outcome. |
| Subject / cluster ID | `Subject`, `School`, `Batch`, `Center` | Yes | Defines the grouping unit for random effects. |
| Fixed-effect predictors | `Time`, `Treatment`, `Age`, `Site` | Usually | Used to model the population-average mean. |
| Random-effect predictors | `Time`, `Dose`, `Difficulty` | Optional | Used for random slopes or richer subject-specific trajectories. |
| Visit / time / order variable | `Visit`, `Day`, `Week` | Conditional | Needed for visit-indexed R-side structures such as AR(1), heterogeneous AR(1), Toeplitz, heterogeneous Toeplitz, diagonal heterogeneous, and unstructured residual covariance. |

The subject or cluster identifier may be text or numeric in the ribbon workflow. Worksheet functions use numeric predictor/design ranges for fixed and random effects, with optional names supplied separately.

---

## Office task pane workflow

1. Select the worksheet rectangle with its header row. Choose the continuous response and the column containing the grouping ID. Select the fixed predictors separately. Leave the fixed predictors empty for a fixed intercept-only model.
2. Select each predictor's continuous or categorical role. For categorical predictors, select the reference level. Use the fixed formula controls to add interactions. A column can contribute to the fixed design, the random design, or both. The grouping ID has its own role. The optional numeric visit role orders observations within subject and is independent of the slope role.
3. Use **Random effects** to select a random intercept and the terms whose coefficients vary by subject. The fixed intercept is a separate choice. Review the expanded random coefficient names and effective covariance before Run. Identity residuals permit repeated visit labels, gaps, and incomplete subjects. A blank visit only excludes an observation if you select the visit role or use the column in either design.
4. Choose REML or ML, the inference method, and any convergence or report options. The initial fit uses both intercepts, REML, Kenward–Roger, average information and automatic gradient selection. An ML request with Kenward–Roger displays the effective REML fit before Run and in the completed report.
5. Select **Run** and review the fit status, requested and effective methods, exclusions, subject sizes, coefficients and covariance outputs. For subject-level predictions, select **Random effects** under report options. Inspect the proposed worksheet output and confirm the exact destination when prompted.

For `Reaction ~ Days + (1 + Days | Subject)`, choose Reaction as the response, Subject as the grouping ID, Days as a continuous fixed term and as a random term, and keep both intercepts selected. Select **Random Intercept + Slope** for an estimated intercept–slope covariance. For independent intercept and slope coefficients, select **Variance Components (VC/Diag)**. It fits two distinct variances and fixes their covariance to zero. This notation describes the model; enter it using the worksheet roles and controls. Centering Days changes the interpretation of the intercept and can change an independent-coefficients model.

To fit a slope without a random intercept, clear the random intercept and keep the slope selected. For multiple terms, factors and interactions, check the expanded column names before Run. The editor supports the native G families below with Identity R. A simple G choice is promoted to VC/Diag when the authored terms require a general random design. Identity uses a common variance for all expanded random coefficients. VC/Diag uses separate coefficient variances.

The expanded random columns index rows and columns of G. The retained observations within each subject index R. Under Identity R, diagonal entries are a common residual variance. For structured G, changing the order of the expanded columns can change the model. Review the covariance matrix in response units and its labels. Near-zero variances or correlations close to ±1 may signal a boundary fit. Review the optimizer status and the affected covariance before using inference or comparing models.

### Compare completed fits

1. Run the random-intercept model and explicitly keep it as the comparator.
2. Add the random slope while keeping the response, source rectangle, fixed terms and estimation method. Review the design and run the second model.
3. Open the comparison table. It identifies the current model and comparator and shows the criteria side by side. Deltas are **current minus comparator**. Use table selection, target inspection and explicit consent to include an eligible comparison in worksheet output.

The comparison requires the same captured data source, physical rows, response values, subject grouping, relevant visit alignment and likelihood scale. An added slope can exclude rows with missing values, even if all fixed predictors are complete. If the samples differ, explicitly select common complete rows and fit both models again. REML comparison additionally requires the same expanded fixed design and parameterization. Fits with different effective likelihoods or unsuccessful termination have descriptive summaries only. A lower criterion describes the fit under that criterion and supplies no significance test.

The Gaussian objective is `−2 × log likelihood`. BESHStatNG uses `AIC = objective + 2k` and `BIC = objective + k log(n)`, with *n* equal to the retained observation count under ML and REML. Under ML, *k* counts covariance parameters and fixed coefficients. Under REML it counts covariance parameters. R's `lme4` counts fixed coefficients in its REML `logLik` parameter attribute, so its reported criteria differ even at the same likelihood.

### Pasteable random-slope control

Paste this tab-separated block at A1. Choose Y, Subject and X in the roles described above. Use ordinary model-based inference, both intercepts, correlated intercept and slope, and Identity residuals. Leave the visit role blank.

```text
Subject	X	Y
S1	-1	6.5
S1	0	6
S1	1	8.5
S2	-1	5.5
S2	0	10
S2	1	11.5
S3	-1	10.5
S3	0	10
S3	1	12.5
S4	-1	9.5
S4	0	14
S4	1	15.5
```

The fixed intercept and slope are 10 and 2. At the REML optimum, G has variances 37/6 and 7/12 with covariance 4/3, and the residual variance is 3/2. The ordinary fixed-slope variance is 1/3. Compare the fitted model with a random-intercept-only fit using the same fixed design and rows. The [R example](../assets/data/lmm-random-slope-worked.R) and [Python example](../assets/data/lmm-random-slope-worked.py) calculate both fits, the keyed conditional predictions, and the criterion deltas for ML and REML. Both accept `--tsv` to print the worksheet data.

Office accepts large-sample normal inference with ordinary model-based fixed-effect covariance and residual-df inference with the same covariance and (n-p) denominator df. The original random-intercept workflow uses the existing REML Kenward–Roger adjustment when its covariance and denominator df are available. For expanded random designs, choose normal or residual-df inference for worksheet output. A Kenward–Roger request on an expanded design retains descriptive estimates and ordinary covariance under effective REML and holds inference and worksheet output. This safeguard reflects differences in independent denominator checks. Office declines Satterthwaite and between-within for LMM.

The completed report identifies the optimizer and gradient that actually ran. For **Random Intercept + Slope** under REML, choose **Projected BFGS** before running. Average Information reported convergence at a different objective in the exact control, and the pane requires the independently checked BFGS path for that combination. The explicit analytic and finite-difference BFGS choices determine the gradient directly. With BFGS auto, use the separate gradient control to choose numerical differentiation or validate the analytic score.

G describes variation between subjects in random coefficients. Identity R describes independent residual variation within each subject. Only the random-intercept-only model contributes one common G variance to every entry of the marginal subject block. With random slopes, the random contribution changes with the rows of Z. Fixed-effect covariance describes uncertainty in the population coefficient estimates. The report distinguishes marginal fitted values `Xβ` and residuals from conditional fitted values `Xβ + Zb` and residuals. A subject BLUP contains one estimated deviation per expanded random coefficient. The report identifies retained and excluded observations by their source worksheet rows.

After Run, use **Post-fit result** to inspect fitted values and residuals by
worksheet row, subject BLUPs when requested, or the population mean over the
retained fixed-effect profiles. The population mean weights retained rows
equally and uses the fixed-effect covariance for uncertainty. It applies no
subject deviation. Selecting another result or destination reuses the fitted
model and requires a fresh inspection before writing.

Office requires enough repeated information to distinguish G from R. Excessive fixed terms, aliased columns, a missing factor reference after exclusions, or a requested random slope require revising the specification. A random intercept with unrestricted compound symmetry or unstructured R may assign the same shared covariance to both sides. Office supports Identity R and reports a refusal for other covariance requests.

### Balanced worked example

Paste this tab-separated table at A1.

```text
Subject	Visit	Y
S1	0	1
S1	1	2
S2	0	2
S2	1	5
S3	0	4
S3	1	5
S4	0	5
S4	1	8
```

Set response **Y**, grouping **Subject** and fixed numeric predictor **Visit**. Leave the optional visit role empty. Keep both intercepts enabled and select **Large-sample normal** for the ordinary model-based comparison. The intercept is 3 and the Visit coefficient is 2. REML gives G variance 4, R variance 2/3 and ordinary variance 1/3 for the Visit coefficient. Under ML those three values are 3, 1/2 and 1/4. The REML deviations for S1–S4 are −30/13, −6/13, 6/13 and 30/13. Add each subject's deviation to its marginal fitted values to obtain the conditional fitted values.

For the REML example, enable **Random effects** and run. Choose **Fitted
values and residuals by worksheet row**. S1 at visit 0 has marginal fit 3 and
conditional fit 9/13. Observed minus fitted gives marginal residual −2 and
conditional residual 4/13. Select the subject table to inspect the BLUPs,
then select a destination, inspect it and confirm the write. The
[post-fit R control](../assets/data/post-fit-worked.R) and
[post-fit Python control](../assets/data/post-fit-worked.py) calculate these
values for all eight rows.

### Treatment worked example

Download and run either worked example with the `--tsv` argument. Paste the resulting table, including its headers, into the worksheet. The example contains intentional exclusions with missing values and a response error.

- [R worked example](../assets/data/lmm-worked.R) uses `nlme`.
- [Python worked example](../assets/data/lmm-worked.py) uses NumPy and SciPy.

Set response **Response_num**, grouping **ID**, and leave the optional visit blank. Add **Male_binary**, **Hematocrit_num** and **Treatment** as fixed predictors. Mark **Treatment** as categorical, select **Validate**, then choose the displayed **control** level as the reference. The other levels are **G1_2uM**, **G1_10uM**, **G2_2uM** and **G2_10uM**. Keep both intercepts on. Select **Large-sample normal** with either ML or REML to compare ordinary estimates and covariance with the scripts. With no arguments the scripts print both fits. The model notation is `Response_num ~ Male_binary + Hematocrit_num + Treatment + (1 | ID)`. Enter the fixed effects using the editor and select the random intercept and grouping separately.

## Windows ribbon workflow

In Excel ribbon:

**BESH Stat NG → Analyse → Regression → Linear Mixed Models (LMM)**

A typical ribbon analysis has this workflow:

1. Arrange the data in long format.
2. Select the continuous response variable.
3. Select the subject, cluster, or grouping identifier.
4. Select a visit/time/order variable if the selected residual covariance structure needs one.
5. Build the fixed-effect model using continuous predictors, categorical factors, polynomials, and interactions.
6. Build the random-effect model using a random intercept, random slopes, multiple random effects, or random-effect interactions.
7. Choose the G-side random-effects covariance structure.
8. Choose the R-side residual covariance structure, usually starting with identity residual covariance.
9. Choose the estimation method, fixed-effect inference method, and convergence options.
10. Select output tables such as covariance matrices, random effects, fitted values, residuals, diagnostics, and trace output.
11. Review convergence, fixed effects, Type III tests, covariance parameters, random effects, residuals, and fit statistics.

The detailed step-by-step dialog guide is available in [Excel ribbon workflow](lmm/user-interface.md).

---

## Recommended starting settings

The best model depends on the design and scientific question, but the following settings are often a practical starting point.

| Setting | Common starting choice | Why |
|---|---|---|
| Estimation method | REML | Common default for estimating variance components and for small-sample fixed-effect inference. |
| Inference method | Kenward–Roger, where available | Adjusts fixed-effect covariance and supplies denominator degrees of freedom for available tests. |
| G-side random covariance | Random Intercept, Random Intercept + Slope, or Variance Components | Start with a structure that matches the random-effect design without over-parameterizing the covariance matrix. |
| R-side residual covariance | Identity | Random effects often explain much of the within-subject dependence; add residual covariance only when needed. |
| Optimizer | Average-information / Fisher-scoring default | Efficient starting point for standard mixed-model fits. |
| Random-effect output | Off for large analyses unless needed | Subject-level random-effect output can be large when many subjects or clusters are present. |
| Diagnostics | On | Convergence and fit diagnostics should be reviewed before reporting results. |

For model comparison involving different fixed-effect terms, use care when comparing ML and REML fits. ML is commonly used when comparing fixed-effect models with different fixed-effect design matrices. REML is commonly used for final variance-component estimation and for comparing covariance structures under the same fixed-effect model.

---

## Random-effect choices

The random-effect part of the model should match the design and the scientific question.

| Random-effect pattern | Interpretation | Example |
|---|---|---|
| Random intercept | Each subject or cluster has its own baseline level. | `(1 | Subject)` style model. |
| Random slope | Each subject or cluster has its own slope for a predictor. | Subject-specific time slopes. |
| Random intercept + slope | Subjects differ in both baseline level and time trend. | Longitudinal trajectory model. |
| Multiple random effects | More than one subject-specific deviation is modeled. | Random slopes for time and difficulty. |
| Random-effect interaction | Subject-specific deviation for an interaction term. | Random time-by-difficulty interaction. |

A random-effect term consumes data support. Rich random-effect designs may improve realism but can also increase convergence difficulty and produce unstable covariance estimates when the number of subjects is small or the random-effect design is sparse.

---

## G-side random-effects covariance structures

The G-side covariance structure describes how the random effects are allowed to vary and covary.

| Structure | Use it when |
|---|---|
| Random Intercept | The random-effect design contains only a random intercept. |
| Random Intercept + Slope | The random-effect design contains a random intercept and one random slope, with their covariance estimated. |
| Identity | Random effects are independent and share one common variance. |
| Variance Components (VC/Diag) | Random effects are independent but each has its own variance. This is often a stable default for multiple random effects. |
| Compound Symmetry (CS) | Random effects share a common variance and common correlation. |
| Heterogeneous Compound Symmetry (CSH) | Random effects have separate variances but a common correlation. |
| Autoregressive (AR1) | Ordered random effects share one variance and have correlations that decay by random-effect column lag. |
| Heterogeneous Autoregressive (ARH1) | Ordered random effects have separate variances and AR(1)-style correlation. |
| Toeplitz (TOEP) | Ordered random effects share one variance and have a separate correlation for each lag. |
| Heterogeneous Toeplitz (TOEPH) | Ordered random effects have separate variances and separate lag correlations. |
| Unstructured Random Effects | Every random-effect variance and covariance is estimated. |

For G-side AR(1), ARH(1), Toeplitz, and heterogeneous Toeplitz structures, the lag order is the **order of the random-effect design columns**, not the visit/time variable. These structures are most meaningful when the random-effect columns themselves have a natural order.

For more detail, see [Random effects and covariance structures](lmm/random-effects-and-covariance.md).

---

## R-side residual covariance structures

The R-side residual covariance structure describes residual correlation after fixed and random effects have been included. The default is identity residual covariance.

| Structure | Use it when |
|---|---|
| Identity | Residuals have a common variance and are independent after random effects. |
| Diagonal Heterogeneous | Residual variances differ by visit/order, with zero residual covariance. |
| Compound Symmetry | Residuals have common variance and common covariance. |
| Heterogeneous CS | Residual variances differ by visit/order, with common residual correlation. |
| AR(1) | Residual correlation decreases with visit/order lag. |
| Heterogeneous AR(1) | Residual variances differ by visit/order, with AR(1)-style correlation. |
| Toeplitz (TOEP) | Residual correlation depends on visit/order lag but does not have to follow a single AR(1) decay. |
| Heterogeneous Toeplitz (TOEPH) | Residual variances differ by visit/order and residual correlations are lag-specific. |
| Unstructured | Every residual variance and covariance across visits is estimated. |

Visit-indexed residual structures require a meaningful visit/time/order variable. Identity and compound-symmetry residual covariance do not require a visit variable.

---

## Main outputs

The LMM output workbook is designed to support model interpretation, review, and reproducibility.

| Output area | What it tells you |
|---|---|
| Model information | Variables, data counts, estimation method, inference method, G-side structure, R-side structure, and options used. |
| Fixed effects | Coefficient estimates, standard errors, test statistics, confidence intervals, p-values, and denominator degrees of freedom where applicable. |
| Type III tests | Term-level fixed-effect tests for main effects and interactions. |
| Covariance parameters | Estimated G-side and R-side variance/covariance/correlation parameters. |
| G covariance and G correlation matrices | Estimated covariance/correlation among random effects. |
| R covariance and R correlation matrices | Estimated residual covariance/correlation pattern. |
| Random effects | Subject- or cluster-specific random-effect estimates. |
| Fit statistics | Log-likelihood, information criteria, and related model-fit summaries. |
| Fitted values and residuals | Row-level predictions and residuals for diagnostics and export. |
| Diagnostics and trace output | Convergence messages, iteration behavior, and numerical diagnostic information when requested. |

**Fitted marginal** is the fixed-effect mean \(X\hat\beta\), and **Residual** is \(y-X\hat\beta\). Subject-specific BLUPs belong to the separate random-effects output. The Data-sheet columns do not add \(Z\hat b\) or report the conditional residual \(y-X\hat\beta-Z\hat b\).

For detailed interpretation of every output block, see [Options and output reference](lmm/options-and-output.md).

---

## Worksheet-function workflow

Users who prefer reproducible worksheet formulas can use the `BESH.REGR.LMM_*` function family. The usual pattern is:

1. fit the model and return a reusable handle with `BESH.REGR.LMM_FIT`;
2. extract coefficient, Type III, covariance, fit-statistic, random-effect, fitted-value, or residual tables from that handle;
3. optionally drop the handle when it is no longer needed.

Common extractor functions include:

| Function | Purpose |
|---|---|
| `BESH.REGR.LMM_RESULTS` | Return all standard result tables. |
| `BESH.REGR.LMM_COEF` | Return the fixed-effects coefficient table. |
| `BESH.REGR.LMM_TYPE3` | Return Type III fixed-effect tests. |
| `BESH.REGR.LMM_COVPARMS` | Return covariance-parameter output. |
| `BESH.REGR.LMM_G_COV` / `BESH.REGR.LMM_G_CORR` | Return G-side covariance or correlation matrices. |
| `BESH.REGR.LMM_R_COV` / `BESH.REGR.LMM_R_CORR` | Return R-side covariance or correlation matrices. |
| `BESH.REGR.LMM_RANEF` | Return subject- or cluster-level random-effect estimates. |
| `BESH.REGR.LMM_FITSTATS` | Return fit statistics. |
| `BESH.REGR.LMM_FITTED` / `BESH.REGR.LMM_RESID` | Return row-level fitted values or residuals. |
| `BESH.REGR.LMM_DROP` / `BESH.REGR.LMM_CLEAR_ALL` | Remove one handle or clear all cached LMM handles. |

The method-oriented worksheet guide is in [Worksheet functions](lmm/worksheet-functions.md). The generated syntax reference starts at [BESH.REGR.LMM_FIT](../udf/regression-models.md#beshregrlmm_fit).

The **Row** column returned by `BESH.REGR.LMM_FITTED` and `BESH.REGR.LMM_RESID` remains the one-based position among retained valid fit rows (`1..n`). It is distinct from the physical source **Row ID** shown on the ribbon output's Data sheet; worksheet-function labels and shapes are unchanged.

---

## How this documentation is organized

The LMM documentation is split into focused pages so that practical users can start with the dialog workflow while advanced users can review the model definition, covariance structures, and implementation details.

| Page | Audience | Use it for |
|---|---|---|
| [Concepts and use cases](lmm/concepts-and-use-cases.md) | All users | Understanding what LMM is, when it is useful, and how the data should be arranged. |
| [Model and mathematics](lmm/model-and-mathematics.md) | Statistical users | Formal model notation, likelihood, ML/REML, covariance structures, and fixed-effect inference. |
| [Excel ribbon workflow](lmm/user-interface.md) | Practical users | Running LMM from the dialog and understanding the main control groups. |
| [Options and output reference](lmm/options-and-output.md) | All users | Choosing options and interpreting output tables, warnings, and diagnostics. |
| [Random effects and covariance structures](lmm/random-effects-and-covariance.md) | Statistical and applied users | Choosing random-effect terms, G-side covariance, and optional R-side covariance. |
| [Worksheet functions](lmm/worksheet-functions.md) | Excel power users | Building reproducible LMM analyses with worksheet formulas. |
| [Implementation details](lmm/implementation-details.md) | Advanced users | Understanding numerical behavior, convergence safeguards, and reproducibility notes. |
| [Comparison with other software](lmm/software-comparison.md) | Validation users | Aligning BESH Stat NG output with R, SAS-style, and other mixed-model workflows. |
| [Examples and interpretation](lmm/examples.md) | Practical users | Worked examples and interpretation templates. |

Recommended reading paths:

- **New practical users:** start with [Concepts and use cases](lmm/concepts-and-use-cases.md), then [Excel ribbon workflow](lmm/user-interface.md), then [Examples and interpretation](lmm/examples.md).
- **Statisticians and reviewers:** read [Model and mathematics](lmm/model-and-mathematics.md), [Random effects and covariance structures](lmm/random-effects-and-covariance.md), and [Options and output reference](lmm/options-and-output.md).
- **Validation and reproducibility users:** read [Implementation details](lmm/implementation-details.md) and [Comparison with other software](lmm/software-comparison.md).
- **Worksheet users:** read [Worksheet functions](lmm/worksheet-functions.md) and the generated [Regression Models UDF reference](../udf/regression-models.md#beshregrlmm_fit).

---

## Relationship to related methods

| Method | Main target | How it differs from LMM |
|---|---|---|
| Ordinary linear regression | Independent continuous outcomes | Does not include random effects or within-cluster covariance. |
| [Mixed Models for Repeated Measures (MMRM)](mixed-models-for-repeated-measures-mmrm.md) | Marginal repeated-measures means and contrasts | Models the repeated-measures covariance directly and does not require user-specified random effects. |
| [Generalized Estimating Equations (GEE)](generalized-estimating-equations-gee.md) | Marginal models for correlated outcomes | Uses working correlation and robust inference rather than likelihood-based random effects. |
| [Generalized Linear Models (GLM)](generalized-linear-models-glm.md) | Independent normal or non-normal outcomes | Does not model subject- or cluster-specific random effects. |
| Repeated-measures ANOVA | Balanced repeated continuous outcomes | Usually has more restrictive assumptions and less flexible covariance handling. |

LMM and MMRM can both be used for continuous repeated-measures data, but they target different modeling strategies. LMM introduces subject- or cluster-specific random effects. MMRM focuses on marginal repeated-measures covariance and is often used when the primary target is adjusted visit-specific means and planned contrasts.

---

## Before reporting an LMM result

Before using LMM output in a report, check that:

- the data are in long format or otherwise aligned so each row represents one observation;
- the response is continuous and measured on a comparable scale across rows;
- the subject or cluster identifier correctly defines the random-effect grouping unit;
- fixed effects and random effects match the scientific question;
- categorical variables and reference levels are interpreted as intended;
- the random-effect covariance structure is supported by the number of subjects and the random-effect design;
- any visit-indexed residual covariance structure uses a meaningful visit/time/order variable;
- the selected ML/REML and inference methods match the analysis objective;
- convergence diagnostics and warnings have been reviewed;
- covariance matrices are positive definite or otherwise scientifically interpretable;
- fitted values, residuals, and influential observations have been checked;
- random-effect estimates are interpreted as model-based conditional estimates, not as directly observed subject effects.

---

## Further reading

For selected English-language books and articles on random-effects modeling, longitudinal LMMs, mixed-model computation, and Kenward-Roger-style small-sample inference, see [Model and mathematics: References and further reading](lmm/model-and-mathematics.md#17-references-and-further-reading).

## See also

- [Concepts and use cases](lmm/concepts-and-use-cases.md)
- [Model and mathematics](lmm/model-and-mathematics.md)
- [Excel ribbon workflow](lmm/user-interface.md)
- [Options and output reference](lmm/options-and-output.md)
- [Random effects and covariance structures](lmm/random-effects-and-covariance.md)
- [Worksheet functions](lmm/worksheet-functions.md)
- [Mixed Models for Repeated Measures (MMRM)](mixed-models-for-repeated-measures-mmrm.md)
- [Regression formula syntax](../udf/regression-formula-syntax.md)

## Windows column selection — Subject, response and design roles

Selected subject, response, fixed/random-effect roles retain physical worksheet rows. Whole columns with headers in row 1 and required data through row 7 are acquired through row 7 before the existing model admission policy applies. A later active-sheet switch does not substitute another source.

See [whole-column selection, headers, size limits and output anchors](../data-selection.md#whole-columns-in-windows-dialogs). Native Excel selection/placement remains an owner check.

## Scientific reconciliation and fit lifecycle

The shared engine recognizes zero-based and one-based contiguous positional row identities when returning fitted values and residuals. Default worksheet input therefore remains associated with its retained input rows despite subject/block computation order. Sparse physical IDs retain legacy block-order fallback; Common mapping sidecars and GUI writers must be checked separately. No LMM objective, covariance, inference, optimizer, row-admission or model domain is changed. See the MMRM implementation notes for the exact positional/fallback boundary; native GUI alignment with gapped worksheet IDs remains unverified.
