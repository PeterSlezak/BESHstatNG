# Generalized Estimating Equations (GEE)

In Office, the background worker computes a single GEE fit on the admitted cohort. Changing Output reprojects the completed tables. Changing Input requires acquisition from the original selection and a new fit. Review both worksheet disclosures when both limits bind. See [Global Settings](../global-settings.md#cell-limits).

**Includes:** Families: Gaussian, Binomial, Poisson, Negative Binomial, Gamma, Covariance structures: Independence, Exchangeable, Autoregressive, Toeplitz, Unstructured, SE types: Robust, Naive, Bias-reduced, categorical factors, polynomial terms, continuous and categorical-factor interactions, optional starting values, and—for Binomial models—optional classifier reporting (confusion matrix, threshold table, calibration table/plot, Brier score, ROC tables and ROC plot).  
**Purpose:** Fit marginal models for correlated/clustered data using GEE with selectable working correlation, including marginal-probability reporting for fitted binary Binomial models.

---

## Overview

When an Office input limit cuts through a worksheet row, a partial model observation is excluded. A reduced selection can also shorten cluster histories. Compare fits using the same retained observations, including weights, offsets and visit order. The Output setting changes the published report positions. See [Cell limits](../global-settings.md#cell-limits) for a worked count.

Independent comparisons must match retained rows, offsets, response coding, family/link, association/time, scale/df, covariance and termination. For a case-weighted comparison, match the actual score operator as well as weights. geepack and statsmodels do not implement every weighted convention identically. Package defaults, elapsed-time AR in place of visit-position AR, or a converged reference for an interrupted fit are different methods. A calculation conditional on captured coefficients/correlation verifies fields at that state; it does not independently refit the association model. The original workflow captures remain NOT_GOLDEN observations. See the [implementation notes](../implementation-notes.md#gee-fit-state-and-reference-scope) for evidence limits.


Generalized Estimating Equations (GEE) extend generalized linear models to data where observations are **correlated within clusters** (subjects, sites, families, etc.). GEE focuses on the **marginal mean model** and uses a **working correlation matrix** to improve efficiency while retaining consistent regression estimates when the mean model is correctly specified.

Let cluster \(i=1,\dots,m\) have observations \(j=1,\dots,n_i\). Define:

- response \(y_{ij}\)
- covariate row vector \(\mathbf{x}_{ij}\in\mathbb{R}^p\) (including one automatic intercept only when requested)
- linear predictor \(\eta_{ij}=\mathbf{x}_{ij}^\top\bf \beta + o_{ij}\) (offset \(o_{ij}\) optional)
- mean \(\mu_{ij}=g^{-1}(\eta_{ij})\)

The working covariance for cluster \(i\) is

\[
\mathbf{V}_i = \phi\,\mathbf{A}_i^{1/2}\,\mathbf{R}(\bf \alpha)\,\mathbf{A}_i^{1/2},
\qquad
\mathbf{A}_i=\mathrm{diag}\{V(\mu_{i1}),\dots,V(\mu_{in_i})\},
\]

where:

- \(V(\mu)\) is the family variance function
- \(\phi\) is a scale/dispersion parameter
- \(\mathbf{R}(\bf \alpha)\) is a **working correlation** (Independence / Exchangeable / AR(1) / Toeplitz / Unstructured)

All implemented families, links, and correlation-structure mathematics are documented separately in: **[GLM/GEE families, links, and working correlation structures](family-link-covmat.md)**

---

## User interface

### Select Variables

![GEE - select variables](../assets/images/034gee/034gee_input1.png)

1. **Dependent Variable (Outcome)**: response \(y\).
2. **Offset** (optional): a known additive term \(o_{ij}\) in \(\eta_{ij}\).  
   For log-link count models this is typically \(\log(\text{exposure})\).
3. **Weights** (optional): observation case weights for the supported weighted structures below; the fitted equations use positive weights and exclude zero-weight rows.
4. **Cluster ID**: subject/cluster identifier. The current Windows GUI import uses the default numeric-data filter: nonnumeric cluster labels can cause rows to be excluded. Use numeric cluster codes and check the retained observations. This limitation is unchanged by the portable workflow extraction.
5. **Within Cluster Ordering**: the visit/time/order variable. The importer sorts retained observations by Cluster ID and then this variable. If omitted, it sorts by Cluster ID and original source Row ID before Core assigns synthetic sequential positions within each cluster. All selected roles move with the observation.
6. **Predictor Variable(s)**: covariates in the linear predictor.

!!! note "Within-cluster ordering"
    The Windows importer supplies sorted data to Core. Equal time values retain the existing sort's tie behavior; a stable tie order is not guaranteed. Explicit visit labels help interpret the working-correlation matrix, but the current AR(1) fit uses adjacent within-cluster positions, not a continuous-time correlation based on numeric visit gaps. Irregular gaps therefore do not create a continuous-time model.

### Observation weights and effective rows

Select the actual weight variable to fit deterministic **observation case weights**. Omitted or all-one weights preserve the default unweighted fit. Positive fractional and unequal weights enter the estimating equations once; these are neither replicated independent observations, analytic inverse variances nor complex-survey/IPW inference. Zero-weight rows are excluded before the effective categorical design and clusters are built. Missing weights follow explicit missing-row handling; negative, nonfinite, mismatched and all-zero weights are invalid. The report distinguishes admitted rows, effective rows, independent clusters and sum of weights. A cluster with no effective rows does not remain an independent cluster.

| Weights | Working structure | Availability |
|---|---|---|
| Effective positive weights all one after zero exclusion | Existing Independence, Exchangeable, AR(1), Toeplitz, Unstructured | Existing qualified conventions; optional intercept uses the actual design |
| Positive nonunit | Independence | Right-multiplied case-weight score; model-based, robust and leverage-adjusted covariance subject to rank/solve availability |
| Positive nonunit | Exchangeable | Right-weight score and safeguarded joint solver; model-based, robust and leverage-adjusted fields subject to current root, rank, solve and resource availability |
| Positive nonunit | AR(1), Toeplitz, Unstructured | Implemented per-structure weighted score and coupled solver; defined axes, repair, domain refusals and numerical/resource availability below |

The prospective correction remains in progress for software-owner review. Focused managed and independent checks support the stated Independence/Exchangeable fields and root routes; weighted AR(1), Toeplitz and Unstructured use the frozen per-structure time/pair/matrix law. Reference coverage remains field-specific and implementation does not guarantee that every request certifies a root or all inference. This table describes current availability, without certifying every family/link/correlation request or changing historical reference and native qualifications.

The weighted score is `sum Dᵀ V0⁻¹ W (y−mu)=0`, with unscaled `V0=A½ R A½`. Its bread can be nonsymmetric. Robust covariance uses an inverse transpose on the right. Weighted model-based covariance assumes actual residual covariance `phi*V0`, rather than treating weights as inverse variances. Bias reduction solves the general leverage residual system; a singular or unreliable system makes that inference unavailable. No covariance is manufactured by a ridge or arbitrary clamping. See the implementation contract for the derivation and reference limits.

The fitted GEE forces Pearson scale for every family, including Binomial, Poisson and fixed-dispersion NB2. Weighted Pearson scale divides `sum(w*r²/A)` by `sum(w)`, with the existing `UseP` multiplier `n/(n−p)` when selected. `EstimateScale(False)` and residual-specific scale can instead use 1 for fixed-family/no-scale requests; that is a different route and does not change the fitted covariance scale. The normalized Exchangeable moment uses `sqrt(w_j*w_k)` per observation pair and its actual normalization; effective rows and parameter count govern finite-count corrections. Global weight rescaling preserves the fitted mean and these normalized covariance/scale definitions, while changing weighted quasi-likelihood.

This rescaling property applies within the nonunit-weight convention. If a rescaling makes every effective weight exactly one, the preserved legacy route applies, including its existing stopping, time and correlation-repair conventions. Do not infer identical computed results or identical time/repair semantics across that boundary. Original-weight QL still changes with the weight scale.

Weighted Exchangeable fitting first follows the specified weighted Independence initialization and rho=0, or a valid explicit coefficient start and rho=0. A certified primary root is retained. If the primary route encounters a classified numerical failure or does not certify the current score and raw association moment within its bounded primary budget, a safeguarded coupled mean/association solver may use the remaining requested iteration budget. It tries declared deterministic seeds in order and stops at the first certified root; it does not select a root by quasi-likelihood or closeness to a reference value. The primary route uses at most 128 mean-step attempts; all routes share the existing requested maximum plus one attempt. A small limit can therefore leave no fallback budget. The default maximum remains 20. Inspect the reported route, stopping reason, score/moment residuals and availability; budget exhaustion is nonconvergence, not proof that no mathematical solution exists.

Some nonlinear weighted equations have multiple valid roots. For one independently checked Gaussian–Inverse Exchangeable input, both beta `(-0.08359121780255, 0.46671377000556)`, rho `-0.39615577466230`, and beta `(0.03701924690220, 0.36496924737064)`, rho `0.97275475141243`, satisfy the equations. The elected primary start reaches the latter; a specified coefficient start can reach the former. Current-root convergence does not prove uniqueness. Changing starts can change estimates and inference; the reported route must accompany a comparison.

Automatic initialization has a separate bounded independence-reference stage. Its nonunit-weight primary uses at most 128 scoring attempts; only a failed or uncertified primary permits strict score-Jacobian fallback with the remaining reference controls. Weighted Exchangeable caps its auxiliary GLM seed Maxiter at 383 and reference attempts at 384, separately from the main 128-primary/four 64-attempt fallback allowance. Lower requested limits remain effective; weighted Independence keeps its existing requested reference allowance. A failed or cancelled seed/reference stage exposes no trial predictions or covariance because no main GEE point has yet been accepted. An accepted main fit retains its established partial-output policy.

For nonunit automatic starts above 2,048 effective rows, the fitted design and weighted Independence reference use a GEE-only nondense candidate route, bypassing an inherited auxiliary-GLM n-by-n offset temporary larger than 32 MiB per array. Ordinary GLM and omitted/unit requests are unchanged. Rowwise/constant family starting-mean transforms and then beta0/offset are declared candidates, not certified fits; offset enters once and the stationary reference still needs its numerical certificate. A valid explicit nonunit coefficient start bypasses the unused reference and remains the selected main start. Unavailable initialization is not a proof of mathematical infeasibility.

For weighted Sqrt/Power fits, supplied and trial linear predictors must stay in the inherited stable positive-eta derivative branch; Gaussian Power(1) retains its real-valued identity behavior. Inverse keeps its positive-eta numerical qualification. An explicit branch-unavailable message does not prove that the mathematical mean model has no solution.

Weighted QL is the sum of weighted family quasi-likelihood contributions. Weighted QIC/QICu are explicitly unavailable until a matching comparison law is qualified; they are not computed from an unweighted auxiliary fit. Compare QL only for the same retained rows, weights, family primitive/additive constants and scale convention. Default unweighted QL/QIC/QICu keep their established definitions.

The weighted leverage adjustment evaluates the same general `(I−H_i)a_i=r_i` law stably using `t_i=(sum other-cluster B_j)⁻¹ K_i r_i` and `a_i=r_i+D_i t_i`, then forms its scaled influence Gram covariance. General leverage and other-cluster solve guards, including the reconstructed residual check, still determine availability. It remains unavailable for any cluster larger than 1,024 effective rows. Two tested nonconverged Binomial–Log predictor-only Exchangeable states have unavailable MD because that reconstructed residual check fails; their finite raw model/robust covariance does not certify MD or convergence. Raw robust/model covariance remains separately retrievable after a later failed leverage correction. Positive weights that underflow after computational normalization, nonfinite totals/fields, rank deficiency and unreliable solves produce explicit numerical unavailability. These are resource/conditioning limits, not a frequency-weight interpretation or arbitrary covariance repair.

Raw response, Pearson, deviance and working residuals are unweighted by default. The explicit Core weighted residual projection applies `sqrt(w)` once to the relevant residuals; scale is a separate option. Classification evaluation weights have a separate descriptive role. Profile/contrast combination weights are not observation case weights.

For a hand-checkable intercept-only Independence example, use responses `1,3,3,1,4,6,6,4`, four two-row clusters and weights `1,1,1,1,8,8,8,8`. The fitted intercept is `14/3`, weighted Pearson scale is `17/9` with `UseP=False`, and weighted QL is `−34`. Robust variance is `64/729`; the stated model covariance under `Sigma=phi*V0` is `1105/2916`, and the leverage-adjusted variance is `12448/65025`. Omitted weights retain intercept `3.5` and the established unweighted outputs. Package model-based variances can differ because their weight/variance assumptions differ; coefficient agreement alone does not qualify every field.

### Weighted working-correlation axes and availability

AR(1) uses adjacent effective observed positions, with correlation `rho^abs(j-k)`. Numeric time labels, gaps and repeats do not change that geometry. Missing/zero exclusions compress the observed axis; this is not elapsed-time or planned-wave correlation. WCORR labels are `position=1`, `position=2`, and so on. GUI/UDF import sorts cluster/time before fitting, while direct Core/Common retains setter occurrence. All-singleton data have identity blocks and explicitly unidentified association.

Toeplitz uses lag between global sorted distinct effective label slots; Unstructured uses those label pairs. Numeric gaps are not elapsed-time distances, and globally absent planned labels are not reserved. Without time, synthesized within-cluster positions provide the labels. WCORR retains `t=<label>` axes. Raw Toeplitz/Unstructured moments and effective working matrices differ when the documented minimal identity shrink is needed. Mean updates and covariance use the effective matrix; diagnostics expose both stages and the repair/conditioning qualification.

**Rejected before fitting:** repeated mapped labels within one weighted Toeplitz/Unstructured cluster; a required Unstructured pair with no observations or zero UseP denominator; or a Toeplitz lag without a usable pair cell. Repeated labels across clusters are valid. Toeplitz omits zero-denominator cells from both numerator and denominator; sparse positive cells below the parameter count retain the existing uncorrected fallback with a warning. A missing cell may be supported by another cell at the same lag, but Unstructured does not invent a missing pair correlation.

Resource limits are also explicit: total mean-plus-association unknowns at most 128, Toeplitz/Unstructured global slots at most 128, and their physical within-cluster pair count at most 2^20. All constraints apply together. The bounded coupled primary/fallback uses at most 256 main attempts within the requested controls, with a separate bounded seed/reference stage. A deterministic arithmetic-size work proxy is not a native timing or total-cost claim. No certificate before the budget ends means nonconvergence/unavailability. Dense AR WCORR output above 1,024 positions is unavailable while other valid analytic fit fields remain usable; this is separate from the existing MD cluster bound. Scientific coverage and availability remain specific to the tested inputs/fields and the current fit; software-owner review and native retesting remain separate.

An exact Gaussian–Identity request still uncertified after all four declared coupled routes can additionally eliminate its conditional mean exactly for each association candidate, then solve the same raw moment equations. Zero association and the last accepted association are the declared seeds. This route uses only remaining shared controls and still requires the original full score/moment/scaled-Jacobian certificate; it cannot replace an already certified primary, use QL to select a root, or retry cancellation/interruption. Its actual use and termination are visible in diagnostics.

### Optional intercept

The **Intercept** checkbox controls the fitted design. On adds one automatic constant column; off fits only expanded predictors. Intercept-only is valid on; off with no predictors is rejected. An explicitly supplied constant predictor remains a predictor, with rank/availability checked. The coefficient names, starts, covariance dimensions, prediction and contrast axes all follow the actual fitted columns. Categorical no-intercept designs retain full coding where required and prediction reuses fitted levels.

In `BESH.REGR.GEE_FIT`, use the existing formula argument with `0 + A` or `A - 1` in relative addressing for predictor-only fitting; default formula requests retain the intercept. Names addressing retains its existing quoted-name syntax, for example `0 + 'x'`. No worksheet argument or export has been added. An R reference uses `y ~ x - 1`; Python's array API receives the explicit predictor-only design `X = data[["x"]].to_numpy()` without adding a constant. Correlated geepack weighting uses a different operator, so it is not automatically a numerical oracle for this fit.

The original admission summary is captured after required-value acquisition and before zero-weight filtering/design expansion. It reports original admitted observations, effective observations/clusters, zero-weight exclusions and the sum of effective case weights. Excluded source IDs remain separate from the retained fitted/residual axes. Core also reports its explicitly named setter input and effective stages: a host can admit nine rows, exclude one zero-weight row, then pass eight rows to Core. Core then reports setter input eight and zero exclusions by that setter, while the original summary correctly reports nine and one. These describe different stages; Core does not reconstruct upstream rows from an eight-row input.

`BESH.REGR.GEE_TESTS` exposes the retained original-admission summary and actual Core diagnostics. `BESH.REGR.GEE_SUMMARY` keeps its eight coefficient columns and parameter rows, then appends rows labelled `GEE diagnostic` for nonunit weights, predictor-only fits, zero-weight exclusions, nonconvergence or unavailable/rank-qualified inference. The diagnostic message occupies the second column; the remaining cells are empty. These rows are not coefficients. Zero exclusions remain visible when all remaining weights are one and the intercept is on. Ordinary converged omitted/unit-weight intercept-on fits without exclusions and with available full-rank inference retain the original table shape. Ordinary Windows output includes the same admission/fit diagnostics in its prepared legacy table; native visibility still requires the owner matching-XLL retest.

An unavailable field or unsupported request is reported explicitly. Weighted AR(1), Toeplitz and Unstructured share the stated case-weight score while retaining their separate association/time laws; the table does not certify every root, field or request.

### Build Model

![GEE - build model](../assets/images/034gee/034gee_input2.png)

- **Add >>** adds the selected variable(s) as continuous main effects.
- **Add as Categorical Factor >>** marks the selected variable(s) as categorical main effects. GEE uses reference coding with the intercept and full coding where required without it; interactions use the fitted expanded columns. Check rank when combining several factors or full interactions.
- **Poly >>** creates polynomial terms for the selected variable(s). The degree is taken from the numeric box next to the button.
- **2-way Interactions >>** creates all pairwise interactions among the currently selected variables.
- **Custom Interaction >>** creates one multi-way interaction term spanning all currently selected variables.
- **Intercept** follows the checkbox; starts must match the effective expanded coefficient count.
- **Initial parameter values** (optional):
  - If provided, they are used as the starting \(\bf \beta^{(0)}\).
  - The number of supplied values must match the number of **expanded** GEE mean-model coefficients, including the automatic intercept only when enabled.
  - If omitted, the current independent mean/reference route uses the actual design, weights and offsets; an auxiliary GLM can supply a candidate, while large nonunit requests use the bounded nondense route described above.

!!! note "Starting values and the QIC reference fit"
    Omitted/unit-weight fits retain the independence reference needed by the existing QIC definition. Nonunit automatic fits use the independent mean initialization with the same effective design, weights and offsets; they do not initialize weighted QIC from it. A valid explicit nonunit coefficient vector is used directly without an unused reference prerequisite, and is not replaced by automatic coefficients. An unresolved independence mean/reference has an explicit unavailable/failure diagnostic. Some family/link paths have a separate stationary independence-equation fallback; this does not guarantee that every request or start will converge.

Current limitations:

- Polynomial terms are supported only for **continuous** predictors.
- Interaction terms support **continuous × continuous**, **categorical × continuous**, and **categorical × categorical** combinations.
- Polynomial subterms inside interactions are not supported; create polynomial main effects separately when needed.

!!! note
    The **Selected Effects** list shows the authored terms, while the fitted coefficient table may contain more columns after expansion (for example, one coefficient per non-reference factor level).

### Options

For most families, the options page looks as follows:

![GEE - options](../assets/images/034gee/034gee_options.png)

When **Family = Binomial**, the page exposes the additional **Perform Classification** block:

![GEE - options for Binomial family](../assets/images/034gee/034gee_options_binomial.png)

**Convergence options**

- **Convergence Criterion** \(\varepsilon\): tolerance for the parameter-change convergence test.
- **Max. Iterations**: maximum number of GEE iterations.
- **Trace Execution**: the checkbox is retained, but the current GEE run does not assign it to a per-model tracing switch. Diagnostic logging follows the existing Core logger configuration.
- **Iterations Details**: outputs a per-iteration table of coefficients and the convergence statistic.
- **Compute Residuals**: appends GLM-style residuals (raw, Pearson, deviance, etc.) to the **Data** worksheet after Prediction. The model tables are written to **GEE**, with optional **GEE Classification** results and charts.
- **Alpha**: two-sided significance level used for Wald confidence intervals. Default: **0.05** (95% confidence interval).

!!! note "Repeated fits, termination and covariance ownership"
    Each admitted fit resets convergence, lazy bias-reduced covariance and other derived caches. A previously converged fit cannot certify an interrupted, cancelled or failed retry. Interruption after a real GEE iteration returns the latest accepted parameters with nonconverged status; cancellation throws. Covariance and residual getters cannot expose a previous generation. Current raw/naive covariance may be available after the covariance stage even when a later bias correction fails; full-rank robust joint inference still requires completed current covariance publication, convergence, sufficient clusters, full cluster-score rank and a finite robust matrix. Singular Mancl–DeRouen residual systems remain unavailable: no symmetrization or pseudoinverse is substituted.

    Invalid scaling, epsilon and supplied-start requests retain their explicit unchanged-state guarantees. The data setter has no transactional rollback promise: it invalidates derived results before mutating raw inputs, including a rejected replacement. Supply valid data again before retrying. Caller-owned starting vectors and working-association state are retained. The verified changed-data cases use independence; arbitrary structural changes to retained association matrices require separate investigation.

**Model specification**

- **Family**, **Link**, and **Power** (for Power link)
- **Dispersion Parameter for NB2 Family**: the NB2 dispersion \(\alpha>0\) (see `family-link-covmat.md`).
- **Covariance Structure**: Independence / Exchangeable / AR(1) / Toeplitz / Unstructured.
- **Standard Err.**:
  - **Robust** (empirical “sandwich”) — default and recommended.
  - **Naive** (model-based; uses the working correlation and estimated scale).
  - **Bias Reduced** (Mancl–DeRouen bias-corrected sandwich; see below).
- **Use the n-p correction for dispersion and correlation estimates**: applies small-sample corrections in the moment estimators used for \(\phi\) and \(\bf \alpha\).

---

## Example dataset

Download the example dataset used here: [034gee.csv](../assets/data/034gee/034gee.csv)

The dataset contains repeated counts by subject:

- `ID`: subject/cluster id
- `Visit`: within-subject visit order (0–4)
- `Count`: response (counts)
- `X1`, `Trt`, `trtx1`: predictors (`trtx1` is an interaction column kept in the example dataset for backward compatibility; the current UI can now author the interaction directly in the **Build Model** tab)
- `Ltime`: log-exposure offset
- (additional columns may be present but not used by the example model)

Residual export from the example: [034gee_residuals.csv](../assets/data/034gee/034gee_residuals.csv)

---

## Mean model

For observation \(j\) in cluster \(i\):

\[
\eta_{ij} = \mathbf{x}_{ij}^\top\bf \beta + o_{ij},\qquad
\mu_{ij} = g^{-1}(\eta_{ij}).
\]

Interpretation depends on the link:

- **Log link** (Poisson/NB2/Gamma typical): \(\mu_{ij} = \exp(\eta_{ij})\).  
  A one-unit increase in \(x_k\) multiplies the mean by \(\exp(\beta_k)\), holding other covariates and the offset fixed.
- **Logit/Probit** (Binomial): \(\beta_k\) is a marginal (population-averaged) effect on the transformed probability scale.

---

## Estimation

### Estimating equations

Define the cluster vectors:

\[
\mathbf{y}_i = (y_{i1},\dots,y_{in_i})^\top,\qquad
\bf \mu_i = (\mu_{i1},\dots,\mu_{in_i})^\top.
\]

Let \(\mathbf{X}_i\) be the \(n_i\times p\) design matrix for cluster \(i\), and define

\[
\mathbf{D}_i = \frac{\partial \bf \mu_i}{\partial \bf \beta^\top}
= \mathrm{diag}\!\left(\frac{d\mu_{i1}}{d\eta_{i1}},\dots,\frac{d\mu_{in_i}}{d\eta_{in_i}}\right)\mathbf{X}_i.
\]

For the default unweighted path (the weighted operator is specified above), the GEE score is

\[
\mathbf{U}(\bf \beta)=\sum_{i=1}^m \mathbf{D}_i^\top \mathbf{V}_i^{-1}\,(\mathbf{y}_i-\bf \mu_i),
\]

and the estimator solves \(\mathbf{U}(\hat{\bf \beta})=\mathbf{0}\).

### Iterative algorithm (Fisher scoring / Newton step)

The omitted/unit-weight route uses the following standard linearization update. Nonunit-weight scoring and coupled routes use the operators and certificates specified above:

\[
\bf \beta^{(t+1)}
=
\bf \beta^{(t)}
+
\Bigg(\sum_{i=1}^m \mathbf{D}_i^\top \mathbf{V}_i^{-1}\mathbf{D}_i\Bigg)^{-1}
\Bigg(\sum_{i=1}^m \mathbf{D}_i^\top \mathbf{V}_i^{-1}(\mathbf{y}_i-\bf \mu_i)\Bigg).
\]

At each iteration:

1. Compute \(\bf \mu_i\) from the current \(\bf \beta^{(t)}\) (including any offset).
2. Update the dependence parameters \(\bf \alpha\) for the chosen working correlation using method-of-moments estimators (see [GLM/GEE families, links, and working correlation structures](family-link-covmat.md)).
3. Repeat until convergence.

### Starting values

If initial values are not supplied, the independent mean/reference route uses the same family/link, effective design, weights and offsets. An auxiliary GLM can supply a candidate for the existing small-request route; a nonunit default request above 2,048 effective rows uses the nondense GEE-only route. The weighted reference still needs its stationary/full-rank certificate. A valid explicit nonunit start is used directly without an unused reference prerequisite. These routes do not change ordinary GLM or omitted/unit initialization.

### Convergence criterion (SAS-style parameter change)

Let \(\Delta_j^{(t)} = \big|\beta_j^{(t+1)}-\beta_j^{(t)}\big|\). For stability, the add-in uses a mixed absolute/relative rule:

\[
d_j^{(t)} =
\begin{cases}
\Delta_j^{(t)} / |\beta_j^{(t+1)}|, & |\beta_j^{(t+1)}| > 0.08,\\
\Delta_j^{(t)}, & \text{otherwise.}
\end{cases}
\qquad
d^{(t)} = \max_j d_j^{(t)}.
\]

The existing coefficient-change rule requires \(d^{(t)} < \varepsilon\) for **two successive iterations**, alongside any existing specialized-path qualification. Nonunit routes additionally need the current signed-score and association-moment certificates; a coupled route also checks its scaled Newton correction. Small coefficient change alone does not establish a weighted joint root.

!!! note
    The “Relative Parameter Values Change” reports the actual last accepted coefficient change. It is separate from association residuals and the scaled Newton certificate; inspect the route/termination diagnostics as well.

---

## Scale (dispersion) and the n-p correction

After the final iteration the add-in forces a Pearson-type fit scale for all families, including Binomial, Poisson and fixed-dispersion NB2. For omitted/unit weights the established expression is:

\[
\hat\phi = \frac{\sum_{i,j} r_{ij}^2}{n}
\quad\text{or}\quad
\hat\phi = \frac{\sum_{i,j} r_{ij}^2}{n-p}\ \ (\text{if n-p correction is enabled}),
\]

where

\[
r_{ij}=\frac{y_{ij}-\mu_{ij}}{\sqrt{V(\mu_{ij})}}.
\]

This \(\hat\phi\) is shown as **Scale** in the Model Analysis table and is used to scale the **Naive** covariance matrix.

!!! important "Poisson/Binomial/NB2 scale vs residual scaling"
    Even when a scale estimate is reported, the exported **Std Pearson Resid.** and **Std Deviance Resid.** are scaled by \(\phi=1\) for Poisson/Binomial/NB2 when the internal scale-type setting is “none” (matching common GLM conventions). This is why standardized and unstandardized residual columns can be identical in Poisson examples.

---

## Covariance matrices and standard errors

Let

\[
\mathbf{B}=\sum_{i=1}^m \mathbf{D}_i^\top \mathbf{V}_i^{-1}\mathbf{D}_i,\qquad
\mathbf{S}_i=\mathbf{D}_i^\top \mathbf{V}_i^{-1}(\mathbf{y}_i-\bf \mu_i).
\]

### Naive (model-based)

\[
\widehat{\mathrm{Var}}_{\text{naive}}(\hat{\bf \beta})
=
\hat\phi\,\mathbf{B}^{-1}.
\]

This uses the specified working correlation and the estimated scale \(\hat\phi\).

### Robust (empirical sandwich)

\[
\widehat{\mathrm{Var}}_{\text{robust}}(\hat{\bf \beta})
=
\mathbf{B}^{-1}
\Big(\sum_{i=1}^m \mathbf{S}_i\mathbf{S}_i^\top\Big)
\mathbf{B}^{-1}.
\]

This is consistent even if the working correlation is misspecified (given correct mean model), and is the default **Standard Err.** option.

### Bias Reduced (Mancl–DeRouen)

For small numbers of clusters, the sandwich variance can be downward biased. If **Bias Reduced** is selected, the add-in computes a bias-corrected sandwich estimator following Mancl & DeRouen (2001), using leverage-adjusted residuals within each cluster:

- Compute a cluster “hat” matrix \(\mathbf{H}_i\) (leverage) based on \(\mathbf{B}^{-1}\) and \(\mathbf{D}_i^\top\mathbf{V}_i^{-1}\mathbf{D}_i\).
- Form adjusted residuals \(\tilde{\mathbf{r}}_i = (\mathbf{I}-\mathbf{H}_i)^{-1}\mathbf{r}_i\).
- Recompute score-like contributions using \(\tilde{\mathbf{r}}_i\), then plug into a sandwich form.

The results sheet includes an additional **Covariance Matrix – Bias Reduced** block when this option is used.

---

## Model diagnostics

### Wald coefficient tests

For each coefficient \(\beta_k\), the add-in reports:

- **Coefficient** \(\hat\beta_k\)
- **Std. Error** \(\widehat{\mathrm{SE}}(\hat\beta_k)\) from the selected SE type
- **Z** statistic:

\[
z_k = \frac{\hat\beta_k}{\widehat{\mathrm{SE}}(\hat\beta_k)}
\]

- **P-value**: two-sided normal approximation \(2\Phi(-|z_k|)\)
- **Confidence interval at level \(1-\alpha\)**:

\[
\hat\beta_k \pm z_{1-\alpha/2}\,\widehat{\mathrm{SE}}(\hat\beta_k).
\]

In the current production UI, **Alpha** is user-selectable. The default is \(\alpha=0.05\), which gives a 95% confidence interval.

### Quasi-likelihood and QIC

The add-in reports:

- **Quasi Likelihood**: \(Q=\sum_{i,j} Q(y_{ij},\mu_{ij})\) where \(Q(\cdot)\) is the family quasi-likelihood contribution (see [GLM/GEE families, links, and working correlation structures](family-link-covmat.md)).
- **QICu** (Pan, 2001):

\[
\mathrm{QICu} = -2Q + 2p.
\]

- **QIC**:

\[
\mathrm{QIC} = -2Q + 2\,\mathrm{tr}\big(\bf \Omega_I^{-1}\,\widehat{\mathrm{Var}}_{\text{robust}}(\hat{\bf \beta})\big),
\]

where \(\bf \Omega_I\) is the **independence** covariance from the initial GLM fit used for starting values.

!!! note "Using QIC/QICu"
    - QIC can be used to compare models that differ in **mean** and **working correlation**.
    - QICu is primarily for comparing **mean structures** (covariates) when correlation structures are fixed.

---

## Residuals (export)

If **Compute Residuals** is checked, the add-in exports a residual table containing the original data columns, fitted mean (**Prediction**), and the residual types below.

### Residual types

Let \(\hat\mu_{ij}\) be the fitted mean and \(\hat\eta_{ij}\) the fitted linear predictor.

**Raw residual:**

$$
r^{\text{raw}}_{ij} = y_{ij}-\hat\mu_{ij}.
$$

**Pearson residual:**

$$
r^{\text{P}}_{ij}=\frac{y_{ij}-\hat\mu_{ij}}{\sqrt{V(\hat\mu_{ij})}}.
$$

**Std Pearson residual:**

$$
r^{\text{P,std}}_{ij}=\frac{r^{\text{P}}_{ij}}{\sqrt{\phi_{\text{res}}}}.
$$

where \(\phi_{\text{res}}\) follows the rule described in the “Poisson/Binomial/NB2 scale vs residual scaling” note above.

**Deviance residual:**

$$
r^{\text{D}}_{ij}=\mathrm{sign}(y_{ij}-\hat\mu_{ij})\sqrt{D(y_{ij},\hat\mu_{ij})}.
$$

where \(D(\cdot)\) is the family deviance contribution (see [GLM/GEE families, links, and working correlation structures](family-link-covmat.md)).

**Std Deviance residual:** \(r^{\text{D}}_{ij}/\sqrt{\phi_{\text{res}}}\).

**Working residual:**

$$
r^{\text{work}}_{ij} = \frac{y_{ij}-\hat\mu_{ij}}{d\mu/d\eta\big|_{\eta=\hat\eta_{ij}}}.
$$

### Residual output file

The residual export produced for the example is provided here: [034gee_residuals.csv](../assets/data/034gee/034gee_residuals.csv)

---

## Output worksheets

### GEE (main results)

![GEE - results](../assets/images/034gee/034gee_results1.png)

The main results sheet contains:

1. **Coefficient table** (Coefficient, SE, Z, P-value, confidence interval at the selected level).
2. **Model Analysis** block (family/link, dependence structure, SE type, counts of clusters/observations, scale, QIC/QICu/quasi-likelihood, iterations, convergence).
3. **Working Correlation Matrix**: weighted AR uses the maximum effective observed-position axis; Toeplitz/Unstructured use the global effective label axis. Unbalanced clusters use their actual positional/principal blocks. A bounded unavailable dense matrix is labelled explicitly while other valid results remain usable. Omitted/unit display conventions are unchanged.
4. **Covariance matrices**:
   - Model-based (Naive)
   - Empirical (Robust)
   - Bias Reduced (if selected)

When **Family = Binomial** and **Perform Classification** is checked, the workbook also includes a separate **GEE Classification** sheet with:

- confusion matrix / classification summary at the chosen threshold
- optional threshold-performance table
- optional calibration table
- optional Brier score table
- ROC summary tables
- ROC plot
- calibration plot

### Classification reporting for binomial GEE

For a fitted Binomial GEE, the reported class probabilities are the fitted **marginal** probabilities \(\hat p_{ij}\). Given a user-selected threshold \(c\), the add-in defines the predicted class by

\[
\hat y_{ij} =
\begin{cases}
1, & \hat p_{ij} \ge c,\\
0, & \hat p_{ij} < c.
\end{cases}
\]

The classification sheet then summarizes:

- threshold-dependent confusion counts and derived measures
- calibration of fitted marginal probabilities
- threshold-free probability error through the **Brier score**
- discrimination through the **ROC** curve and AUC-related summaries

Because GEE targets the marginal mean, these classification summaries should be interpreted as **population-averaged** rather than subject-specific.

### Additional matrices

![GEE - correlation and covariance matrices](../assets/images/034gee/034gee_results2.png)

---

## Brief interpretation of the example output

For the example Poisson log-link model with offset `Ltime`:

- \(\exp(\hat\beta_{\text{Trt}})\) is the marginal multiplicative treatment effect when `X1=0`.
- The interaction `trtx1` modifies the treatment effect when `X1=1`.  
  With a log link, the treatment effect for `X1=1` becomes \(\exp(\hat\beta_{\text{Trt}}+\hat\beta_{\text{trtx1}})\).
- Robust SEs provide inference that is less sensitive to the working correlation assumption.

---

## R code reference (illustrative comparison)

`geepack` can provide an independent comparison where its mathematical definition matches the fitted design. Match retained rows and cluster order, response coding, family/link, offsets, association update, time convention, scale/df, covariance estimator and termination before comparing numbers. For a case-weighted comparison, match the actual score operator as well as weights. geepack and statsmodels do not implement every weighted convention identically. Package defaults, an AR(1) fit substituted for Toeplitz, or a fully converged fit compared with an interrupted fit are not equivalent references. The example below is illustrative and does not qualify every family/correlation/SE option; R 4.5.1/geepack 1.3.13 and Python 3.14.7/statsmodels 0.15.0 are installed and independently exercised in the current development evidence. Package comparisons are field-specific: the inspected statsmodels correlated weighted covariance/bias/association paths have limitations, and geepack uses a different correlated-weight operator. Full joint-reference coverage remains separately qualified.

### Fit the model (geepack)

```r
# install.packages("geepack")
library(geepack)

dat <- read.csv("034gee.csv")

# Example mean model (matches the add-in example):
# Count ~ X1 + Trt + trtx1 with log-link Poisson and offset Ltime
fit <- geeglm(
  Count ~ X1 + Trt + trtx1,
  id      = ID,
  waves   = Visit,          # within-cluster ordering (important for AR1 / Toeplitz / unstructured)
  family  = poisson(link = "log"),
  offset  = Ltime,
  corstr  = "unstructured", # or "ar1", "exchangeable", "independence"; use an available Toeplitz option if supported
  data    = dat
)

summary(fit)
coef(fit)
confint(fit)

# Working correlation estimate
fit$geese$alpha   # structure-specific parameterization

# QIC (Pan 2001) is available in geepack
QIC(fit)
```

### Expected differences vs BESH Stat NG

- **Working-correlation parameter updates (especially AR(1), Toeplitz, and Unstructured):** Different packages use different method-of-moments formulas, different normalization (sum vs mean), and different small-sample corrections for the correlation update. Small differences in \(\hat{\alpha}\) can propagate to small differences in \(\hat{\beta}\) and SEs when the working correlation is not independence. 
- **AR(1) “lag-1” definition:** Implementations differ in whether the lag-1 moment uses only *adjacent rows in the supplied order* (equal-spacing assumption) versus using actual time gaps (e.g., \(\rho^{\Delta t}\)) or skipping gaps differently. This mostly affects \(\hat\rho\) and the naive/model-based SEs under AR(1). 
- **Scale/dispersion handling (\(\phi\)) for Poisson/Binomial/NB2:** Some software fixes \(\phi=1\) (common GLM convention for Poisson/Binomial), while others estimate a Pearson-type scale and/or apply an \(n-p\) correction. BESH Stat NG’s outputs can therefore differ depending on whether \(\phi\) is fixed or estimated, and whether that \(\hat\phi\) is used to scale the **Naive** covariance. 
- **Finite-sample / bias-corrected SE options:** Not all R packages implement the same “bias-reduced” sandwich (e.g., Mancl–DeRouen) or apply it the same way. If you compare BESH “Bias Reduced” SEs to standard robust SEs in R, Z/P/CI differences can be noticeable with modest cluster counts. 
- **Convergence criteria and iteration schedule:** Defaults vary: absolute vs relative parameter change, “two successive iterations” rules, and how often correlation/scale are re-estimated. That can yield small numeric differences even with the same mean model and correlation structure. 
- **QIC/QICu conventions:** QIC depends on (i) the quasi-likelihood implementation and (ii) the specific “independence” covariance used in the trace term. Packages may implement the trace term with slightly different reference matrices, so QIC/QICu can differ even when coefficients match closely. 
- **Residual standardization and boundary conventions:** Residual columns (raw/Pearson/deviance/standardized) are broadly comparable, but differences arise from whether residuals are standardized by \(\sqrt{\hat\phi}\) for Poisson/Binomial and how deviance contributions behave at boundaries (e.g., \(y=0\) in Poisson). 

---

## References

- Nelder, J. A., & Wedderburn, R. W. M. (1972). *Generalized Linear Models*. Journal of the Royal Statistical Society: Series A (General), 135(3), 370–384.
- McCullagh, P., & Nelder, J. A. (1989). *Generalized Linear Models* (2nd ed.). Chapman & Hall/CRC.
- Liang, K.-Y., & Zeger, S. L. (1986). Longitudinal data analysis using generalized linear models. *Biometrika*, 73(1), 13–22. https://doi.org/10.1093/biomet/73.1.13
- Zeger, S. L., Liang, K.-Y., & Albert, P. S. (1988). Models for longitudinal data: A generalized estimating equation approach. *Biometrics*, 44(4), 1049–1060.
- Diggle, P. J., Heagerty, P. J., Liang, K.-Y., & Zeger, S. L. (2002). *Analysis of Longitudinal Data* (2nd ed.). Oxford University Press.
- Hardin, J. W., & Hilbe, J. M. (2012/2013). *Generalized Estimating Equations* (2nd ed.). Chapman & Hall/CRC.
- Pan, W. (2001). Akaike’s information criterion in generalized estimating equations. *Biometrics*, 57(1), 120–125. https://doi.org/10.1111/j.0006-341X.2001.00120.x
- Mancl, L. A., & DeRouen, T. A. (2001). A covariance estimator for GEE with improved small-sample properties. *Biometrics*, 57(1), 126–134. https://doi.org/10.1111/j.0006-341X.2001.00126.x

## See also
- [Family - Link](family-link-covmat.md)
- [Generalized Linear Models (GLM)](generalized-linear-models-glm.md)
- [Home](../index.md)

## Contrasts and host availability

There is **no GEE contrast panel in the Windows dialog**. The existing Excel-DNA
worksheet API provides `BESH.REGR.GEE_LSMESTIMATE` for weighted combinations of
matched observed design profiles, optionally restricted by visit/time and AT settings.
Its existing Wald inference uses the selected coefficient covariance and a normal
reference distribution. Response-scale output applies the inverse link to the combined
link-scale estimate; it is not generally a difference of separately transformed means.
The observed design profiles do not add an offset term to the contrast vector.
The portable policy does not add a GUI panel or change these worksheet exports.

### Office add-in availability

Open **Generalized Estimating Equations (GEE)** in the Office Regression menu. Select the worksheet range, then choose the response, subject or cluster ID, predictors and optional numeric visit, case weight and offset columns. Validate after changing roles or settings. Review the effective observation and cluster counts, run the analysis and inspect the destination before approving the write. A fit without convergence or selected covariance can show diagnostics while withholding worksheet output.

Office runs GEE in the background. **Cancel operation** stops that run and clears its result and write consent. Validate again before retrying after cancellation. If the background calculation files fail to load, retry Run. Reload the task pane and validate again if Office reports a build mismatch. For a run that exceeds its time limit, try a smaller range or simpler model. Worksheet inspection and writes require their own explicit actions after a completed result.

The task pane offers Independence, Exchangeable, AR(1), Toeplitz and Unstructured with model-based, robust and Mancl–DeRouen covariance. The initial choices are Binomial/logit, Independence and robust covariance. The intercept is included, with 50 iterations and tolerance `1e-6`. Select Gaussian/identity for the example below. A negative-binomial GEE uses fixed dispersion, with default 1. `Use n − p` uses the physical effective observation count. The covariance scale multiplier changes covariance and standard errors. It is separate from the fitted Pearson scale and fixed negative-binomial dispersion.

### Worked weighted AR(1) example

Paste this tab-separated dataset with headers. Select `Y` as the response, `X` as the predictor, `Subject` as the cluster, `Visit` as the visit label, `Weight` as case weight and `Offset` as the additive linear-predictor offset.

```text
Y	X	Subject	Visit	Weight	Offset
1.4700000000000002	0	S00	2	0.69999999999999996	-0.17999999999999999
1.5927759584012757	0.80000000000000004	S00	11	0.95999999999999996	-0.13999999999999999
2.0480435199239473	0.29000000000000004	S01	2	0.95999999999999996	-0.14999999999999999
1.6887179053893724	0.89000000000000012	S01	5	1.0899999999999999	-0.13
2.1791091195379746	1.0900000000000001	S01	11	1.22	-0.10999999999999999
1.5168886784595101	0.58000000000000007	S02	2	1.22	-0.12
1.5370251246083548	0.78000000000000003	S02	5	1.3500000000000001	-0.099999999999999992
2.6246443918656039	1.3800000000000001	S02	11	1.48	-0.079999999999999988
1.1926173160322446	0.87000000000000011	S03	2	1.48	-0.089999999999999997
2.1454073384135626	1.0700000000000001	S03	5	0.69999999999999996	-0.069999999999999993
2.0404011006356324	1.6700000000000002	S03	11	0.82999999999999996	-0.049999999999999996
1.5762290596610316	0.76000000000000001	S04	2	0.82999999999999996	-0.059999999999999998
1.9092224645937592	1.3600000000000001	S04	5	0.95999999999999996	-0.039999999999999994
1.5143146338675866	1.5600000000000001	S04	11	1.0899999999999999	-0.019999999999999997
1.853848466165799	1.05	S05	2	1.0899999999999999	-0.029999999999999999
1.4809021953822072	1.6500000000000001	S05	5	1.22	-0.0099999999999999985
2.2863251809353073	1.8500000000000001	S05	11	1.3500000000000001	0.010000000000000002
1.4918367911909491	1.3400000000000001	S06	2	1.3500000000000001	0
1.9206000188975798	1.54	S06	5	1.48	0.02
2.7066125633772473	2.1400000000000001	S06	11	0.69999999999999996	0.040000000000000001
1.9483990140862519	1.6300000000000001	S07	2	0.69999999999999996	0.029999999999999999
2.4671937928281324	2.4299999999999997	S07	11	0.95999999999999996	0.070000000000000007
2.8047440102367469	1.52	S08	2	0.95999999999999996	0.059999999999999998
2.7527350358952463	2.1200000000000001	S08	5	1.0899999999999999	0.080000000000000002
2.7205863698411239	2.3200000000000003	S08	11	1.22	0.10000000000000001
3.0181934937583477	1.8100000000000001	S09	2	1.22	0.089999999999999997
2.836136062496903	2.4100000000000001	S09	5	1.3500000000000001	0.11
3.7853910458632112	2.6099999999999999	S09	11	1.48	0.13
2.7119285581263615	2.1000000000000001	S10	2	1.48	0.12
3.4765042131174395	2.2999999999999998	S10	5	0.69999999999999996	0.13999999999999999
3.8626936708815398	2.9000000000000004	S10	11	0.82999999999999996	0.16
3.2071434131578958	2.3899999999999997	S11	2	0.82999999999999996	0.14999999999999999
3.7908314654720083	2.5899999999999999	S11	5	0.95999999999999996	0.16999999999999998
3.4077121966522728	3.1899999999999995	S11	11	1.0899999999999999	0.19
```

Choose Gaussian/identity, AR(1), robust covariance, an intercept, alpha `0.08`, 100 iterations, tolerance `1e-8`, covariance multiplier `1.25`, and enable `Use n − p`. Leave starts blank. With 34 observations in 12 clusters the expected intercept is **1.18584063** (SE **0.21487075**) and the `X` coefficient is **0.69726124** (SE **0.11176350**). The positional AR association is **0.13898218** and the Pearson scale is **0.18995961**.

Visits are sorted within each subject. AR(1) uses retained occurrence positions. For a subject with visits 2 and 11 only, those observations are neighbors in AR(1). Toeplitz uses the global slot lag across labels 2, 5 and 11, so that pair has lag two. Unstructured uses the pair of visit labels. Office retains the physical worksheet rows for fitted means and residuals. Zero-weight rows are excluded before the effective design is constructed. Missing required cells follow the selected skip or reject policy. Weighted Toeplitz and Unstructured require distinct effective visits within subjects and adequate lag or pair support.

Nonunit case weights enter the score on the right of the inverse working correlation. They are distinct from replicate counts, precision weights and survey weights. Model-based covariance assumes the chosen working covariance describes the residual covariance. Robust covariance uses cluster score variation. Bias reduction adjusts the residual contribution within each cluster and remains subject to numerical and size limits. Weighted QIC and QICu are unavailable. A missing statistic is displayed separately from a numeric zero.

The downloadable calculations solve the weighted Gaussian mean and AR(1) association independently. R uses base R. Python uses NumPy and SciPy. [R example](../assets/data/gee-office-reference.R) · [Python example](../assets/data/gee-office-reference.py)

## Windows column selection — Response, design and cluster roles

Select the intended worksheet, response, predictors and cluster/ID roles in the lists. Required selected columns determine the occupied extent, rather than unrelated worksheet data. With headers in row 1 and values through row 7, acquisition uses the corresponding row-1-to-7 coordinates and retains the established missing-row/cluster policy.

See [whole-column selection, headers, size limits and output anchors](../data-selection.md#whole-columns-in-windows-dialogs). Native Excel selection/placement remains an owner check.

### Covariance publication completion

The full-rank robust covariance predicate and its `TryGet` route require the current covariance stage to have completed publication. Finite preallocated storage alone is not an available covariance. Naive/robust matrices are published after their existing inversion, multiplication and scaling finish; bias-reduced covariance is cached only after its complete construction returns. A failure during construction cannot cache a finite placeholder as success. Completed current naive/robust covariance can still be retrieved after a later selected-bias or QIC failure; full report completion is not required for that raw covariance policy.

The targeted completion-guard regression uses explicitly manufactured reflection state and a synthetic bias-construction boundary. It is not evidence of an ordinary-data numerical failure or native execution. Existing successful-fit numerical definitions, operation order, convergence/rank predicates and scaling remain unchanged.


## Automatic initialization and numerical availability

Nonunit case-weight initialization requires an **interior stationary Independence reference** under the existing score, correction, domain and variance guards. An interior stationary reference may not exist: a Binomial Identity weighted likelihood can attain its closed-domain optimum at a zero mean for an observed zero. The implementation retains strict interior means and does not clip probabilities, relax the variance floor or manufacture boundary inference. A failure to establish the reference is an initialization limitation; it does **not** establish that the correlated GEE has no root or that the family/link or working structure is universally unsupported. A valid explicit start can use the documented supplied-start route but does not guarantee correlated convergence.

For two independently examined 44-row designs, twelve structure/UseP default requests share this boundary limitation. Independent exact-input, 90-digit numerical KKT calculations identify active original source row248 without an intercept, and rows248/282 with an intercept, with positive lower-bound multipliers. Both designs have full rank and feasible strict interiors. This is high-precision numerical evidence, not an interval certificate or a general infeasibility classifier. The general worksheet failure message says a stationary reference **may** not exist; it does not assert an unobserved boundary optimum. Failed automatic initialization registers no fitted handle; cleanup and a subsequent valid fit remain available.

All five weighted structures retain their distinct per-type association and time laws. The existing deterministic primary-first solver, effective identity shrink and numerical guards are unchanged by the final bounded investigation. The proposed reduced formulation, profiling raw association as its unchanged moment function of beta, did not establish a safe certified improvement for the eight net10/seven net48 known-root targets. No additional production fallback was added. These exact data-dependent noncompletions remain qualified limitations, even though independently qualified roots exist. Poisson Sqrt and Power(0.5) are link aliases, not separate mathematics.

The hard300 evidence retains145 reference-open cases per population and qualified alternative-root observations; successful examples do not establish uniqueness or universal convergence. Final certification uses the original full score, raw moment and scaled joint-Jacobian correction, which differs from a conditional bread-inverse-score metric. Nonconvergent outputs require their published qualifications. Weighted QIC/QICu remain unavailable. MD remains unavailable above1,024 effective rows per cluster or when leverage solves fail their numerical guards; raw completed model/robust covariance availability is separate. Four examined MD cells and one examined net48 bread refusal remain guarded unavailable. No covariance substitute or relaxed cutoff is used.

### Fitted values, predictions and charts in Office

The optional fitted output retains source worksheet rows. Diagnostic charts use the same completed fit and report omitted points. An optional range with training predictor and offset headers supplies new observations for point predictions. [Regression predictions and diagnostic charts in Office](regression-diagnostics-office.md)

For a four-column rectangle at A1:D10001, an **Input** limit of 40,003 reads A1:D10000 and A10001:C10001. The incomplete last record cannot enter the model. The first row counts as a header if selected. Truncating ordered observations can change cluster membership and visit histories. Review the admitted observations and effective cluster count before using the results. **Output** limits trim published worksheet positions after fitting. Transfer, convergence and model constraints still apply. [Cell limits](../global-settings.md#cell-limits)
