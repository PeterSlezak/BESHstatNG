# Negative Binomial Regression (NB2)

Managed reference restoration distinguishes reporting significance from dispersion: `settingInputs(0.05, 200, epsilon)` requests 95% coefficient intervals; it does not set NB dispersion. A separate valid alpha of0.03 requests97% intervals without changing the mean, dispersion or p-values. The original80-row reference CSVs remain immutable; their historical finite AICc is superseded only by the explicit current unavailable status. Independent likelihood roots and covariance/residual checks do not certify native execution or global optimality.

A rejected pre-admission request preserves an earlier completed terminal packet where the API promises that behavior. An admitted failed, interrupted or cancelled refit discards the terminal packet; selected result queries fail until a successful retry. The worksheet fit registers a handle only after completion, and dropped/unknown handles return `#N/A`. A completed current handle supplies detached output copies. No partial NB2 candidate is published as converged.

**Includes:** Negative Binomial (NB2) regression, Overdispersion parameter (estimated), categorical factors, polynomial terms, continuous and categorical-factor interactions, optional starting values, optional offset/weights, covariance matrix, residuals.  
**Purpose:** Model overdispersed count outcomes using an NB2 variance function.

---

## Overview

### Office add-in availability

See [Negative Binomial Regression (NB2) in Office](negative-binomial-2-office.md)
for the Office task pane workflow, worked example and output qualifications.
The instructions and screenshots on this page describe the Windows Excel-DNA add-in.

### Current output-label limitation

With an intercept and covariance output enabled, the Windows **Data** sheet can
still label the response column **Intercept**. Core report construction now keeps
the supplied variable identifiers intact. Correcting that Windows Data header is
pending native verification and activation; coefficient and covariance numbers
are not changed by the identifier fix. Existing screenshots have not been
revalidated against a live Excel instance for this change.

Negative Binomial regression (NB2) is a count-data regression model used when the outcome is a non-negative integer (0, 1, 2, …) and the data show **overdispersion** (variance larger than the mean), which often violates the Poisson assumption. NB2 extends Poisson regression by introducing a dispersion parameter that allows the variance to increase quadratically with the mean:

\[
Y_i \sim \text{NB2}(\mu_i, \alpha), \qquad \mathrm{Var}(Y_i)=\mu_i+\alpha\mu_i^2,
\]

where \(\mu_i=\mathbb{E}[Y_i\mid x_i]\) and \(\alpha>0\) is the overdispersion parameter (\(\alpha = 1/\theta\), where \(\theta\) is sometimes called the “size” parameter).

With the default **log link**, the model is:

\[
\log(\mu_i)=\eta_i=\beta_0+\beta^\top x_i + \text{offset}_i,
\qquad \mu_i=\exp(\eta_i).
\]

**Interpretation (log link):** each coefficient \(\beta_j\) corresponds to an **incidence rate ratio (IRR)** of \(\exp(\beta_j)\). Holding other variables constant, a one-unit increase in \(x_j\) multiplies the expected count by \(\exp(\beta_j)\).

The current checked-in **NB2 Regression** route estimates coefficients and dispersion through a bounded local-profile candidate. Its supported domain and report qualifications are described below. It is not the former unrestricted alternating `MASS::glm.nb` workflow, and agreement with that R function is not implied. Residual and covariance output remains optional; several inferential and information-criterion fields are explicitly unavailable.

**When to use NB2 vs Poisson vs ZIP (rule of thumb):**

- **Poisson**: mean \(\approx\) variance; little overdispersion.
- **NB2**: variance \(\gg\) mean due to unobserved heterogeneity (overdispersion) without a distinct “structural zero” mechanism.
- **Zero-Inflated Poisson (ZIP)**: excess zeros best explained by a separate “always-zero” process in addition to a count process.

If your main issue is **overdispersion** (variance > mean) without a clear structural-zero mechanism, **NB2 is typically preferred** over ZIP because it is simpler and often more stable.

## Screenshots

**Select variables**

![NB2 - Select variables](../assets/images/035negativebinomial/035negativebinomial_input1.png)

**Build model**

![NB2 - Build model](../assets/images/035negativebinomial/035negativebinomial_input2.png)

- **Add >>** adds the selected variable(s) as continuous main effects.
- **Add as Categorical Factor >>** marks the selected variable(s) as categorical main effects. Internally, BESHStatNG expands each selected factor into reference-coded indicator columns; if the factor is used in an interaction, the interaction is built from those expanded columns.
- **Poly >>** creates polynomial terms for the selected variable(s). The degree is taken from the numeric box next to the button.
- **2-way Interactions >>** creates all pairwise interactions among the currently selected variables.
- **Custom Interaction >>** creates one multi-way interaction term spanning all currently selected variables.
- **Initial parameter values** are optional. If supplied, they are used as the optimizer starting values, and the required count is based on the **expanded** design matrix.

Current limitations:

- Polynomial terms are supported only for **continuous** predictors.
- Interaction terms support **continuous × continuous**, **categorical × continuous**, and **categorical × categorical** combinations.
- Polynomial subterms inside interactions are not supported; create polynomial main effects separately when needed.

**Options**

![NB2 - Options](../assets/images/035negativebinomial/035negativebinomial_options.png)

**Results (coefficients + model analysis)**

![NB2 - Results](../assets/images/035negativebinomial/035negativebinomial_results1.png)

**Results (covariance matrix)**

![NB2 - Covariance matrix](../assets/images/035negativebinomial/035negativebinomial_results2.png)

## Example dataset

This example uses the same dataset as the ZIP regression example:

- Input data: [038zeroinflatedpoisson.csv](../assets/data/038zeroinflatedpoisson/038zeroinflatedpoisson.csv)
- Residual output example (from the add-in): [035negativebinomial_residuals.csv](../assets/data/035negativebinomial/035negativebinomial_residuals.csv)

## Model specification

Let \(Y_i\) be a count response with mean \(\mu_i = E(Y_i)\). The NB2 model used here assumes:

\[
Var(Y_i) = \mu_i + \alpha \mu_i^2, \qquad \alpha>0.
\]

The linear predictor is

\[
\eta_i = \beta_0 + \mathbf{x}_i^\top\beta + o_i,
\]

where \(o_i\) is an optional **offset** (commonly \(\log(\text{exposure})\)). The mean is linked to \(\eta\) by a link function \(g\):

\[
\eta_i = g(\mu_i), \qquad \mu_i = g^{-1}(\eta_i).
\]

### Link settings in the Windows interface

The bounded estimated-dispersion fitter currently requires the built-in Log link.
Windows and worksheet option handling historically recognize the following forms.

- **Log**: \(g(\mu)=\log\mu\), so \(\mu=\exp(\eta)\)
- **Identity**: \(g(\mu)=\mu\), so \(\mu=\eta\)
- **Power**: \(g(\mu)=\mu^p\), so \(\mu=\eta^{1/p}\) (user-specified exponent \(p\))

## Likelihood and parameterization

BESHStatNG uses the NB2 parameterization with dispersion \(\alpha = 1/\theta\) (where \(\theta\) is sometimes called the NB *size* parameter). The log-likelihood contribution for observation \(i\) can be written as:

\[
\ell_i(\beta,\alpha)= \log\Gamma\left(y_i+\tfrac{1}{\alpha}\right) - \log\Gamma\left(\tfrac{1}{\alpha}\right) - \log(y_i!)
+ y_i\log(\alpha\mu_i) - \left(y_i+\tfrac{1}{\alpha}\right)\log(1+\alpha\mu_i).
\]

The add-in reports the fitted variance function as `u + (alpha) u^2`.

## Estimation algorithm

### Current bounded estimator and supported domain

The checked-in Windows caller reaches a bounded log-link profile estimator.
For each trial dispersion it fits the conditional mean, then applies safeguarded
observed-Newton polishing. Finite dispersion scanning and score-bracket refinement
select a qualified finite-interior **local candidate**. A local candidate is not a
proof of a global maximum or of finite-sample confidence-interval coverage.

The current implementation requires:

- the built-in **Log** link; other link selections are rejected by this route;
- 2–1024 admitted rows, 1–16 expanded mean parameters, and more rows than parameters;
- integer responses from 0 through 4096, with total count work at most 65,536;
- finite design/offset values, finite nonnegative weights and positive total weight;
- at least eight requested conditional-fit iterations, positive finite epsilon,
  and a significance alpha strictly between zero and one.

The finite positive-dispersion search is bounded to `1e-8` through `10000` and
256 profile evaluations. Boundary, unsupported, unresolved and exhausted-work
cases are reported unavailable; zero dispersion or an arbitrary finite replacement
is not invented. Supplied finite starts must match the expanded coefficient count.
Cancellation and interruption retain the current terminal-result policy.

The source labels this estimator a nonshipping candidate although the current
Windows caller invokes it. This source/availability discrepancy requires owner
disposition; this documentation does not activate or scientifically accept the
candidate. Historical screenshots and example output below do not verify its
current numerical results.

## Options

- **Convergence criterion**: positive finite \(\varepsilon\) supplied to the conditional fits; the profile candidate also has its own score/curvature and work checks.
- **Max. IRLS iterations**: requested conditional-fit iteration limit (at least eight in the current bounded route), not a promise of that many dispersion updates.
- **Compute residuals**: exports a residual/influence table (see below).
- **Covariance matrix of parameters**: prints the covariance matrix \(\widehat{Var}(\hat\beta)\) on the results sheet.
- **Iteration details table**: prints the stored candidate information. The model table identifies profile evaluations and maximum normalized joint score; the former alternating-loop metric is not the current stopping rule.
- **Alpha**: two-sided significance level supplied for coefficient intervals. It starts from the saved Default alpha preference (otherwise 0.05); it is distinct from the estimated NB dispersion parameter also conventionally called alpha.

## Output and interpretation

### Coefficient table

The results sheet reports for each coefficient:

- **Coefficient** \(\hat\beta_j\)
- **Std. Error** from the model-based covariance matrix
- **Z** statistic: \(z_j = \hat\beta_j / SE(\hat\beta_j)\)
- **P-value** (two-sided) from the standard normal approximation
- **Confidence interval at level \(1-\alpha\)**: \(\hat\beta_j \pm z_{1-\alpha/2}\,SE(\hat\beta_j)\)
  The dialog’s significance **Alpha** is user-selectable and starts from the saved Default alpha preference (otherwise 0.05). At 0.05 the printed normal-reference coefficient interval is 95%; its conditional plug-in calibration qualifications still apply.

With the **log link**, \(\exp(\hat\beta_j)\) is an **incidence rate ratio (IRR)**: multiplying \(x_j\) by 1 unit multiplies the mean count \(\mu\) by \(\exp(\hat\beta_j)\), holding other predictors fixed.

### Model analysis section

The current table explicitly qualifies its fields. Coefficient uncertainty uses
conditional expected Fisher information with plug-in dispersion; its weight-model
calibration is unqualified. Joint observed-information and dispersion uncertainty,
when available, are separate supplemental reports and do not provide boundary
inference. The legacy unweighted deviance-difference, deviance GOF and Pearson
diagnostic values are not current calibrated tests: their p-values are unavailable.
The null dispersion has not been refitted for likelihood-ratio inference.

The retained numeric fields and definitions include:

- **Null deviance** and **Residual deviance**
- **Log likelihood**
- **Legacy fixed-alpha unweighted deviance difference**: a retained diagnostic; likelihood-ratio inference is unavailable.
- **Legacy deviance GOF** and **Pearson diagnostic**: retained values with unavailable p-values.
- **Pseudo(McFadden) R^2**: reported as \(1 - \text{ResidualDev}/\text{NullDev}\)
- **AIC**: \( \mathrm{AIC} = -2\,\ell(\hat\theta) + 2k \)
- **AICc**: unavailable; an NB2 small-sample correction is not established by this route.
- **BIC** (Schwarz criterion): \( \mathrm{BIC} = -2\,\ell(\hat\theta) + k\log(n) \)

  where \(n\) is the sample size and \(k\) includes the estimated dispersion parameter. The reported objective is the weighted full NB2 log likelihood at the selected local candidate, not an asserted global maximum. The ordinary AIC/BIC cells are available only for positive unit weights; other weight interpretations need their separately qualified report.

- **Dispersion** \(\phi\) (Pearson chi-square / df)
- **Variance function** \(V(\mu)=\mu+\alpha\mu^2\)
- Iteration count and convergence status

## Deviance and goodness-of-fit (GOF) statistics

The formulas below explain the textbook meanings of three related diagnostics.
They are **not claims that the current bounded route supplies these tests**.
Its visible table retains legacy unweighted quantities, with likelihood-ratio,
deviance-GOF and Pearson p-values unavailable. In particular, do not interpret a
fixed-dispersion null deviance difference as a refitted NB2 likelihood-ratio test.

### 1) Deviance \(G^2\) (likelihood ratio)

**Purpose:** Tests whether the fitted model with predictors improves fit compared with the **null model** (intercept only).

Let \(\ell(\hat\theta)\) be the maximized log-likelihood for the fitted model and \(\ell(\hat\theta_0)\) for the null model (same distribution family, i.e., NB2). The LR deviance statistic is:

\[
G^2 = -2\left(\ell(\hat\theta_0) - \ell(\hat\theta)\right)
\]

Equivalently, since NB GLMs report *deviance* \(D\) as \(-2\) times the log-likelihood ratio against the saturated model, this is often presented as:

\[
G^2 = D_{\text{null}} - D_{\text{residual}}
\]

**Interpretation:**

- Large \(G^2\) indicates the predictors explain variation beyond the intercept-only model.
- Under standard regularity conditions, \(G^2\) is approximately \(\chi^2\) with \( \mathrm{df} = p \), where \(p\) is the number of regression coefficients added (excluding intercept). A small p-value suggests at least one predictor is associated with the outcome.

**Notes for NB2:** This is the standard global test reported in many GLM outputs (analogous to the Poisson/Logistic “LR test”).

---

### 2) Deviance GOF (residual deviance)

**Purpose:** Checks whether the fitted model is consistent with the data **as an absolute fit measure** (not a comparison to the null model).

The **residual deviance** is:

\[
D = 2\sum_{i=1}^n \left(\ell_i^{\text{sat}} - \ell_i(\hat\theta)\right)
\]

where \(\ell_i^{\text{sat}}\) is the log-likelihood contribution under the saturated model (perfect fit) and \(\ell_i(\hat\theta)\) is the fitted model contribution. In NB2, the deviance uses the NB2 deviance contribution implemented by the family (NB2 variance \(\mu+\alpha\mu^2\)).

**Approximate reference distribution:**

- If the model is correctly specified, \(D\) is often compared to a \(\chi^2\) distribution with \( \mathrm{df} = n - k \), where \(k\) is the number of estimated parameters (including the intercept; some software counts dispersion separately, but GOF df is typically \(n-k\)).

**Interpretation:**

- \(D \approx \text{df}\): the model fits “about as expected”.
- \(D \gg \text{df}\): lack of fit (missing predictors, wrong link, outliers, remaining structure).
- \(D \ll \text{df}\): may indicate overfitting or that the variance is larger than assumed (less common for NB than for Poisson).

**Important:** For count models, especially with small counts or strong heterogeneity, the \(\chi^2\) approximation can be rough. Use deviance GOF as a *diagnostic indicator*, not a strict decision rule.

---

### 3) Pearson GOF (Pearson chi-square)

**Purpose:** Another absolute-fit check based on Pearson residuals, often used alongside deviance.

Let \(y_i\) be the observed count and \(\hat\mu_i\) the fitted mean. For NB2, the variance function is:

\[
V(\hat\mu_i)=\hat\mu_i+\hat\alpha\,\hat\mu_i^2
\]

The Pearson residual is:

\[
r_{P,i}=\frac{y_i-\hat\mu_i}{\sqrt{V(\hat\mu_i)}}
\]

The Pearson GOF statistic is:

\[
X^2 = \sum_{i=1}^n r_{P,i}^2
\]

**Approximate reference distribution:**

- \(X^2\) is commonly compared to \(\chi^2\) with df \(=n-k\).

**Interpretation:**

- \(X^2 \approx \text{df}\): fit is broadly consistent with the assumed mean–variance relationship.
- \(X^2 \gg \text{df}\): suggests lack of fit, remaining dispersion, influential points, or misspecification.
- \(X^2/\text{df}\) is often reported as an over/under-dispersion diagnostic (sometimes called \(\hat\phi\)).

---

### Practical guidance

- A refitted likelihood-ratio test would address improvement over an intercept-only model; that inference is unavailable in the current NB2 route.
- Use **Deviance GOF** and **Pearson GOF** to answer: *Does the fitted model describe the data adequately in an absolute sense?*
- If GOF statistics are large relative to df, check:
  - functional form (missing nonlinear terms/interactions),
  - omitted predictors,
  - outliers/influential points (Cook distance, leverage),
  - whether a different model class is needed (e.g., ZIP for structural zeros, or alternative dispersion structure).

## Residuals and influence diagnostics

If **Compute residuals** is selected, the add-in outputs a residual table containing:

- **Prediction** \(\hat\mu_i\)
- **Raw residual**: \(r_i = y_i-\hat\mu_i\)
- **Pearson residual**:

  $$
  r_{P,i}=\frac{y_i-\hat\mu_i}{\sqrt{\hat\mu_i+\hat\alpha\,\hat\mu_i^2}}.
  $$

- **Deviance residual** \(r_{D,i}=\operatorname{sign}(y_i-\hat\mu_i)\sqrt{D_i}\), where \(D_i\) is the NB2 deviance contribution
- **Leverage** \(h_i\) (diagonal of the GLM hat matrix)
- **Standardized Pearson residual**: \(r_{P,i}/\sqrt{1-h_i}\)
- **Standardized deviance residual**: \(r_{D,i}/\sqrt{1-h_i}\)
- **Cook distance** (GLM influence): \( \mathrm{Cook}_i = \frac{1}{p}\,\frac{h_i}{1-h_i}\,r_{P,\mathrm{std},i}^2 \), where \(p\) is the number of regression coefficients.

A sample residual export is provided as [035negativebinomial_residuals.csv](../assets/data/035negativebinomial/035negativebinomial_residuals.csv).

!!! note Relation to the general GLM tool
    BESHStatNG also includes a general GLM procedure with the negative binomial family (see: [generalized-linear-models-glm](generalized-linear-models-glm.md)). The **NB2 Regression** tool is specialized for the NB2 model **with dispersion estimation**, meaning the overdispersion parameter \(\alpha\) (equivalently \(\theta=1/\alpha\)) is **estimated from the data**.
    In contrast, the **general GLM** tool’s negative binomial family treats the dispersion parameter as **fixed**: the value entered by the user (or the default value **1** if none is provided) is used as a constant in the variance function \(Var(Y)=\mu+\alpha\mu^2\) while estimating the regression coefficients \(\beta\). In other words, the general GLM negative binomial fit estimates \(\beta\) conditional on a fixed \(\alpha\), whereas the NB2 Regression tool estimates **both** \(\beta\) **and** \(\alpha\).

## R reference code (comparison model, not an equality guarantee)

The following code fits a conventional comparison model with **MASS::glm.nb**. It does not reproduce the current bounded local-profile selection, domain checks, terminal availability or qualified inference fields.

```r
library(MASS)

dat <- read.csv("038zeroinflatedpoisson.csv")

# NB2 with log link (default in glm.nb)
fit <- glm.nb(count ~ child + camper + persons + nofish + livebait + xb, data = dat)
summary(fit)

# Add-in reports alpha = 1/theta
theta <- fit$theta
alpha <- 1/theta
alpha

# --- Analogous residual columns for this R comparison fit; not exact add-in output ---
mu <- fitted(fit)
raw <- dat$count - mu
pearson <- raw / sqrt(mu + alpha * mu^2)
dev <- residuals(fit, type = "deviance")
h <- hatvalues(fit)

std_pearson <- pearson / sqrt(1 - h)
std_dev <- dev / sqrt(1 - h)

p <- length(coef(fit))
cook_addin <- (1/p) * (h/(1-h)) * std_pearson^2

out <- data.frame(
  RowID = seq_len(nrow(dat)) + 1,
  dat,
  Prediction = mu,
  RawResid = raw,
  DevianceResid = dev,
  PearsonResid = pearson,
  Leverage = h,
  StdDevianceResid = std_dev,
  StdPearsonResid = std_pearson,
  CookDistance = cook_addin
)

```

### Expected differences vs R

- Differences may reflect the estimator and availability policy, not just numerical rounding: the checked-in route selects a qualified bounded local candidate and can reject a boundary or unresolved case that another fitter reports.
- The current estimated-dispersion NB2 route accepts only the built-in Log link. Non-log or Power links belong to different fixed-dispersion GLM configurations, not this bounded estimated-dispersion estimator.

## References

- Hilbe, J. M. *Negative Binomial Regression*. Cambridge University Press.
- McCullagh, P., Nelder, J. A. *Generalized Linear Models*. Chapman & Hall.
- Venables, W. N., Ripley, B. D. *Modern Applied Statistics with S* (MASS / glm.nb).

## See also

- [Generalized Linear Models (GLM)](generalized-linear-models-glm.md)
- [Zero-Inflated Poisson Regression](zero-inflated-poisson-regression.md)
- [Home](../index.md)

## Managed route qualification

Both GLM-typed and GLM_NB-typed requests now enter the same NB2 mutation and worker-snapshot boundary. Data, row identities, offsets, weights and names are copied; controls and these request methods reject updates during an active fit. Explicit all-zero offset presence is retained separately from its numerical effect. The ten selected response/weight/mean/design/predictor/covariance/likelihood/df/convergence getters use the same current terminal packet through either static type, including busy/unavailable errors and detached returned arrays.

The original reviewed historical fixture lost a requested offset through base dispatch. Those original zero-effective-offset captures remain diagnostic history; they are not current expectations for nonzero-offset requests. The correction changes inherited dispatch, without a fixture-local workaround, solver change, new admission domain, weight interpretation or activation. Legacy public fields and nonselected report/diagnostic helpers retain their existing compatibility limits; this is not a new whole-object transaction guarantee. Native input delivery and the separate NONSHIPPING/exposure policy remain unapproved by managed testing.

The coefficient table uses conditional expected information and plug-in dispersion; joint observed information remains a separate supplemental report. Arbitrary likelihood powers are not automatically calibrated sampling or frequency weights. Original frozen report snapshots, ambiguous historical iteration rows, unavailable AICc/null-refitted LR inference and source candidate/Windows exposure remain qualified even where current named numerical fields have independent support.

## Scientific reconciliation and fit lifecycle

The accepted inherited request contract also applies to the mixed workflow's GLM-typed NB2 object: offsets, including explicit zero offsets, weights, row IDs and copied inputs enter the same guarded worker snapshot and selected terminal getters as subclass-typed calls. For the authenticated 80-row weighted-offset example, likelihood-power weights give fitted variance-law alpha 1.2191078861768969, weighted log likelihood −248.30135690014362 and coefficients (.86025174210098521, .14098910618305707, .036571890533228325). The former effective-zero-offset fit is diagnostic history, not the intended model. Conditional expected covariance and joint observed information are different quantities.

The report row labelled Dispersion contains Pearson phi, not fitted NB2 alpha. Significance alpha selects the confidence level and is separate from variance-law dispersion. Selected unscaled likelihood retains its unweighted convention. Nonunit likelihood powers do not establish sampling-calibrated IC/LR/GOF, or an available AICc. The existing exposure/NONSHIPPING policy question remains open. Twelve extended frozen assertions and their original reference bytes remain active; this reconciliation does not replace them or reopen stopped historical campaigns.
