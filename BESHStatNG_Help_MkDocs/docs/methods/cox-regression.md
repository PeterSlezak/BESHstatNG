# Cox Regression

**Includes:** Cox proportional hazards model, tie handling (Breslow, Efron, Exact), categorical factors, polynomial terms, continuous and categorical-factor interactions, user-selected hazard-ratio confidence level (default 95%), optional starting values for the optimizer, robust variance (optional), residuals + PH score test (optional), baseline + adjusted survival curves.  
**Purpose:** Fit a proportional hazards model to time-to-event data and report hazard ratios with diagnostics.

## Office workflow

Open **Analyse → Survival → Cox proportional hazards**. Select a worksheet range
with time, status, predictors and optional strata in separate columns. Choose the
roles, then define the predictor effects. Office offers reference-coded factors,
continuous effects and interactions. There is no fitted intercept.

Enter **1 for an event** and **0 for right censoring**. Times can equal zero.
An observation is in its stratum's risk set at an event time when its follow-up
is at least that time. A censor at the same time therefore contributes to the
risk set. Office uses exact numeric equality to determine ties. Missing values
exclude the entire row when the exclusion policy allows it. The report retains
physical worksheet row numbers and counts the exclusions.

Strata define separate risk sets and baseline hazards. Predictors share one
coefficient vector across all strata. For a continuous main effect, the hazard
ratio describes a one-unit increase holding the other fitted columns fixed.
For a factor main effect it compares the named level with its reference level.
When the model contains interactions, the combined effect depends on the
interacting values.

The initial tie method is Breslow. Efron adjusts the risk sums across tied
failures, and Exact uses the conditional likelihood over subsets of the risk
set. The default alpha is .05 unless the Office preference supplies a different
default. The initial limits are 50 iterations and a log-likelihood tolerance of
`1e-6`. Optional starting values follow the displayed expanded coefficient order.
They initialize the optimizer at the supplied coefficients.

Model-based inference uses the fitted information matrix. Robust inference
uses the native sandwich calculation for supported tie methods. Its standard
errors and intervals can differ, while the partial likelihood uses the
selected tie method in either case. Exact supports model-based inference.
The results identify the variance basis, confidence level and available
diagnostic tables. Observation residuals carry worksheet rows. Schoenfeld
residuals use event rows and one column per expanded coefficient when those
values can be identified. The optional PH score test uses the same fitted
observations and coefficients for the selected tie method.

The fitted baseline evaluates the profile with all expanded covariates zero.
Its risk denominators use the fitted coefficients. Exact coefficient fits use
the Breslow baseline approximation. Each stratum has its own cumulative
hazard and survival table. An event-free stratum has zero cumulative hazard.

For new profiles, select **Profile range** under **Survival profiles**. Use
the original predictor headers and the exact fitted stratum label under its
original header. Enter nonnegative times separated by spaces. The prediction
table preserves the supplied profile order, time order and repeat slots.
The chart uses the full fitted time grid in each stratum, including event jumps
between the requested times. Solid lines show fitted baselines and dashed lines
show adjusted survival for the profiles in the selected row order. Both use the
original time scale and end at the last observed follow-up in that stratum. A
prediction table entry beyond that time carries the terminal fitted value and
has a follow-up flag. The curves have no uncertainty bands. After Run, choose
a captured profile to inspect its table. Changing the profile input or requested
times requires a new run.

The results distinguish invalid input from an unsuccessful fit and report
the fit status alongside any available descriptive information. A failed
fit cannot be written. For a successful fit, **Write results** inspects the chosen
destination before asking for consent. On compatible Excel clients the chart is
an editable numeric XY chart linked to cells with the fitted coordinates. Keep
those cells to preserve the chart links. The worksheet chart retains the fitted
profiles from the run. To predict for different covariates, change the profile
input and run the analysis again. If the editable chart is unavailable, you can
allow a static worksheet image or write the tables alone. The Office pane preview
uses SVG. Changing the destination keeps the fit and requires a new inspection.

If Input omits positions, review the retained cohort and affirm the analysis
before the worker fits the model. Increase Output to publish a larger extract
from the same fitted result. Large worksheet requests and results can use
multiple transfers. Method-specific risk-set and report safeguards still apply.

### Worked controls

For control A, enter the following data with headers. Select X as a continuous
predictor and Stratum as the stratum role. With model-based variance, each tie
method gives a coefficient of `ln(2)`, a hazard ratio of 2 and a variance of 1.5.
Removing the stratum role changes the risk sets and fitted log likelihood from
about −1.90954 to −3.70130. The coefficient is the same in this particular example.

| Time | Status | X | Stratum |
|---:|---:|---:|:---|
| 1 | 1 | 1 | A |
| 2 | 0 | 0 | A |
| 3 | 1 | 1 | B |
| 4 | 0 | 0 | B |
| 5 | 1 | 0 | C |
| 6 | 0 | 1 | C |

For a prediction, paste these profiles separately, for example at H1:I3.

| X | Stratum |
|---:|:---|
| 0 | A |
| 1 | A |

Set **Profile range** to that rectangle and **Prediction times** to
`1 0 1 2`. Select **Run analysis**, then pick Profile 2 under **Post-fit
result**. At time 0 both profiles have survival 1. At time 1, Profile 1 has
cumulative hazard 1/3 and survival `exp(-1/3)`. Profile 2 has cumulative
hazard 2/3 and survival `exp(-2/3)`. The first and third slots repeat the
same time. Inspect the target sheet and confirm to write the selected output.
Open the **Fitted Cox survival curve** preview. The curves for A use times
`0, 1, 1, 2, 2`. The two entries at time 1 show the vertical drop from 1 to
`exp(-1/3)` for the baseline and Profile 1, and to `exp(-2/3)` for Profile 2.
The last entries keep the curves flat through the censor at time 2.

For control B, select X as the only predictor and request model-based
covariance. The coefficient is zero and the hazard ratio is 1. The variance
is 2 under Breslow and Efron and 3 under Exact.
The first baseline jump is 1/2 for Breslow, 7/12 for Efron and 1/2 for
the Exact-fit Breslow baseline.

| Time | Status | X |
|---:|---:|---:|
| 1 | 1 | 0 |
| 1 | 1 | 1 |
| 2 | 0 | 0 |
| 2 | 0 | 1 |

Run the examples with the [R script](../assets/data/cox-worked.R) or the
[Python risk-set calculation](../assets/data/cox-worked.py). The R example
disables automatic merging of near-equal times.
The [post-fit R control](../assets/data/post-fit-worked.R) and
[post-fit Python control](../assets/data/post-fit-worked.py) reproduce the
fitted baseline jumps and ordered time slots.

## Windows workflow boundaries and limitations

Use finite nonnegative time and exact **0 = censored / 1 = event** status. Only raw
predictors needed by the selected effects are imported. The shared effect builder
expands categorical factors with reference omission and interactions; supplied starts
must match the **expanded** coefficient count. The dialog defaults to Breslow ties,
50 iterations and epsilon `1e-6`; alpha starts from the application preference
(otherwise .05). Efron and Exact retain their existing Core implementations.

Stratification keeps separate baselines in Core's first-seen stratum order. The
raw-matrix/UDF importer supports text strata, but the shipping GUI acquisition uses a
different default character-column policy and can exclude nonnumeric strata. This
existing discrepancy is retained pending input/native validation; numeric strata and
worksheet-row alignment retain the native acquisition behavior. The Windows
stratified importer can round adjacent floating-point times through a text
conversion. Such times can tie in Windows and remain distinct in Office.
UDF array positions are not proof
of original worksheet coordinates. Missing predictors exclude the complete row.

The form creates a new workbook, then writes **Cox Regression**, **Adjusted Curves**
and **Residuals** in that order. The residual sheet is created even when the optional
full residual diagnostics are unchecked; Core supplies only the residual blocks it
actually computed. The covariance option prints the selected model-based or robust
matrix. PH tests and residual scaling retain Core's model-based conventions.
**Residual Plots is disabled and has no functional wiring**; this option produces no
residual graph. Exported residual tables can be plotted manually.

Adjusted survival uses the first baseline stratum by default and
`S0(t) ^ exp(sum(beta * covariate))`. Editable cells, Excel formulas/comments, changing
the selected stratum/time axis and native chart series remain Windows operations.
Portable curve payloads describe those inputs; they do not execute workbook formulas.
An event-free stratum contributes no information to the partial likelihood.
Singular or separated designs can produce undefined inference. Check the fit
status and the availability of the statistics before interpreting estimates.


---

## Overview

The Cox proportional hazards (PH) regression model relates a subject’s time-to-event outcome to one or more predictors without requiring a parametric form for the baseline hazard. It is widely used for survival analysis when follow-up times vary and observations may be right-censored.

Let \(T\) be the event time and \(x\) a vector of covariates. The Cox model is:

\[
h(t \mid x)=h_0(t)\exp(\beta^\top x),
\]

where \(h(t\mid x)\) is the hazard at time \(t\), \(h_0(t)\) is an unspecified baseline hazard, and \(\beta\) are regression coefficients estimated by maximizing the partial likelihood.

**Interpretation:** For a one-unit increase in covariate \(x_j\) (holding others constant), the hazard is multiplied by the hazard ratio (HR)

\[
\text{HR}_j=\exp(\beta_j).
\]

- \(\text{HR}>1\): higher instantaneous risk (shorter expected survival)
- \(\text{HR}<1\): lower instantaneous risk (longer expected survival)

This add-in fits Cox PH models with configurable tie handling (Breslow, Efron, Exact), optional robust (sandwich) variance, residual diagnostics (Martingale, Deviance, Schoenfeld, score, influence measures), proportional-hazards tests, and baseline/adjusted survival curve output for user-specified covariate profiles.

---

## User interface

### Select Variables

![Cox regression - select variables](../assets/images/033cox/033cox_input1.png)

1. **Worksheet Columns**: select the columns that contain your time, event indicator, optional stratum, and predictors.
2. **Time**: time-to-event variable.
3. **Censoring**: event indicator (see note below).
4. **Strata** (optional): stratum identifier for stratified Cox models.
5. **Predictor Variable(s)**: covariates for the linear predictor.

!!! note "Event coding"
    In BESHStatNG Cox regression, the **Censoring** variable must be coded **1 = event occurred** and **0 = censored**.

### Build Model

![Cox regression - build model](../assets/images/033cox/033cox_input2.png)

- **Add >>** adds the selected variable(s) as continuous main effects.
- **Add as Categorical Factor >>** marks the selected variable(s) as categorical main effects. Internally, BESHStatNG expands each selected factor into reference-coded indicator columns; if the factor is used in an interaction, the interaction is built from those expanded columns.
- **Poly >>** creates polynomial terms for the selected variable(s). The degree is taken from the numeric box next to the button.
- **2-way Interactions >>** creates all pairwise interactions among the currently selected variables.
- **Custom Interaction >>** creates one multi-way interaction term spanning all currently selected variables.

Current limitations:

- Polynomial terms are supported only for **continuous** predictors.
- Interaction terms support **continuous × continuous**, **categorical × continuous**, and **categorical × categorical** combinations.
- Polynomial subterms inside interactions are not supported; create polynomial main effects separately when needed.

**Initial parameter values**

- If provided, the values are now used as the **starting point** for the Cox Newton–Raphson optimizer.
- The number of supplied values must match the number of **expanded** Cox coefficients.
- For categorical predictors, one selected factor may expand to multiple fitted coefficients because BESHStatNG uses **reference-level coding**.

!!! note
    The **Selected Effects** list shows the authored terms, while the fitted coefficient table may contain more columns after expansion (for example, one coefficient per non-reference factor level).

### Options

![Cox regression - options](../assets/images/033cox/033cox_options.png)

**Convergence options**

- **Convergence Criterion**: tolerance \(\varepsilon\) used to stop the Newton--Raphson iterations (based on the absolute change in log partial likelihood).
- **Max. Iterations**: maximum Newton--Raphson iterations.
- **Trace Execution Information**: when enabled, writes iteration tracing to the log.
- **Iterations Details Table**: outputs a per-iteration table of coefficients and log-likelihood.

**Ties handling methods**

- **Breslow**: standard approximation.
- **Efron**: improved approximation (recommended when ties are common; this is the default in many packages).
- **Exact**: exact partial likelihood for ties (uses dynamic programming; can be slower).

**Model output / diagnostics**

- **Alpha**: significance level used for hazard-ratio confidence intervals in the coefficient table.  
  Default: **0.05** (95% confidence interval).
- **Covariance Matrix of Parameters**: prints the selected model-based or robust covariance matrix.
- **Robust Variance**: additionally computes the Lin--Wei--Ying sandwich estimator and uses it for the coefficient table.
- **Residuals**: outputs residual diagnostics to a separate worksheet.
- **Tests for Proportional Hazard Assumption**: adds the optional proportional hazards score table. The Office checkbox is **Proportional hazards score test**.

!!! note
    **Residual Plots** is currently disabled in the UI. Residuals are exported so you can plot them in Excel.

---

## Example dataset

Download the example dataset used here: [033cox.csv](../assets/data/033cox/033cox.csv)

The dataset contains:

- `TIME`: observed time.
- `Censorship`: event indicator (1 = event, 0 = censored).
- Covariates: `SEX`, `AGE`, `TX`, `GRADE`, `COND`, `T_STAGE`, `N_STAGE`.

The residual output for the example is provided as: [033cox_residuals.csv](../assets/data/033cox/033cox_residuals.csv)

---

## Model

Let \(T_i\) be the observed time for subject \(i\), \(\delta_i\in\{0,1\}\) the event indicator (1 = event), and \(\mathbf{x}_i\in\mathbb{R}^p\) the covariate vector.

The Cox proportional hazards (PH) model is

\[
\lambda_i(t \mid \mathbf{x}_i) = \lambda_{0,s}(t)\,\exp(\mathbf{x}_i^\top\beta),
\]

where \(\lambda_{0,s}(t)\) is the (possibly stratum-specific) baseline hazard, and \(\beta\) is the vector of log hazard ratios.

### Stratification

If a **Strata** variable is supplied, BESHStatNG fits a **stratified Cox model**:

- the regression coefficients \(\beta\) are shared across strata;
- each stratum \(s\) has its own baseline hazard \(\lambda_{0,s}(t)\);
- risk sets and likelihood contributions are computed **within each stratum**.

---

## Estimation

### Risk sets

BESHStatNG uses left-continuous risk sets (matching the convention in R's `survival::coxph`):

\[
R_s(t) = \{ i\in s : T_i \ge t \}.
\]

### Partial log-likelihood

Let \(t\) be a distinct event time in stratum \(s\), with \(d\) events at that time and event set \(D_s(t)\). Write \(\eta_i=\mathbf{x}_i^\top\beta\) and \(w_i=\exp(\eta_i)\).

**Breslow** (for a tied block at time \(t\)):

\[
\ell(\beta)\;+=\;\sum_{i\in D_s(t)} \eta_i\; -\; d\,\log\Big(\sum_{j\in R_s(t)} w_j\Big).
\]

**Efron** (averages denominators across \(d\) pseudo-steps):

\[
\ell(\beta)\;+=\;\sum_{i\in D_s(t)} \eta_i\; -\;\sum_{l=0}^{d-1}\log\Big(\sum_{j\in R_s(t)} w_j - \frac{l}{d}\sum_{i\in D_s(t)} w_i\Big).
\]

**Exact** (exact partial likelihood for tied failures):

\[
\ell(\beta)\;+=\;\sum_{i\in D_s(t)} \eta_i\; -\;\log\Big(\sum_{S\subseteq R_s(t),\;|S|=d} \exp\big(\sum_{i\in S} \eta_i\big)\Big).
\]

The exact method is evaluated using dynamic programming (Therneau-style), rather than enumerating all combinations.

### Optimization algorithm

BESHStatNG fits the model by **Newton-Raphson** on \(\ell(\beta)\):

\[
\beta_{new} = \beta - H(\beta)^{-1} U(\beta),
\]

where:

- \(U(\beta)\) is the score vector (first derivative of \(\ell\));
- \(H(\beta)\) is the observed information (negative Hessian of \(\ell\)).

Implementation details:

- The linear system \(H\,\Delta = U\) is solved using a **QR-based solver**.
- If **Initial parameter values** are supplied in the dialog, they are used as the optimizer starting point; otherwise fitting starts at \(\beta=0\).
- A **step-halving line search** is applied if \(\ell(\beta_{new})\) decreases.
- The optimizer checks the change in log-likelihood against \(\varepsilon\) and stops when the iteration budget is exhausted. An exhausted budget is a separate fit outcome.

---

## Inference and reported statistics

### Coefficients table

BESHStatNG reports for each covariate \(j\):

- **Coefficient**: \(\hat\beta_j\)
- **Std. Error**: \(\widehat{\mathrm{SE}}(\hat\beta_j)\) (model-based or robust; see below)
- **Z**: \(z_j = \hat\beta_j / \widehat{\mathrm{SE}}(\hat\beta_j)\)
- **P-value**: two-sided normal approximation, \(2\Phi(-|z_j|)\)
- **HR**: hazard ratio \(\exp(\hat\beta_j)\)
- **Confidence interval at level \(1-\alpha\)**: \(\exp\!\big(\hat\beta_j \pm z_{1-\alpha/2}\,\widehat{\mathrm{SE}}(\hat\beta_j)\big)\)

In the dialog, **Alpha** is user-selectable. The default is \(\alpha=0.05\), which gives a 95% confidence interval.

### Model information

- **Chi2 (Null model - final solution)**: likelihood ratio statistic

\[
\chi^2_{LR}= -2\,(\ell_0-\ell_{fit})\;\sim\;\chi^2_{p},
\]

where \(\ell_0\) is the log-likelihood at \(\beta=0\) and \(p\) is the number of covariates.

- **Chi2 Score Test**: the Cox score test evaluated at \(\beta=0\)

\[
\chi^2_{Score} = U(0)^\top I(0)^{-1} U(0)\;\sim\;\chi^2_{p}.
\]

- **Log likelihood with no covariates**: \(\ell_0\)
- **Final Log likelihood**: \(\ell_{fit}\)
- **Number of iterations**, **Converged?**, **N**, **Events**, **Method** (tie handling).

---

## Variance estimation

BESHStatNG maintains **two** covariance matrices:

- **Model-based**: \(\widehat{\mathrm{Var}}(\hat\beta)=(-H(\hat\beta))^{-1}\)
- **Robust (optional)**: Lin--Wei--Ying sandwich (see below)

The **main coefficient table** uses:

- model-based SEs when **Robust Variance** is **unchecked**;
- robust SEs when **Robust Variance** is **checked**.

!!! important
    Centered scaled Schoenfeld residuals use model-based covariance. The PH score test uses model-based risk-set information at the fitted coefficients. The coefficient table continues to use sandwich standard errors and confidence intervals when robust inference is selected.

### Model-based covariance

Let \(H(\hat\beta)\) be the observed information matrix accumulated during fitting (negative Hessian). The model-based covariance is

\[
\widehat{\mathrm{Var}}(\hat\beta) = \big(-H(\hat\beta)\big)^{-1}.
\]

### Negative Hessian (observed information)

Let \(\eta_i=\beta^\top x_i\) and define the risk set at time \(t\) as \(R(t)=\{j: t_j \ge t\}\).
For any event time \(t\), define the weighted sums over the risk set:

\[
S^{(0)}(t)=\sum_{j\in R(t)} e^{\eta_j},\quad
S^{(1)}(t)=\sum_{j\in R(t)} x_j e^{\eta_j},\quad
S^{(2)}(t)=\sum_{j\in R(t)} x_j x_j^\top e^{\eta_j}.
\]

Then the **negative Hessian** of the Cox partial log-likelihood (i.e., the observed information matrix) under **Breslow** ties is:

\[
-\,\frac{\partial^2 \ell(\beta)}{\partial\beta\,\partial\beta^\top}
=\sum_{t \in \mathcal{T}} d(t)\left[
\frac{S^{(2)}(t)}{S^{(0)}(t)}
-\frac{S^{(1)}(t)}{S^{(0)}(t)}\left(\frac{S^{(1)}(t)}{S^{(0)}(t)}\right)^\top
\right],
\]

where \(\mathcal{T}\) is the set of distinct event times and \(d(t)\) is the number of events at time \(t\). For Efron and Exact ties, the information uses the corresponding tie-adjusted denominators; the expression above is the standard Breslow form.

Equivalently, using the weighted mean \(\bar x(t)=S^{(1)}(t)/S^{(0)}(t)\),

\[
I(\beta)=\sum_{t \in \mathcal{T}} d(t)\sum_{j\in R(t)} w_j(t)\,
\bigl(x_j-\bar x(t)\bigr)\bigl(x_j-\bar x(t)\bigr)^\top,
\quad
w_j(t)=\frac{e^{\eta_j}}{S^{(0)}(t)}.
\]

### Robust (sandwich) covariance (Lin--Wei--Ying)

If **Robust Variance** is checked, BESHStatNG additionally computes

\[
\widehat{\mathrm{Var}}_{rob} = H^{-1}\,\Big(\sum_{i=1}^n U_i U_i^\top\Big)\,(H^{-1})^\top,
\]

where \(U_i\) is the **per-subject score residual vector** and \(H^{-1}=\big(-H(\hat\beta)\big)^{-1}\).

When robust variance is selected, the coefficient table uses \(\sqrt{\mathrm{diag}(\widehat{\mathrm{Var}}_{rob})}\) as standard errors and the results sheet includes the footnote:

> Standard Errors are based on Lin--Wei--Ying robust sandwich variance.

---

## Baseline and adjusted survival curves

BESHStatNG creates an **Adjusted Curves** worksheet with:

- baseline survival \(S_0(t)\) and cumulative hazard \(H_0(t)\) by stratum;
- an **Adjusted Survival** column based on user-entered covariate values.

### Baseline hazard / survival

For each stratum and each distinct event time \(t\), the baseline cumulative hazard is incremented as:

- **Breslow** (and used for baseline even when the fit uses **Exact**, matching common software behavior):

\[
\Delta H_0(t) = \frac{d}{\sum_{j\in R(t)} \exp(\eta_j)}.
\]

- **Efron**:

\[
\Delta H_0(t) = \sum_{l=0}^{d-1} \frac{1}{\sum_{j\in R(t)} \exp(\eta_j) - (l/d)\sum_{i\in D(t)}\exp(\eta_i)}.
\]

Baseline survival is then

\[
S_0(t)=\exp\big(-H_0(t)\big).
\]

### Adjusted survival in this add-in

In the **Adjusted Curves** sheet, BESHStatNG computes the displayed baseline from the **fitted model** (i.e., using the fitted coefficients \(\hat\beta\) in the risk scores when estimating \(\hat H_0(t)\)). The adjusted survival for a covariate profile \(\mathbf{z}\) is then:

\[
S_{adj}(t\mid \mathbf{z}) = S_{0,\text{fit}}(t)^{\exp(\mathbf{z}^\top\hat\beta)}
= \exp\!\left(-\hat H_{0,\text{fit}}(t)\,\exp(\mathbf{z}^\top\hat\beta)\right).
\]

This is implemented directly in Excel as `BaselineSurvival ^ exp(b1*z1 + ... + bp*zp)`.

!!! note "Consistency with standard Cox prediction"
    This is the standard Cox prediction formula and should closely match R's `survfit(fit, newdata=...)` when the same tie method and covariate coding are used. For the closest match to the **baseline columns** shown in the sheet (baseline at \(x=0\)), use R's `basehaz(fit, centered=FALSE)`.

!!! note "Stratified models"
    The default adjusted curve formula references the **first stratum's** baseline. If you fit a stratified model, you can change the formula (and chart X-axis range) to use the baseline columns for the desired stratum.

---

## Residuals and influence diagnostics

BESHStatNG always creates a **Residuals** worksheet containing aligned input data and the residual blocks Core computed. Checking **Residuals** requests the full diagnostics below.

### Residual output columns

The residual export uses grouped headers. The second header row contains the actual column names, in this order:

- **Data**: `Row ID`, `Time`, `Censorship`, covariates
- **Score Residuals**: `Row ID`, then one column per covariate
- Scalar residuals: `Martingale Residuals`, `Deviance Residuals`, `Cox-Snell Residuals`, `Likelihood Displacement`
- **Schoenfeld Residuals**: one column per covariate (events only)
- **Scaled Schoenfeld Residuals**: one column per covariate (events only)
- **Scaled Score Residuals (delta-betas)**: one column per covariate (dfbeta)
- **Standardized (delta-betas) Residuals**: one column per covariate (dfbetas)

See the provided file for exact formatting: [033cox_residuals.csv](../assets/data/033cox/033cox_residuals.csv)

### Score residuals (per-subject score contributions)

For subject \(i\), the score residual is a \(p\)-vector \(U_i\) such that

\[
U(\hat\beta)=\sum_{i=1}^n U_i.
\]

BESHStatNG computes score residuals using counting-process notation:

\[
\Delta U_i(t) = \big(\mathbf{x}_i-\bar{\mathbf{x}}(t)\big)\,\Delta M_i(t),\quad
\Delta M_i(t)=\Delta N_i(t)-Y_i(t)\exp(\eta_i)\,\Delta H_0(t),
\]

summed over event times within each stratum.

### Martingale residuals

Martingale residuals are

\[
M_i = \delta_i - \hat\Lambda_i(T_i),\qquad \hat\Lambda_i(t)=\exp(\eta_i)\,\hat H_{0,\,\text{fit}}(t),
\]

where \(\hat H_{0,\,\text{fit}}\) is computed using the **fitted** coefficients (this matches R's `basehaz(fit)` convention).

### Deviance residuals

Deviance residuals symmetrize martingale residuals:

\[
D_i = \mathrm{sign}(M_i)\,\sqrt{\max\{0,-2\,[M_i+\delta_i\log(\delta_i-M_i)]\}}.
\]

For \(\delta_i=1\), this is \(\mathrm{sign}(M_i)\sqrt{-2\,[M_i+\log(1-M_i)]}\). For \(\delta_i=0\), it reduces to \(\mathrm{sign}(M_i)\sqrt{-2M_i}\).

### Cox--Snell residuals (implementation note)

In this add-in, **Cox--Snell residuals use the fitted-model baseline cumulative hazard** (the same baseline used on the **Adjusted Curves** sheet):

\[
\text{CS}_i = \exp(\eta_i)\,\hat H_{0,\,\text{fit}}(T_i),
\qquad \eta_i=\mathbf{x}_i^\top\hat\beta.
\]

With this definition, the martingale residual satisfies the usual identity

\[
M_i = \delta_i - \text{CS}_i
\]

(up to floating-point rounding), because both quantities use the same fitted baseline cumulative hazard.

### Schoenfeld residuals

For events only (\(\delta_i=1\)) at time \(t\):

\[
r_i^{Sch} = \mathbf{x}_i - \bar{\mathbf{x}}(t),
\]

where \(\bar{\mathbf{x}}(t)\) is the risk-set weighted mean. Under **Efron** ties, BESHStatNG uses the usual fractional risk-set adjustment across tied failures. Censored observations have `NaN`/blank Schoenfeld residuals.

### Scaled Schoenfeld residuals

BESHStatNG scales Schoenfeld residuals as

\[
r_i^{Scaled} = m\,\widehat{\mathrm{Var}}_{\text{model}}(\hat\beta)\, r_i^{Sch},
\]

where \(m\) is the number of events and \(\widehat{\mathrm{Var}}_{\text{model}}\) is the **model-based** covariance matrix.

### Dfbeta and dfbetas

BESHStatNG computes these using the **model-based** covariance matrix.

- **Dfbeta** (delta-betas): approximate change in coefficients due to case \(i\)

\[
\mathrm{dfbeta}_i \approx \widehat{\mathrm{Var}}_{\text{model}}(\hat\beta)\,U_i.
\]

- **Dfbetas**: standardized dfbeta in SE units

\[
\mathrm{dfbetas}_{ij}=\frac{\mathrm{dfbeta}_{ij}}{\sqrt{\widehat{\mathrm{Var}}_{\text{model}}(\hat\beta)_{jj}}}.
\]

### Likelihood displacement (influence)

BESHStatNG outputs an approximate likelihood displacement:

\[
LD_i \approx U_i^\top\,\widehat{\mathrm{Var}}_{\text{model}}(\hat\beta)\,U_i.
\]

Large values can indicate influential observations (analogous to `ldcase` in R).

---

## PH assumption tests

Enable **Tests for Proportional Hazard Assumption** in Windows or **Proportional
hazards score test** in Office. This option is off initially. For each
transformation the report tests whether the fitted log hazard ratios have a
time trend. The test uses the full fitted design and conditions on the fitted
main effects.

- **Time** uses the original follow-up time.
- **Log time** uses the natural logarithm. A zero-time failure makes this
  transformation unavailable. A zero-time censor can remain in the fitted sample.
- **Rank time** uses one-based average ranks for tied times.
- **KM**, the default in R's `cox.zph`, uses the pooled Kaplan–Meier failure
  probability just before each failure time. At a shared time the pre-jump
  value is used and same-time censors are still at risk.

Ranks and Kaplan–Meier use every fitted row, including censored rows, and pool
the strata for the time transformation. Each transformation is centered over
failures. The regression risk sets and their score contributions are calculated
within strata. For comparison with `survival::cox.zph`, match the fitted
observations, coefficient order and coding, fitted coefficients, ties, strata,
time preprocessing, transformation and hypothesis scope. BESHStatNG uses exact
equality of follow-up times. R may first coalesce nearly equal times with its
default `timefix` setting.

Each expanded coefficient has a one-degree-of-freedom test. A term with multiple
columns, such as a factor or an interaction, has a joint row with one degree of
freedom per column when the authored assignment is available. Single-column
terms are represented by their coefficient rows. **GLOBAL** tests all expanded
coefficients jointly. The information incorporates correlations among effects,
so the global statistic can differ substantially from the sum of the marginal
statistics. The table shows chi-square, its upper-tail p-value, scope, degrees
of freedom for available statistics, and any unavailable transforms.

The score test uses Efron or Breslow diagnostic risk sets as indicated.
Exact coefficient fits use the Breslow diagnostic convention at the
Exact-fitted coefficients. A robust fit uses model-based information for
this diagnostic and the selected sandwich variance for coefficient inference.
A constant transformed failure time or insufficient time-effect information
can make a test unavailable. The table identifies affected transforms.

A small p-value is evidence of time dependence for the tested effect or set of
effects along the chosen time transformation. A large p-value provides limited
evidence against proportional hazards and cannot establish proportionality.
Prespecify a primary transformation for formal interpretation. Treat comparisons
among the four columns as exploratory because inspecting several p-values
increases the opportunity to find a small one. The score test and the
Schoenfeld residual plots serve different purposes. The plots retain their
existing residual definitions.

### Worked checks

Use [the 24-row data](../assets/data/cox-ph-efron-data.csv) with `time`, `status`
and 18 events. Choose Efron ties and enter predictors `x1` then `x2`.

| Host | Initial parameter values | Format |
| --- | --- | --- |
| Windows Excel-DNA | `0.1 -0.1` | Space-separated numbers |
| Office task pane | `0.1, -0.1` | Comma-separated numbers with decimal points |

Using rank, the coefficient chi-square values are
approximately 2.889588 and 1.172150, with p-values 0.089154 and 0.278960. The
joint rank test gives χ² = 8.495809, df = 2 and p = 0.014294. The marginal
statistics sum to 4.061739.

For [the eight-row arithmetic control](../assets/data/cox-ph-breslow-data.csv),
use Breslow ties. At β = 0 the two failure risk sets have sizes 8 and 4 and
contain two failures each. Both risk-set means are 1/2. Their score
contributions are +1 and −1 and their information contributions are both 1/2.
The event midranks are 2 and 6. The pre-jump KM values are 0 and 1/4. All four
transforms give χ² = 4, df = 1 and p ≈ 0.0455002638963584 for both rows of the
test report.

Download the inputs and run the [R check](../assets/data/cox-ph-reference.R)
using `survival` 3.8-3 or the [Python risk-set check](../assets/data/cox-ph-reference.py)
using NumPy and SciPy. Each script reads the two CSV files from its working directory.

### Test proporcionality rizík

Vo Windowse zapnite **Tests for Proportional Hazard Assumption**. V Office
zapnite **Skórový test proporcionality rizík**. Test je predvolene vypnutý.
Tabuľka uvádza výsledky pre čas, logaritmus času, poradie a Kaplanovu–Meierovu
transformáciu, ktorá je predvolená v R. Ak má udalosť nulový čas, nie je
dostupný logaritmus. Celkový riadok **GLOBAL** je spoločný test všetkých
koeficientov. Pri exaktnom odhade používa test Breslowove rizikové množiny.
Pri robustnej inferencii používa test informáciu podľa modelu.

V príklade je 24 pozorovaní a 18 udalostí. Zvoľte Efronovu metódu a poradie
prediktorov `x1`, potom `x2`. Vo Windowse zadajte `0.1 -0.1` (oddelené medzerou).
V Office zadajte `0.1, -0.1` (oddelené čiarkou, s desatinnou bodkou).

Malá p-hodnota svedčí o zmene účinku v čase pre zvolenú transformáciu.
Veľká p-hodnota proporcionalitu nepotvrdzuje. Primárnu transformáciu určte
vopred. Porovnanie viacerých transformácií berte ako prieskumné.

---

## Output worksheets

### Cox Regression (main results)

![Cox regression - results](../assets/images/033cox/033cox_results1.png)

The main results include:

1. Coefficients table (Coefficient, SE, Z, P-value, HR, confidence interval at the selected level).
2. Model info (LR chi-square, score test, log-likelihoods, iterations, N, events, tie method).
3. Optional covariance matrix (model-based and/or robust, depending on options).
4. Optional PH score tests.
5. Optional iteration details table.

### Adjusted Curves (baseline + adjusted survival)

![Cox regression - adjusted curves](../assets/images/033cox/033cox_results2.png)

This sheet contains baseline survival and cumulative hazard (by stratum), the **Adjusted Survival** column, and a small table where you enter covariate values (highlighted in yellow).

### Residuals

If residuals are requested, BESHStatNG writes a **Residuals** sheet containing:

- Row ID, time, event indicator, covariates, then
- blocks for: score residuals, Schoenfeld residuals, scaled Schoenfeld residuals, dfbeta, dfbetas, martingale, deviance, Cox--Snell, likelihood displacement.

The residual output produced from the example dataset is provided here: [033cox_residuals.csv](../assets/data/033cox/033cox_residuals.csv)

---

## Brief interpretation of the example output

From the example results (Efron ties, robust SEs):

- `COND` shows a statistically significant association with the hazard (HR > 1, p < 0.01).
- `T_STAGE` is also significant (HR > 1, p < 0.05).
- Other covariates are not significant at the 0.05 level in this example.

Interpretation reminder: an HR of \(\exp(\hat\beta_j)\) is the multiplicative change in hazard for a one-unit increase in \(x_j\), holding other covariates constant.

---

## R code reference (to reproduce results)

The add-in is designed to closely match `survival::coxph` when you use the same tie method and risk set definition.

### Fit the model (coefficients + robust SEs)

```r
library(survival)

dat <- read.csv("033cox.csv")

# BESHStatNG uses: 1 = event, 0 = censored
fit <- coxph(
  Surv(TIME, Censorship) ~ SEX + AGE + TX + GRADE + COND + T_STAGE + N_STAGE,
  data = dat,
  ties = "efron",
  robust = TRUE,   # Lin-Wei-Ying sandwich SEs
  x = TRUE
)

summary(fit)
exp(coef(fit))
exp(confint(fit))

# Variance matrices
vcov_robust <- vcov(fit)        # robust when robust=TRUE
vcov_model  <- fit$naive.var    # model-based (needed to match BESHStatNG residual scaling)
```

### Residuals

```r
# Most residuals correspond directly to BESHStatNG outputs
score      <- residuals(fit, type = "score")
martingale <- residuals(fit, type = "martingale")
dev        <- residuals(fit, type = "deviance")
sch        <- residuals(fit, type = "schoenfeld")

# Note: R's scaledsch uses its own variance handling; to match the add-in,
# scale Schoenfeld residuals using the model-based covariance and m events.
#
# In R, `type="schoenfeld"` returns rows for events only;
# BESHStatNG outputs `NaN` for censored rows.

m <- sum(dat$Censorship == 1)
sc_sch_addin <- t(m * vcov_model %*% t(sch))

# Dfbeta / dfbetas (add-in uses model-based covariance)
score_mat <- as.matrix(score)
dfbeta_addin  <- t(vcov_model %*% t(score_mat))
dfbetas_addin <- sweep(dfbeta_addin, 2, sqrt(diag(vcov_model)), "/")

# Likelihood displacement (add-in uses model-based covariance)
ldcase_addin <- rowSums((score_mat %*% vcov_model) * score_mat)
```

### PH tests (cox.zph)

```r
# survival 3.8-3. Use coefficient rows and a joint GLOBAL row.
for (transform in c("identity", "log", "rank", "km")) {
  z <- cox.zph(fit, transform = transform, terms = FALSE, global = TRUE)
  print(z$table)
  joint_terms <- cox.zph(fit, transform = transform, terms = TRUE,
                       singledf = FALSE, global = TRUE)
  print(joint_terms$table)
}
```

### Baseline + adjusted survival curve (matching the add-in)

BESHStatNG's **Adjusted Curves** uses the baseline estimated from the **fitted** Cox model and then applies
\(S_{adj}(t)=S_0(t)^{\exp(\mathbf{z}^\top\hat\beta)}\).
To match the baseline columns produced by the add-in (baseline at \(x=0\)), use `basehaz(fit, centered=FALSE)`.

```r
# Baseline cumulative hazard from fitted model (baseline at x=0)
bh <- basehaz(fit, centered = FALSE)     # columns: time, hazard (cumhaz)
S0 <- exp(-bh$hazard)

# Example covariate pattern z (fill with your values)
z_df <- data.frame(SEX=1, AGE=60, TX=2, GRADE=1, COND=2, T_STAGE=4, N_STAGE=3)

# Linear predictor (no centering)
lp <- as.numeric(predict(fit, newdata = z_df, type = "lp"))

# Adjusted survival (matches add-in formula)
S_adj <- S0 ^ exp(lp)

plot(bh$time, S_adj, type = "s", xlab = "Time", ylab = "Survival")

# Direct R prediction (should be very close)
sf <- survfit(fit, newdata = z_df)
lines(sf$time, sf$surv, type = "s")
```

### Cox--Snell residuals

The add-in uses \(\text{CS}_i = \exp(\eta_i)\,H_{0,\text{fit}}(T_i)\), i.e., fitted-model baseline cumulative hazard.

```r
eta <- predict(fit, type = "lp")

# Fitted baseline cumulative hazard (baseline at x=0)
bh <- basehaz(fit, centered = FALSE)

# helper: fitted H0 at each subject's time (last value with time <= TIME)
H0_at_time <- function(t) {
  ii <- max(which(bh$time <= t))
  if (is.finite(ii)) bh$hazard[ii] else 0
}

H0_fit <- vapply(dat$TIME, H0_at_time, numeric(1))
coxsnell_addin <- H0_fit * exp(eta)
```

### Expected differences vs R

- The **Adjusted Curves** output is now based on the **fitted-model baseline** and should closely match `survfit(fit, newdata=...)` when the same tie method and covariate coding are used. Small differences can still occur due to rounding and minor implementation details (e.g., baseline centering conventions).
- With robust inference, the coefficient table uses sandwich standard errors. Residual scaling continues to use model-based covariance. For PH comparisons, match the settings and hypothesis in [PH assumption tests](#ph-assumption-tests).
- The **Exact** ties option can be slow in both environments for large tie blocks.

---

## References

- Cox, D. R. (1972). Regression models and life-tables. *Journal of the Royal Statistical Society: Series B*.
- Breslow, N. (1974). Covariance analysis of censored survival data. *Biometrics*.
- Efron, B. (1977). The efficiency of Cox's likelihood function for censored data. *Journal of the American Statistical Association*.
- Grambsch, P. M., & Therneau, T. M. (1994). Proportional hazards tests and diagnostics based on weighted residuals. *Biometrika*.
- Therneau, T. M., & Grambsch, P. M. (2000). *Modeling Survival Data: Extending the Cox Model*. Springer.

## See also
- [Kaplan–Meier Plot](kaplan-meier-plot.md)
- [Logrank Test](logrank-test.md)
- [Home](../index.md)

## Windows column selection — Time, event and predictor roles

Time/event, predictors and enabled auxiliary model roles retain the same source rows. Selecting columns with headers in row 1 and required data through row 7 gives the corresponding row-1-to-7 acquisition. A longer selected event or predictor column is considered when establishing the extent; an unrelated sheet column is not.

See [whole-column selection, headers, size limits and output anchors](../data-selection.md#whole-columns-in-windows-dialogs).

## Chart meaning and access

The returned owned chart receives both its baseline curve and the worksheet-linked Adjusted curve. The adjusted curve uses the displayed covariate inputs; the existing first-stratum default/time-selection limitation remains. No confidence limits are drawn. Deferred residual chart controls remain unavailable. See [chart descriptions and host limits](../implementation-notes.md#chart-descriptions-and-host-limits).

<a id="scientific-reconciliation-and-fit-lifecycle"></a>

## Comparing Cox residuals and checking a refit

Efron tied-event Schoenfeld residuals subtract the average risk-set covariate mean over all fractional tie steps from each failing subject's covariates. All failures at one time use the same mean; permuting tied subjects must not change their residuals. Breslow and untied definitions remain unchanged. Centered scaled residuals are event count times model-based covariance times raw Schoenfeld residual; unlike R's displayed scaled residuals they do not add beta. Robust inference uses its existing score aggregation; strata define separate risk sets and baselines, not a new cluster policy.

The baseline is uncentered at the zero covariate profile. Match tie convention, strata and covariate reference before comparing external baseline hazards or survival. Current martingale residuals use the baseline-plugin definition `event - H0(time)*exp(eta)`; deviance residuals transform those values. For Efron ties that exposure can differ from another package's fractional-risk residual convention. See [PH assumption tests](#ph-assumption-tests) for the separate score diagnostic and the settings to match in R.

After refitting, use the results for the current model and enable the required residual, robust covariance or proportional hazards options. The reported iteration count and trace count completed Newton steps. If a run is cancelled, rerun it to obtain current diagnostics. A sample with no events cannot identify Cox coefficients. An event-free stratum can still be present when other strata contain events. Treat estimates from an interrupted or nonconverged run as provisional.
