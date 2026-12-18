# Multiple Linear Regression (LM)

**Includes:** Ordinary and weighted least squares, categorical factors and interactions, optional intercept, term ANOVA, coefficient covariance, residual and influence diagnostics, VIF and partial predictor correlations. Windows offers Types I and III. The Office development workflow also offers Type II.
**Purpose:** Fit a standard linear regression model, report coefficients and ANOVA-style term tests.
 
---

## Overview

The current Windows preparation, Office workflow and LM worksheet function pass the selected alpha to the fit. An alpha of 0.05 gives 95% coefficient intervals where inference is available. The Windows screenshots below show the native interface.

Multiple linear regression models a continuous outcome \(y\) as a linear combination of predictors:

\[
y_i = \beta_0 + \beta_1 x_{i1} + \cdots + \beta_p x_{ip} + \varepsilon_i,\qquad i=1,\ldots,n,
\]

where \(\varepsilon_i\) are random errors (often assumed independent with mean 0 and constant variance). The fitted coefficients \(\hat\beta\) quantify the expected change in \(y\) for a one-unit change in a predictor, holding other predictors constant.

This add-in fits the model using **OLS** (all weights \(w_i=1\)) or **WLS** (user-specified positive weights), and reports:

- coefficient estimates, standard errors, t-tests, and confidence intervals,
- overall model fit (R², adjusted R², overall F-test),
- ANOVA decomposition and **Type I**, **II** and **III** term tests where the host offers them,
- multicollinearity and adjusted-association diagnostics (VIF and partial r),
- residual and influence diagnostics (optional).

---

## User interface

### Office worksheet workflow

1. Choose **Regression → Multiple Linear Regression (LM)**. Capture a contiguous worksheet range, or enter a worksheet-qualified reference. Select whether the first row contains headers. Read the current selection or validate the typed reference to discover the columns.
2. Select a numeric response, distinct predictors and an optional positive weight column. Mark categorical predictors in the visual editor. Add effects in the order you want, or switch to the manual formula field. With no visual effects, the selected predictors enter as main effects.
3. Keep or clear the intercept. Type III and residual output are initially selected. Covariance is initially off. Set alpha and the term test, then validate. Review the design columns, rank, residual degrees of freedom, used observations and omitted-row count.
4. Choose **Run analysis**. Inspect the coefficients, fit, overall and term ANOVA, VIF/partial correlations and selected supplemental tables. Select a destination and inspect it. Use the write button for an empty destination or explicitly approve the inspected occupied cells. Changing input or destination invalidates relevant validation or consent. A submitted write can leave partial changes if the host fails, so check the worksheet before trying again.

An Office formula is a right-hand side such as `factor('Treatment', ref=1) + 'Dose' + factor('Treatment', ref=1):'Dose'`. The response and intercept have separate controls. Use `+` between terms, `:` for explicit interactions, `^2` through `^16` for integer powers in manual formulas, and single quotes around headers. Double an apostrophe inside a quoted name. Relative letters refer to the selected predictor list. Excel expressions, `y ~ x`, R-style `*` expansion, and polynomial components inside interactions are outside the grammar.

All required model fields use one complete-observation mask. Blank required fields can be omitted with worksheet-row reasons or rejected. Unused columns have no effect on row admission. Required error cells and nonnumeric continuous values are validation errors. The Office workbook reader accepts numeric text with an invariant decimal point in continuous roles. Headers must identify columns unambiguously. Numeric factors retain their values, Boolean factors use 0/1, and text or mixed levels receive numeric codes in complete-case encounter order. With an intercept, the smallest observed code is the default reference. Explicit references must be observed. Without an intercept, all levels are included and the total sum of squares is uncentered. Selections with aliased terms or insufficient residual degrees of freedom require a revised design.

- **Type I** tests successive term blocks in their specified order. Powers of a predictor share the parent predictor's term block, following the Windows LM design.
- **Type II** tests each term after terms that do not strictly contain its base variables. Both nested models omit higher-order containing terms. The denominator comes from the full model.
- **Type III** tests a term's coefficient block with all other fitted columns retained. With treatment coding and an interaction, a main-effect test can depend on the other factor's reference level. This differs from a Type III hypothesis based on sum-to-zero contrasts.

Coefficient tests use one parameter at a time. An ANOVA row can test multiple parameters. Overall and term F tests calculate the upper tail directly. The write plan stores each available p-value as a number, including very small positive tails. Its displayed format can round to fewer digits. Coefficient inference uses the same weighted factorization with any combination of covariance and residual output settings.

Leverage is the diagonal of the projection of the weighted design. At unit leverage, the deleted residual, standardized residual and Cook's distance are undefined and are left blank. A representable near-unit case uses its computed distance from unit leverage. Perfect fits may have unavailable variance-dependent quantities even when leverage and fitted values are available. Office shows blank cells for undefined quantities and holds worksheet output if a numerical safety check fails.

A formula term such as `'X'^3` is evaluated from the captured numeric X using extra working precision. Only the requested powers are included. Coefficients remain in raw power units, including for sparse powers and models without an intercept. A worksheet column supplied as a predictor enters with its captured values. For an ill-conditioned polynomial, such as the NIST Filip example, rounding the individual powers in advance can change reported standard errors. Compare an explicit design with a reference calculated from those exact column values.

The Filip validation fits the certified model from the original X and Y data with authored powers. The same fit is also checked against a high-precision reference for the captured binary64 X and Y values. A separate comparison uses the exact bits of precomputed worksheet predictors. In the Filip example, the B2 standard error is about 466.47757213 for the authored polynomial and 466.47758154 for the supplied predictor columns in the managed reference design.

### Pasteable Office control

Paste this tab-separated example into an empty worksheet. Select response **Y** and predictor **X**. Use the default intercept, leave **Unused** out of the model, and choose any term test. Expected intercept and slope are 0.8 and 2.1, with residual SS 1.9 and 3 residual degrees of freedom. The row with response 17 is omitted because X is blank. The two retained tables identify residuals and omitted cases by worksheet row.

```text
Y	X	Unused
1	0
3	1
17
4	2
8	3	5
9	4
```

Independent checks for the hand control, the weighted and no-intercept fits, the unbalanced factorial model and the direct F survival probability are available as [R](../assets/data/linear-model-reference.R) and [Python](../assets/data/linear-model-reference.py) downloads.

For the small-tail control, put X = 0 through 19 into one column. Set Y to `1 + 2*X + 0.01` for even X and `1 + 2*X - 0.01` for odd X. Fit Y on X with an intercept. The overall F statistic is about 24,117,736.5 with 1 and 18 degrees of freedom. Its p-value is about \(1.33259 \times 10^{-56}\).

### Windows dialog

### Select Variables

![Multiple linear regression - select variables](../assets/images/032linearmodel/032linearmodel_inputs1.png)

1. **Dependent Variable (Outcome)**: numeric response \(y\).
2. **Predictor Variable(s)**: covariates used to build the design matrix \(X\).
3. **Weights** (optional): if supplied, the model is fit by **weighted** least squares with weights \(w_i>0\).

### Build Model

![Multiple linear regression - build model](../assets/images/032linearmodel/032linearmodel_inputs2.png)

- Use **Add >>** to move selected variables into **Selected Effects** as **main effects**.

#### Adding categorical factors

- **Add as Categorical Factor >>**: marks the selected predictor(s) as categorical main effects in the linear model.
- The Windows dialog uses numeric-coded factors, for example `0/1` or `1/2/3`. Office also accepts typed text levels.
- Categorical predictors can be used as main effects and in interactions.
- Interactions are expanded after reference coding: factor × continuous interactions create one product column per non-reference factor level; factor × factor interactions create product columns for non-reference level combinations.
- Polynomial subterms inside interactions are not supported; create polynomial main effects separately when needed.

#### Adding polynomial and interaction terms

The LM dialog can also create derived terms directly from the selected variables:

- **Poly >>**: creates polynomial terms for the currently selected variables in **Selected Variables**.
  - Choose the degree using the spin control (e.g. `2` for squared terms).
  - A polynomial effect is shown in **Selected Effects** using the convention: `"Age | VarA"^2`
    - The quoted part (`"Age | VarA"`) is the underlying *raw* variable.
    - The coefficient/term label is reported as `Age^2` (based on the header portion of the variable name).

- **2-way Interactions >>**: creates *all pairwise* interactions among the currently selected variables in **Selected Variables**.
  - Interaction effects are shown using the convention: `"Age | VarA":"Sex | VarB"`
  - The coefficient/term label is reported as `Age:Sex`.

- **Custom Interaction >>**: (advanced) creates a single interaction term from the currently selected variables (e.g. a 3-way interaction).  
  Use this when you want one combined interaction term instead of all pairwise combinations.

**Important notes**

- Derived terms are supported for **Multiple Linear Regression (LM)**.
- **Type I sum-of-squares** depends on the **order** of terms in **Selected Effects**. If you use Type I SS, arrange the list (remove and re-add effects in the desired sequence) in the intended sequence (e.g., add main effects before interactions).
- For **term-wise ANOVA**, polynomial terms are grouped with their corresponding main effect (e.g., `Age` and `Age^2` are tested as a single term with multiple degrees of freedom).
- **Intercept**: include or exclude \(\beta_0\). When excluded, the total sum-of-squares and R² follow the **uncentered** convention.
- For a **categorical predictor with an intercept**, the model uses the smallest observed numeric level as the reference level.
- If the model is fit **without an intercept**, all observed levels are included and no reference level is omitted.

### Options

![Multiple linear regression - options](../assets/images/032linearmodel/032linearmodel_options.png)

**Sum-of-squares decomposition**

- **Type I Sum-of-Squares**: sequential (depends on the order of effects in **Selected Effects**).
- **Type III Sum-of-Squares**: partial (tests each effect adjusting for all other effects).

**Model output / diagnostics**

- **Compute Residuals**: exports fitted values, residuals, leverage, standardized residuals, Cook’s distance, and jackknife/PRESS residuals to the **Data** sheet.
- **Covariance Matrix of Parameters**: prints \(\widehat{\mathrm{Var}}(\hat\beta)\) to the **LM** sheet.

---

## Example dataset

Download the example dataset used here: [038zeroinflatedpoisson.csv](../assets/data/038zeroinflatedpoisson/038zeroinflatedpoisson.csv)

The dataset contains:

- `count`: outcome \(y\) (numeric).
- Predictors: `child`, `camper`, `persons`, `nofish`, `livebait`, `xb`.

The residual output for the example is provided as: [032linearmodel_residuals.csv](../assets/data/032linearmodel/032linearmodel_residuals.csv)

---

## Model and estimation

### OLS / WLS objective

Let \(X\in\mathbb{R}^{n\times p}\) be the design matrix (including an intercept column if selected), \(y\in\mathbb{R}^n\) the response, and \(W=\mathrm{diag}(w_1,\ldots,w_n)\) a diagonal matrix of **positive** weights.

The fitted coefficients minimize the weighted sum of squares:

\[
\mathrm{SSE}(\beta) = \sum_{i=1}^n w_i (y_i - x_i^\top\beta)^2
= (y - X\beta)^\top W (y - X\beta),
\]

with solution (when \(X^\top W X\) is full rank):

\[
\hat\beta = (X^\top W X)^{-1} X^\top W y.
\]

### Implementation details

BESHStatNG computes WLS by the standard transformation:

\[
y_i^{*} = \sqrt{w_i}\,y_i,\qquad x_i^{*} = \sqrt{w_i}\,x_i,
\]

then solves an OLS problem on \((X^{*},y^{*})\).


Internally:

- the normal equations are formed via \(X^\top W X\) and \(X^\top W y\);
- coefficients are obtained by solving \((X^\top W X)\hat\beta = X^\top W y\) using a QR-based solver on \(X^\top W X\);
- \((X^\top W X)^{-1}\) for covariance/diagnostics is computed via a Cholesky-based matrix inverse.

---

## Inference and reported quantities

### Residual sums of squares and degrees of freedom

Let residuals be \(e = y - \hat y\) with \(\hat y = X\hat\beta\).

- Weighted residual sum of squares:

\[
\mathrm{SSE}=\sum_{i=1}^n w_i e_i^2.
\]

- Mean squared error:

\[
\mathrm{MSE}=\frac{\mathrm{SSE}}{n-p},
\qquad \text{with } df_{\mathrm{resid}} = n-p.
\]

- Total sum of squares:
  - if an intercept is included:

\[
\mathrm{SST}=\sum_{i=1}^n w_i (y_i-\bar y_w)^2,\quad
\bar y_w=\frac{\sum_i w_i y_i}{\sum_i w_i},
\]

  - if no intercept, the **uncentered** convention is used:

\[
\mathrm{SST}=\sum_{i=1}^n w_i y_i^2.
\]

- Regression sum of squares: \(\mathrm{SSR}=\mathrm{SST}-\mathrm{SSE}\).

Degrees of freedom:

- \(df_{\mathrm{model}} = p-1\) with intercept, else \(df_{\mathrm{model}}=p\),
- \(df_{\mathrm{total}} = n-1\) with intercept, else \(df_{\mathrm{total}}=n\).

For a categorical predictor with K observed levels:

- with intercept: the term contributes K-1 degrees of freedom
- without intercept: the term contributes K degrees of freedom

In the ANOVA table, all dummy columns for a categorical predictor are tested together as a single term.

### R² and adjusted R²

\[
R^2 = 1-\frac{\mathrm{SSE}}{\mathrm{SST}},\qquad
\bar R^2 = 1-(1-R^2)\frac{df_{\mathrm{total}}}{df_{\mathrm{resid}}}.
\]

### Coefficient covariance, t-tests, and confidence intervals

The (model-based) coefficient covariance is

\[
\widehat{\mathrm{Var}}(\hat\beta)=\mathrm{MSE}\,(X^\top W X)^{-1}.
\]

Standard errors: \(\mathrm{SE}_j = \sqrt{\widehat{\mathrm{Var}}(\hat\beta)_{jj}}\).

t-statistics and two-sided p-values:

\[
t_j = \frac{\hat\beta_j}{\mathrm{SE}_j},\qquad
p_j = 2\left[1 - F_t\left(|t_j|; df_{\mathrm{resid}}\right)\right].
\]

Two-sided \(100(1-\alpha)\%\) confidence intervals:

\[
\hat\beta_j \pm t_{1-\alpha/2,\,df_{\mathrm{resid}}}\,\mathrm{SE}_j.
\]

### Overall model F-test

\[
\mathrm{MSR}=\frac{\mathrm{SSR}}{df_{\mathrm{model}}},\qquad
F=\frac{\mathrm{MSR}}{\mathrm{MSE}},
\]

with p-value \(1-F_F(F; df_{\mathrm{model}}, df_{\mathrm{resid}})\).  
(For an intercept-only model, \(df_{\mathrm{model}}=0\) and the overall F-test is undefined.)

### AIC, BIC, and log-likelihood

BESHStatNG reports the Gaussian log-likelihood using the **ML** variance estimator \(\hat\sigma^2 = \mathrm{SSE}/n\):

\[
\log L = -\frac{n}{2}\left[\log(2\pi\hat\sigma^2)+1\right],
\]

\[
\mathrm{AIC} = -2\log L + 2p,\qquad
\mathrm{BIC} = -2\log L + \log(n)\,p.
\]

!!! note "Constant-offset conventions"
    Some software reports \(n\log(\mathrm{SSE}/n)+2p\), which differs from the expression above by an additive constant \(n(\log(2\pi)+1)\). Model comparisons on the same data are unaffected by this constant offset.

---

## Term tests: Type I vs Type III sums of squares

BESHStatNG can compute an ANOVA-style table by **refitting reduced models** and comparing SSE.

### Type I (sequential) SS

Terms are added in the order shown in **Selected Effects**. For term \(k\),

\[
\mathrm{SS}_k^{(I)} = \mathrm{SSE}(\text{previous model}) - \mathrm{SSE}(\text{model with term }k\text{ added}),
\]

with \(df_k\) equal to the number of columns added for that term. The F-test uses

\[
F_k = \frac{\mathrm{SS}_k^{(I)}/df_k}{\mathrm{MSE}_{\text{full}}}.
\]

Type I results **depend on term order** when predictors are correlated.

### Type III (partial) SS

Each term is tested **adjusting for all other terms**. For term \(k\),

\[
\mathrm{SS}_k^{(III)} = \mathrm{SSE}(\text{reduced model without term }k) - \mathrm{SSE}(\text{full model}),
\]

with \(df_k\) equal to the number of columns dropped. The F-test uses

\[
F_k = \frac{\mathrm{SS}_k^{(III)}/df_k}{\mathrm{MSE}_{\text{full}}}.
\]

For single-degree-of-freedom terms, the Type III F statistic matches the squared t-test: \(F_k = t_k^2\).

---

## Residual and influence diagnostics

If **Compute Residuals** is enabled, the add-in exports a table (on the **Data** sheet) with:

- **Fitted**: \(\hat y_i\)
- **Residual**: \(e_i = y_i - \hat y_i\)
- **Leverage** (\(h_{ii}\)): diagonal of the WLS hat matrix

\[
h_{ii} = w_i\,x_i^\top (X^\top W X)^{-1} x_i
\]

- **Std. Residual** (internally studentized):

\[
r_i = \frac{\sqrt{w_i}\,e_i}{\sqrt{\mathrm{MSE}(1-h_{ii})}}
\]

- **Jackknife Residual** (deleted/PRESS residual):

\[
e_{(i)}=\frac{e_i}{1-h_{ii}}
\]

- **Cook’s D** (as implemented):

\[
D_i = \frac{w_i e_i^2}{p\,\mathrm{MSE}} \cdot \frac{h_{ii}}{(1-h_{ii})^2}.
\]

!!! note
    BESHStatNG reports the *internally* studentized residual and the PRESS residual. If you need externally studentized (deleted) residuals, you can compute them in R (`rstudent`) or from leave-one-out MSE.

---

## Multicollinearity and partial correlations: VIF table

The add-in reports a VIF table with one row per modeled predictor column (intercept excluded). The table includes:

\[
\mathrm{VIF}_j = (R^{-1})_{jj}.
\]

**Partial r**: the partial correlation between the response and predictor column \(j\), adjusting for the other modeled predictor columns. It is computed from the signed coefficient t-statistic and residual degrees of freedom:

\[
r_{y x_j \cdot X_{-j}} = \frac{t_j}{\sqrt{t_j^2 + \mathrm{df}_{\mathrm{resid}}}}.
\]

Large VIF values indicate strong linear dependence among predictors and inflated standard errors. The **Partial r** value ranges from -1 to +1 and gives the direction and strength of the predictor's adjusted linear association with the outcome.

---

## Output (worksheets)

### Data sheet

Contains:

1. **Row ID** (Excel row index of the retained observation),
2. the selected variables,
3. optional **Weights** column (if used),
4. optional residual diagnostics table (if enabled).

### LM sheet

![Multiple linear regression - results](../assets/images/032linearmodel/032linearmodel_results1.png)

![Multiple linear regression - results (continued)](../assets/images/032linearmodel/032linearmodel_results2.png)

The LM sheet includes:

- **Coefficient table**: estimate, SE, t, p-value, and confidence intervals.
- **Model summary**: \(n\), \(p\), df, \(R^2\), adjusted \(R^2\), overall F-test, logLik, AIC, BIC.
- **ANOVA (Overall fit)**: SSR/SSE/SST and overall F-test.
- **ANOVA (Type I or Type III)**: term tests based on selected SS type.
- **VIF / Partial r** table.
- Optional **Covariance Matrix of Parameters**.

If categorical predictors are used, the **Coefficient table**, **ANOVA table(s)**, **VIF / Partial r** table, and optional **Covariance Matrix** include footnotes identifying which predictors were treated as categorical and which reference levels were used. In coefficient-style tables, categorical predictors are expanded into indicator columns with labels such as `x1[2]`, `x1[3]`, etc., while ANOVA reports the grouped term using the base predictor name.

---

## R code to reproduce the example

This script reproduces the example output using base R plus `car` for Type III ANOVA and VIF.

```r
# Packages
library(car)      # Anova(type=3), vif()
# library(broom)  # optional for tidy output

dat <- read.csv("038zeroinflatedpoisson.csv")

# Fit OLS model (matches add-in example)
fit <- lm(count ~ child + camper + persons + nofish + livebait + xb, data = dat)

summary(fit)                 # coefficients with t-tests
confint(fit, level = 0.95)   # confidence intervals
vcov(fit)                    # covariance matrix of coefficients

# Overall ANOVA (model / residual / total)
anova(fit)                   # Type I (sequential) SS by default in base R

# Type III term tests (matches add-in when Type III selected)
Anova(fit, type = 3)         # partial SS/F tests

# VIF (matches add-in for OLS; WLS may differ by weighting convention)
vif(fit)

# Partial r values reported beside VIF in the add-in
tvals <- coef(summary(fit))[, "t value"]
partial_r <- tvals / sqrt(tvals^2 + df.residual(fit))
partial_r[names(partial_r) != "(Intercept)"]

# Diagnostics to match residual export
h <- hatvalues(fit)                          # leverage
e <- resid(fit)                              # raw residual
r_std <- rstandard(fit)                      # internally studentized residual
cook <- cooks.distance(fit)                  # Cook's D
press <- e / (1 - h)                         # jackknife / PRESS residual
yhat <- fitted(fit)

diag_tbl <- data.frame(
  Fitted = yhat,
  Residual = e,
  Leverage = h,
  Std.Residual = r_std,
  CooksD = cook,
  Jackknife.Residual = press
)

head(diag_tbl)

# Information criteria
logLik(fit)
AIC(fit); BIC(fit)
```

### Expected differences vs R

- **Type I SS** depends on predictor order in both environments. Ensure the same order in the Excel **Selected Effects** list and in the R formula. (If you need a different order in BESHstatNG, remove and re-add effects in the desired sequence.)
- **Type III SS** in R (`car::Anova(type=3)`) matches BESHStatNG when the same term structure, factor coding, and reference levels are used.
- **VIF**: BESHStatNG uses a **weighted** predictor correlation matrix for WLS; some R functions compute VIFs from the (unweighted) model matrix by default. For OLS, results should match closely.
- **Partial r**: BESHStatNG computes this from each coefficient t-statistic and the residual degrees of freedom. It should match software that uses the same design matrix, factor coding, weights, and coefficient inference.
- **AIC/BIC**: constant-offset conventions differ across some software; R’s `AIC(lm)`/`BIC(lm)` should match BESHStatNG’s convention for OLS.
- **Categorical predictors**: BESHStatNG can now treat numeric-coded predictors as categorical main effects directly from the LM dialog.
- To reproduce the same result in R, convert the predictor to a factor and use the same reference level. With an intercept, BESHStatNG uses the smallest observed numeric value as the reference level.

```r 
dat$x1 <- factor(dat$x1)
dat$x1 <- relevel(dat$x1, ref = as.character(min(as.numeric(as.character(dat$x1)))))
fit <- lm(y ~ x + x1, data = dat)
car::Anova(fit, type = 3)
```

---

## Notes and assumptions

- Observations with missing values in any selected variable (and in the weights column, if used) are removed during import.
- Weights must be **finite and strictly positive**.
- Standard linear model assumptions (linearity, independent errors, constant variance, and approximate normality for t/F inference) should be assessed using residual plots and domain knowledge.

---

## References

- Draper, N. R., & Smith, H. (1998). *Applied Regression Analysis* (3rd ed.). Wiley.
- Montgomery, D. C., Peck, E. A., & Vining, G. G. (2012). *Introduction to Linear Regression Analysis* (5th ed.). Wiley.
- Kutner, M. H., Nachtsheim, C. J., Neter, J., & Li, W. (2005). *Applied Linear Statistical Models* (5th ed.). McGraw-Hill/Irwin.
- Fox, J., & Weisberg, S. (2019). *An R Companion to Applied Regression* (3rd ed.). Sage. *(Type I/III tests, ANOVA conventions, VIF discussion in an applied context.)*

## See also

- [Generalized Linear Models (GLM)](generalized-linear-models-glm.md)
- [Theil–Sen Simple Regression](theil-sen-simple-regression.md)
- [One-way ANOVA](one-way-anova.md)

## Windows column selection — Response, predictors and ancillary roles

Choose the source worksheet and response/predictors in the list boxes. For headers in row 1 and selected numeric data through row 7, internally derived whole columns use the corresponding row-1-to-7 data. Weights/offsets where supported remain attached to their physical observation rows. No typed range control is implied by this example.

See [whole-column selection, headers, size limits and output anchors](../data-selection.md#whole-columns-in-windows-dialogs). Native Excel selection/placement remains an owner check.

### Fitted values, predictions and charts in Office

The optional fitted output retains source worksheet rows. Diagnostic charts use the same completed fit and report omitted points. An optional range with training predictor and offset headers supplies new observations for point predictions. [Regression predictions and diagnostic charts in Office](regression-diagnostics-office.md)
