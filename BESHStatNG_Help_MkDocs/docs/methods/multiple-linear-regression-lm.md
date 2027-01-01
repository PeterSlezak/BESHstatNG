# Multiple Linear Regression (LM)

**Includes:** Ordinary, supplied-weight and estimated-weight least squares, model-based and HC0–HC3 coefficient inference, categorical factors and interactions, optional intercept, term ANOVA, coefficient covariance, residual and influence diagnostics, VIF and partial predictor correlations. Windows offers Types I and III. The Office workflow also offers Type II.
**Purpose:** Fit a standard linear regression model, report coefficients and ANOVA-style term tests.
 
---

## Overview

The current Windows preparation, Office workflow and LM worksheet function pass the selected alpha to the fit. An alpha of 0.05 gives 95% coefficient intervals where inference is available. The Windows screenshots below show the native interface.

Multiple linear regression models a continuous outcome \(y\) as a linear combination of predictors:

\[
y_i = \beta_0 + \beta_1 x_{i1} + \cdots + \beta_p x_{ip} + \varepsilon_i,\qquad i=1,\ldots,n,
\]

where \(\varepsilon_i\) are random errors (often assumed independent with mean 0 and constant variance). The fitted coefficients \(\hat\beta\) quantify the expected change in \(y\) for a one-unit change in a predictor, holding other predictors constant.

This add-in fits the model using **OLS** (all weights \(w_i=1\)) or **WLS** (positive supplied or estimated precision weights), and reports:

- coefficient estimates, standard errors, t-tests, and confidence intervals,
- overall model fit (R², adjusted R², overall F-test),
- ANOVA decomposition and **Type I**, **II** and **III** term tests where the host offers them,
- multicollinearity and adjusted-association diagnostics (VIF and partial r),
- residual and influence diagnostics (optional).

---

## Stepwise model selection

Stepwise selection is off when you open a regression workflow. In Windows, open **Model Selection** after defining the effects on **Build Model**. In the Office task pane, use **Model selection** below the formula builder. Enable the search and run the analysis through the usual **Calculate** or **Run analysis** button. Review the selection and fitted model before confirming worksheet output.

**Stepwise selection is exploratory. The chosen model can change with the sample or starting model. Ordinary p-values and intervals ignore the selection process. Validate predictions on independent data and retain scientifically required variables.**

- The authored effects and any generated candidates form the upper model. **Protect** marks effects that must stay in the model. Forward starts with the protected effects. Backward starts with the whole upper model and considers deletions. Both directions start with the upper model and can add or drop terms at every step. **Use a custom starting model** allows a different starting subset containing all protected effects.
- A factor or interaction moves as a whole, with all associated design columns. Include the immediate parent effects of every interaction. For example, \(A:B:C\) requires \(A:B\), \(A:C\) and \(B:C\), which in turn require their main effects. For a separate power, include the preceding power. Add missing parents to the authored effects or remove the dependent term. With the intercept off, protect an estimable nonempty lower model.
- The intercept setting stays fixed. The Windows Power link uses the same finite nonzero exponent for all models. Choose Log for a logarithmic link. An intercept with zero selected effects is a real fitted model. The same observations are used throughout, after applying the selected missing-data policy to all upper effects and fixed roles. A row absent because of a missing upper-model predictor stays absent even if that predictor is dropped.
- The path reports the starting model, accepted moves, degrees of freedom, scores or tests, and why the search stopped. The optional trace retains up to 5,000 entries, including the unchanged model and considered moves. The summary gives the omitted count. Trace truncation does not interrupt the search. Information criteria and adjusted R² evaluate the full neighborhood before committing a step. An IC difference within \(10^{-8}\) retains the current model, and equally improving moves follow the original effect order.
- The default limits are 1,000 accepted moves and 1,000 distinct candidate fits. A budget cutoff, an unresolved candidate, an invalid start or a cycle stops the search. Use the diagnostic to revise the model before writing results. Clear supplied coefficient starting values when enabling selection.

### Candidate generation and hierarchical block entry

The controls under **Candidate terms** are independent and off by default. **Generate two-way interactions** adds distinct pairs. **Generate three-way interactions** adds distinct triples and their two-way parents. **Generate polynomial terms** adds every power from 2 through the chosen maximum degree, initially 2, for continuous predictors. The automatic degree range is 2–16. Interactions can combine continuous predictors and categorical factors. Factor powers and interactions involving existing powers are outside the generator.

Add the desired main effects using the existing builder, or specify them in the Office formula. Check at least one predictor in **Predictors for generation**. Clearing a predictor there leaves its main effect and manually authored terms in the model. The candidate preview and Protect/Start table show the effective scope. If a preview is invalid, such as when triples take the scope over its limit, fitting is blocked and compatible Protect and Start choices return when the scope is valid again. A valid pool change that removes candidate terms also removes their Protect and Start choices. Expanding the pool again makes those terms available for fresh choices.

Generated terms follow the manual terms. Pairs precede triples, and powers proceed from lower to higher degree. Within each group, terms follow the ascending numeric positions of their main effects in the authored sequence, compared from the first position onward. For example, with mains **Z, A, B** in that order, the pair of **Z** and **A** takes precedence over the pair of **A** and **B** when their improvements tie. Narrowing the pool retains that priority among the remaining terms. Factor coding and references come from the model. Preview sizes count named effects, coded columns and fitted parameters separately. A three-level factor contributes two columns with an intercept and three without. Estimates for unknown factor levels assume two levels. ZIP also fits the coefficients of the fixed inflation formula.

**Allow hierarchical block entry** lets an absent target enter jointly with only its missing parents and ancestors. For example, with **A** present, **A:B** can enter together with **B** in one move. All three mains and all three pairs are required for a triple. A degree-three power needs the square and the main effect. Required ancestors stay in the model while their child remains, even if they have large individual p-values. The search compares the entire block against the current model in one fit and one joint test or score comparison. A whole factor can contribute several degrees of freedom. Removal still considers one eligible effect at a time.

For a clear block-entry example use **Forward** or a reduced custom starting model. **Backward** has no entry moves. Selection is greedy and depends on the allowed neighbors and starting model. The final model's ordinary tests and intervals are conditional on that selected model.

The preview bounds generation to 10,000 potential additions and 2,048 effective effects. Narrow the pool or lower the degree if the preview reaches a limit. The start and each proposed fit must satisfy the host's column and workspace limits. Selection with these controls uses at most 4,000,000 expanded design cells per fitted model. The Office task pane applies its existing limits, including a 128-column specification cap and the stricter NB2 limit. Windows applies a 2,048-column ceiling for these comparisons and checks the NB2 and ZIP workspaces. A wide upper model can still have an admissible reduced start.

Long report cells continue in **Selection text details**. Its row and column numbers count from the top left of the named report table, including its title and headers. To recover the original text, join the original cell and its numbered continuation parts in order, preserving spaces and separators already present in the parts. If the output limit prevents writing the continuation table, increase the limit and retry worksheet output for the retained fit.

#### Worked examples

Open each CSV in a disposable workbook. In Windows choose **Multiple Linear Regression (LM)**, set **Y** as the response, and add the listed continuous predictors on **Build Model**. In the Office task pane choose **Linear model**, set the same roles, and add the predictors as main effects in the model builder. Keep the intercept, use OLS, and choose **Forward** and **AIC** with no protected terms and the default start. Apply the generation setting in the table. Run once with block entry off, then enable it and run again.

| Data | Main effects and setting | Block entry off | Block entry on |
| --- | --- | --- | --- |
| [Pure interaction](../assets/data/stepwise-pure-interaction.csv) | A, B. Generate two-way interactions. | Intercept only, AIC 103.2827663423. | One move adds A, B and A:B. AIC 77.5867428405, RSS 64, K = 5. |
| [Pure quadratic](../assets/data/stepwise-pure-quadratic.csv) | X. Generate powers through degree 2. | Intercept only, AIC 125.6873611662. | One move adds X and X². AIC 50.8945977170, RSS 10, K = 4. |
| [Pure triple](../assets/data/stepwise-pure-triple.csv) | A, B, C. Generate three-way interactions. | Intercept only, AIC 103.2827663423. | One move adds all seven effects. AIC 85.5867428405, RSS 64, K = 9. |

With **Significance thresholds** and block entry on, the joint entry tests are F(3,12) = 25, F(2,17) = 428.4 and F(7,8) ≈ 7.14285714 respectively. In the interaction example, protecting A leaves a two-degree-of-freedom block containing B and A:B. Use the supplied [reference calculations](../assets/data/stepwise-block-reference.py) to regenerate the inputs and calculate OLS reference values.

#### Worksheet formulas

The Excel-DNA worksheet functions `BESH.REGR.LM_FIT`, `BESH.REGR.GLM_FIT`, `BESH.REGR.GLMNB_FIT` and `BESH.REGR.ZIP_FIT` fit explicitly specified models and return the existing fit handles. ZIP takes separate count and inflation formulas. The formula parser accepts explicitly authored effects such as `A + B + A:B` or `A + A^2`. `BESH.REGR.FORMULA_VALIDATE` validates an explicit formula. Automatic candidate generation and stepwise selection are available through the Windows dialog and Office task pane. The Office add-in has no regression worksheet custom-function registrations.

### Criteria

For information criteria, the search minimizes \(-2\ell + kK\). AIC uses \(k=2\), BIC uses \(k=\log(n)\), and a custom penalty must be finite and positive. Here \(n\) counts retained independent observations, and \(K\) counts free fitted coefficients and fitted likelihood nuisance parameters. Fixed offsets, known dispersion, fixed link parameters and the covariance display option add no parameters.

For OLS and supplied precision WLS, let \(r\) be the fitted design rank, \(w_i\) the fixed relative precision weights and \(RSS=\sum_i w_i(y_i-\widehat y_i)^2\). The likelihood term is

\[
-2\ell = n\{\log(2\pi)+1+\log(RSS/n)\}-\sum_i \log(w_i),
\qquad K=r+1 .
\]

An arbitrary common rescaling of the weights leaves the score unchanged. A zero residual sum has no finite normal ML fit. R's `extractAIC.lm` uses \(n\log(RSS/n)+kr\); its additive constant is fixed across all candidates in the search. Selection uses the precision likelihood above. The ordinary LM summary retains its historical coefficient-only penalty, and the ordinary GLM fit can report fixed-scale diagnostics.

For linear models, AICc adds \(2K(K+1)/(n-K-1)\) to AIC and requires \(n>K+1\). With an intercept, adjusted \(R^2\) uses \(1-[RSS/(n-r)]/[TSS/(n-1)]\), with centered weighted \(TSS\) for supplied WLS. Gaussian GLMs compare the normal likelihood with the residual variance estimated on the response scale.

**Significance thresholds** use a partial F test for classical LM and fixed precision WLS. For two nested models with rank difference \(q\), it uses \(((RSS_0-RSS_1)/q)/(RSS_1/(n-r_1))\). In supported discrete GLMs it compares \(2(\ell_1-\ell_0)\) to the upper chi-square tail with \(q\) degrees of freedom. The default entry and removal probabilities are 0.05 and 0.10. Moves at a threshold are retained as-is. For bidirectional thresholds, compare all eligible deletions first. Drop the whole term with the largest p-value strictly above the removal cutoff and restart. If no deletion qualifies, compare additions and add the term with the smallest p-value strictly below the entry cutoff. A failed candidate in a required pass makes the search incomplete. HC0–HC3 are available for the final fit under IC or adjusted \(R^2\). The classical F threshold requires model-based covariance.

### GLM selection and weights

| Workflow | Search basis |
| --- | --- |
| Gaussian | Normal ML on the response scale. Positive relative precision weights are supported. |
| Binomial | Individual 0/1 responses. Use the Office logit or probit link, or a supported Windows link. Proportions, arbitrary case weights and grouped trials are unavailable for selection. |
| Poisson | Full count likelihood with fixed offsets. Office uses log. Windows can use its available links when a fit is identifiable and in-domain. Nonunit prior weights are excluded from selection. A log-link design with a direction that drives zero-count means toward zero while leaving positive-count means fixed has no finite estimate. |
| Gamma | Unweighted positive responses. Shape \(a\) solves \(\log a-\psi(a)=\operatorname{mean}\{y/\mu-1-\log(y/\mu)\}\) and counts as one parameter. The score uses the full Gamma likelihood with scale \(\mu/a\). It may differ from software reporting criteria at a scale estimate other than ML. Office offers inverse and log. |
| Negative binomial | The fixed-dispersion Windows workflow uses α = 1 when the dispersion box is blank. Enter a finite positive α to use another value. Every candidate and the final fit use the same α, which is listed in the selection summary and does not add a parameter. For estimated-dispersion NB2 with log link in either host, the dispersion is estimated again per model and counts as one parameter. A finite interior fit is required. |
| Zero-inflated Poisson | Only count effects can move. Both coefficient blocks are re-estimated jointly under the fixed inflation formula. The two components require intercepts and the fit must have resolved interior likelihood and joint information. The start and every candidate must fit within the ZIP workspace limit. A boundary, unresolved joint score, or singular joint information prevents likelihood comparison. Scores describe the fitted local solution. |

Generated feasible WLS weights are excluded from automatic selection. To analyze them conditionally, fit an ordinary feasible WLS model, export the applied observation weights, then select that column as **Supplied weights** in a new run over the same rows. The comparison and final inference treat the weights as fixed. They omit the uncertainty from estimating weights.

### Reproduce the selection

Download the [linear example](../assets/data/stepwise-linear.csv) or [Bernoulli example](../assets/data/stepwise-binomial.csv). Open the CSV in a disposable workbook. Choose **Y** as the response and **A**, **B**, **C** and **D** as continuous main effects, with the intercept enabled. In the Bernoulli example choose logit. Set **Forward** and leave the protected effects empty.

| Example | AIC path | BIC result |
| --- | --- | --- |
| LM, 16 observations | Start, add **A**, add **B**, add **C**. Final coefficients are 100, 15, 5 and 2. | **A+B**. AICc also stops at **A+B**. |
| Bernoulli logit, 320 observations | Start, add **A**, add **B**. Final AIC is approximately 393.13017. | **A**. BIC is approximately 402.48980. |

The [R reference](../assets/data/stepwise-reference.R) uses explicit scope and `na.fail` across all three directions. The [Python reference](../assets/data/stepwise-reference.py) independently fits and enumerates one-effect moves with NumPy and SciPy. Compare score differences when using R's LM path. At a tie, R may choose a different equally improving move.

## User interface

### Office worksheet workflow

1. Choose **Regression → Multiple Linear Regression (LM)**. Capture a worksheet range or aligned areas on the same worksheet, or enter a reference such as `'Data'!A1:B11,D1:D11`. Each area must cover the same rows, including headings. Columns in the gap are outside the sample. Select whether the first row contains headers. Read the current selection or validate the typed reference to discover the columns.
2. Select a numeric response and distinct mean predictors. Choose the weighting and coefficient standard error methods in the analysis options. Mark categorical predictors in the visual editor. Add effects in the order you want, or switch to the manual formula field. With no visual effects, the selected predictors enter as main effects.
3. Keep or clear the intercept. Type III and residual output are initially selected. Covariance is initially off. Set alpha and the term test, then validate. Review the design columns, rank, residual degrees of freedom, used observations and omitted-row count.
4. Choose **Run analysis**. Inspect the coefficients, fit, overall and term ANOVA, VIF/partial correlations and selected supplemental tables. Select a destination and inspect it. Inspect the destination before confirming the write. If the global Output limit cuts off the report, the preview identifies the first omitted cell. You can raise Output and publish again from the completed fit. Changing input or destination invalidates relevant validation or consent. A submitted write can leave partial changes if the host fails, so check the worksheet before trying again.

An Office formula is a right-hand side such as `factor('Treatment', ref=1) + 'Dose' + factor('Treatment', ref=1):'Dose'`. The response and intercept have separate controls. Use `+` between terms, `:` for explicit interactions, `^2` through `^16` for integer powers in manual formulas, and single quotes around headers. Double an apostrophe inside a quoted name. Relative letters refer to the selected predictor list. Excel expressions, `y ~ x`, R-style `*` expansion, and polynomial components inside interactions are outside the grammar.

All required model fields use one complete-observation mask. Blank required fields can be omitted with worksheet-row reasons or rejected. Unused columns have no effect on row admission. Required error cells and nonnumeric continuous values are validation errors. The three auxiliary methods admit rows using all required fields in both equations. The Office workbook reader accepts numeric text with an invariant decimal point in continuous roles. The LM editor adds worksheet column identifiers to duplicate captions so you can select the intended column. Numeric factors retain their values, Boolean factors use 0/1, and text or mixed levels receive numeric codes in complete-case encounter order. With an intercept, the smallest observed code is the default reference. Explicit references must be observed. Without an intercept, all levels are included and the total sum of squares is uncentered. Selections with aliased terms or insufficient residual degrees of freedom require a revised design.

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

## Weighting and coefficient inference

A precision weight specifies how strongly an observation contributes to the fit. Under the working variance model, its error variance is proportional to the reciprocal of its precision weight. A supplied weight of 4 gives a squared residual four times the contribution of a weight of 1.

Choose the **mean equation** and its intercept first. Estimated weighting starts with one unweighted fit on the complete sample, producing fitted responses \(f_i\) and raw residuals \(e_i=y_i-f_i\). The first three estimated methods then fit a separate unweighted **weighting equation**, using the selected numeric predictors and its own intercept checkbox. The weighting predictors can be shared with the mean equation or selected from other columns. For a squared weighting predictor, put its square in a worksheet column and select that column. The response is ineligible as a weighting predictor. The final regression uses the same mean equation with the resulting precision weights.

| Weighting method | Auxiliary response or input | Raw precision weight |
| --- | --- | --- |
| Ordinary least squares | None | 1 |
| Supplied weights | Separate positive finite numeric column | Its cell value |
| Estimated SD from absolute residuals | Fit \(\lvert e_i\rvert\) | \(1/\widehat{\mathrm{SD}}_i^2\), using the fitted absolute residual |
| Estimated variance from squared residuals | Fit \(e_i^2\) | \(1/\widehat{v}_i\) |
| Estimated log variance | Fit \(\log(e_i^2)\) | \(\exp(-\widehat{\eta}_i)\) |
| Variance proportional to squared fitted response | Use \(f_i\) directly | \(1/f_i^2\) |

Two additional choices use the transformations in UCLA wls0 1.5. **UCLA wls0 e2 transformation** uses the inverse square of fitted squared residuals. **UCLA wls0 loge2 transformation** uses the inverse square of fitted log squared residuals. These choices use the BESHStatNG estimation sample and numeric precision. A zero or numerically unresolved fitted log variance stops that fit.

The two intercepts are independent. The weighting intercept starts on and applies only to the auxiliary regressions. Use an estimable design with positive residual degrees of freedom in both equations. A missing required weighting predictor follows the current incomplete-row policy. A nonpositive fitted SD or variance, an unresolved zero fitted response for the last method, or an unresolved zero residual for the log method stops estimation. Negative, resolved fitted responses are valid for the squared-fitted method.

**Original** keeps supplied weights on their original scale and is the default for supplied weights. **Mean = 1** multiplies all raw weights by a common factor so their sum equals the retained observation count and is the default for estimated weights. Scaling affects weighted sums of squares and RMSE. The fitted coefficients and both types of coefficient uncertainty are invariant to a common positive weight multiplier, subject to numeric precision. A raw weight outside the display range can be blank when the normalized fit is representable. The export includes its log weight.

**Model-based** standard errors are the default. **HC0**, **HC1**, **HC2** and **HC3** use the final weighted design. HC0 uses squared weighted residuals, HC1 multiplies these by \(n/(n-p)\), HC2 divides by \(1-h_i\), and HC3 divides by \((1-h_i)^2\). Here \(h_i\) is the weighted leverage and \(p\) is the fitted rank, including an intercept when fitted. Coefficient tests and intervals use the residual degrees of freedom as a finite-sample t convention. The covariance table, when selected, uses the same estimator as the coefficient table. HC uncertainty assumes independent observations. Exact fits, insufficient variation and unavailable leverage complements can leave coefficient inference blank.

Overall and term F tests, partial correlations, influence and prediction continue to use their model-based definitions. Estimated-weight inference is approximate and conditional on the fitted weights. It omits first-stage uncertainty. Model-based tests depend on an adequate variance model. Compare weighted working AIC, BIC and R² only within the same weight definition and normalization.

### Copyable weighted regression

Paste into A1 of an empty worksheet:

```text
Y	X	Precision	X_squared
5	1	1	1
8	2	2	4
7	3	3	9
10	4	4	16
14	5	5	25
10	6	6	36
18	7	7	49
14	8	8	64
24	9	9	81
16	10	10	100
```

1. Open **Multiple Linear Regression (LM)**. In Office select A1:D11 with headers. In Windows use the worksheet’s variable list. Set **Y** as the response, **X** as the sole mean predictor and keep the mean intercept.
2. Select **Estimated SD from absolute residuals**, use **X** as the sole weighting predictor and clear **Include intercept in weighting equation**. Choose **Mean = 1**, **HC3** and **Output observation weights**. In Windows these controls are on the **Options** tab. In Office, validate the roles before running.
3. Fit and review the summary and observation weights. The intercept is about **3.479654423**, the slope **1.669629790**, its HC3 SE **0.283400517**, and weighted residual SS **12.80066135**. The first applied weight is about **6.452579828**. Residual df is **8**. The weighted residual is \(\sqrt{w_i}(y_i-\hat y_i)\).
4. Write the results. You can toggle **Output observation weights** and inspect a new destination using the same fitted model. Copy the full **Applied precision weight** column to a new column next to the original sample, matching **Source row** or Windows **Row ID**. Change the method to **Supplied weights**, select that new column and choose **Original**. Keep the mean model and HC3 selection. The refit reproduces the reported estimates and uncertainties up to numeric precision.

Selecting **Precision** as supplied weights gives a slope of about **1.545454545**. It uses 1 through 10 directly as precision weights. Using **X** in the weighting equation estimates the residual scale and uses the inverse of its squared fitted values. The same distinction applies to income in the [UCLA worked example](https://stats.oarc.ucla.edu/stata/ado/analysis/stata-analysis-toolsweighted-least-squares-regression/).

| Method on the copyable sample | First applied weight | Intercept | Slope | Model SE for slope | HC3 SE for slope |
| --- | ---: | ---: | ---: | ---: | ---: |
| Ordinary least squares | 1 | 3.733333333 | 1.612121212 | 0.356727293 | 0.480017399 |
| Supplied Precision | 0.181818182 | 4.2 | 1.545454545 | 0.502569157 | 0.768575602 |
| Estimated SD | 6.452579828 | 3.479654423 | 1.669629790 | 0.235679461 | 0.283400517 |
| Estimated variance | 3.414171521 | 3.582150628 | 1.639608977 | 0.264542699 | 0.319488203 |
| Estimated log variance | 4.227698590 | 3.600588062 | 1.636834380 | 0.268671004 | 0.285705262 |
| Squared fitted response | 3.324751995 | 3.592378621 | 1.639665238 | 0.265847581 | 0.300090626 |

The weighted rows use **Mean = 1**. The auxiliary intercept is off for estimated SD and variance and on for log variance. Download the independent [R](../assets/data/linear-model-weight-reference.R) and [Python](../assets/data/linear-model-weight-reference.py) programs. The Python program uses NumPy, SciPy and statsmodels and prints full-precision results for all five covariance choices.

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


BESHStatNG factors the scaled weighted design directly with column-pivoted QR and restores the original coefficient order and units.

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
- **Partial r**: BESHStatNG computes this from each model-based coefficient t-statistic and the residual degrees of freedom. It should match software that uses the same design matrix, factor coding, weights, and coefficient inference.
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

- Missing required observations follow the host’s existing incomplete-row policy across both equations.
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

See [whole-column selection, headers, size limits and output anchors](../data-selection.md#whole-columns-in-windows-dialogs).

### Fitted values, predictions and charts in Office

The optional fitted output retains source worksheet rows. Diagnostic charts use the same completed fit and report omitted points. An optional range with training predictor and offset headers supplies new observations for point predictions. [Regression predictions and diagnostic charts in Office](regression-diagnostics-office.md)
