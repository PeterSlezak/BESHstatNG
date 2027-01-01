# Binomial GLM in Office

[Stepwise model selection](multiple-linear-regression-lm.md#stepwise-model-selection) compares authored terms on one retained sample. It is off by default. The [candidate generation and block entry controls](multiple-linear-regression-lm.md#candidate-generation-and-hierarchical-block-entry) are separate opt-ins for the modeled predictors.

Use **Regression → Binomial GLM (binary event)** to estimate the probability of event **1**. Enter a numeric **1** for an event and **0** for a non-event. This workflow accepts individual binary observations. A prior weight controls a row's contribution to the fit and carries no trial count. The model uses unit Binomial dispersion.

## Set up the fit

1. Select the training range with headers. Choose the response and predictors. Use the model builder to select continuous predictors, factor levels and references, and interactions. The initial model includes an intercept and uses logit. Probit models the inverse standard-normal quantile of the event probability.
2. Select a separate **Offset** column when you have a known additive term on the chosen link scale. Select a separate **Prior weight** column when needed. Use finite inputs and nonnegative weights. Validate to see which worksheet rows enter the fit and why any observations were omitted. A row of weight zero provides no information for estimation.
3. Check the expanded design, link, significance level and optional output settings. The initial fit uses 50 iterations and a tolerance of \(10^{-6}\). Confidence alpha follows your Office preference until edited. At alpha 0.05, two-sided coefficient and contrast intervals use 95% confidence.
4. Run the model and inspect the completed tables. A design that cannot estimate its requested parameters, a separated response, or a failed fit can prevent writing. Check the listed reason before changing the design or iteration settings.

Complete separation strictly divides the positive-weight outcomes. Quasi-complete separation also leaves some observations tied at the boundary. Both prevent a finite maximum-likelihood report. An iteration-limit warning means the fit stopped before convergence. A numerical-difficulty warning can mean the calculation could not resolve separation. Fit warnings withhold coefficient tests and intervals when the fit could not be established.

Probit can fit a well-identified model with fitted probabilities near 0 or 1. Its likelihood uses both tails at the finite linear predictor. Very small event probabilities can underflow to 0 and large ones can round to 1.

## Worked example

Paste these two columns with headers. Select **Y** as the response, add **Group** as a factor and select **A** as its reference. Keep the intercept, logit link and alpha 0.05. Leave prior weight and offset empty.

```tsv
Group	Y
A	0
A	0
A	0
A	1
B	0
B	0
B	1
B	1
C	0
C	1
C	1
C	1
```

Six of the twelve rows have the modeled event. The fitted probabilities are 0.25, 0.50 and 0.75 for A, B and C. The intercept is \(-\log 3\) and the two slopes are \(\log 3\) and \(\log 9\). At the same offset, event odds for B are three times those for A, and event odds for C are nine times those for A.

To check C versus B, select **B** as the factor reference and rerun. The A slope is \(-\log 3\) and the C slope is \(\log 3\). The fitted probabilities are unchanged. In the first design the same comparison is the C coefficient minus the B coefficient. Its variance is \(7/3\), using the covariance between those two coefficients, so its standard error is \(\sqrt{7/3}\). C versus B gives an odds ratio of 3. B versus C gives its reciprocal, with the reciprocal confidence limits in reverse order. A no-intercept design with an indicator for every group gives group odds of 1/3, 1 and 3.

[Python worked verification](../assets/data/binomial-glm-office-reference.py) · [R worked verification](../assets/data/binomial-glm-office-reference.R)

## Interpret coefficients and contrasts

Treatment coding uses the selected reference level. Check the design report for the labels, coefficient order and reference. Formula coding determines which columns enter the fit. A reported linear comparison is a difference of two fitted linear predictors, with uncertainty from the full covariance matrix.

On the logit scale the intercept is baseline log odds, evaluated with the other design columns and offset at zero. Its exponential is baseline odds. Exponentiating a logit contrast gives an odds ratio when the two modeled observations use the specified covariates and fixed offset. For interactions, a main effect is evaluated at the reference levels and at zero for interacted numeric predictors. Ratios comparing other conditions need the corresponding change in all design columns. A continuous coefficient applies per one unit on its predictor scale when the other design terms stay fixed. With probit, interpret coefficients and differences on the probit scale.

With nonunit prior weights, the reported deviances are descriptive unweighted row sums. Likelihood-ratio inference, deviance-based pseudo \(R^2\), likelihood criteria and Cook distance are withheld. With an intercept and varying offsets, likelihood-ratio inference and pseudo \(R^2\) are also withheld because convergence of the native null fit is unavailable. A blank diagnostic field means the model cannot furnish that value under the reported conditions.

## Diagnostics, classification and worksheet output

Fitted probabilities and observed outcomes stay aligned to their original worksheet rows. The raw response residual is observed minus fitted. Pearson residuals standardize that difference by the Binomial variance. Signed deviance residuals use the same sign and reflect each observation's deviance contribution. Leverage-dependent quantities require a resolved leverage complement. Choose fitted rows and charts before validating to inspect their source values together.

Optional classification describes the same observations used to fit the model. The default threshold is 0.5. A fitted probability at or above the threshold is classified as event 1. In the worked example the exact probability of 0.5 for group B therefore counts as a positive prediction. Classifications depend on the computed value before display rounding. The example's Brier score, the mean squared probability error, is \(5/24\). The threshold table and calibration summaries describe model performance in this training sample. Undefined rates stay unavailable. Use a separate assessment design to evaluate performance on new observations.

The optional Hosmer–Lemeshow test is available for a logit fit with unit weights, at least three groups, and at least five expected events and non-events per group. With sparse groups, the available descriptive results are retained while the test cells are left blank.

For a point prediction with the worked model, select a separate range with header **Group** and enter **C**. The fitted probability is about 0.75. Use the same predictor headers and trained factor levels. Include the same offset role if the training design selected one. Prediction rows enter only the prediction calculation and require no outcome or prior weight.

Inspect the tables and any image destinations. Approve an occupied destination only if you intend to replace its inspected content. Changes to the training data, prediction data, model settings or destination require a fresh validation or inspection before writing.

[Generalized linear models](generalized-linear-models-glm.md) · [Office regression diagnostics](regression-diagnostics-office.md)
