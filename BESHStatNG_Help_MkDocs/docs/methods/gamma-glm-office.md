# Gamma GLM in Office

[Stepwise model selection](multiple-linear-regression-lm.md#stepwise-model-selection) compares authored terms on one retained sample. It is off by default. The Gamma inverse link uses the reciprocal of the actual positive linear predictor, including any offset. Rescaling the response with consistently scaled offsets preserves the AIC differences. Selection estimates the Gamma shape by maximum likelihood. The [candidate generation and block entry controls](multiple-linear-regression-lm.md#candidate-generation-and-hierarchical-block-entry) are separate opt-ins for the modeled predictors.

Use **Regression → Gamma GLM** to fit an expected value for a strictly positive continuous response. Select **Inverse** for a reciprocal-mean predictor, or **Log** for a log-mean predictor. The workflow estimates Pearson dispersion.

The Windows dialog and worksheet fitter also recognize Identity, Sqrt, and Power. The Office workflow limits fitting and point prediction to Inverse and Log with Pearson coefficient dispersion.

## Set up the fit

1. Select the worksheet rectangle with headers and assign the response and predictors. Choose references for any factors and review the resulting coefficient order. The initial model includes an intercept and uses Inverse.
2. Select a separate offset column for a known term on the chosen link scale. An offset is used as entered. A prior-weight column controls each row's contribution to estimating the coefficients. Use nonnegative weights. Zero-weight rows can remain in the row map but supply no estimation information.
3. Validate to check the retained rows, fitted roles, and exclusions. A zero or negative response requires correction. Enter optional starts in expanded coefficient order. The initial iteration limit is 50 and the tolerance is \(10^{-6}\). Significance alpha follows the Office preference until edited.
4. Run and inspect the completed result. Check the fit and any availability messages before writing. Select a destination and consent to the inspected output. Replacement of occupied cells requires approval.

## Worked example

Paste this tab-separated range. Set **Y** as the response, **X** as a numeric predictor, intercept on, and alpha 0.05. Leave prior weight and offset empty.

```tsv
X	Y
0	1
0	2
0	3
1	2
1	4
1	6
```

Both links fit means of 2 for the first three rows and 4 for the last three. The Pearson sum is 1 on 4 residual degrees of freedom, giving Pearson dispersion 0.25. The unscaled residual deviance is \(4\log(4/3)\), about 1.1507283. Dividing it by 4 gives about 0.2876821, a different descriptive quantity.

Inverse fits an intercept of 0.5 and a slope of −0.25. A new **X** of 0.5 gives an estimated mean of 8/3. At **X** equal to 3, the reciprocal predictor is negative, so the prediction is unavailable. Log fits an intercept and slope of \(\log(2)\), giving a mean ratio of 2 for a one-unit change in **X**. With Log, a new **X** of 0.5 gives \(\sqrt{8}\).

For a separate prior-weight check, fit an intercept-only Log model with **Y** of 1, 2 and 4, and weights of 2, 1 and 1. The fitted mean is 2. The weighted Pearson sum is 1.5, yielding coefficient dispersion 0.75 on 2 residual degrees of freedom. The unweighted Pearson sum is 1.25, yielding a descriptive reporting scale of 0.625. The log-intercept covariance is 0.1875.

[Python worked verification](../assets/data/gamma-glm-office-reference.py) · [R worked verification](../assets/data/gamma-glm-office-reference.R)

## Interpret dispersion and diagnostics

The Gamma variance function is \(\mu^2\). The conditional variance under the fitted model is \(\phi\mu^2\), where \(\phi\) denotes dispersion. The corresponding shape parameter is \(1/\phi\). For a positive outcome \(y\) and mean \(\mu\), the unit deviance is \(2[(y/\mu-1)-\log(y/\mu)]\). Its signed square root has the sign of \(y-\mu\). The raw residual is \(y-\mu\), and the Pearson residual divides it by \(\mu\).

The coefficient covariance uses the prior-weighted Pearson dispersion. Its denominator is the number of admitted physical rows minus the number of coefficients. The reporting scale and model deviances use unweighted row sums. With nonunit prior weights, likelihood tests, information criteria and Cook distance are unavailable. For eligible unit-weight fits, the native log likelihood evaluates the fitted model at Pearson dispersion. The displayed AIC, AICc and BIC use the native likelihood evaluated at dispersion 1. These evaluations use specified dispersions. An unresolved null fit leaves the affected null comparison unavailable. A fit without a usable dispersion or covariance cannot supply ordinary confidence limits.

Log coefficients describe changes on the log-mean scale. For a one-unit predictor change that holds other design terms and the offset fixed, exponentiating the corresponding log-mean difference gives a mean ratio. Inverse effects are on the reciprocal-mean scale. Interpret an interaction at the specified predictor settings.

## Prediction and writing

Use a separate prediction range with the training predictor and offset headers. Use the same factor levels. The fitted coefficients and selected link determine the mean for each new row. The prediction is a point estimate, and the linear predictor remains available when only its conversion to a positive mean fails. Fitted values and diagnostic plots come from the inspected model and retain worksheet row identity. Revalidate after input or setting changes and obtain fresh consent after changing the output destination.

[Generalized linear models](generalized-linear-models-glm.md) · [Office regression diagnostics](regression-diagnostics-office.md)
