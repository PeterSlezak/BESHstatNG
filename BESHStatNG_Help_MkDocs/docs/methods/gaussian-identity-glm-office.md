# Gaussian GLM (identity link) in Office

[Stepwise model selection](multiple-linear-regression-lm.md#stepwise-model-selection) compares authored terms on one retained sample. It is off by default. The [candidate generation and block entry controls](multiple-linear-regression-lm.md#candidate-generation-and-hierarchical-block-entry) are separate opt-ins for the modeled predictors.

Fit a continuous response using **Regression → Gaussian GLM (identity link)**. Negative, zero and fractional outcomes and fitted means are valid. An offset adds once to the fitted mean in the same units as the response. A prior weight controls a row's contribution to IRLS. A complete row with zero weight stays in the source audit and physical degrees of freedom and contributes zero to the weighted score.

Choose the response, predictors, optional offset and prior weight by column. The model builder supports factor references, powers and interactions. The initial fit settings use an intercept, 50 iterations and a tolerance of 0.000001. Confidence alpha follows your Office preference until edited.

## Worked example

Paste this training range with headers. Select **Y** as the response and **X** as the predictor. Select **Offset** and **Weight** for their named roles.

```tsv
Y	X	Offset	Weight
1.5	0	0.5	1
2	1	-1	2
4	2	2	1
6.25	3	0.25	2
```

The adjusted responses are 1, 3, 2 and 6. With weights, the intercept is 1 and the slope is 1.5. The fitted means including offsets are 1.5, 1.5, 6 and 5.75. The signed response residuals are 0, 0.5, −2 and 0.5. The weighted residual sum of squares is 5, so coefficient inference uses a Pearson dispersion of 2.5 with two residual degrees of freedom. The legacy descriptive unweighted row sum is 4.5 on the same fit. If you omit the weight role, the fitted coefficients are 0.9 and 1.4 and the unweighted residual sum of squares is 4.2.

For a new-data prediction, select a separate range with headers **X** and **Offset** and a data row with values 4 and −2. The weighted fit predicts 5. The new range uses the training headers and factor levels and requires no response column. Point predictions use the original response units.

## Reading the report

Coefficient tests and confidence limits use the Gaussian GLM's normal reference and Pearson-scaled covariance. An equivalent linear model on the response minus the offset can match the coefficients and fitted means. The separate Linear Model workflow uses its own t and F inference.

For unit weights, the report labels the native Gaussian log likelihood at the estimated Pearson scale and the native information criteria at unit scale. These are legacy definitions. The deviance reduction uses the native chi-square reference. The Gaussian deviance divided by its estimated unweighted Pearson scale equals the residual degrees of freedom, so the report gives no separate goodness-of-fit probability. For nonunit prior weights, the native deviance totals are descriptive unweighted row sums. Likelihood, information criteria, deviance tests and Cook distance are withheld because their native definitions do not provide matched weighted summaries.

Select **Fitted values with source rows** or **Diagnostic charts and their source values** before validating. Response, Pearson and signed deviance residuals use the observed-minus-fitted sign on the Gaussian response scale. Rows with unresolved leverage complements retain their other available fields. The chart and accompanying table identify any omitted points. Inspect all tables and images together, check the destination and explicitly approve the write. A change to either source selection invalidates the consent.

[Python worked verification](../assets/data/gaussian-identity-office-reference.py) · [R worked verification](../assets/data/gaussian-identity-office-reference.R) · [Office regression diagnostics](regression-diagnostics-office.md)
