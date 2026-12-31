# Regression predictions and diagnostic charts in Office

The Linear Model, Poisson/log, Gaussian/identity GLM, NB2/log, Binomial GLM, Gamma GLM, ZIP, GEE, Multinomial Logistic and Ordinal Logistic editors offer **Fitted values with source rows** and **Diagnostic charts and their source values**. Choose these before validating. The results keep worksheet rows, rows relative to the selection, and fit positions. In GEE, fit positions can differ from worksheet order because clusters and visits are ordered for computation. The exclusion table identifies omissions independently of blank diagnostics on retained observations.

| Model | Read the plot on this scale |
|---|---|
| Linear model | Observed and fitted response use the original response units. The raw residual is observed minus fitted. Cook distance describes influence and is plotted against leverage when defined. |
| Poisson/log | Fitted response is the expected count. The additive exposure offset enters the log predictor. The residual plot shows the raw count difference. The report can also provide signed deviance and Pearson residuals. |
| [Gaussian/identity GLM](gaussian-identity-glm-office.md) | The fitted response equals the identity predictor, including any additive offset. Residuals are in response units. The leverage uses prior weights. Cook distance is available for unit-weight fits with a resolved complement. |
| [ZIP](zero-inflated-poisson-office.md) | Plots use marginal fitted counts and observed counts. ZIP Pearson residuals use the mixture variance. Leverage and Cook distance are unavailable. |
| [NB2/log](negative-binomial-2-office.md) | The observed/fitted and residual plots use fitted mean counts. The response residual is the observed count minus that fitted mean. Pearson residuals use the fitted NB2 variance. Cook distance is unavailable for joint estimation of the mean and dispersion. |
| [Binomial GLM](binomial-glm-office.md) | Fitted values are probabilities of event 1. The raw residual is the observed 0 or 1 minus the fitted probability. Signed deviance and Pearson residuals use the Binomial variance model. |
| [Gamma GLM](gamma-glm-office.md) | Fitted values are positive response means. Pearson residuals divide the raw residual by the fitted mean. Signed deviance residuals use Gamma unit deviance. Standardized diagnostics depend on a resolved leverage complement. |
| GEE | Fitted response is the marginal mean. The raw residual uses the response scale. Cluster association and covariance use separate tables. |
| Multinomial logistic | Every series gives a named class probability, including the baseline. Each worksheet row has one probability per class. Baseline-relative logits use the selected reference and the fitted offset convention. |
| Ordinal logistic | Every series gives a class probability in the effective order. Cumulative probabilities through cutpoints are separate table columns. In that order the model uses cutpoint minus linear predictor for the lower-tail logit. |

Points are drawn independently even if their coordinates tie. The horizontal line in the residual plot marks zero residual. The source table retains full precision, category labels and unavailable cells. A missing leverage complement can leave Cook distance blank. A chart with unavailable or excessive points explains the omission. A fit without reliable convergence or inference can report a warning and withhold the write.

## Worked linear example

Paste this training range and choose **Y** as the response and **X** as the predictor. Select the fitted-values and chart options.

```tsv
Y	X
1	0
4	1
4	2
7	3
```

The fitted line is `1.3 + 1.8 X`. The fitted responses are 1.3, 3.1, 4.9 and 6.7. Raw residuals are −0.3, 0.9, −0.9 and 0.3. Leverage is 0.7, 0.3, 0.3 and 0.7 and sums to the rank of two. The second and third residuals have equal magnitudes on different sides of zero.

For a separate **New prediction range**, paste a column with header **X** and values 4 and 5. The expected responses are 8.5 and 10.3. Prediction rows are listed separately from the training residuals. Use the same headers for required predictors and the offset. Use trained factor levels with their original worksheet types. Missing roles or unknown levels are validation faults. The supported new-data results are point predictions. Coefficient confidence intervals in the model tables describe parameter uncertainty.

Choose **Run analysis** to validate your input and review the fitted plots. Choose a destination and click **Write results** to inspect the table, chart and backing ranges. Approve an occupied destination when you intend to overwrite the displayed cells. A destination edit keeps the fit and requires fresh inspection. A source change requires a new run.

Expand each chart in **Worksheet plot review** to see the source worksheet, the result table when linked, and the actual X and Y ranges for each series. In the worked example, the observed-versus-fitted markers link to the **Fitted response** and **Observed response** columns in **Fitted observations and source mapping**. The residual markers share the fitted X column and use **Response residual** for Y. The zero reference line uses its own linked helper cells. Keep the listed ranges with their editable charts.

The review explains a missing Excel capability or a destination where the helper cells are unavailable. Try another location when cells are unavailable, or increase the output limit when the report needs more cells. You can allow an eligible static picture if the destination supports it. A picture has no source ranges and does not update when cells change. **Chart placement** lets you place the stack beside the results or below the last table. **Auto** uses the below-table layout when the worksheet viewport cannot be verified.

[Python worked verification](../assets/data/regression-diagnostics-reference.py) · [R worked verification](../assets/data/regression-diagnostics-reference.R)
