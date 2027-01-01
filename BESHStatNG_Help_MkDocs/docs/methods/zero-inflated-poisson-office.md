# Zero-Inflated Poisson Regression in Office

[Stepwise model selection](multiple-linear-regression-lm.md#stepwise-model-selection) compares authored terms on one retained sample. It is off by default. ZIP checks the workspace for the starting model and each candidate. The count terms can change while the inflation formula stays fixed. Both coefficient blocks are re-estimated jointly. A ZIP fit can reach zero structural inflation in one estimable group even when other groups retain inflation. A boundary makes regular joint inference and stepwise information criteria unavailable. The fitter checks the score in directions supported by each actual design and checks joint observed information. A small change in likelihood can occur while an inflation coefficient continues to diverge. ZIP checks for certified boundaries and tests the likelihood gradient in the probability directions permitted by the inflation design. A certified boundary or an unresolved fit withholds regular joint inference and stepwise scores. The [candidate generation and block entry controls](multiple-linear-regression-lm.md#candidate-generation-and-hierarchical-block-entry) are separate opt-ins for the count component.

Use **Regression → Zero-Inflated Poisson Regression** for counts that can arise from either a structural-zero state or a Poisson count state. The count state can also produce zeros.

\[
\log(\lambda_i)=x_i^\top\beta+o_i,
\qquad \operatorname{logit}(\pi_i)=z_i^\top\gamma.
\]

Here \(\lambda_i\) is the mean in the Poisson state, \(\pi_i\) is the probability of the structural-zero state, and \(o_i\) is an optional offset already on the log scale. For a known exposure, enter its natural logarithm in the offset column. ZIP uses these two fixed links and has no user weight or dispersion setting.

## Set up the fit

1. Select the input range with headers and choose the count response. Include both zero and positive counts. Admitted counts must be nonnegative integers.
2. Choose predictors and the intercept separately for the **Count** and **Zero inflation** components. Use continuous predictors or reference-coded factors as appropriate. For an intercept-only component, select its intercept and leave its predictor list empty. A component with its intercept disabled needs at least one predictor.
3. If you enter starting values, give one value per expanded term in that component, in the effective order shown by validation. Use the independent inner IRLS and outer EM settings if you need to change the fit budget. The Office initial settings are 50 inner iterations, 500 outer iterations and a tolerance of \(10^{-6}\). **Alpha** sets the confidence level.
4. Choose **Validate**. Review the effective component designs, selected roles and the retained and omitted observations. Both components use the same retained rows. Under the skip policy a missing required value in either component or in the offset excludes the entire observation. The prediction range can have its own worksheet and does not require the count response.
5. Choose **Run analysis**, then inspect the reported status, warnings, tables and chart previews. Choose **Inspect** with the intended destination and explicitly approve the inspected write. Changes to model options or sources require fresh validation and consent.

The legacy worksheet function `ZIP_FIT` uses the count predictors when its zero predictors are omitted. See the [native ZIP Help](zero-inflated-poisson-regression.md) for the Windows and worksheet entry points and their defaults.

## Boundary and interior examples

Download the [grouped inflation example](../assets/data/stepwise-zip-boundary.csv). Keep both intercepts, leave the count predictor list empty, and add numeric **Z** to the inflation predictors. There are zeros and positives in both groups. The group at Z = −1 has its optimum at zero structural inflation, while the other group has an interior inflation probability. The fit reports a boundary and withholds ordinary joint inference.

Download the [count-term example](../assets/data/stepwise-zip-count.csv). Keep both intercepts and leave the inflation predictors empty. Add **X** to the count candidate scope and choose forward AIC. The local count-term comparison moves from approximately 112.419655 to 90.750457. The Poisson-state mean for X = 1 is 9. The predicted response includes structural zeros, so its mean there is approximately 5.215916. The [Python reference](../assets/data/stepwise-zip-reference.py) independently evaluates both examples.

Download the [ordered inflation contrast example](../assets/data/stepwise-zip-ordered-inflation.csv). Keep both intercepts, leave the count predictor list empty, and use numeric **Z** as the only inflation predictor.

- With **YBoundary** as the response, the slope can grow without reaching a finite joint stationary point. The fitted likelihood approaches a limit as the outer groups' structural-zero probabilities approach 0 and 1. The model reports a boundary. For a forward AIC comparison with **X** in the count candidate list, the count intercept starts at the same boundary and selection stops without a winner.
- With **YInterior** as the response and the same inflation design, a finite joint fit qualifies. The count-state mean is approximately 2.704732 and the three structural-zero probabilities are approximately 0.399500, 0.517656 and 0.633870. One group contains only a zero in both examples.

## Worked example

Paste these tab-separated values into four worksheet columns. Choose `y` as the response, `x` as the count predictor, `z` as the zero-inflation predictor, and `logExposure` as the offset. Keep both intercepts. The effective count design is `y ~ x` with `logExposure` added to its linear predictor, and the structural-zero design is `~ z`.

```tsv
y	x	z	logExposure
0	-1	-1	-0.15
0	-1	-1	0.15
0	-1	-1	-0.15
0	-1	-1	0.15
1	-1	-1	-0.15
1	-1	-1	0.15
1	-1	-1	-0.15
2	-1	-1	0.15
2	-1	-1	-0.15
2	-1	-1	0.15
3	-1	-1	-0.15
4	-1	-1	0.15
0	-1	1	-0.15
0	-1	1	0.15
0	-1	1	-0.15
0	-1	1	0.15
0	-1	1	-0.15
0	-1	1	0.15
0	-1	1	-0.15
1	-1	1	0.15
1	-1	1	-0.15
2	-1	1	0.15
2	-1	1	-0.15
3	-1	1	0.15
0	1	-1	-0.15
0	1	-1	0.15
1	1	-1	-0.15
2	1	-1	0.15
2	1	-1	-0.15
3	1	-1	0.15
3	1	-1	-0.15
4	1	-1	0.15
4	1	-1	-0.15
5	1	-1	0.15
5	1	-1	-0.15
6	1	-1	0.15
0	1	1	-0.15
0	1	1	0.15
0	1	1	-0.15
0	1	1	0.15
0	1	1	-0.15
0	1	1	0.15
1	1	1	-0.15
2	1	1	0.15
3	1	1	-0.15
4	1	1	0.15
5	1	1	-0.15
6	1	1	0.15
```

Direct maximization gives approximately \((0.79282,0.41242)\) for the count intercept and `x`, and \((-0.98753,0.86501)\) for the structural-zero intercept and `z`, with full observed log likelihood \(-74.67802\). The native EM fit stops at the requested tolerance, so it can differ slightly from the direct optimum.

Download the [base R example](../assets/data/zero-inflated-poisson-office-reference.R) or the [Python example](../assets/data/zero-inflated-poisson-office-reference.py) (NumPy and SciPy). Both maximize the observed mixture likelihood directly and include an intercept-only control with counts `0, 0, 0, 0, 0, 0, 1, 1, 2, 2, 3, 3`. For that control the count-state mean is approximately 1.593624, the structural-zero probability is 0.372500, and the marginal mean is 1.

## Read the results

With ill-conditioned data, the fit may fail to converge or may report convergence even when estimates are unstable. Check model warnings and the sensitivity of estimates before relying on inference.

The coefficient tables use their own term names and scales. Exponentiating a count coefficient gives a conditional count-rate ratio within the Poisson state. Exponentiating a zero-inflation coefficient gives an odds ratio for the structural-zero state. A predictor can have different effects in the two components. When both components include intercepts and the native observed information supports inference, the standard errors use its joint inverse. The optional covariance output includes the two within-component blocks and the cross-component block. The Office and worksheet confidence intervals use the selected alpha. The native Windows report retains its historical interval convention.

The fit reports the observed log likelihood including factorial constants and information criteria where available. The outer EM loop monitors the absolute change in observed log likelihood at accepted steps. The native budget check allows the update at the configured outer limit. A small change establishes the stopping condition. Finite, identifiable estimates and valid inference also depend on the data, the component fits and the observed information. A Poisson-boundary chi-square test is unavailable.

Use the status and diagnostics to identify a fit stopped by the iteration budget or with unavailable estimates or uncertainty. For example, an all-zero response cannot identify the Poisson state. A response with no zeros cannot support an interior structural-zero estimate. An aliased design needs independent terms. Very large offsets or near separation can leave probabilities or information unresolved even when a finite iteration returns values. The workflow prevents a write when the result is unsafe to publish.

## Predictions and residuals

| Quantity | Definition |
| --- | --- |
| Count-state mean | \(\lambda=\exp(x^\top\beta+o)\) |
| Structural-zero probability | \(\pi=\operatorname{logit}^{-1}(z^\top\gamma)\) |
| Marginal fitted mean | \((1-\pi)\lambda\) |
| Total zero probability | \(\pi+(1-\pi)\exp(-\lambda)\) |
| Posterior structural-zero responsibility | \(\pi/P(Y=0)\) for a known zero and 0 for a known positive count |

Point predictions require the trained predictors and factor levels for both designs and the fitted count offset role, if present. The posterior responsibility uses the observed count. The observed-versus-fitted chart compares raw counts with marginal fitted means. The ZIP Pearson residual uses variance \((1-\pi)\lambda(1+\pi\lambda)\). See [Office regression diagnostics](regression-diagnostics-office.md) for worksheet row identities, chart inspection and output consent.
