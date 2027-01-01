# Negative Binomial Regression (NB2) in Office

[Stepwise model selection](multiple-linear-regression-lm.md#stepwise-model-selection) compares authored terms on one retained sample. It is off by default. With selection enabled, the estimator checks the actual expanded starting model and each proposed neighbor before fitting. With the intercept off, count the full factor coding. An oversized upper model can still supply a valid reduced start, provided any later candidate also meets the dimension and workspace limits. The [candidate generation and block entry controls](multiple-linear-regression-lm.md#candidate-generation-and-hierarchical-block-entry) are separate opt-ins for the modeled predictors.

Use **Regression → Negative Binomial Regression (NB2, log link)** to model nonnegative integer counts and estimate overdispersion. The workflow fits the log of the expected count and uses the NB2 variance model:

\[
\log(\mu_i)=x_i^\top\beta+o_i,\qquad
\operatorname{Var}(Y_i)=\mu_i+\alpha_{\mathrm{NB2}}\mu_i^2.
\]

The estimated dispersion \(\alpha_{\mathrm{NB2}}\) is the inverse of size \(\theta\). The GLM scale for inference is one. The editor's **Alpha** sets the confidence level. Its default of 0.05, or your saved default preference, requests a 95% interval.

## Set up the fit

1. Select the training range with headers. Choose the count response and predictors. The model builder supports continuous effects, reference-coded factors, powers of continuous predictors and interactions. The initial model includes an intercept.
2. Select an optional **Offset** column already on the log scale. For a known exposure, supply its natural logarithm. The fitted mean includes the offset once through \(\mu=\exp(x^\top\beta+o)\).
3. Select an optional **Prior weight** column. Weights multiply the row contributions to the full log likelihood. Fractional weights are allowed. A complete row with zero weight contributes zero to that objective and remains among the physical rows used for residual degrees of freedom. Arbitrary likelihood powers do not establish sampling or replication semantics.
4. Choose optional diagnostics, covariance, iteration details or a separate range for point predictions. Select **Validate** to review the resulting design, including expanded columns and omitted rows, then **Run analysis**.

The estimator requires 2–1,024 admitted rows and 1–16 expanded mean coefficients, including the intercept when selected. Rows must outnumber those coefficients. Each admitted count must be between 0 and 4,096 inclusive. Their unweighted total must be at most 65,536, including zero-weight rows. Prior weights must be finite and nonnegative with finite positive total weight. Supply finite offsets and any optional coefficient starting values in the expanded coefficient order. Full-rank designs and these input limits allow the numerical fit to proceed. Fit availability also depends on the data and the profile search.

The initial conditional fitting controls are 50 iterations and a tolerance of \(10^{-6}\). Set at least eight iterations and a positive finite tolerance. The Office worker allows up to 8 MiB for each conditional iteration array. The allowable iteration setting therefore depends on the number of expanded mean coefficients. The separate dispersion search checks for a finite interior solution within its own bounds and work budget.

## Worked example

Paste the following into two worksheet columns. Set **Count** as the response and **X** as a continuous predictor. Keep the intercept, and leave the offset and weight roles empty.

```tsv
Count	X
0	0
0	0
1	0
3	0
6	0
0	1
1	1
2	1
7	1
10	1
```

The fitted means are approximately 2 and 4 for **X** equal to 0 and 1. Both coefficients are approximately 0.69314718. The exponentiated slope is about 2, the expected-count ratio for a one-unit increase in **X** at equal exposure. The exponentiated intercept is the baseline expected count at offset zero. In an exposure model, the slope ratio also compares rates.

The mathematical reference for these ten individual rows gives estimated dispersion 1.11809427, size 0.89437897 and full log likelihood −22.04457086 including count factorial terms. There are eight residual degrees of freedom. The information criteria count the two mean coefficients and the estimated dispersion, giving an AIC of about 50.08914171 and a BIC of about 50.99689699. The values in Office can differ slightly according to the numerical stopping rule.

For a point prediction, choose a separate range with header **X** and a data row of **1**. The forecast mean is approximately 4. A prediction range uses the fitted predictor headers and any selected offset role. Factor levels must occur in the training design. The output supplies point means on the response scale.

[Python worked verification](../assets/data/negative-binomial-2-office-reference.py) · [R worked verification](../assets/data/negative-binomial-2-office-reference.R)

## Inspect and write the result

Check the fit status and warnings before choosing a destination. Validation can reject a design column that can drive positive-weight zero counts towards fitted means of zero while leaving all positive counts unchanged. This design lacks a finite optimum along that direction. After validation, the estimator can return a qualified finite interior local fit or report that an estimate is unavailable. Some data admit a certified Poisson boundary. Other unsuccessful searches can reflect insufficient information or exhausted numerical work. A finite search endpoint supplies no dispersion estimate.

For unit weights, the coefficient table labels two sets of normal-reference p-values and intervals. The conditional set uses standard errors that hold the fitted dispersion fixed. The joint set uses observed information for coefficients and dispersion together. The dispersion standard error also uses the joint observed information. AIC and BIC are available for positive unit weights. AICc and calibrated null-refitted likelihood-ratio, deviance goodness-of-fit and Pearson goodness-of-fit probabilities are unavailable. The displayed deviances are descriptive unweighted sums. The optional profile details show the selected fit, its score check and the number of completed evaluations.

Fitted rows retain worksheet identities and identify omitted observations. Diagnostic plots use fitted means and response residuals, with source values in tables. An unresolved deviance residual near an exact fitted count is left blank with a warning. A separate raw residual can remain available for that row. Inspect the complete destination footprint for tables and images and approve the write explicitly. Changes to training data, prediction data or the inspected destination require a fresh validation or inspection. A fit without usable inference can block writing even with optional diagnostics off.

Poisson regression uses the same log-link mean structure with variance \(\mu\). The fixed-dispersion negative binomial GLM uses a supplied inverse-size value when fitting the mean. This NB2 workflow estimates the inverse size from the data and accepts the log link.

[Windows NB2 regression](negative-binomial-regression-nb2.md) · [Generalized linear models](generalized-linear-models-glm.md) · [Office regression diagnostics](regression-diagnostics-office.md)
