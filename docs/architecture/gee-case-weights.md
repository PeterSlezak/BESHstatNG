# GEE case weights, fitted design and availability

This document records the prospective 04A.88 contract. The implementation is present; independent verification retains named scientific/root-policy gaps and the batch is review-required. It does not certify every family/link/correlation combination or replace the historical NOT_GOLDEN observations. Native execution remains owner pending.

## Estimating equations

Clusters are independent. Observation weights are finite deterministic case weights, conditional on the fitted mean covariates, with `E[y-mu | X,W]=0`. They are neither replicated independent observations, analytic inverse variances nor a complex survey design. Zero weights exclude rows before effective cluster construction; missing/negative/nonfinite weights are invalid. Effective row count, independent cluster count and sum of weights are separate quantities.

Write `V0=A^(1/2) R A^(1/2)` without dispersion, `D=dmu/dbeta`, `r=y-mu`, and `W=diag(w)`. The elected operator is `K=D^T V0^-1 W`, score `U=sum(K r)` and mean-step bread `B=sum(K D)`. Solve `B delta=U`. For nonconstant weights within a correlated cluster, `W` and `V0` need not commute and `B` need not be symmetric. Cholesky, symmetrizing the bread and silently substituting a pseudoinverse are inappropriate for this new path. Rank, conditioning, finite values and backward error determine solve availability.

The robust covariance is `B^-1 sum(s_i s_i^T) B^-T`, with `s_i=K_i r_i`. The model-based covariance explicitly assumes residual covariance `Sigma_i=phi V0_i` and is `B^-1 sum(K_i Sigma_i K_i^T) B^-T`. It is generally different from `phi B^-1` and from a frequency-weight variance. The existing reporting covariance multiplier applies once to the completed matrix. A common positive rescaling of all weights leaves these covariances and the mean root unchanged.

The leverage adjustment uses `H_i=D_i B^-1 K_i`. Solve the generally nonsymmetric system `(I-H_i)a_i=r_i`, then form adjusted scores `K_i a_i` and the same transpose sandwich. This is a first-order weighted extension of the Mancl–DeRouen residual adjustment. It does not establish small-sample coverage for arbitrary case weights. A singular or unreliable residual system makes that inference unavailable; no ridge or arbitrary clamping manufactures a covariance. Successful current raw covariance remains distinct from later bias/criterion availability.

Omitted and explicit all-one weights retain the accepted unweighted arithmetic route. The new path must not alter ordinary GLM/NB2, Cox, survival, mixed models or legacy unweighted correlation repairs.

## Scale, association and criteria

Weighted Pearson scale is `sum(w*r^2/A)/sum(w)`; the existing `UseP` option multiplies it by `n/(n-p)`, using effective rows and effective parameter count. Existing forced-Pearson versus fixed-family scale calls remain distinguishable. This denominator is invariant to globally rescaling case weights; subtracting `p` from `sum(w)` would elect a different interpretation.

The prospective Exchangeable moment uses pair weights `q_jk=sqrt(w_j)*sqrt(w_k)`. For fixed weights its expectation is `q_jk*phi*R_jk`. Normalize the residual pair sum by the actual sum of pair weights and the defined Pearson scale. Existing relative observation/pair-count corrections apply when `UseP` is requested. Weighted iterations use deterministic half mean/half association steps with further bounded domain/SPD backtracking. The equations are unchanged; convergence requires the actual current mean score and raw association moment as well as coefficient change. Diagnostics distinguish raw moments from the effective positive-definite working iterate. The default iteration limit remains 20, so some new weighted fits need a larger explicit limit. Nonconvergence is retained honestly.

Independent checks found two finite stationary weighted Gaussian–Inverse Exchangeable roots for one frozen input, with positive means, full-rank bread and valid leverage solves. One has beta `(-0.08359121780255, 0.46671377000556)` and rho `-0.39615577466230`; the independence-start iteration reaches beta `(0.03701924690220, 0.36496924737064)` and rho `0.97275475141243`. Convergence therefore does not establish uniqueness or equality to an arbitrarily selected reference branch. The software owner must dispose of the branch policy before this disputed scope is certified. No alternative coupled solver or preferred root has been silently elected. Other named noncanonical joint-start/termination reference cases remain open in the batch support ledger.

Weighted AR(1), Toeplitz and Unstructured association updates remain a separate qualification obligation. AR(1) must specify observation-position versus elapsed-time gaps. Toeplitz/Unstructured must specify sparse-pair normalization, raw versus repaired matrices and full joint refits. Until verified they must reject a nonunit-weight request before fitting. Unweighted no-intercept fitting retains each structure's existing qualified semantics. The owner has not yet accepted a reduction of the requested target support.

Weighted quasi-likelihood is `sum(w*q(y,mu))` using the existing family primitive and additive constants. Compare it only for identical admitted rows, weights, family primitive and scale convention. It changes under weight rescaling. Weighted QIC/QICu require a separately established comparison law and compatible independence reference; unavailable criteria must be explicit, never filled from an unweighted reference. Default unweighted criteria retain their existing definitions.

Arithmetic may normalize positive case weights by their maximum without changing these roots or covariance definitions. Original weights remain the residual-projection/QL weights and are echoed separately. An underflowed positive computational weight is refused rather than silently excluded. If the original-weight QL is not representable, that field is unavailable with a diagnostic. Weighted leverage correction has a 1,024-effective-row per-cluster bound for its dense residual solve; already completed raw model/robust covariance survives later correction failure.

## One effective design

Intercept-on adds exactly one automatic all-one column; intercept-off fits only the expanded predictor columns. A caller's explicit constant predictor remains a predictor. Intercept-only is valid on; no-intercept with no predictors is invalid. The same effective columns, order and names govern starts, rank, degrees of freedom, covariance, prediction, contrasts, classification and fitted-design metadata. Zero-weight exclusion precedes categorical level capture, avoiding columns for levels absent from the effective data.

Existing public calls continue to default to intercept-on. Additive APIs carry the design option without rebinding compiled callers. GEE-only formula handling provides predictor-only syntax without changing the existing worksheet export descriptor or the ordinary GLM/NB2/mixed parser contract. Prediction reuses fitted categorical coding. Observation case weights and profile/contrast combination weights have distinct meanings.

Input arrays and public cluster/time/mean containers are copied; modifying a returned nested array or dictionary cannot change the lazy covariance generation. Existing Core-only storage supplies internal numerical reads without copying dictionaries inside pair loops. Public method signatures remain stable. The legacy public `results` field and caller-owned family/link/correlation objects retain their established ownership; this batch does not replace that ABI with a new immutable model type. Managed GUI/UDF requests and returned tables remain detached from their private fit handles.

The new weighted route refuses Sqrt/Power branches below the inherited stable positive-eta derivative region (except Power(1), whose derivative is exactly one and retains the Gaussian real identity domain). Inverse has its existing positive-eta numerical qualification. The refusal describes numerical availability, not general mathematical infeasibility; shared link helpers and default/unit numerical policies are unchanged.

Raw response, Pearson, deviance and working residual definitions remain unweighted by default. An explicit weighted residual projection applies `sqrt(w)` once to the appropriate residuals; optional Pearson/deviance scale is separate. Classification evaluation weights are separately interpreted and do not apply the fitting weights a second time to the fit.

## Reference limits

The actual installed references are R 4.5.1/geepack 1.3.13 and Python 3.14.7/statsmodels 0.15.0, with NumPy 2.5.5/SciPy 1.18.1. Independent calculations and exact input/control/budget freezes are retained locally under the batch evidence directory, outside Git.

For unequal correlated case weights, geepack's matched fixed-correlation example uses a symmetric square-root-weight operator, which differs from the elected right-weight operator. The installed statsmodels mean step matches the right-weight operator, but the inspected robust covariance omits the inverse transpose, its bias reduction has an observation/parameter-vector shape problem, and its association paths have additional weight limitations. Package agreement is consequently field-specific. Package availability alone is no scientific certification. No package is a runtime dependency.

Original Liang–Zeger, Mancl–DeRouen and Pan results remain the foundations for their stated unweighted assumptions. The weighted extensions and their limits above are explicit prospective choices; they do not retrospectively certify historical captures, stopped48 authority or any native release.
