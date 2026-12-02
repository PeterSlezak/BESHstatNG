# Regression UDFs

_Generated from the current ExcelUDFs VB declarations and authored numerical documentation notes._
## Related dialog documentation

- [Mixed Models For Repeated Measures Mmrm](../methods/mixed-models-for-repeated-measures-mmrm.md)

## BESH.REGR.MMRM_CS_INFERENCE_V1

**Function wizard:** Opt-in explicit-input residual-CS REML report with approximate expected-affine Kenward-Roger inference.

### Syntax

`=BESH.REGR.MMRM_CS_INFERENCE_V1(response, fixedDesign, subjectIds, visits, sourceRowIds, alpha)`

### Parameters

- **response** — Finite response vector, with one value per admitted observation.
- **fixedDesign** — Finite six-column matrix in the exact order intercept, binary treatment, visit-2, visit-3, treatment-by-visit-2, treatment-by-visit-3. It is not an arbitrary six-column design; see the bounded design and visit requirements in Notes.
- **subjectIds** — Numeric subject IDs; every value must be an exact finite Int32 and the axis must match response.
- **visits** — Finite scheduled visit values; exactly three distinct values define the supported visit ordering.
- **sourceRowIds** — Numeric source-row IDs, finite exact distinct Int32 values, aligned with the response axis.
- **alpha** — Significance level with 0 < alpha < 1; optional declaration default 0.05.

### Returns

A rectangular report table from one fresh bounded residual-CS REML fit, with approximate expected-affine Kenward–Roger inference for six coefficients and three visit-specific treatment contrasts when available. Invalid or unavailable requests retain an explicit status/reason table rather than partial inference or default substitution. This function consumes no fitted-model handle.

### Notes

This specialized opt-in report performs one fresh Gaussian REML fit with no
random effects and residual compound symmetry `V=(v-c)I+cJ`. It preserves the
default LMM/MMRM and fitted-handle inference routes.

Supply 7 to 128 observations from 2 to 64 subjects at exactly three distinct
scheduled visit values, ordered to define visits 1, 2 and 3. Each subject has
at most one row per visit. Missing visits are permitted when the resulting
six-column design is estimable; remove missing/nonfinite observations before
calling and retain distinct source-row identities.

The fixed design must have exactly these six columns in this order:
intercept (all ones), binary treatment (0/1), visit-2 indicator, visit-3
indicator, treatment-by-visit-2 and treatment-by-visit-3. Treatment is constant
within subject. This is not an arbitrary six-column regression design.

Response and visit values and every fixed-design entry must be finite.
Subject IDs and source-row IDs must be finite exact Int32 values; source-row
IDs are distinct. All input axes have the same observation count. Alpha is
finite with `0 < alpha < 1` and defaults to 0.05.

The nine inference rows cover six coefficients and three visit-specific
treatment contrasts. Covariance adjustment and denominator degrees of freedom
use natural-affine expected information and approximate Kenward-Roger
inference from that same REML fit. Confidence intervals and p-values are
approximate; there is no exact t-law or guaranteed nominal coverage.

Invalid, unsupported, interrupted, cancelled, nonconverged or numerically
unavailable requests return an explicit status table rather than a partial
inference table. Inputs belong to this request and are copied; no model handle
or retained workspace is consumed. Native registration is a separate gate.
