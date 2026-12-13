# Games-Howell independent reference cases

These are the owner's 36 explicitly supplied visible observations. Long-form source row order, repeated values and first-occurrence labels are preserved; blank cells were not imputed. The six group counts are 7,7,5,7,5,5.

The 30 comparison rows cover every pair at alpha .05 and .03. They were calculated independently in R 4.5.1 using the positive normal-range-density / chi-square-CDF mixture, with no BESHStatNG assembly or algorithm imported:

f_R(r) = k(k-1)/pi * exp(-r^2/4) * integral(exp(-x^2) * [Phi(x+r/2)-Phi(x-r/2)]^(k-2), x=0..infinity).

SF(q) = integral(f_R(r) * P(chi-square_df <= df*(r/q)^2), r=0..infinity).

The private recorded numerical evaluation uses x<=12, r<=24, explicit normal-range truncation estimates, inner relative tolerance 2e-12 and outer 2e-10. Each critical was separately checked with this independent positive law at q*(1 +/- 5e-7), one quarter of the original production relative critical budget. Error estimates are computational estimates, not formal interval proofs. p_reference_error records the independent probability uncertainty. The immutable earlier R ptukey reference observations remain historical; these newly added cases do not replace old golden files. For the 1A/7D comparison this direct positive mixture gives p=0.011199122584004111, agreeing with the owner's independently supplied SciPy anchor without subtracting a nearly-one CDF.

Frozen production/test budgets are unchanged: statistics absolute 1e-9; positive probabilities relative 1e-7; critical relative 2e-6; endpoint budget abs(SE/sqrt(2))*2e-6*abs(critical) + 1e-9*(1+abs(critical)/sqrt(2)). There is no absolute probability floor. Decisions are compared away from a numerical boundary. Only 1A/7D rejects at both alphas.

Provenance (SHA256):

- visible-long.tsv: abb00354106a5abfd5119c3bf3fe8b10dd09eae6b2120fc6473161707dc357c9
- pairs.csv: f5589748491cb61391e4bc0352842402ff6134a57883ebfba07a9f237ce34dd8
- expanded-reference.R: 65e948883d2b3f775a7fbcf46fe1c0c22c1a2f2315fb819b65f5ae7e4b01304a
- frozen-budgets.json: 25943cfd70209c7b63ee1f8bd5e01024dfa6d5520a93602dccf5e952cbdacc25

## Current fixture location (13 December 2026)

The source snapshot's `GamesHowellScientificReferenceTests.vb` reads
`visible-long.tsv` and `visible-pairs.tsv` (30 comparison rows). The former
matches the historical SHA-256 above exactly. The latter is the current
checked-in TSV consumed by the test:

- `visible-pairs.tsv`: SHA-256
  `6581fb36534d5840740b0a4e0e73121021de64a9a6efb1190168a21c7951151c`
  (6,574 bytes, LF, 30 data rows).

The original `pairs.csv`, `expanded-reference.R` and `frozen-budgets.json`
are historical provenance pins; those exact bodies are not present in the
supplied source snapshot. The current TSV hash does not replace or
independently authenticate the historical CSV hash. `scalability-pairs.csv`
is a separate checked-in scalability fixture used by
`GamesHowellScalabilityTests.vb`. Preserve all existing data, tolerances
and historical evidence; this README note makes no new scientific claim.
