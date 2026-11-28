# 04A.56 — Hsu constrained MCB numerical engine

Scope: portable single-step constrained MCB, both best directions; explicit
candidate-specific one-sided finite-df calibration and unequal-n gap-box
partition projection. Original roadmap ID and dependency authority retained.

Implementation: `HsuMcb56.vb` and isolated `HsuMcbIntegrator56.vb` in Core;
immutable count/mean/SSE summaries reuse `DunnettGroup53`, without invoking
Dunnett inference or modifying any existing solver. Every admitted group has a
row, tied best-of-others identities and endpoint-driving IDs. Candidate margin,
conservative critical bracket and numerical boundary status are explicit.
No nonlinear-estimand SE, p-value or zero-exclusion rejection is fabricated.

Limits: 2–20 groups, residual df 1–1,000,000, count ratio <=10,000,
alpha 0.000001–0.5; positive finite pooled variance. Per-calibration 64M checked
evaluations, cumulative 256M and 300 seconds, with cancellation. Repeated count
signatures share work within a call. Unsupported/unresolved families return an
explicit diagnostic without a partial successful family. Existing ANOVA
admission and arithmetic remain unchanged.

Predeclared raw and probability fixtures and budgets precede candidate runs.
Independent base R uses lm and adaptive linear-radius integration; Python
stdlib uses fixed Gauss–Legendre refinement, independent Student tails and
inverse. Gap-box corner enumeration independently verifies all projections;
seeded simulation checks designated-best retention and joint coverage with
binomial uncertainty. Actual reference scripts/results and Debug test receipts
are in the consolidated private delivery. The first expanded test session hit
the existing 60-second session limit; rerun uses a local 900-second session
limit, with unchanged assertions/tolerances. This is not an inference tolerance
change. Final runtime-qualified counts and error maxima are in FEATURE_REPORT.

Actual method Help now documents derivation, LFC reasoning, constrained-zero
interpretation, domain, reproducible long/wide examples and R/Python references.
04A.57/58 add the typed report, actual Designer controls and standard MCP plot
in the same authorized task; no intermediate owner acceptance is claimed.

04A48_STOPPED_BY_OWNER_INCOMPLETE remains: C2 UNMET, C3 UNAPPROVED/NOT_GOLDEN,
S0/S1 UNPROVEN, S2 DENY, MayRunNative=False, N1/N2 NOT_RELEASED_NOT_EXECUTED.
Native Excel/COM/UIA/RefEdit, browser/WASM, Mac/Online, Release, installers,
signing/deployment/publication and manual acceptance remain NOT_RUN.

## Bounded follow-up within the same 04A.56–58 task

Integrated boundary/plot verification exposed two audit details in the new MCB
code, resolved additively without changing any accepted shared solver. A zero
projected endpoint is attained by every feasible partition; all such identities
are now recorded (also independently checked by gap-box corner enumeration).
Estimates, criticals, bounds and membership of the four-group worked fixtures
remain bit-for-bit unchanged after that identity-only correction.

For two groups, independent high-df Student checks showed the initially assigned
8e-15 relative tail-error estimate was too small (observed error about 2e-10
relative). MCB now applies its 5e-9 relative computational allowance, already
used by the isolated one-factor method, and expands a binary64-ULP bracket
until evaluated lower/upper tails resolve both sides of alpha. The upper
endpoint constructs intervals; alpha=.5 remains exactly zero. Shared Student
and Dunnett source/arithmetic/defaults are untouched. This changes the new
MCB uncertainty guard, not the frozen probability/critical/endpoint acceptance
budgets. Direct upper-tail R qt/pt avoids reference cancellation from 1-alpha.
Seven fixed Student cases cover df 1,2,4,1,000,000 and alpha .1/.05/.01/.001/
1e-6/.5. Unresolved brackets remain explicitly unavailable. Active quadrature
cancellation, per-solve/cumulative/time budgets, exact adjacent boundary values,
and raw 2^40 translation/reflection receive targeted managed checks. This
follow-up is a narrow additive local numerical commit before the final 04A.58
commit, not a separate owner-review gate or a reopened 04A.48 campaign.
