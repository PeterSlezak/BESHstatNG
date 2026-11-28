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
