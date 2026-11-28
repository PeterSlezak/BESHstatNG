# 04A.53 — portable Dunnett inference

Owner-authorized consolidated 04A.53–55 task; branch `04A.53-55` in the normal
`C:\Users\peter\source\repos\BESHstatNG` checkout. Parent/main on entry:
`6cfbefb28b831e08a649d289fa59ad791427f7b6`. The first read saw style-refresh
`2718e4792327914aadb9260b8ed74f6a9a8487c4`; before branch creation the owner
committed `Update whats-new.md`. The captured initial refs, actual feature parent
and baseline all include that subsequent owner commit. Required 04A.51 and corrected 04A.52
ancestry verified. No merge, push, framework change, new runtime dependency,
native execution or later-batch work. The original 226 roadmap IDs are retained.

Core `Dunnett53.vb` adds immutable summaries, probability/error records, one
copy-safe family result, explicit identity-based control, ordered signed
contrasts, pooled residual df/MSE, a unit-diagonal scale matrix, common critical
bracket, adjusted probabilities, simultaneous intervals and stored strict
decisions. Entire-family unavailability is explicit. Cancellation/programming
failures propagate; no mutable shared cache. Existing ANOVA/distribution,
Tukey/Games–Howell, 04A.51 and 04A.52 sources are untouched.

The supported domain and statistical assumptions are documented in actual
`docs/methods/one-way-anova.md`. Quadrature is deterministic common-control
finite-df mixing, with direct conditional tails, standardized log radius,
normal truncation at 12, chi-square Chernoff truncation at exp(-85), numerical
error estimates, bounded per-call work and diagnosed numerical boundaries.
This is bounded software evidence, not general multivariate-t certification.

Frozen inputs and budgets preceded candidate evaluation. The executed base-R
4.5.1 worked example and independent Python 3.14 standard-library fixed-order
quadrature resolve ordinary p/critical/CI results and a stratified probability
matrix (m=1,2,3,5,10,20; df=1,2,5,7,10,18,30,100,1000,100000; imbalance;
positive tails below 1e-12). Optional mvtnorm/multcomp/NumPy/SciPy are absent;
no installation. Full commands, versions, refinement/error budgets and outputs
are retained in the single ignored private review area. An initial work-budget
failure was investigated and retained; final outcomes are in the consolidated
FEATURE_REPORT. Focused tests run on the actual portable and managed net48
projects, not a source copy. Legacy baseline captures and fresh failing TRX
messages are retained separately, without waivers or tolerance changes.

Crosswalk: 04A.53 numerical engine/result/reference fixtures and ANOVA Help;
04A.54 owns selection/report/GUI integration; 04A.55 owns the CI scene/renderer.
Final stage-specific outcomes and unique final test totals are authoritative in
the consolidated private FEATURE_REPORT, not historical repeated-run totals.

Retained: `04A48_STOPPED_BY_OWNER_INCOMPLETE`; C2 UNMET; C3 UNAPPROVED/NOT_GOLDEN;
S0/S1 UNPROVEN; S2 DENY; MayRunNative=False; N1/N2 NOT_RELEASED_NOT_EXECUTED.
Excel/COM/UIA/RefEdit, browser/WASM, Mac/Online, Release, installers, signing,
deployment/publication and manual smoke checks remain NOT_RUN.

Final consolidated outcome: **04A.53 software checks PASS** (25 portable Core
and the same 25 actual net48 numerical test identities). Frozen independent
references, R raw-data lm/aov covariance, analytic t quantiles, direct tails,
critical residual/brackets and simultaneous endpoints satisfy their original
budgets. Final 04A.55 maximum-family integration motivated marginal-bound
absolute error allocation and explicit underflow/resolution diagnostics inside
this isolated evaluator; no shared distribution, legacy ANOVA or prior solver
changed. The three milestone commits retain the original per-stage crosswalk;
these final in-scope numerical corrections are grouped with 55 and reverified.
