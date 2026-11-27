# 04A.51 — Friedman–Nemenyi — 27 November 2026

Software implementation and focused verification are complete for owner review.
Exact local commit/activation and private archive receipts are delivered outside
Git. No owner acceptance, scientific/native acceptance, phase exit or release.
Only 04A.51 is implemented; no 04A.52 diagrams/plots, new UDF or Office UI.

## Baseline and authority

Actual repository: `C:/Users/peter/source/repos/BESHstatNG`. Clean `main` was
`301d47e4c1c615c4fda40f02b24c3872f8ec5bfe`, one worktree, no untracked files,
no existing 04A.51. It contains reviewed 04A.50
`e7997bed1c2aa4891543b8f5a88eea98ffc86bf3` (parent
`5e4a9cc331d2b76f4c0e89a07344bef724fcbe3b`), followed by owner warning-fix
commit `34d47f917ae44c4ca7f585d2002eafadf63d5393` and What's New commit
`301d47e4c1c615c4fda40f02b24c3872f8ec5bfe`. Both are preserved.
Prior refs: 04A.49 `9ebcd48cd3ae23db1ee48e4556d114a140cb4ba0`;
04A.50 `34d47f917ae44c4ca7f585d2002eafadf63d5393`. The new branch was created
from verified main without advancing main or earlier refs.

The current master plan and root AGENTS.md were inspected; their unchanged
hashes, relevant project/fixture identities, ignore/attribute rules and Git
receipts accompany the ZIP. All **226** roadmap IDs and original charter remain
unchanged. Owner authorization supersedes the obsolete enhancement sequencing
blocker, retaining `04A48_STOPPED_BY_OWNER_INCOMPLETE` and every scientific/native
gate. No Campaign 15, ballots, historical reconciliation or restricted activation.

## Scientific contract and implementation

The separate immutable `Friedman.Nemenyi(alpha)` result consumes the last completed
finite rank snapshot and captured treatment labels. Ordinals distinguish duplicate
labels. There is no additional ranking pass for Nemenyi. Core compute/MCP/legacy
wrap signatures and arithmetic remain unchanged; added fit state is diagnostic.
The existing standard infinite-df range integration/inverse is reused unchanged;
no legacy distribution, finite-df/Games–Howell solver or restricted workspace is
modified or enabled.

The full normal range Q(k, Infinity) convention uses
`s=sqrt(k*(k+1)/(12*b))`, `SE_difference=sqrt(2)*s`,
`CD=qcritical*s`, signed difference `(S_i-S_j)/b`, `q=abs(difference)/s`, and direct
upper-tail single-step adjusted p. Count products use Double arithmetic. No extra
sqrt(2), finite residual df, omnibus gate, tie variance correction or p adjustment.
The strict authoritative decision is `abs(difference)>CD`; equality is false.
Near-boundary p/CD disagreement is diagnosed using the existing inverse solver's
reported log-quantile bracket, without changing the decision. Disagreement outside
that bracket makes the result unavailable. Numerical uncertainty is not a CI.

Eligibility: b>=2, 3<=k<=200, finite 0<alpha<1. Invalid alpha retains the existing
ArgumentOutOfRangeException contract. Missing/uncomputed/nonfinite ranks, invalid
identity shape, insufficient counts, unresolved/quantized tails or exhausted work
produce explicit unavailable statuses, absent CD/q and no partial pair table.
The cumulative quadrature budget is 4 million; an individual existing evaluator
invocation has its own 4-million bound. Positive tails below normal Double range
are unavailable rather than fabricated zeros. Cancellation/unrelated exceptions
propagate. Local duplicate-q caching avoids unnecessary pair quadratures.

Average ties use classical untied-null variance; the approximation can be
conservative/inexact and is asymptotic for small b. All-tied finite blocks retain
defined CD and p=1, with no-discrimination and legacy chi-square-omnibus
availability diagnostics. Equal aggregate ranks with genuine within-block
variation are distinguished. Non-rejection is not equivalence.

Common `FriedmanNemenyiReport51.Create` accepts only the typed result. The explicit
`CreateWithNemenyi` route appends separate summary/pair tables after the four
legacy tables. Legacy `Create` and UDF preparation retain four tables and their
existing numeric/spill contracts. Windows RunFriedman invokes a managed shared
report seam using actual global alpha. Existing dynamic collision bounds, writer
styles, offsets, following optional tables and cleanup remain in place. An
unavailable result appends only its diagnostic summary. Native chart positioning
remains untested; the unchanged box plot uses Excel's default Shapes.AddChart.

## Independent numerical verification

Budgets were recorded before comparisons: q/CD error <=1e-7+1e-6*abs(reference),
p error <=1e-8+1e-6*abs(reference), and <=1% relative error for resolved positive
tails <=1e-6. These targets were not inflated. Python 3.14.7 has no SciPy, NumPy
or scikit-posthocs; R/stats 4.5.1 has no PMCMRplus. These are **NOT_AVAILABLE**,
not PASS and not installed. The authorized fallback used independently executed
base-R qtukey/ptukey plus Python/libm adaptive Simpson defining-normal-range
integrals and a distinct R/pnorm adaptive integral for adjudication. No GPL or
reference implementation code was copied into production.

The compact matrix covers k=3,4,5,10,20,50,100,200; b=2,3,4,10,12,30,100,120;
alpha .1/.05/.01/.001, 1e-10/1e-12, 1-1e-10 and a representable subnormal alpha;
q=0, central/ordinary tails, 10/15/25/35, inverse consistency, boundary neighbors,
ties, missing blocks, permutations and identical/duplicate-label cases.
**27 range cases and 48 worked pair records** meet the predeclared budgets against
the independent integrals. Maximum q absolute difference: **1.10e-9**. Maximum
resolved tiny-tail relative difference: **5.69e-14**. R's standard endpoint
quantiles/floors/zeros are retained as discrepancies, adjudicated by direct
integrals and Gaussian pair-event/union bounds. Reference integration uncertainty
is assessed on its declared scaled quadrature tolerance, not treated as exact.

All scripts, installed versions, inputs/outputs, times, exits, per-row differences
and limits accompany the ZIP. The k=200 / 19,900-pair managed test passed under
one second on this machine; this is a measured case, not a universal time bound.

## Focused Debug checks

Pre-change wrapper: Core **37 PASS**, Common **66 PASS**, Windows **20 PASS**.
Pre-change live-source capture includes the seven 04A.50 cases. Final comparison
is bit/type/string identical for **28 statistics, 252 MCP cells and 406 report
cells**: the original mapped 378 cells plus 21 Sum Rank body cells and 7 headers.
All shapes/p-value metadata and old UDF contracts remain unchanged. Frozen legacy
fixtures and tolerances are untouched.

Final commands use installed tools and cached dependencies, with no network
restore/install: `powershell -NoProfile -ExecutionPolicy Bypass` invoking
`scripts/verify-beshstatng.ps1 -Legacy -VisualStudio 2026 -Configuration Debug
-NoRestore` with focused Friedman, nonparametric-reference, paired-block and
studentized-range filters, external results and the authenticated configuration
omission target. Packaging/debugger setup/post-build signing are disabled through
supported MSBuild properties; private app.config/Settings items are omitted before
discovery/compilation. BuildDate remains the owner's 2026-11-27 value. No private
configuration or .vs/.vibe contents are read/copied. No app-config outputs exist.

| Final check | Outcome |
|---|---|
| Actual Core/Common tests and VS2026 net48 host/test build, focused wrapper | exit 0: **98/98 Core, 77/77 Common, 36/36 Windows PASS** |
| Expanded Common paired/UDF/Friedman selection | exit 1: **123 PASS / 1 inherited FAIL / 124** |
| New managed cases in these totals | **88 PASS**: Core 61, Common 11, Windows 16 |
| Distinct managed final selection; repeated Common subset excluded | **257 PASS / 1 inherited FAIL / 258** |
| Catalog/analysis metadata/Help links/resolver/UDF docs checks | all exit 0 |
| Metadata/catalog/Help metadata unit tests | **3 + 12 + 5 PASS** |
| Strict MkDocs latest and v1.2.6.0 | both exit 0 |
| Affected Help tests | exit 1: **25 PASS / 4 inherited FAIL / 29**, including **3 new PASS** |

Raw final command arguments/exits, test identities/TRX, separate reference
receipts and complete comparisons are external. Repeated development executions
are not added to these denominators. Net48 tests independently check every worked
contrast at .05/.01, a small-alpha positive tail, and the actual GUI report seam /
recording writer at invariant and sk-SK cultures. The 04A.50 suite remains included.

Inherited Common failure:
`UdfPreparation38Tests.ScalarChoicesRetainTruncationAndDistinctBooleanRules`,
`Assert.IsTrue failed.` Its ID/message match the earlier authenticated failure.
Four inherited Help failures retain their IDs/assertions: 272/274 and 268/274
export counts, 13/14 page count, and the expected explicit violin `.Checked=False`
designer assignment. No unrelated failure or numerical expectation is repaired.
One affected Help wiring assertion is strengthened for the explicit enhanced GUI
seam and unchanged legacy route; actual managed tests prove the wiring and old
tables. It does not replace the frozen numeric/UDF preservation tests.

## Same-batch documentation crosswalk

| Source/report | Documentation and generated output |
|---|---|
| Typed Core result, full-range scaling, assumptions/limits and decision | Friedman method's classical Nemenyi section, independent references and worked .05/.01 tables |
| Admitted counts, ties, missing blocks and treatment identities | Data-selection tutorial, prior tied/missing fixtures, new four-treatment/mixed-tie CSVs and full reference CSV |
| Common/Windows additive report and portable implementation | Output descriptions, implementation notes, availability and What's New |
| Method description | methods.yml, generated Common metadata, HelpLinks/HelpContext and resolver checksum headers |

No new option/resource key or localized control is needed. English report headers
follow existing conventions; no UDF source/export or generated UDF page changes.
Existing screenshots are explicitly identified as predating Sum Rank/Nemenyi.

## Retained gates and manual checklist

C2 **UNMET**; C3 **UNAPPROVED/NOT_GOLDEN**; S0/S1 **UNPROVEN**; S2 **DENY**;
**MayRunNative=False**; N1/N2 **NOT_RELEASED_NOT_EXECUTED**. Historical ROC/scatter,
C5/C11/C12/C14 and preservation records remain binding, not rerun/repaired here.

All following checks are **NOT_RUN**, pending separate native authorization:

1. Run the four-treatment example at alpha .05/.01; compare CD, every adjusted p
   and decision with the independent worked reference.
2. Verify legacy/new/optional table placement and output width, native chart
   positioning, repeated execution/cleanup, and missing/all-tied/unavailable cases.
3. Open actual updated Help and downloads.

Native Excel/COM/UIA/RefEdit, screenshots, manual Help navigation, browser/WASM,
Release, signing, installation, deployment/publication are **NOT_RUN**. No merge
or push. Portable Core/Common and managed Windows support do not establish
released native, Mac/Online or Office/WASM functionality.
