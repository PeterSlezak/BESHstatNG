# GEE fit ownership and scientific references

04A.83 is a bounded software-owner-review candidate from main a8c62af0d7231696449f1bdaf9890e90c96a78ec. Revision 2.32 and the owner's explicit 7 December authorization govern this work. Accepted counters remain 80/87 Phase04A and120/238 overall; 81/87 and121/238 are forecasts only on owner acceptance. No84–87 or74 implementation is authorized here.

## Owning state boundary

`BESHStat.Core/src/RegModels/GEE.vb` owns `ResetFitState`. Fit runs explicit scaling/supplied-vector guards first, then invalidates convergence, covariance-stage availability, naive/robust/lazy bias covariance, independence information, means, iteration/rank, scale/QL/QIC, elapsed time and residuals. Epsilon validation still precedes control mutation. Valid current raw/naive covariance can survive a later selected-bias/QIC failure; it cannot belong to an earlier generation. Full-rank robust inference keeps the existing convergence/cluster/rank/finite-matrix rule.

The data setter mutates raw fields before all preprocessing can succeed. It invalidates derived state before its first mutation, clears per-cluster lists/dictionaries on preprocessing, and replaces the missing-time flag for explicit time. Rejected data has no rollback promise; resupply valid data before Fit. Starting vectors and the supplied association object are not reset. Independence data replacement and equivalent converged association refits are tested; a new arbitrary time grid with retained Unstructured/Toeplitz state is not certified.

## Before/after regressions

Untouched Gaussian interruption returns the same beta/robust covariance for fresh and reused models but reused convergence/full-rank availability incorrectly remain true. Cached lazy bias covariance under Robust/Naive constructors remains .059000445372822244 at factor2, versus the independently fresh .11800089074564449; beta/scale and other covariances discriminate the defect. Power2 already reset convergence but also retained lazy covariance. Cancellation, disabled residuals and repeated data expose further lifecycle failures. Focused new tests retain raw observations, exact callbacks/cleanup, aliases/clones, invalid requests, failure/retry, rank/singular cases and independently authored nonsymmetric Mancl–DeRouen algebra. Numerical budgets were frozen before production edits; no solver/convergence/statistical definition changes are made.

## Original observations and independent support

All120 original captures are authenticated against the immutable04A12 registry and keep NOT_GOLDEN. The entry census freshly reproduces25,747PASS/259FAIL across26,006 identities. The assigned120 executions remain active failures; no blanket replacement, retirement or expected-failure marking occurs. Original and prospective culture/route/field comparisons are nonadditive. The complete private named-field ledger covers51source rows, missing IDs22/35/51,48admitted observations/12clusters, original offset/weight/time ordering, alpha.1, scale/df/UseP and all original controls.

Python3.14.7 standard-library independent roots/matrix/score/rank/residual/distribution calculations and installed R4.5.1 base-matrix cross-checks support naive/robust/Mancl–DeRouen covariance with exact current scaling. No geepack/statsmodels package ran. Thirteen independence designs have independent refits;12correlated designs have conditional mean/matrix checks;4Unstructured designs retain effective-covariance repair/reference limits;1limit design fails auxiliary independence initialization. Joint association refits and Toeplitz raw-moment repair conventions stay open. Captured beta/R conditional checks are not independent association fits. Source/assembly pins, immutable protocol, failed reference attempts and all old→current field dispositions reside in `.beshstat-review/04A83/run-20261207/`.

Common table projection is independently checked even where a frozen length assertion masked downstream fields. Separate actual Windows adapter/writer probes cover every design/culture, including valid supplied starts, without amending the eight active old-start exception guards assigned to84. UDF prefix tests project actual convergence/rank rows. Existing real post-fit UDF/adapter tests and producer/consumer contracts remain separate from numerical oracles.

## Weights, intercept and warning visibility

The eight-row Gaussian anchor gives the unweighted intercept3.5 (hypothetical weighted14/3), phi3.25, naive.40625, robust.5625, Mancl–DeRouen1, QL−13, QICu28, QIC35. Main equations, auxiliary independence GLM, association, scale/QL/QIC are unweighted. Supplied weights are retained/echoed and may enter classification; explicit Core weighted residual projection scales Pearson/deviance/working only. Core adds an intercept regardless of the requested-intercept metadata.

Typed intent diagnostics reach `GeeReport.Document.Warnings`. `LegacyTables`/Ui13GEE and direct worksheet functions do not explicitly publish those warning messages. Native visibility is NOT_RUN. No weighted or intercept-off GEE or rejection policy is introduced. Any expansion needs an owner election covering frequency/prior/sampling weights, cluster correlation, bread/meat/bias correction, scale/df/QIC, intercept and concrete host/UI/UDF publication.

## Retained decisions and handoff

84 owns all eight old supplied-start guards; their original failures and current success/numerical evidence remain separate. 87 may use the exact ignored-input plan and semantic overlap findings: fixture/direct/Common/Windows/UDF numerical versus projection responsibilities differ, and both runtimes remain necessary. No tests are deduplicated here.

Original physical GEE/covariance pins cannot be reconstructed from current canonical Git bytes by EOL conversion. Those historical physical-source limits remain open; all original capture bytes are available/authenticated. Earlier scientific handover source mappings do not close stopped48. Preserve04A48_STOPPED_BY_OWNER_INCOMPLETE: P=NO,N1=NO GO,N2=NO,C2 UNMET,C3 UNAPPROVED/NOT_GOLDEN,S0/S1 UNPROVEN,S2 DENY,MayRunNative=False,N1/N2 NOT_RELEASED_NOT_EXECUTED. No Campaign15/historical recorder/golden rerun. Original71 conditional review,81 source-only pre-edit evidence,82 missing historical physical/EOL/rawXML and formal74 obligations persist. Native/Excel/COM/UIA/browser/Office/Mac, trim/AOT, signing, installer, deployment and release certification remain NOT_RUN.
