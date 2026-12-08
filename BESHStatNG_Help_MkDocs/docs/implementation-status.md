# Current implementation and evidence limits

This guide describes checked-in Windows behavior and the development host boundaries as reconciled on 2 December 2026. A documented method, portable routine, successful build or managed chart recording is not proof of native Excel, Office, browser, Mac or accessibility validation.

## Products and contracts

| Surface | Current scope |
| --- | --- |
| Windows Excel-DNA | The shipping Ribbon/dialog and worksheet-function surface. Windows owns RefEdit, COM, native chart/shape operations, output placement and model-handle lifetime. |
| Portable libraries | `BESHStat.Core` and `BESHStat.Excel.Common`, both `netstandard2.0`, with roots `BESHStatNG.Core` and `BESHStatNG.Excel.Common`. Numerical/geometry owners and shared contracts do not activate a new host feature. |
| Windows/test runtime | `BESHstatNG` uses root `BESHStatNG` and .NET Framework 4.8; the actual legacy test project remains net48. Modern tests and existing Office/WASM consumers target .NET 10. Assembly identities are unchanged. |
| Development Office task pane | Two stable registered analysis IDs: One-Way ANOVA and Kruskal–Wallis, with their existing supported editors/options. Other catalog methods remain unavailable. New Workbook and Office chart export are unavailable. Managed/simulated-host checks do not certify genuine Office or Mac execution. |
| Independent WASM smoke harness | Compatibility/regression development tooling, separate from the Office task pane and the supported Windows product. No browser/WASM execution is performed by this reconciliation. |
| Help and UDF reference | 76 catalog methods, two utility Help pages and 274 exported worksheet functions in 13 UDF categories. Category output has 14 generated pages including the overview; curated cookbook/formula pages are separate. |

The canonical authored catalog is `docs/_meta/methods.yml`. Windows Ribbon XML and actual `<ExcelFunction>` declarations remain separate authorities for callback/export contracts. The generated navigation descriptions cannot register executable handlers. Declaration-derived UDF syntax includes all ordered arguments and zero-argument functions; display-only contract notes fill missing parameter/return prose for six accepted opt-in exports without changing their XML-comment or runtime contracts. A CLR optional default of `Nothing` may be an omission sentinel: use the documented wrapper interpretation, not an invented statistical default.

## Statistical and chart interpretation

Use the method guide for hypotheses, admitted input, effective alpha and unavailable outcomes. Not every method has an alpha control; Passing–Bablok retains its fixed 95% coefficient intervals, for example. Decisions come from raw owning results rather than rounded chart labels. Non-rejection and interval inclusion of a no-bias value do not establish equivalence.

- Dunnett plots use treatment-minus-control simultaneous intervals; Hsu MCB uses its selected best direction and constrained bounds. A constrained zero is not ordinary zero-exclusion significance. Numerical/performance limits remain; this documentation does not optimize their solvers.
- Friedman–Nemenyi's rank ruler is a critical difference, not an individual confidence interval. Histogram bars, box whiskers, violin summary connections and the optional paired first-minus-second difference box describe admitted data, not confidence intervals for a mean.
- Kaplan–Meier limits are pointwise transformed Greenwood limits, not simultaneous bands or a between-group test. Control, specification and target lines in SPC have different roles. Agreement limits and confidence intervals around their estimates are also different quantities.
- Normality's fitted-normal AD approximation has a bounded domain. Above the adjusted-statistic 1.159 critical point, the report displays **Beyond the approximate 0.005 critical value** with unavailable p and no invented decision. Fixed-null KS and refitted-normal Monte Carlo KS are separate calibrations; Wilson simulation uncertainty is not a CDF confidence band.
- Ratio forests use stored method-specific intervals on a logarithmic ratio axis with null 1; ordinal forests use a linear coefficient axis with null 0 and retain valid Wald endpoints outside the theoretical parameter range. Unavailable endpoints are not invented or clipped.

See [implementation notes](implementation-notes.md#chart-descriptions-and-host-limits) for supported chart/shape descriptions, marker roles and default-white contrast limits. Exported images lose interactive alternative text. Native font/theme/layout and screen-reader behavior require separate owner verification.

## Output and native observations

Output behavior is route-specific. The validated optional-chart paths use captured owners, ignore disabled output controls, create owned charts before report writes and move those same objects afterward. Other valid routes are report-first. In particular, ordinary-only Normal Plot follows its existing report-first path; the detrended-enabled combined route uses the chart-first transaction. Do not infer one path's cleanup, retry, overwrite or destination guarantees for another.

The owner confirmed that the original numerical-only **Correspondence Analysis** B2:E6 / New Worksheet failure is resolved. Its 20 counts total 193; automatic identities are Row 1–Row 5 and Col 1–Col 4. Individual first-axis percentages are approximately 87.76% and 11.76%. The equivalent labelled A1:E6 selection retains explicit labels and the same numerical coordinates. See the [worked example](methods/correspondence-analysis.md#numerical-only-worked-example).

That confirmation is limited to the reported CA scenario. Codex has not run native Excel/COM/UIA/RefEdit, browser/Office/WASM, installer/signing/publishing or screen-reader tests in this batch. Other native checklist items and historical screenshots remain unconfirmed unless a specific owner observation is recorded; existing screenshots were not regenerated or re-certified.

## Known issues and open decisions

The retained test failures are not all established product defects. The current managed reference is a reconciled **24,362 PASS / 260 retained FAIL**, not a fresh complete census. Original 04A.71 had report-based conditional review; unavailable independent review of its original ZIP/raw census is not represented as completed. Focused new executions and unchanged historical identities must be reported separately.

The supplemental correction evaluates SW tiny tails directly and preserves constant-data descriptives/independent normality groups, with undefined inference explicitly unavailable. Constant Normal Plot reference geometry is unavailable per group and does not erase valid groups. Native owner retest remains pending. Conditional mid-p Cornfield endpoint convergence is also corrected and independently reference-checked; its historical score-method/over-limit nonpasses and mid-p coverage limitations remain. Remaining limitations include ROC discrepancies, GEE/mixed/regression and NB cases requiring their existing dispositions, and factor-GLS numerical/domain limitations. Method guides and the reconciliation backlog identify concrete evidence and distinguish stale expectations, reference-definition differences, unsupported domains and unresolved scientific questions. The original documentation-only reconciliation changed no algorithms; the separately authorized supplement corrects SW tails, constant handling and conditional mid-p endpoint convergence with individually justified prospective assertions and preserved historical failures.

The checked-in bounded NB2 caller and a retained nonshipping source comment conflict; documentation states the actual caller/domain and leaves activation/scientific disposition to the owner. The 205 existing export HelpTopic strings with a double path slash remain protected attributes; local generated pages have canonical routes, but genuine HTTP/native Help clicks were not executed. Correcting those attributes requires separate contract authorization.

Original 04A.81 source-only pre-edit observations, original 04A.82 missing historical physical/EOL preimages/raw XML, and the original 04A.71 review limitation remain historical gaps. Current evidence cannot retroactively replace them. Stopped 04A.48 remains incomplete with all original gates unchanged; serialization/WASM enhancement, numerical MCP optimization and formal phase exit remain later separately authorized work.

## Scientific reconciliation and fit lifecycle

Regression/survival/mixed reconciliation is pending software-owner review. Current managed corrections clear stale GLM outputs, gate unavailable GLM handle registration, average Efron tied Schoenfeld risk means, invalidate optional Cox caches, report completed Cox steps and preserve contiguous positional mixed-model output order. Retained root-precision, PH/KM calibration, probit interpretation and sparse physical GUI alignment questions remain explicit. Native execution and current loadable XLL are NOT_RUN; accepted roadmap counters remain82/88 and122/239.


## GEE case-weight and optional-intercept development

The authorized GEE feature changes prospective nonunit-weight/intercept-off requests and publishes actual fit/availability diagnostics through GUI legacy tables and supported worksheet results. [GEE Help](methods/generalized-estimating-equations-gee.md#observation-weights-and-effective-rows) distinguishes the elected operator, original admission versus Core setter stages, effective design, all five weighted built-in structures, deterministic primary/fallback root rules, distinct positional/global time laws, raw versus repaired working matrices and unavailable QIC/QICu. Precise identification/domain/conditioning/resource refusals and nonconvergence remain possible. Qualified worksheet SUMMARY results append diagnostic rows while ordinary converged default tables retain their original shape. Weighted MD remains unavailable above 1,024 effective rows in a cluster or when its leverage solve is unreliable, without erasing completed raw model/robust covariance. Large nonunit automatic starts use the GEE-only nondense initialization/reference route; ordinary GLM and omitted/unit routes are unchanged. Dense AR WCORR above 1,024 positions is unavailable without erasing usable analytic fit fields. The installed package versions were probed and exercised with field-specific limitations; independent references remain essential. Software verification and owner-native matching-XLL retest are pending. The existing GEE history and all unrelated model/native dispositions remain active.

<!-- 04A88 final same-batch correction layer: actual pinned successor evidence -->

## 8 December 2026 — final same-batch correction review layer

**04A88_REVIEW_REQUIRED; not accepted.** The final executed source/test generation is `2f3b2542c6c9aba28c7f862b5117ac2479f19755` (tree `0c3a356a262a51ed796423af7fef84c07bb54c60`). One fresh complete five-project census contains **27,828 identities = 27,614 PASS / 214 FAIL**. The raw dual-baseline ledger retains every identity from accepted85 and the original unaccepted88 delivery, with no missing, skipped or retired identity. These histories remain separate; passing accounting or integrity tools do not turn retained nonzero test exits into success.

All four explicit Walsh304 runtime/culture observations pass their frozen fields: 4,702,480 numerical comparisons, no finite-budget or unexpected-unavailable-field failures, and no symmetry/PSD failures. They are supplemental scientific observations, not additional census identities or a universal convergence proof. The actual hard300 records remain separate:

| Runtime/culture | Completed | Converged | Throws | Finite90 fields | Outside budget | Explicitly unavailable | Unexplained missing/nonfinite |
| --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
| net10/invariant | 288 | 164 | 12 | 151,596 | 0 | 180 | 0 |
| net10/sk-SK | 288 | 164 | 12 | 151,596 | 0 | 180 | 0 |
| net48/invariant | 287 | 165 | 13 | 151,087 | 0 | 162 | 0 |
| net48/sk-SK | 287 | 165 | 13 | 151,087 | 0 | 162 | 0 |

These explicit correction-case observations and preserved earlier mean/stopping records carry their actual source-generation qualifications. Covariance/residual refinements do not imply a retrospective full refit or universal root availability. The independent qualified-root failures, default Independence-reference/seed limits, reference-open cases and unavailable inference remain distinct from corrected finite-field precision.

Remaining material limits and requested owner disposition:

- The hard unbalanced fixture still has eleven known-independent-root requests that do not converge or complete in net10 and ten in net48 under the elected bounded default route. The original mandatory200 I/E cases and both supplied low-root cases now pass in both explicit cultures/runtimes; those successes do not close these additional exact case IDs. Owner disposition is needed on further bounded solver work versus explicit data-specific exceptions before full-scope readiness.
- Twelve hard-fixture Binomial Identity requests (three extended structures, both intercept modes and UseP settings) still do not establish the required stationary default Independence reference. The invalid logarithmic seed was replaced by validated family/link candidates; the stationary-reference requirement was not bypassed. No infeasibility claim follows. Retaining precise default refusals/valid explicit starts where available versus a different initialization/root policy needs owner disposition; no worksheet descriptor or argument was changed.
- Each hard300 population retains145 request IDs without a qualified independent full-refit result under the declared reference attempts. Twenty of those converge in the product per runtime. Conditional field checks and the separate qualified304 positive fixtures do not manufacture the missing independent full-refit evidence or close historical83 reference gaps.
- Available current hard-case fields pass the unchanged90-digit budgets. Of the original64 true net10 error fields,60 remain finite and pass while four MD cells belong to a matrix now explicitly refused by the existing reconstructed general leverage backward-error guard. Net48 also has one new guarded bread refusal on an already nonconvergent reference-open NB2 Power2/no-intercept/Unstructured/UseP request. The exact conditions are near the retained numerical boundary; no guard is widened and unavailability is not relabeled as a finite numerical correction or mathematical singularity.

All five built-in structures have real unequal-weight fitting paths. The elected right-weight score, physical effective-n UseP scaling, general nonsymmetric bread/transpose sandwich and stated model covariance assumption remain. AR uses effective setter occurrence positions, with upstream host sorting; Toeplitz uses global sorted effective-label slots and Unstructured uses label pairs. Raw moments and identity-shrunk effective matrices are distinct. Precise identification/domain/rank/conditioning/resource refusals, bounded nonconvergence and field unavailability remain possible. Weighted QIC/QICu and MD/dense AR output beyond their documented bounds remain unavailable. Implementation breadth and matched positive fixtures do not establish all-request scientific readiness.

Final-generation actual Core/Common prepared-output transport passes on the same document, including 229 scalar cells, exact types/bits/UTF16/nulls/NaN/axes, original nine-admitted/eight-effective/one-zero-excluded counts and source row23, alongside the explicitly scoped Core8/8/0 stage. It adds no census identities and compares no bits across independent refits. Registered GUI/UDF adapter/query/writer execution remains separately established by its actual host tests; this passive producer is not a live Excel run. SUMMARY/TESTS and prepared legacy output retain meaningful diagnostics and ordinary default layouts. The twelve original target host clauses/identities and the separate exact auxiliary-limit successor retain their scoped coverage.

Accepted progress remains **83/88 (94.3%) Phase04A and 123/239 (51.5%) overall**. Forecast only after owner acceptance: **84/88 and 124/239**. All239 numbered identities, both indexes, the complete88 charter and order **88→86→87→74** are preserved. No new numbered sub-batch, original-failure quota, later-batch start, merge/push/tag or automatic acceptance follows.

Native Excel/COM/UIA, Office/Mac, actual browser/WASM, trim/AOT, signing, installer, deployment and release remain NOT_RUN. Managed Debug exclusions do not certify a loadable XLL. Future owner retesting must bind the correct worktree/solutions, bitness and actually built/loaded unpacked XLL plus adjacent DLL hashes/MVIDs. Stopped04A48 remains incomplete: P=NO, N1=NO GO, N2=NO, C2 UNMET, C3 UNAPPROVED/NOT_GOLDEN, S0/S1 UNPROVEN, S2 DENY, MayRunNative=False and N1/N2 NOT_RELEASED_NOT_EXECUTED. No Campaign15, historical recorder/golden rerun, retrospective closure or formal74 waiver is authorized. Original71 report-conditional,81 source-only,82 missing historical physical/EOL/rawXML and other scientific/native dispositions remain unchanged.
