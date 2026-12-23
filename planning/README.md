# Planning and architecture roadmap

The main development and migration plan is [`BESHStatNG_CrossPlatform_MasterPlan.md`](BESHStatNG_CrossPlatform_MasterPlan.md). It covers the portable numerical engine, shared spreadsheet layer, supported Windows product and future Office.js/WebAssembly product. It is a development guide, not a released feature list or a substitute for source and review evidence.

## Current status — 20 December 2026, Phase 07 opening

Peter integrated **07.05** in commit `945cda89ae742e326938ea4f218af258100d530b`. Office uses completed Cox, MMRM and LMM fits for survival profiles, directed comparisons and keyed diagnostics. The observed-design MMRM Kenward–Roger denominator df is 74.91656 in the shared engine and 74.91959 in R at the same fitted covariance. This difference exceeds the review's df tolerance of 0.0005. The existing inference algorithm and its availability holds are retained. [Fitted artifact architecture](../docs/architecture/fitted-model-artifacts-office.md)

Peter accepted and integrated **07.04** in commit `fa3418b322c4ea873c27e550c85e7764e6372648`. Office LMM uses the shared fitter for a subject random intercept with Identity residuals. The workflow supports ML and REML, normal and residual-df inference, and available Kenward–Roger inference. Dedicated LMM Satterthwaite and between-within inference require separate scientific work. [LMM Office architecture](../docs/architecture/lmm-office-workflow.md)

Peter accepted and integrated **07.03** in commit `6408ba75616c6c829f84229b97f73c7ea24b6381`. Office MMRM uses the shared fitter for long-format repeated measures with nine covariance structures, estimated means and consented worksheet output. The batch depends on 01.06, 04.05 and 03.03. [MMRM Office architecture](../docs/architecture/mmrm-office-workflow.md)

Peter accepted and integrated **07.02** in commit `dc9dec4338edb5c91154b7c8ac0bd0e7085e3897`. It adds Office Cox proportional hazards with right censoring, optional strata and Breslow, Efron and Exact ties. The batch depends on 07.01 and 06.01. [Cox Office architecture](../docs/architecture/cox-office-workflow.md)

Peter accepted and integrated **07.01** in commit `366c31fd18cbe84e585c51417a6c4898d9e3bc70` with reviewed tree `af66d9f5138ff2d96e42c42b00dd7715332bc994`. The Office Kaplan–Meier and log-rank workflows use the shared survival engine and the Office output consent workflow. [Office survival architecture](../docs/architecture/survival-office-workflow.md)

Peter integrated **07.08** in commit `3887f9f4f6f43378a0e53a194d15b5777392cdfd`. It provides portable Aalen–Johansen point estimates with typed risk-set audits and independent verification. [Competing risks architecture](../docs/architecture/competing-risk-cumulative-incidence.md)

Peter accepted and integrated **07.09** in commit `427e07c1e318c195ade5a35188eee4b16dbddd75`. Fine–Gray provides point fitting, a zero-design baseline and profile CIFs. Coefficient inference is withheld. [Fine–Gray architecture](../docs/architecture/fine-gray-regression.md)

The 07.10 worksheet I/O correction moves limit resolution into the ordinary importer and table writer. Verification of specialized transfers, compound publication and the remaining Office transport paths is under review. Earlier frozen sample-size, Office GEE and descriptive statistics fixtures remain part of the regression evidence. The accepted totals below still apply.

**07.10** Windows and Office tabular access for Aalen–Johansen and Fine–Gray remains under owner review after correction of typed discovery, status mapping ownership, fixed Designer layout and named registrations. Worksheet limits for legacy routes remain under review. Native CIF plotting stays in this candidate and Office chart parity remains in 10.04. Overall accepted implementation is **177/240 (73.8%)**, with **63 remaining**. Phase 07 is **9/11 (81.8%)**. The candidate adds two Office analysis IDs and four typed Run registrations. The native worksheet export and argument identities are unchanged.

Peter integrated **07.06** in commit `a742ec93049593717592d52fce3c094121a38cd3`. Office MMRM supports explicit post-estimation families, fitted contrast inference, a common reference distribution and consented worksheet output. Advanced results retain estimates and ordinary model variance for incomplete panels with Unstructured Kenward–Roger or Satterthwaite inference, or homogeneous AR(1) Satterthwaite inference. Matched-covariance denominator differences exceeded the original 0.0005 tolerance in those scopes. The existing simple Kenward–Roger qualification remains in effect. [MMRM Office architecture](../docs/architecture/mmrm-office-workflow.md)

Peter integrated **07.07** in commit `30162d826433b77be5f599f6a71113993ec3f438`. Office LMM supports random slopes and comparison of completed fits on the same captured rows. Simple correlated REML requires Projected BFGS. Expanded Kenward–Roger requests retain ordinary estimates and covariance under REML with inference and worksheet output held. Three default precision differences remain documented for exact unstructured ML slope BLUPs, an exact diagonal REML conditional residual and an unbalanced diagonal ML conditional residual. The independent checks passed with tighter settings. These findings remain in the scientific follow-up scope. [LMM Office architecture](../docs/architecture/lmm-office-workflow.md)

The owner accepted and integrated **06.01** in commit **044bbba0532b22af8a9b7294608470ddb3c9b34d** with reviewed tree **0296b7c17fb35db68a38964b75657e175f48748a**. The Office workflow includes Type I/II/III ANOVA, certified authored Filip and independent exact-input supplied-column checks. Live host verification remains pending. [Linear model Help](../BESHStatNG_Help_MkDocs/docs/methods/multiple-linear-regression-lm.md)

**06.02** implements the fixed Poisson/log workflow for Office preview, fit, result inspection and consented table writes. The corrective candidate retains the shared native IRLS estimator and adds direct Poisson/log chi-square tails, stable signed deviance residuals, qualified nonunit prior-weight reports and leverage-based diagnostic availability. The owner integrated 06.02 at commit `752f33bc846facd6f421349b8aa3495808b7e39b` with reviewed tree `6444d8c92b0be3253063da3fedf64a50db9c5bfb`. [GLM Help](../BESHStatNG_Help_MkDocs/docs/methods/generalized-linear-models-glm.md)

**06.03** integrated the shared GLM family contract at `6b0cad162e3af760be319416a4ed6092a52eca3b`. The accepted Office GLM entries are Poisson/log and Gaussian/identity. The owner integrated **06.04** Office GEE at `c961142a3a688145d55611c1504da91c4cf4dae8`. **06.05** integrated the multinomial and ordinal Office workflows at `94389add6b0f406dd373ad2c0ff787df168652d4`. **06.06** integrated at `91e25a68843b3a9ff82c406edf851bcc0f16b407`. The owner integrated 06.07 at `f1045e0ea4cb76a289263346c1a30e9f96f28387`, tree `e85f7b7e1fb6bb594b3c0d05c17b3a38c105b894`. The owner integrated 06.08 at `461fb1f0ca1cb4e946e0f54c856e2ceab6e207c7` (tree `38a72a43a05079f9645d3a09ac5da45c7ac96aa4`), bringing Phase 06 to 8/11 and accepted progress to 165/240 (68.75%). The owner integrated 06.10 at `67224ea060b5ab0692f52ed278b99de5e0ad3208` with reviewed tree `185f7e4e87a6b4e8dd3db030c5556fa042483d84`. Peter accepted the Gamma G1–G7 decisions. Integrated 06.11 is `b380e503fd619859d07d3a0eb6ad9280b6932e56`, tree `7f63675ee509843b5a17d9c064882066c8e0b1a6`. [Gamma GLM Office architecture](../docs/architecture/gamma-glm-office.md) [Binomial GLM Office architecture](../docs/architecture/binomial-glm-office.md) [Gaussian GLM Office architecture](../docs/architecture/gaussian-identity-office.md) [Office regression diagnostics architecture](../docs/architecture/regression-diagnostics-office.md). [GLM family contract](../docs/architecture/glm-family-contract.md) · [GEE Office architecture](../docs/architecture/gee-office-workflow.md) · [Categorical logistic Office architecture](../docs/architecture/categorical-logit-office-workflows.md)

The original 06.09 campaign ended CLOSED_BY_OWNER_INCOMPLETE. Peter accepted the subsequently restored Office ZIP workflow with its documented convergence limitation, integrated in `e6660865ddaf5164d90b910a4256dac039e4c8ce`. It uses the existing estimator. On ill-conditioned data, ZIP may fail to converge or may report convergence with unstable estimates. Detected failures still block unsafe writes. [Office ZIP workflow](../docs/architecture/zero-inflated-poisson-office.md)

The owner accepted and integrated 05.31 in `42626097db4433cbb1d711fe6f131b51d4b29d55`. The two Office workflows cover Cochran’s Q and Skillings–Mack, use direct chi-square upper tails, and require a connected comparison graph across every selected Skillings–Mack treatment. Batch 05.31 depends on 05.16.

Accepted implementation is **31/31 Phase 05 (100%)**. All 31 Phase 05 batches and the closure documentation are integrated. Formal Phase 05 closure awaits separate owner sign-off. Phase 04A retains its administrative closure and historical qualifications, the retained Fisher–Freeman–Halton ordering limitation applies, and 07.11 remains planned.

**Follow-up for the accepted weighted Gaussian GLM reporting limitation.** Native deviance and likelihood summaries retain unweighted row-sum conventions when coefficients use prior weights. Office withholds the affected tests, likelihood criteria and Cook distance for nonunit weights. Any future revision needs an owner-defined weight/likelihood interpretation and separate validation of native and worksheet inference. [Gaussian reporting architecture](../docs/architecture/gaussian-identity-office.md)

## Historical status — 17 December 2026 after 05.29–05.30 integration

The owner accepted and integrated 05.29–05.30 as commit 2dcbf9a5c4c531cdab85141240f8ccab2353ba45 with reviewed tree ebf08271b919ac041f3058847c96b3a5839f1a3a. Accepted progress at that integration was **30/31 Phase 05 and 156/240 overall**.

## Historical status — 16 December 2026 after 05.25–05.26 integration

Local main and its recorded remote-tracking ref identify the accepted Kappa and Lin corrections at `8a49b798d4f3ee0e619b1529f8cc5411952a1cb1`, tree `4fadd56e1be51e0466e0e5d5cdeeecc6d5b97dd5`. Accepted progress is **26/31 Phase 05 and 152/240 overall**. Phase 04A remains closed. The retained FFH decision and planned 07.11 retain their scope.

The Office candidate adds log-rank and both Cox modes in 05.27, plus ICC hypothesis testing and Bland–Altman precision in 05.28. Both depend on 05.22. The owner approved twelve numerical corrections for these two batches. The corrective candidate retains the existing planning models and remains pending software owner acceptance. After acceptance and integration, projected progress is **28/31 and 154/240**. See the [scalar execution architecture](../docs/architecture/sample-size-scalar-execution.md).

## Historical status — 16 December 2026

Local main and the recorded `origin/main` identify the accepted 05.23–05.24 corrective integration in `11e058bcf19e2c7b5b911a7f6009d34f614d0aaa`, tree `b4335eddc6783977ab91dfc274680896655d6065`. Acceptance covers the approved Deming numerical corrections and the Bland–Altman within-subject target, uncertainty, omission, transformation and trend corrections. Accepted progress is **24/31 (77.4%) in Phase 05** and **150/240 (62.5%) overall**.

Weighted Cohen’s kappa (05.25) and Lin’s concordance correlation (05.26) both depend on 05.20. The owner approved bounded corrections to Kappa intervals, variance and tails, and to Lin endpoints, omissions, tails and centered moments. Lin retains its binary64 tie convention. The corrected workflows remain pending software owner acceptance. Acceptance and integration of both would produce **26/31** and **152/240**. The four public sizing calculators and five internal adapters retain their scope, Phase 04A is closed, the retained FFH decision applies, and 07.11 remains planned.

## Historical status — 16 December 2026 before agreement integration

Local main and the recorded `origin/main` both point to `0d15214234465f1a9f44a4146c14ff82f2d40c73`, with the exact accepted 05.21–05.22 tree `1aa77dceaf8e1b507add3eb063dc4d3d8c657637`. Accepted progress is **22/31 (71.0%) in Phase 05** and **148/240 (61.7%) overall**. The four public sizing calculators and five internal adapters retain their accepted scope.

Deming regression (05.23) and Bland–Altman agreement (05.24) depend on 05.19 and each remain pending owner acceptance. Acceptance and integration of both would advance progress to **24/31** and **150/240**. The retained FFH decision, closed Phase 04A and planned 07.11 retain their recorded scope.

The owner approved bounded corrections to the two agreement workflows after the held scientific review. These cover Deming direction, through-origin fits, analytical covariance and bootstrap eligibility, and Bland–Altman repeated bias uncertainty, complete clustered omissions, subject input, descriptive trends and stable scale transformations. The Bland–Altman BCa binary64 tie convention is retained. Owner acceptance and integration are separate from implementation approval.

## Historical status — 15 December 2026

Integrated main `29a9e46bfc4131fff7b762b5c6661e628599c8e4` matches the owner-reviewed 05.19–05.20 closure tree `ce7047265be1fb60ef37fa4020bc500a52fb3421`. The FFH ordering limitation remains recorded. Accepted progress is **20/31 (64.5%) in Phase 05** and **146/240 (60.8%) overall**.

The four Office sample-size calculators and five advanced internal adapters are in combined review as 05.21 and 05.22. Both depend on 05.08. Public Office activation for the advanced variants remains with 05.27 and 05.28. Acceptance of both batches would produce 22/31 and 148/240. Phase 04A remains closed and 07.11 remains planned.

The owner approved bounded t sizing corrections after the held candidate exposed skipped refinement and unstable critical values at very large degrees of freedom. The corrected search checks estimability and the strict criterion before reporting a count. Combined integration awaits final software owner review. Proportion sizing and advanced adapter availability retain their reviewed scope.

## Previous authoritative status — 15 December 2026

The master plan retains **Revision 2.34** and records the owner's acceptance of 05.15 and 05.16. Integrated main `f7bf2cf977bc473ceff3362a81935ff74b8d08de` matches the exact accepted tree `1580e4c9bcd17df6f6f57e6f40f749a44aa66927`.

| Measure | Owner-accepted software |
|---|---:|
| Phases 00–04 | 40/40 |
| Phase 04A — closed by owner | 86/88 verified (97.7%) |
| Phase 05 | 16/31 (51.6%) |
| Phase 07 | 0/11 |
| Overall | **142/240 (59.2%)** |

The owner authorized combined implementation and review of 05.17 and 05.18. Both depend on 05.06 and have separate verdicts. The owner authorized bounded scientific corrections for both candidates, subject to independent validation and final review. If the owner accepts both, progress will reach 18/31 in Phase 05 and 144/240 overall.

The documentation closure leaves **05.17 and 05.18 ready for software owner review**. The owner accepted D1a–D1e and D2a–D2f. D2g is **DECLINED_BY_OWNER — RETAINED_R_COMPATIBLE_LIMITATION**. The worked FFH discrepancy against strict enumeration remains documented. Accepted progress stays **16/31** in Phase 05 and **142/240** overall pending owner integration. Projected progress afterward is **18/31** and **144/240**, respectively.

Phase 04A remains permanently closed: 04A.48 is stopped incomplete and 04A.74 is administratively closed, not verified passes. Unnumbered correction/usability work does not add roadmap identities. The addition of one future Phase 07 batch changes the denominator from 239 to 240 without changing the accepted numerator.

| Recent scope | Status |
|---|---|
| 05.01–05.04 | Shared supplements, descriptive, independent t and Mann–Whitney accepted |
| 05.05–05.06 | Blocked/subject and categorical foundations accepted |
| Office usability (unnumbered) | Native-style defaults, observation policy and test-infrastructure correction accepted |
| 05.07 | Six-family agreement foundation and corrected native/fit binding accepted and integrated |
| 05.08 | Thirteen scalar sample-size variants accepted and integrated |
| 05.09 | Normality tests and distribution checks accepted and integrated |
| 05.10 | Outlier tests and flagged-row annotations accepted and integrated, including the Rosner correction |
| 05.11 | Variance, homogeneity and symmetry workflows accepted and integrated, including the five-file Help packaging correction |
| 05.12 | Paired tests as a distinct workflow accepted and integrated |
| 05.13 | Spearman correction and correlation workflow accepted and integrated |
| 05.14 | Wilcoxon signed-rank workflow and D1a–D1e corrections accepted and integrated |
| 05.15 | One-way repeated-measures ANOVA workflow and bounded D1a–D1d corrections accepted and integrated |
| 05.16 | Friedman workflow, bounded D2a–D2b corrections and earlier F-approximation correction accepted and integrated |
| 05.17 | 2×2 Table and Proportions authorized for combined implementation and review |
| 05.18 | RxC Table and Mantel–Haenszel Test authorized for combined implementation and review |
| 07.11 | **PLANNED_NOT_STARTED** — R-compatible Cox proportional hazards assumption tests; dependencies 07.02 and 07.05, after 07.10 |

07.11 is a future score-information diagnostic enhancement with independent R `survival::cox.zph()` verification. It preserves current Cox fitting and unrelated outputs, and does not reopen Phase 04A or imply that all retained Cox reference comparisons are PH-related.

## Evidence and acceptance

The accepted 05.15–05.16 Debug census is **30,574 executions = 30,561 PASS / 13 retained FAIL**. Node recorded 1,945 passes.

The accepted 05.09 Debug composite is **30,144 executions = 30,131 PASS / 13 retained FAIL** (Core 2,758/0, Common 11,563/13, Legacy 15,045/0, Office 717/0, Execution 48/0). Legacy was freshly executed for D5. The other suites keep their authenticated reviewed results. Earlier owner GEE recoveries, parallel-policy changes and the accepted 437-file reference profile remain separately accounted for.

For current implementation consult project READMEs, the checked-in source, owner acceptance records and the [architecture dossiers](../docs/architecture/README.md). Historical dated plan layers and the [Windows portability audit proposal](BESHStatNG_Phase04A_Windows_Portability_Audit_20261018.md) preserve their original scope; their old next-batch instructions and counts are not current. Do not rerender or rewrite sealed evidence to make it agree with the latest status.

The supported product is the Windows Excel-DNA add-in. Phase 06 closure evidence includes 627 focused Debug passes and 128 Node passes. Chromium ran the production Debug WASM worker against a simulated workbook. The earlier full regression run belongs to 06.11 and retains the 13 inherited Common failures. The historical Stage 3.04 inventory discrepancy remains recorded. Live Excel-DNA, genuine Office and Excel Online in Edge were NOT_RUN. Mac was UNOBSERVED. Scientific qualifications, release, installer, signing, deployment and real-host validation retain separate verification. LibreOffice remains an architectural consideration.

When updating the roadmap, preserve existing identities, order, dependencies and historical evidence, distinguish accepted versus integrated software, and verify current registered handlers, host capabilities, project targets and actual test populations. Use [the repository verification guide](../scripts/README.md) for development checks.
