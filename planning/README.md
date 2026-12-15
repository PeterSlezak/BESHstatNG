# Planning and architecture roadmap

The main development and migration plan is [`BESHStatNG_CrossPlatform_MasterPlan.md`](BESHStatNG_CrossPlatform_MasterPlan.md). It covers the portable numerical engine, shared spreadsheet layer, supported Windows product and future Office.js/WebAssembly product. It is a development guide, not a released feature list or a substitute for source and review evidence.

## Current authoritative status — 15 December 2026

The master plan retains **Revision 2.34** and records the owner's acceptance of 05.14. Integration was verified against local main and the recorded origin/main ref at `9c57ccc6b96329153a0ed32cf32f1a73589d8906`, including the two approved What's New commits and the approved BuildDate update.

| Measure | Owner-accepted software |
|---|---:|
| Phases 00–04 | 40/40 |
| Phase 04A — closed by owner | 86/88 verified (97.7%) |
| Phase 05 | 14/31 (45.2%) |
| Phase 07 | 0/11 |
| Overall | **140/240 (58.3%)** |

The owner authorized the 05.15 and 05.16 corrective continuation and the two Office workflows for combined implementation and review. The held candidate recorded 30,531 passing managed executions and 13 retained Common failures. Acceptance remains at 14/31 in Phase 05 and 140/240 overall. If the owner accepts both, progress will reach 16/31 (51.6%) in Phase 05 and 142/240 (59.2%) overall.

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
| 05.15 | One-way repeated-measures ANOVA workflow and bounded D1a–D1d corrections authorized for corrective continuation and review |
| 05.16 | Friedman blocked-rank workflow and bounded D2a–D2b corrections authorized for corrective continuation and review. The earlier F-approximation correction remains in scope. |
| 07.11 | **PLANNED_NOT_STARTED** — R-compatible Cox proportional hazards assumption tests; dependencies 07.02 and 07.05, after 07.10 |

07.11 is a future score-information diagnostic enhancement with independent R `survival::cox.zph()` verification. It preserves current Cox fitting and unrelated outputs, and does not reopen Phase 04A or imply that all retained Cox reference comparisons are PH-related.

## Evidence and acceptance

The accepted 05.14 Debug census is **30,519 executions = 30,506 PASS / 13 retained FAIL**. The Node census is 1,928 passes. Combined 05.15–05.16 review keeps the two method dispositions separate.

The accepted 05.09 Debug composite is **30,144 executions = 30,131 PASS / 13 retained FAIL** (Core 2,758/0, Common 11,563/13, Legacy 15,045/0, Office 717/0, Execution 48/0). Legacy was freshly executed for D5. The other suites keep their authenticated reviewed results. Earlier owner GEE recoveries, parallel-policy changes and the accepted 437-file reference profile remain separately accounted for.

For current implementation consult project READMEs, the checked-in source, owner acceptance records and the [architecture dossiers](../docs/architecture/README.md). Historical dated plan layers and the [Windows portability audit proposal](BESHStatNG_Phase04A_Windows_Portability_Audit_20261018.md) preserve their original scope; their old next-batch instructions and counts are not current. Do not rerender or rewrite sealed evidence to make it agree with the latest status.

The accepted Office baseline has twelve public analysis IDs and twenty-four handlers. The supported product is the Windows Excel-DNA add-in. Native Excel-DNA, genuine Office in Edge and browser WASM are NOT_RUN for the latest reviewed generation. Mac is UNOBSERVED. Scientific qualifications, release, installer, signing, deployment and real-host validation retain separate verification. LibreOffice remains an architectural consideration.

When updating the roadmap, preserve existing identities, order, dependencies and historical evidence, distinguish accepted versus integrated software, and verify current registered handlers, host capabilities, project targets and actual test populations. Use [the repository verification guide](../scripts/README.md) for development checks.
