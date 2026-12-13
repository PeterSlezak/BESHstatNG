# Planning and architecture roadmap

The main development and migration plan is [`BESHStatNG_CrossPlatform_MasterPlan.md`](BESHStatNG_CrossPlatform_MasterPlan.md). It covers the portable numerical engine, shared spreadsheet layer, supported Windows product and future Office.js/WebAssembly product. It is a development guide, not a released feature list or a substitute for source and review evidence.

## Current authoritative status — 13 December 2026

The supplied source snapshot includes **Revision 2.34** of the master plan and the accepted 05.08 scalar implementation.

| Measure | Owner-accepted software |
|---|---:|
| Phases 00–04 | 40/40 |
| Phase 04A — closed by owner | 86/88 verified (97.7%) |
| Phase 05 | 8/31 (25.8%) |
| Phase 07 | 0/11 |
| Overall | **134/240 (55.8%)** |

The owner accepted 05.08 and intends integration into main. Acceptance and integration are independently evidenced through 05.07 (7/31 Phase 05; 133/240 overall). The current snapshot is not a Git ancestry record; verify 05.08 integration at entry to the next batch before treating the reviewed census as the live main baseline.

Phase 04A remains permanently closed: 04A.48 is stopped incomplete and 04A.74 is administratively closed, not verified passes. Unnumbered correction/usability work does not add roadmap identities. The addition of one future Phase 07 batch changes the denominator from 239 to 240 without changing the accepted numerator.

| Recent scope | Status |
|---|---|
| 05.01–05.04 | Shared supplements, descriptive, independent t and Mann–Whitney accepted |
| 05.05–05.06 | Blocked/subject and categorical foundations accepted |
| Office usability (unnumbered) | Native-style defaults, observation policy and test-infrastructure correction accepted |
| 05.07 | Six-family agreement foundation and corrected native/fit binding accepted and integrated |
| 05.08 | Thirteen scalar sample-size variants accepted; integration verification pending |
| 05.09 | **Next authorized implementation** — Normality tests and distribution checks, after entry verification |
| 07.11 | **PLANNED_NOT_STARTED** — R-compatible Cox proportional hazards assumption tests; dependencies 07.02 and 07.05, after 07.10 |

07.11 is a future score-information diagnostic enhancement with independent R `survival::cox.zph()` verification. It preserves current Cox fitting and unrelated outputs, and does not reopen Phase 04A or imply that all retained Cox reference comparisons are PH-related.

## Evidence and acceptance

The latest reviewed isolated Debug baseline is **30,074 executions = 30,061 PASS / 13 retained FAIL** (Core 2,758/0; Common 11,541/13; Legacy 15,006/0; Office 708/0; Execution 48/0). All 188 05.08 additions passed. Earlier owner GEE recoveries, parallel-policy changes and the accepted 437-file reference profile remain separately accounted for. The later owner parallel-test changes are not covered by that census.

For current implementation consult project READMEs, the checked-in source, owner acceptance records and the [architecture dossiers](../docs/architecture/README.md). Historical dated plan layers and the [Windows portability audit proposal](BESHStatNG_Phase04A_Windows_Portability_Audit_20261018.md) preserve their original scope; their old next-batch instructions and counts are not current. Do not rerender or rewrite sealed evidence to make it agree with the latest status.

The Office development host currently has five public analysis IDs/ten handlers. Shared preparation services do not establish public method availability or rendering; the supported product is the Windows Excel-DNA add-in. Native Excel-DNA, genuine Office/Edge and browser WASM are NOT_RUN for the latest reviewed generation; Mac is UNOBSERVED. Scientific/golden qualifications, release/installer/signing, deployment and real-host validation remain separate. LibreOffice is an architectural consideration, not an implemented Python/UNO client.

When updating the roadmap, preserve existing identities, order, dependencies and historical evidence, distinguish accepted versus integrated software, and verify current registered handlers, host capabilities, project targets and actual test populations. Use [the repository verification guide](../scripts/README.md) for development checks.
