# Phase 04A.48 v13 owner review

**Host access works through a specific approved command. Native testing remains denied.** The fresh independent decision is `S2_DENY`; `S0_PASS=False`, `S1_PASS=False`, and `MayRunNative=False`. The first missing fact is owner certification that the existing Win10 guest is disposable and has no protected workload or irreplaceable data. No affirmative certification arrived before this review's evidence cutoff. No guest session, checkpoint creation, credential entry, Excel/COM/UIA construction, XLL load, transfer, canary or native test occurred.

Branch, HEAD, main/merge-base and empty-index hash match the owner pins. The six accepted source postimages remain exact and unstaged; all 955 protected source/test/project/guard pins authenticate. V13 authors only its evidence tree and these two review documents. The existing source/plan modifications are retained. V12 and its DENY decision are historical, unchanged. Authority path/size/SHA-256 pins are in `v13/entry/authority-and-git-authentication-v1.json`; the approved 1970-byte proposal remains PREPARATION_ONLY.

| Check | Evidence status | Actual result |
|---|---|---|
| Sandbox identity/groups | FRESH | Low-privilege sandbox account; no Hyper-V group match. Exact identity-bearing stdout remains private. |
| Sandbox VM query | FRESH | Access denied; exit 1. |
| Sandbox adapter query | FRESH | Access denied followed by `0`; shell exit 0 does **not** make the count valid. |
| Approved host inventory | FRESH / CODEX_APPROVED_HOST_EXECUTED | Win10, Running, Generation 1; VMId `59b08d88-bc7a-4dcf-9f26-6b6e4f23d071`; adapter count **0 without error**, command exit 0. |
| Host execution token | FRESH scope limitation | Approved execution context worked; its account identity/integrity was not separately queried. Sandbox rights were unchanged. |
| Existing checkpoint | FRESH host observation | `6b63ae31-97d1-42f6-887e-9e9c0423bf52`; exact VM binding. Fresh recovery baseline, consistency and restore feasibility **UNPROVEN**. No restore/delete/create. |
| Integration/redirection | FRESH host observation | Six services: Guest Service Interface disabled; heartbeat, key-value exchange, shutdown, time synchronization and VSS enabled. Host Enhanced Session mode enabled. Actual guest redirections unproven. |
| Guest Windows/PowerShell Direct | OWNER_SUPPLIED | Windows 10 Pro; owner reports successful interactive credentialed guest commands and session closure. No fresh guest execution by Codex. |
| Guest Excel x64/license/profile | NOT_RUN | No guest executable, license usability, profile or interactive-session proof. Host Office cannot substitute. |
| Test XLL | FRESH static authentication | 6,600,192 bytes; unsigned x64; SHA-256 `9e3053b4903e73b6cc883b20e39408411a8dc5074648712c8b6e3d997c2c4d4b`. All 638 immutable copied inputs, 12 resources and three product DLLs exact. |
| Guest deployment/runtime dependencies | NOT_RUN | No transfer/path binding or actual load-resolution observation. Runtime readback is a post-ALLOW obligation. |
| Native lifecycle | FRESH | False on entry, never True, no lease, False at close. N1: 0 attempted / 0 executed / 802 blocked. N2: 0 / 0 / 13. No chart, workbook or UDF observations. |
| High-risk queue/exits | FRESH structural authentication | All 104 host-dependent IDs retain predicates; 0 new finite contexts. Nine metadata-only and six unavailable members retained. Current 1111 / historical 161 / canonical 1169 exits OPEN; 0 discharges. |
| C2/C3/charter | INHERITED restrictions | C2 UNMET; C3 UNAPPROVED/NOT_GOLDEN; all 16 final-charter votes null; 04A.49 NOT_AUTHORIZED. |

The access supplement distinguishes three provenances. `OWNER_SUPPLIED` identifies the owner's ordinary-token group membership, Windows 10 Pro and working PowerShell Direct report. `CODEX_APPROVED_HOST_EXECUTED` identifies both the preceding individually approved successful queries and this fresh, separately approved host inventory. `GUEST_EXECUTED_OWNER_ASSISTED` is reserved for future authenticated receipts: **none exists in this run**. Historical test results are `INHERITED`; unperformed guest and native operations are `NOT_RUN`.

Self-contained diagnostic provenance is in `v13/environment/owner-access-diagnostic-provenance-v1.json`, linked to all four actual sandbox command receipts and the actual approved-host raw digest. The exact commands were `whoami`, `whoami /groups | Select-String "Hyper-V"`, `Get-VM -Name "Win10" | Select-Object Name,State,VMId`, and `@(Get-VMNetworkAdapter -VMName "Win10").Count`. Verbatim failure fragments are `Get-VM : Access denied`, `Get-VMNetworkAdapter : Access denied`, and the spurious `0`. These are distinct from the error-free approved host zero. Identity-bearing verbatim material stays owner-local; the public record explicitly withholds host/account tokens to meet the privacy requirement. No public full-verbatim identity transcript is claimed. B independently opened and rehashed all four fresh sandbox raw records and the approved-host raw.

| Independent subpredicate | Current state |
|---|---|
| S0 host VM identity | PASS_HOST_QUERY_ONLY |
| S0 disposable ownership/workload | UNPROVEN |
| S0 snapshot/recovery | UNPROVEN |
| S0 guest OS/architecture | OWNER_SUPPLIED_NOT_GUEST_REVALIDATED |
| S0 guest Excel x64/license | NOT_RUN |
| S0 profiles/shares/redirections/allowlist | UNPROVEN |
| S0 network topology | HOST_NIC_ZERO_GUEST_BOUNDARY_UNPROVEN |
| S0 alternate management channels | UNPROVEN; PowerShell Direct is a recognized channel |
| S0 negative IPv4/IPv6 canaries and positive boundary control | NOT_RUN |
| S0 credential separation | NOT_RUN |
| S0 source/XLL binding | PASS_STATIC_ONLY |
| S0 guest transfer/path/dependency binding | NOT_RUN |
| S1 enforced write allowlist | UNPROVEN |
| S1 entire updater check | UNPROVEN |
| S1 Task/macro/teardown lifetime | UNPROVEN |
| S1 active process/file/network/UI monitoring | NOT_RUN |
| S2 exclusive interactive controller | UNPROVEN |
| S2 exact case lease | DENY; allowed case lists empty |
| S2 immediate pre-load recheck | NOT_APPLICABLE_NO_ALLOW |

Fresh source review pins eight startup-related files and 29 callback witnesses. Logging/settings writes precede the delayed updater; APPDATA update-state is saved before HTTP; the updater Task and queued prompt have no retained cancellation/request-owner handle. The conceptual log/settings/update-state allowlist and test-only monitor contract are inactive, unbound and unenforced. No shipping updater bypass was made; `AUTOUPDATE_SCHEDULED_BUT_CONTAINED` is not established. B rejected 38 synthetic false S0/S1/event claims. C replayed four static PE/DLL mutations, and E/F rejected seven forged native/exit/golden/vote claims. These are software adversarial checks, not containment or native results.

The approved host script had a real setup defect: five parent traversals placed its private receipt one directory above the intended repository. The original remains untouched; its exact bytes were copied into excluded review storage and independently rehashed. No production or VM change occurred. This is not a successful intended output-boundary check. The original script/attempt remain preserved; corrected host v2 has a repository/output guard and is NOT_RUN. The owner-operated guest inventory helper is also NOT_RUN: final SHA-256 `f396ad6c9389a4251d804bc9fbe40220815d921fb604af58eb0e4eced84a99fb`. B reviewed its final syntax, exact-VM/snapshot checks, local-file/reparse protections and memory-only credential/session cleanup. Earlier preparation validations/reviews retain their earlier hashes; final validation v3 binds the hardened helper. These reviews grant no guest execution or native clearance.

Fresh cache readback found six generated SDK cache differences against copied inputs, while all 638 copied inputs and all 955 authored pins remain exact. V12 disclosed four cache changes. This is a hash observation with no causal attribution or rollback. Initial Git ownership denial, inaccessible Python aliases, wrong assumed script paths and the receipt-placement defect remain recorded; command-local Git trust and an existing interpreter were used without installation or global configuration changes.

| Verification population | Actual provenance/outcome |
|---|---|
| Managed Debug | INHERITED v11: 21,878 PASS / 17 FAIL; NOT_RERUN v13 |
| Selected Release | INHERITED v11: 15,882 PASS / 13 FAIL; NOT_RERUN v13 |
| SPC/inherited failures | Six genuine ParseRuleKind/Side/Scope failures, three/configuration; other 14 Debug / 10 selected Release failures preserved with fingerprints |
| Original focused Python | INHERITED v12: 65 PASS / 2 FAIL, including `test_product_source_generation_exact` and `test_no_production_or_index_changes` |
| Original repository verifiers | INHERITED v12: actual exits 1 / 1 under documented adapters; orchestration exit is not verifier PASS |
| Full Release / broad Python 956 / Node 916 | NOT_RERUN; no changed product or newly executed native case requiring a consolidated numerical campaign |
| Scientific preparation | 23 existing datasets and 10 scripts freshly rehashed; seven library metadata records INHERITED; 23 exception cases retained; no R/statistical execution, tolerance or golden promotion |

Both `powershell -NoProfile -ExecutionPolicy Bypass -File scripts/verify-beshstatng.ps1` and its `-Legacy` variant are NOT_RERUN under the owner's continuation instruction to avoid repeated expensive suites without product/native changes. Their original exit-1 results remain. The ROC mirror remains excluded as an independent oracle. Alpha-default, GEE/MMRM RETAIN_OPEN votes, unavailable original source and original-control/reference restrictions remain intact. No unavailable source was searched for or reconstructed.

The publication deliverable is the physical v13 ZIP and a **separate external receipt** under `v13/local-only.tmp/publication-v13/`; that receipt lists every member including the internal index, size/CRC32/SHA-256, scan outcomes, exact source/contract pins and adversarial results. Its actual digest and physical readback results are reported separately after sealing, avoiding a circular checksum in this document. The standalone reader takes 22 explicit physical paths, newest first: v13, v12, v11b, v10b, v9b, v8, v7b, v6, v5, v4c, v4b ZIP/receipt pairs. Preparation authenticated all 20 predecessor paths with no missing files. Historical privacy seals are inherited; final fresh privacy scope is the original full candidate scopes and every physical v13 ZIP member, including index. Raw traces, credentials and binaries are excluded.

The only new blocking owner action is disposable-guest certification, detailed in the companion document. Conditional manual checks remain genuine RefEdit Enter/Leave/SheetActivate/cancel/disposal, followed only after a safe scoped N1 by vector charts/Chart.Axes/UDF recalculation. Both are NOT_RUN; WASM manual smoke is NOT_RUN and no permanent UI was added. No staging, commit, merge, push, installation, policy/security change or next phase occurred.

`NOT_READY_04A48_RESTRICTED_EXIT_REVIEW`

`P=NO; N1=NO GO; N2=NO; C2=UNMET; C3=UNAPPROVED; NOT_GOLDEN; 04A49_NOT_AUTHORIZED`
