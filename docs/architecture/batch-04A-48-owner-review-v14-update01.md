# Phase 04A.48 v14 — update 01

**Excel x64 is now authenticated in Win10. The prior architecture mismatch is resolved for the observed executable; native testing remains denied.** This is an append-only update. The sealed v14 x86 observations, decision, ZIP and receipt are unchanged and remain historical evidence.

The owner reported reinstalling Office as64-bit, approved one new owner-operated process, and reported `echo %ERRORLEVEL% returned 0`. The new raw and sanitized receipt files independently bind the fixed read-only helper, exact VM/checkpoint and raw digest. No password values were received by Codex. The source uses one memory-only PowerShell Direct session and `finally` cleanup; owner exit0 and source order support scoped completion, with no independent global guest-session/process cleanup audit.

| Registered Excel fact | Original v14, historical | Fresh update-01 observation |
|---|---|---|
| Architecture / PE | x86;`0x014c` /`0x010b` | **x64;`0x8664` /`0x020b`** |
| Office platform | x86 | **x64** |
| Executable bytes |48,496,448 |**63,761,720** |
| File version |16.0.14026.20302 |16.0.14026.20302 |
| SHA-256 |`592921104e567aae3e68d2a1e467dbf0af6aa60d331a01f510253e75b1ff607e` |`268e9c3d4b4c4f417bb979d57b3584acf8f00a84f6e0561bc7a700e3f8d356e9` |
| Accepted x64 XLL architecture match |No |**Yes, architecture only; no load/runtime proof** |

The accepted test-only x64 XLL remains6,600,192bytes, SHA-256`9e3053b4903e73b6cc883b20e39408411a8dc5074648712c8b6e3d997c2c4d4b`. No replacement/rebuild/guest deployment or load occurred. The new typed Excel summary matches all raw PE/hash/version values; the historical null-projection receipt and its original raw bytes were preserved.

| Current environment evidence | Actual status |
|---|---|
| Host | CODEX_APPROVED_HOST_EXECUTED; exact Win10 VMId`59b08d88-bc7a-4dcf-9f26-6b6e4f23d071`, Running, Generation1,0virtual adapters; host read-only command exit0 |
| Checkpoint | Same3Standard IDs. Existing owner-associated`26eed75b-0bec-4cdd-9b39-e8e8406b6285`, named`BESHStatNG-04A48-PreNative-Win10 - (11/18/2026 - 6:09:00 PM)`, passes identity checks only. Post-reinstall recovery, application consistency, storage adequacy and restore feasibility remain UNPROVEN |
| Guest inventory | GUEST_EXECUTED_OWNER_ASSISTED; Windows10Pro10.0.19045,64-bit;4profiles,12hidden adapters,134processes;0Excel processes at capture |
| Partial network |2loopback addresses,7routes,no observed default IPv4/IPv6 route,2DNSrecords with3configured server entries; no canary or independent boundary control, so containment UNPROVEN |
| License |18metadata records(16status0,1status1,1status5); interactive permitted usability UNPROVEN |
| S0 / S1 / S2 |S0 UNPROVEN; S1 UNPROVEN/NOT_RUN; fresh independent **S2_DENY** |
| Native |MayRunNative=False throughout; no lease, allowed native IDs empty; N1 0attempted/0executed/802blocked, N2 0/0/13; no workbook/COM/chart/UDF observations |

The new raw47,185-byte receipt SHA-256 is `a6ac56414aba9edf8d345956b48a77b095a0b62e9dbbf0fe6152bbb197beb420`; sanitized1,290-byte receipt SHA-256 is `fcd317f7e0d56eaab34cc8694f7383a49437d09cea97716c9415986e2c73e744`. Raw profiles, private paths, network identities, license strings and remoting details remain excluded. B independently reopened the actual files and prior x86 baseline, checked the raw/summary/source/VM/checkpoint bindings, and rejected16 software receipt/parser/architecture falsifications. Those controls are not native observations.

| Independent current predicate | State |
|---|---|
| S0-HOST-VM-IDENTITY | PASS_HOST_AND_OWNER_ASSISTED_CONTEXT |
| S0-DISPOSABLE-CERTIFICATION | OWNER_SUPPLIED_YES_INHERITED |
| S0-CREDENTIAL-SEPARATION | SUPPORTED_OWNER_ASSISTED_SCOPE |
| S0-CHECKPOINT-IDENTITY | FRESH_IDENTITY_REVALIDATED_ONLY |
| S0-POST-OFFICE-RECOVERY | UNPROVEN_PREINSTALL_CHECKPOINT |
| S0-GUEST-OS | PASS_OWNER_ASSISTED_METADATA |
| S0-REGISTERED-EXCEL-X64 | PASS_STATIC_EXECUTABLE_ARCHITECTURE |
| S0-GUEST-EXCEL-LICENSE-USABILITY | UNPROVEN |
| S0-PROFILES-PATHS-ACL | PARTIAL_METADATA_UNPROVEN |
| S0-SHARES-REDIRECTIONS | UNPROVEN |
| S0-NETWORK-TOPOLOGY | PARTIAL_METADATA_UNPROVEN |
| S0-ALTERNATE-MANAGEMENT-FORWARDING | UNPROVEN |
| S0-CANARY-POSITIVE-BOUNDARY | NOT_RUN |
| S0-ACCEPTED-XLL-STATIC | PASS_STATIC_ONLY |
| S0-XLL-EXCEL-ARCHITECTURE | PASS_X64_FORMAT_MATCH_ONLY |
| S0-GUEST-TRANSFER-DEPENDENCIES | NOT_RUN |
| S1-ENFORCED-WRITE-PROCESS-NETWORK-UI-ALLOWLIST | UNPROVEN |
| S1-WHOLE-UPDATER-CHECK | UNPROVEN_NOT_RUN |
| S1-TASK-MACRO-TEARDOWN | UNPROVEN |
| S1-ACTIVE-MONITORS | NOT_RUN |
| S2-EXCLUSIVE-INTERACTIVE-EXCEL-CONTROLLER | NOT_ESTABLISHED |
| S2-SPECIFIC-NATIVE-LEASE | DENY |
| S2-TOCTOU | NOT_APPLICABLE_NO_ALLOW |

Existing recovery IDs predate this Office change and cannot establish a post-install baseline. Source-derived logger/settings/update-state effects, timer, delayed Task/QueueAsMacro, prompt/URL/HTTP and teardown concerns remain. No active write/process/network/UI enforcement, canary/positive boundary observation, startup execution or teardown monitor was performed. The prior concrete observer/confinement proposal and readiness helper remain unexecuted preparation. No shipping updater bypass or product change is authorized or made. Architecture matching does not clear these gates.

All6accepted sources,955protected authored files,638copied inputs,12XLLresources/3productDLLs,111priorZIPmembers/110published files and1,504unique prior candidate-file pins authenticate. The6existing ignored SDK-cache differences are unchanged from v14. Original Debug21,878PASS/17FAIL, selectedRelease15,882PASS/13FAIL, sixSPCguard events, other14/10managed failures, Python65PASS/2FAIL and original verifier exits1/1 remain INHERITED. No numerical suite was rerun. Both original verifier commands, full Release, broad Python956 and Node916 are NOT_RERUN because product sources and native observations did not change. Four focused static binary mutation controls passed. New source-generation/quoting/filename diagnostic failures are preserved; no scanner, original guard or active test was weakened.

All1,111current/161historical/1,169canonical exits remain OPEN; all104high-risk contexts,9metadata-only and6unavailable members retained; no forbidden wholefile searched/reconstructed. C2UNMET, C3UNAPPROVED/NOT_GOLDEN,16final votes null, alpha compatibility defect and GEE/MMRM profiles unchanged; no new science or04A.49 authority.

The updated physical ZIP and separate receipt reside under `update-01/local-only.tmp/publication-v14-update01/`. Actual final scan/mutation/readback results and both delivery digests are in the external receipt and final handoff, avoiding circular document hashes. The standalone reader takes26explicit physical paths: new update01pair followed by v14,v13,v12,v11b,v10b,v9b,v8,v7b,v6,v5,v4c,v4b pairs. All24physical predecessors authenticated, none missing. Final privacy scope remains both unchanged original full Git-candidate scopes and every physical new ZIP member including index, with32positive/4negative controls. First failed preparation attempts remain preserved; raw traces, credentials, binaries and user data are excluded.

Only update01evidence and these two new owner documents were authored. Historical documents/helpers/archives remain unchanged. The owner performed the Office reinstall before this recheck. Codex made no Office/VM changes, ran no installer, and made no persistent security-policy or sandbox privilege change; no staging, commit, merge or push occurred. One new, explicitly approved owner-only process exception was used for this read-only inventory.

The smallest next prerequisite is owner-managed creation/qualification of a post-Office recovery checkpoint for this same certified guest. This is not another disposable-certification or generic Excel request. Containment, licensed usability and independent S2 remain required afterward. RefEdit lifetime and chart/Chart.Axes/UDF manual smoke remain conditional NOT_RUN; WASM manual smoke is NOT_RUN.

`NOT_READY_04A48_RESTRICTED_EXIT_REVIEW`

`P=NO; N1=NO GO; N2=NO; C2=UNMET; C3=UNAPPROVED; NOT_GOLDEN; 04A49_NOT_AUTHORIZED`
