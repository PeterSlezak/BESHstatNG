# Phase 04A.48 v14 owner review

**The owner-operated guest inventory completed; native testing is denied because the observed guest Excel is 32-bit and the accepted XLL is 64-bit.** Independent B sealed `S2_DENY`. `S0_PASS=False`, `S1_PASS=False`, and `MayRunNative=False` throughout. No Excel/COM/UIA object, XLL load, native pilot, installer or Office change occurred.

The new owner statement is preserved verbatim: “I confirm that the Win10 is used only for testing and contains no personal, production or irreplaceable data. I have just saved a checkpoint.” It is `OWNER_SUPPLIED_YES`, not technical proof of recovery or containment. The owner separately confirmed credential rotation and the exact checkpoint association; neither approval was requested again.

| New observation | Provenance | Actual result |
|---|---|---|
| Host VM | CODEX_APPROVED_HOST_EXECUTED | Win10, Running, Generation1; VMId `59b08d88-bc7a-4dcf-9f26-6b6e4f23d071`; read-only command exit0 |
| Fresh checkpoint identity | HOST_AUTHENTICATED_PASS, owner association | `26eed75b-0bec-4cdd-9b39-e8e8406b6285`; `BESHStatNG-04A48-PreNative-Win10 - (11/18/2026 - 6:09:00 PM)`; created `2026-11-18T17:09:03.2747770Z`; Standard |
| Recovery qualification | UNPROVEN | No application-consistency, adequate-storage or restore-feasibility proof; no restore, creation, rename or deletion by Codex |
| Actual inventory | GUEST_EXECUTED_OWNER_ASSISTED | Owner-reported external process exit0; real raw46,759-byte and sanitized1,210-byte files authenticated, exact helper/checkpoint/VM binding |
| Guest OS | FRESH owner-assisted metadata | Windows10Pro10.0.19045, 64-bit |
| Registered Excel | FRESH owner-assisted metadata | **x86**, machine`0x014c`, PE32`0x010b`;48,496,448bytes; version`16.0.14026.20302`; Office.Platform`x86` |
| Excel executable SHA-256 | FRESH | `592921104e567aae3e68d2a1e467dbf0af6aa60d331a01f510253e75b1ff607e`; private path withheld |
| Accepted XLL | FRESH static identity | x64,unsigned,6,600,192bytes; SHA-256`9e3053b4903e73b6cc883b20e39408411a8dc5074648712c8b6e3d997c2c4d4b`; incompatible with observed x86 Excel |
| License usability | UNPROVEN |18 metadata records:16status0,1status1,1status5; metadata does not prove interactive permitted usability |
| Host/guest network | PARTIAL only | Host0virtual adapters; guest12hidden adapters,2loopback addresses,7routes, no observed default IPv4/IPv6 route;2DNSrecords containing3configured servers. No external probe or containment claim |
| Guest baseline | FRESH metadata only |4profiles,3special SMB shares,132processes;0Excel processes at capture; OneDrive process observed. Empty redirection policy is UNKNOWN, not disabled sharing |
| Runtime binding | NOT_RUN | No guest XLL transfer, dependency readback, executable load or runtime resolution |

The raw inventory SHA-256 is `cb0872e4b1fa24785f14bc66f406a85ccdad7222628f7213b4ccff5f1ee30399`; original sanitized receipt SHA-256 is `8e908c7cb3bbf0bf86aa9bf631db0e8dc3a6ab0cedc2b01e82d0b14400469104`. Raw profiles, addresses, usernames, paths, license strings and remoting details remain excluded. The remoting target matches Win10 and its runspace is a valid UUID. B independently opened and rehashed the actual files. Owner exit0 plus source `finally`/`Remove-PSSession` supports scoped completion; no live global guest session/process cleanup audit was performed.

The original sanitized receipt projects Excel fields to null even though the raw metadata contains the executable identity. That projection defect is preserved. Windows PowerShell5.1 `ConvertFrom-Json` also rejected raw case-variant `value`/`Value` keys; subsequent singleton-null counts were **INVALID and rejected**. A strict exact-key case-sensitive Python reader recovered actual data without changing either original file or the immutable helper.

| Independent predicate | Actual state |
|---|---|
| S0-HOST-VM-IDENTITY | PASS_HOST_AND_OWNER_ASSISTED_CONTEXT |
| S0-DISPOSABLE-CERTIFICATION | OWNER_SUPPLIED_YES |
| S0-CREDENTIAL-SEPARATION | SUPPORTED_OWNER_ASSISTED_SCOPE |
| S0-CHECKPOINT-IDENTITY | HOST_AUTHENTICATED_PASS |
| S0-CHECKPOINT-RECOVERY | UNPROVEN |
| S0-GUEST-OS | PASS_OWNER_ASSISTED_METADATA |
| S0-REGISTERED-EXCEL-X64 | FAIL_X86_REGISTERED_EXCEL |
| S0-GUEST-EXCEL-LICENSE-USABILITY | UNPROVEN |
| S0-PROFILES-PATHS-ACL | PARTIAL_METADATA_UNPROVEN |
| S0-SHARES-REDIRECTIONS | UNPROVEN |
| S0-NETWORK-TOPOLOGY | PARTIAL_METADATA_UNPROVEN |
| S0-ALTERNATE-MANAGEMENT-FORWARDING | UNPROVEN |
| S0-CANARY-POSITIVE-BOUNDARY | NOT_RUN |
| S0-ACCEPTED-XLL-STATIC | PASS_STATIC_ONLY |
| S0-XLL-EXCEL-COMPATIBILITY | FAIL_ARCHITECTURE_MISMATCH |
| S0-GUEST-TRANSFER-DEPENDENCIES | NOT_RUN |
| S1-ENFORCED-WRITE-PROCESS-NETWORK-UI-ALLOWLIST | UNPROVEN |
| S1-WHOLE-UPDATER-CHECK | UNPROVEN_NOT_RUN |
| S1-TASK-MACRO-TEARDOWN | UNPROVEN |
| S1-ACTIVE-MONITORS | NOT_RUN |
| S2-EXCLUSIVE-INTERACTIVE-EXCEL-CONTROLLER | NOT_ESTABLISHED |
| S2-SPECIFIC-NATIVE-LEASE | DENY |
| S2-TOCTOU | NOT_APPLICABLE_NO_ALLOW |

S1 remains unproven independently of the architecture failure. Eight startup sources and29callback witnesses authenticate logging create/truncate/append and one-second timer, settings XML recovery/copy/move/delete, APPDATA update-state writes before HTTP, delayed Task, QueueAsMacro, prompts/URL handlers and teardown gaps. No shipping updater bypass or source fix is authorized. The new executable observer-readiness probe and concrete write-restricted-token/private-ACL/job/loss-aware-observer proposal are **NOT_RUN, inactive and unenforced**. Any future guest trace/control/transfer requires exact separate scope approval. FileSystemWatcher/polling alone is insufficient. No canary/positive boundary test or `AUTOUPDATE_SCHEDULED_BUT_CONTAINED` claim exists.

The owner handoff had genuine failures. Relative paths failed from the environment directory; a new v14v2 launcher resolves absolute paths and temporarily sets/restores the required root, keeping the9,227-byte v13 helper hash`f396ad6c9389a4251d804bc9fbe40220815d921fb604af58eb0e4eced84a99fb` exact. A task-local v1 source changed after review, actor unknown; its observed variant and authenticated original reconstruction are private, and its public historical form fails closed. Execution-policy blocking was preserved; all five reported scopes were Undefined. Two separate owner approvals covered only individual new PowerShell process settings, with no persistent policy, group or sandbox changes. The first process cancelled at Get-Credential before New-PSSession; the separately approved ConsoleHost retry completed. No credential values passed through Codex, files or logs.

Three newly authored evidence source/driver files initially exposed a private full-path literal. Each original scanner reported3findings per affected file. First source variants and actual findings remain private; only these new sources were narrowly corrected, all public candidate paths retained, and no scanner/ignore scope changed. Corrected bounded diagnostics are distinct from final full-scope publication. Other schema/validator/filename/quoting diagnostic failures are preserved, including the final raw-reader failure above. The first real publication seal exited1 on a missing explicit native flag in the new consolidated record; its exact state/source/output were retained, genuine false/zero fields added, and strict reader checks retained. No original guard or test was weakened.

| Preserved population | Actual disposition |
|---|---|
| N1 |0attempted /0executed /802blocked;385P0,416P1,1UNKNOWN_HIGH;1,514obligations/927CONTROLreferences preserved |
| N2 |0attempted /0executed /13blocked; no workbook/COM/chart/UDF observation or recalculation |
| High risk |104host-dependent IDs retained;0new finite contexts;9metadata-only and6unavailable retained; forbidden unavailable wholefile never sought/reconstructed |
| Product exits/charter |1111current /161historical /1169canonical OPEN;0discharges; all16final votes null, historical RESTRICTION characterizations do not replace them;143documentary candidates and7gates unaccepted |
| Debug/selected Release |INHERITED v11, NOT_RERUN:21,878PASS/17FAIL and15,882PASS/13FAIL;268exports and29,424frozen comparisons/configuration inherited |
| Genuine nonpasses | SixSPCguard events(3/configuration), other14Debug/10Release failures, original Python65PASS/2FAIL and original verifier exits1/1 preserved |
| Original Python FAIL names |`test_product_source_generation_exact`;`test_no_production_or_index_changes` |
| Scientific |C2UNMET;C3UNAPPROVED/NOT_GOLDEN;23exception cases,23datasets,10scripts and7actual metadata files pinned;9additional library records unavailable; no statistical/R execution or tolerance/golden choice; ROC mirror excluded |
| Other restrictions |Alpha missing-default0.10→0.05 defect, GEE/MMRM profiles and21design-only proposals retained;04A.49NOT_AUTHORIZED |

No changed product or newly executed native case justified rerunning numerical suites. `powershell -NoProfile -ExecutionPolicy Bypass -File scripts/verify-beshstatng.ps1` and its `-Legacy` variant are NOT_RERUN; their original exit1/1 outcomes remain INHERITED, not orchestration PASS. Full Release, broad Python956 and Node916 are NOT_RERUN. New focused checks cover actual source/static byte authentication,4binary mutation controls,14offline receipt claims,9actual-receipt/parser/architecture controls,10contract/science claims, path/working-directory recovery and publication attacks. These are not native results.

All six accepted sources,955protected authored files,638copied build inputs and1,394unique prior candidate files authenticate. Six previously documented generated SDK-cache differences remain separately identified without causal attribution or rollback. Branch/HEAD/main/merge-base and original index pins remain exact. Authored scope is v14 evidence plus these two owner documents; explicitly approved owner-helper outputs reside only in excluded v13 owner-guest-private storage. No staging, commit, merge, push, Office/VM changes, source patch, installer or persistent policy/security change occurred; owner process-only exceptions are recorded separately.

The real v14ZIP and separate external receipt reside in `v14/local-only.tmp/publication-v14/`. The receipt is authoritative for final physical member/index CRC32/SHA-256/size, original full Git-candidate/member privacy scans,32positive/4negative controls and executed physical forgery counts; actual checksums are reported after sealing to avoid circular document hashes. The standalone reader takes24explicit paths: v14,v13,v12,v11b,v10b,v9b,v8,v7b,v6,v5,v4c,v4b ZIP/receipt pairs. All22predecessor paths authenticated, none missing. Historical seals remain inherited; fresh scope is reported exactly in the external receipt. Raw traces, credentials, network identities, binaries and user data are excluded.

The smallest next prerequisite is owner-managed availability of licensed **Excel x64 in this certified Win10 guest**, followed by executable authentication. No installation or architecture switch is authorized for Codex. Containment, recovery and independent S2 remain required afterward. Conditional manual smoke remains RefEdit Enter/Leave/SheetActivate/cancel/dispose, then only after safe scoped N1 chart/Chart.Axes/UDF checks: both NOT_RUN. WASM manual smoke is NOT_RUN.

`NOT_READY_04A48_RESTRICTED_EXIT_REVIEW`

`P=NO; N1=NO GO; N2=NO; C2=UNMET; C3=UNAPPROVED; NOT_GOLDEN; 04A49_NOT_AUTHORIZED`
