# Phase 04A.48: V17-TARGETED-METADATA-01 authorized execution, policy stop

The owner explicitly authorized all four scopes. The new [authorization event](../../evidence/04A48/v17/execution-01/owner-authorization-event-v1.json) records that grant without changing the sealed v17 PREPARED records. No additional owner consent for H1, Deploy, G1 or Collect is requested.

The exact three sources, final manifests, independent B READY classifications and prior B seal were authenticated. The branch, HEAD/main/merge-base, index and empty staging matched the required state. All six expected operation output paths were absent before the attempt.

One specifically escalated host-tool command launched PowerShell with the approved H1 source and exact hash parameter, without an execution-policy override:

```powershell
powershell -NoProfile -File evidence/04A48/v17/operations/host-recovery-boundary-preflight-v1.ps1 -ExpectedSourceSha256 6d8243d6f0afe446dafdfecd136bed92a92ff9511f17f34c8cf836d74cc9b474
```

The real process exited **1**. PowerShell reported that running scripts is disabled: category `SecurityError`, error ID `UnauthorizedAccess`, record type `ParentContainsErrorRecordException`. The source was blocked before entry. The effective policy's origin was not queried or inferred. There was no policy override or automatic retry.

| Scope | Owner authority | Actual result |
|---|---|---|
| V17-H1 | AUTHORIZED | One host process launch, exit1; approved source executions0; stopped before any preflight query or internal receipt creation |
| V17-T1-DEPLOY | AUTHORIZED | NOT_ATTEMPTED because H1 stopped |
| V17-G1 | AUTHORIZED | NOT_ATTEMPTED; no guest console command or metadata invocation |
| V17-T1-COLLECT | AUTHORIZED | NOT_ATTEMPTED; no new guest receipt export |

The actual raw launch result is held only in excluded local storage: 1,004 bytes, SHA-256 `f0fc6b0f00ad211ec729f3a69992e8ad728fd62c7297f776207167faeeb62377`. Both expected H1 receipts and all four expected new transfer/collected outputs remain absent. No PSD session or credential prompt was created. No new VM/checkpoint/NIC value was observed; these fields remain null, not zero or PASS. No guest read/write, containment activation, Excel launch or XLL load occurred. Local repository readers, receipt writers and Git checks ran; no global host effects monitor was active.

[Independent B's policy-stop decision](../../evidence/04A48/v17/execution-01/safety/independent-policy-stop-and-gate-decision-v1.json) authenticated the owner grant, source/manifests, prior22 sealed inputs and actual raw launch. Its SHA-256 is `85c95712d68e25b337ce941319d244dd6ed69d186919c62d736af901b4d3f1a8`; the separate [B content seal](../../evidence/04A48/v17/execution-01/safety/independent-B-seal-v1.json) is `8227bbf2182b03d141fdb4cde276c4def78640f5cac788f7ff4f4b8b064bb104`. B confirms a technical execution blocker, not missing owner permission or new safety evidence.

The [actual stopped-outcome record](../../evidence/04A48/v17/execution-01/actual-stopped-outcome-v2.json) preserves the exact command result and output-absence checks. Its local predecessor recorder exited1 because it assumed a PSSecurityException label; the actual error ID above was then used by an append-only successor, which exited0. This local classification correction did not retry H1. The original recorder and diagnostic remain recorded.

Fresh local preservation rehashed six accepted source postimages,955 protected pins,638 copied inputs,30 predecessor physical ZIP/receipt inputs and the two retained original guest receipts. The original source/control/resource/export/frozen-case authorities remain unchanged. N1 remains0 attempted/0 executed/802 blocked; N2 remains0 attempted/0 executed/13 blocked, with original literal IDs and mapping fingerprints retained in the sealed v17 ledger. All1,111 current/161 historical/1,169 canonical exits remain OPEN and all16 final-charter votes null. Original managed/Python/verifier/science failures are preserved; their suites and Windows/WASM manual smoke were NOT_RERUN/NOT_RUN. No product/test/project/guard file was edited, staged, committed, merged, pushed or rebaselined.

Current control state remains `NOT_READY_04A48_RESTRICTED_EXIT_REVIEW; P=NO; N1=NO GO; N2=NO; C2=UNMET; C3=UNAPPROVED; NOT_GOLDEN; 04A49_NOT_AUTHORIZED; S0_UNPROVEN; S1_UNPROVEN; S2_DENY; MayRunNative=False`. Entry/during/exit native permission is false, released native IDs are empty, and no bootstrap lease exists. There are no new guest receipts for B to qualify; a future actual collection still requires independent B authentication and predicate reassessment.

The next operational step is the exact already-approved H1 command in the **existing owner PowerShell terminal**, from the repository, only if that terminal's current security policy permits it. Codex has no tool exposing that owner's interactive terminal input or a qualified guest console. This is an owner-operated capability handoff, not a new approval request or an automatic retry:

```powershell
& .\evidence\04A48\v17\operations\host-recovery-boundary-preflight-v1.ps1 -ExpectedSourceSha256 '6d8243d6f0afe446dafdfecd136bed92a92ff9511f17f34c8cf836d74cc9b474'
```

If that terminal also blocks execution, stop and preserve the error. Do not change or bypass policy, elevate Visual Studio, widen privileges or use an alternative invocation to suppress the restriction. Authenticate successful physical H1 receipts before advancing to Deploy. The remaining exact approved commands are retained in the [v17 decision packet](batch-04A-48-owner-decision-packet-v17.md); its historical PROPOSED status is superseded only by the new actual owner-authorization event. No remaining scope has been run or queued.

This is an append-only local execution checkpoint. Raw launch output stays excluded. No new ZIP or external delivery receipt was attempted, and no full Git-candidate/ZIP publication privacy claim is made. New local evidence receives a separately recorded check with both unchanged original scanner APIs.
