# Phase 04A.48 v17: one pending targeted-metadata decision

Decision ID: `V17-TARGETED-METADATA-01`. Status: PROPOSED, NOT OWNER AUTHORIZED, NOT EXECUTED. This packet is a request for a new precise scope, not owner consent written on the owner's behalf. All16 final-charter votes remain null.

The smallest next action is one owner decision covering the four ordered scopes below, only to the extent independently B-reviewed exact bytes are READY. A1-A3 and B-TWO-RECEIPT-EXPORT-01 are already completed; none is repeated. Purpose: recover the six failed query diagnostics, two unresolved ACL targets, original-user/session policy and effective rule associations, and current host recovery/boundary metadata. This cannot grant S0_PASS, S1_PASS or S2_ALLOW.

| Order and scope | Exact reviewed source SHA-256 | Execution boundary |
|---|---|---|
| 1. V17-H1 | `6d8243d6f0afe446dafdfecd136bed92a92ff9511f17f34c8cf836d74cc9b474` | Existing owner host token with Hyper-V read rights; one individually approved host command. |
| 2. V17-T1-DEPLOY | `cc6e9cc21e5b043e807cafc3db7d4af7ddcde4cd37776f0ea12470b0b4b374a3` | Visible owner ConsoleHost, unredirected input; exactly one memory-only PSD session; copy only the new G1-v2 source CreateNew, source/transport/actual destination hashes equal. |
| 3. V17-G1 | `3ddfd52a7271a3dc52616db50e71ff39878865571bb65c5e444db9bff7d99398` | Existing elevated interactive guest console, actual live positive process SessionId; read-only targeted metadata plus two CreateNew receipts. No automatic elevation or hive loading. |
| 4. V17-T1-COLLECT | `cc6e9cc21e5b043e807cafc3db7d4af7ddcde4cd37776f0ea12470b0b4b374a3` | Exactly two NEW G1 receipts through one memory-only owner-credentialed PSD session; matching source/transport/destination/postcopy hashes, CreateNew host outputs and immediate finally teardown. |

Exact source lengths/paths/parameters, all outputs, privileges, errors, stop and teardown conditions are in [metadata manifest v2](../../evidence/04A48/v17/operations/metadata-source-operation-manifest-v2.json) and [transfer manifest v4](../../evidence/04A48/v17/operations/metadata-transfer-operation-manifest-v4.json). [B's decision](../../evidence/04A48/v17/safety/independent-operation-and-gate-decision-v1.json) and [seal](../../evidence/04A48/v17/safety/independent-B-seal-v1.json) control technical readiness; source/manifest versions1/2/3 remain historical and are not selected for transfer. No current owner authorization or tool approval is inferred from a ready classification.

Target only: Win10/VMId `59b08d88-bc7a-4dcf-9f26-6b6e4f23d071`, Generation1. Require exact checkpoint `BESHStatNG-04A48-PreNative-x64Office-20261118`/`01f735a2-a854-4a31-b100-cb5818a6637b`/Standard/`2026-11-18T19:11:47.0121440Z`, correct actual VMId binding, Running and a successful NIC query0. Mandatory sandbox/Windows prompts remain separate per-command controls. No new Hyper-V membership, elevated Visual Studio, automatic policy override or unrestricted execution is permitted.

Guest fixed path is reconstructed as fixed drive C plus `BESHStatNG04A48v15`. Deploy only `controller/guest-targeted-boundary-gap-probe-v2.ps1`. G1 writes only `private/v17-gap-attempt01-private.json` and `private/v17-gap-attempt01-sanitized.json`; Collect copies exactly these new names to excluded host `evidence/04A48/v17/local-only.tmp/targeted-gap-private/`. Existing receipt names from A3 are neither read nor copied by this proposal. Host transfer receipts are exactly `metadata-transfer-state/deploy-attempt01-private.json` and `collect-attempt01-private.json` beneath v17 local-only storage.

Credentials are entered only by the owner into Get-Credential in the visible unredirected owner host terminal. Deploy and Collect each create one owner-operated PSD session and remove exactly it in finally, verifying InstanceId disappearance. Collect credentials must be the actual G1 administrator producer; the source binds the live collector SID to the new raw G1 schema/source hash/VM/operator/token/session evidence before export. This permits that individual file owner without changing the original directory/file Allow ACE scope. It does not authenticate a raw JSON claim as S0/S1 success; independent B must review actual receipts, provenance and teardown afterward. No credential is placed in chat, arguments, files or logs.

After an actual approval, the exact host invocations, from the repository in the owner terminal, are:

```powershell
$hostRead = Join-Path (Get-Location) 'evidence/04A48/v17/operations/host-recovery-boundary-preflight-v1.ps1'
& $hostRead -ExpectedSourceSha256 '6d8243d6f0afe446dafdfecd136bed92a92ff9511f17f34c8cf836d74cc9b474'
$transfer = Join-Path (Get-Location) 'evidence/04A48/v17/operations/owner-targeted-metadata-transfer-v4.ps1'
& $transfer -Mode Deploy -ExpectedSourceSha256 'cc6e9cc21e5b043e807cafc3db7d4af7ddcde4cd37776f0ea12470b0b4b374a3' -ExpectedHelperSha256 '3ddfd52a7271a3dc52616db50e71ff39878865571bb65c5e444db9bff7d99398'
```

Stop after any failure; do not proceed merely because an orchestration shell returns success. The owner switches to the existing elevated guest console and invokes the pinned G1 exactly once, only after independently verifying the actual guest copy's bytes/hash:

```powershell
$volume = 'C' + [IO.Path]::VolumeSeparatorChar + [IO.Path]::DirectorySeparatorChar
$taskRoot = Join-Path $volume 'BESHStatNG04A48v15'
$probe = Join-Path $taskRoot 'controller/guest-targeted-boundary-gap-probe-v2.ps1'
if ((Get-FileHash -LiteralPath $probe -Algorithm SHA256).Hash.ToLowerInvariant() -cne '3ddfd52a7271a3dc52616db50e71ff39878865571bb65c5e444db9bff7d99398') { throw 'ACTUAL_GUEST_SOURCE_HASH_MISMATCH' }
$actualSession = [Diagnostics.Process]::GetCurrentProcess().SessionId
if ($actualSession -le 0) { throw 'INTERACTIVE_GUEST_SESSION_REQUIRED' }
& $probe -AssociatedVMId '59b08d88-bc7a-4dcf-9f26-6b6e4f23d071' -ExpectedAdminInteractiveSessionId $actualSession -ExpectedSourceSha256 '3ddfd52a7271a3dc52616db50e71ff39878865571bb65c5e444db9bff7d99398'
```

The two receipts' existence is not a safety PASS. If G1 completes with the expected exact outputs, in the owner host console use the same reviewed transfer source for Collect:

```powershell
& $transfer -Mode Collect -ExpectedSourceSha256 'cc6e9cc21e5b043e807cafc3db7d4af7ddcde4cd37776f0ea12470b0b4b374a3' -ExpectedHelperSha256 '3ddfd52a7271a3dc52616db50e71ff39878865571bb65c5e444db9bff7d99398'
```

Stop on wrong identity/checkpoint/state/NIC, unavailable approved operator/privilege/channel, script policy or mandatory prompt refusal, any source drift, reparse/link/ACL mismatch, pre-existing output, unexpected effect, partial writes, hash mismatch or teardown gap. Preserve all partial evidence. No retry, overwrite, automatic repair, rollback, deletion, alternate channel or widened privilege. Provider timeouts are cooperative; a blocked native/provider call does not become a zero result. Failed and partial metadata remain UNPROVEN/null. If a tool cannot operate the owner console, this exact owner-run procedure is the capability boundary; it is not a reason to seek duplicate policy consent.

No other operation is in this ballot: no capsule creation, policy/ACL/account change, WFP activation, ETW trace, listener, canary, process termination, XLL/DLL transfer, Excel/COM/UIA launch or native test. The compiled qualification prototypes are NEEDS_CORRECTION; the requested complete interactive Excel UI/COM guarantee is technically infeasible under their current primitives. Source corrections and further exact reviews can continue without an owner safety waiver; activation needs a later concrete, independently reviewed operation.

The stable first-load proposal `04A48-V16R1-BOOTSTRAP-ONE-SHIPPING-STARTUP-EXPERIMENT-01` remains unapproved, nonexecutable and outside this ballot. Its original-charter ruling and an experiment-specific B release remain separate prerequisites; neither is requested as an automatic consequence of this metadata decision. Missing enforceable bounds are still a veto. No lease or native allowed ID exists. All original scientific/source decisions and Phase04A.49 restrictions remain unchanged.

Current outcome: `S0_UNPROVEN; S1_UNPROVEN; S2_DENY; MayRunNative=False`. The full reviewed findings and preserved obligations are in [the v17 checkpoint](batch-04A-48-owner-review-v17.md).
