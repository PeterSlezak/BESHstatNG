# Phase 04A.48: physical H1 receipts accepted, authorized Deploy handoff

The two actual H1 output files were freshly authenticated at their exact approved destinations. Independent B accepted H1's metadata only as the prerequisite for the already-owner-authorized `V17-T1-DEPLOY` step. No additional owner authorization is requested.

| Actual physical output | Bytes | SHA-256 |
|---|---:|---|
| Excluded `local-only.tmp/host-preflight-v1/host-preflight-attempt01-private.json` under v17 | 10,087 | `10aa9abe4e7e55ea53efcbf1b3892e1d2a03c834351549dc9de1196a2afe3773` |
| `evidence/04A48/v17/operations/host-preflight-attempt01-sanitized.json` | 4,980 | `3e8c3361893cab2e4378b79fe86969375310816beea40d3d6946ad5bbafff332` |

The sanitized receipt's raw-file size/hash reference matches the physical raw file. Both schemas, source hash, capture timestamp, success status and VM/snapshot projections match. The capture started `2026-11-19T18:13:42.0226969Z`. Status is `OBSERVED_HOST_METADATA_NO_RECOVERY_OR_CONTAINMENT_PASS`, with source-generated CommandExit0 and no raw errors, corroborated by the owner's actual console report. This is an owner-console execution and physical receipt authentication, not a newly captured Codex H1 process exit. H1 source remains unchanged: SHA-256 `6d8243d6f0afe446dafdfecd136bed92a92ff9511f17f34c8cf836d74cc9b474`.

The actual VM is Win10, VMId `59b08d88-bc7a-4dcf-9f26-6b6e4f23d071`, Generation1, Running. The checkpoint is `BESHStatNG-04A48-PreNative-x64Office-20261118`, Id `01f735a2-a854-4a31-b100-cb5818a6637b`, Standard, created `2026-11-18T19:11:47.0121440Z`; the actual snapshot `VMId` binding matches. All three older checkpoint IDs and parent links remain present. Independent B reconciled the four snapshot-to-disk bindings against the five-node active-to-base disk chain, using the actual VM/snapshot/checkpoint property values in the raw records.

The real host NIC query succeeded and returned **0** adapters. The raw NIC array is empty; the sanitized `HostVnicQuerySucceeded=true` and `SuccessfulHostVnicCount=0` are coherent with the exact terminating source and successful run. This is a successful zero, not a fallback value after a failed query.

All five VHDX chain entries report one volume with 983,059,808,256 free bytes and a virtual disk size of54,760,833,024 bytes. These observations support the documented disk relationship and headroom comparison; they do not prove a restore, application consistency or full containment. `CapturedState=Off` is the snapshot configuration property, not independently observed capture-time guest power. The empty `Storage` array is an unused source field; actual volume observations are in the chain entries. Enhanced Session Mode and Key-Value Pair Exchange are enabled; Guest Service Interface is disabled. Those settings, and VSS being enabled, do not close all host-mediated channels. VMConnect host Session3/window metadata is not an interactive guest controller qualification.

The [controller authentication record](../../evidence/04A48/v17/execution-02/H1-physical-authentication-and-preservation-v1.json), [independent B physical authentication](../../evidence/04A48/v17/execution-02/safety/independent-H1-physical-authentication-v1.json), [B current gate decision](../../evidence/04A48/v17/execution-02/safety/independent-H1-and-current-gate-decision-v1.json), and [separate B content seal](../../evidence/04A48/v17/execution-02/safety/independent-B-seal-v1.json) retain exact custody and limitations. B's decision SHA-256 is `9d14ce75e625711b1a2cfe07bd741c0aa52faa68192d7b9099ac632d74495373`; its seal is `a602d4ea7047df18f0b4d7fa069bad0f490b1a479bc889bac368e12620a94d3e`.

Both historical failures remain preserved. The actual policy-rejection launch receipt is unchanged at1,004 bytes/SHA-256 `f0fc6b0f00ad211ec729f3a69992e8ad728fd62c7297f776207167faeeb62377`, together with the execution-01 decision/seal and stop record. The subsequent working-directory rejection is separately recorded as **OWNER_SUPPLIED_HISTORY**, with time/exit/raw transcript null because no corresponding tool receipt was independently located in the reviewed local evidence. The pinned source's working-directory guard is a static witness, not an invented error transcript. The [new owner success/history event](../../evidence/04A48/v17/execution-02/owner-success-and-history-event-v1.json) makes this provenance distinction explicit. No historical receipt or prepared source was overwritten.

## Already-approved next operation

The approved transfer source v4 remains15,328 bytes/SHA-256 `cc6e9cc21e5b043e807cafc3db7d4af7ddcde4cd37776f0ea12470b0b4b374a3`. Its one allowed payload is G1-v2,22,395 bytes/SHA-256 `3ddfd52a7271a3dc52616db50e71ff39878865571bb65c5e444db9bff7d99398`. Source, parameters and current owner grant were reauthenticated against the final v17 manifests. Historical PREPARED labels remain unchanged; the actual owner-authorization event governs current authority.

The current Codex command context has redirected console input (`ConsoleInputRedirected=true`). Transfer v4 explicitly refuses that context before Get-Credential. The available tools expose no input control for the required existing visible owner terminal or qualified guest console. Deploy was therefore not invoked through this unsuitable context, and no credential prompt or PSD session was created. No alternative terminal/channel or policy override is introduced.

Run the exact already-approved command from the repository in the **existing normal, visible owner host PowerShell terminal with unredirected input**, subject to its current security policy and any mandatory security prompt:

```powershell
& .\evidence\04A48\v17\operations\owner-targeted-metadata-transfer-v4.ps1 `
  -Mode Deploy `
  -ExpectedSourceSha256 'cc6e9cc21e5b043e807cafc3db7d4af7ddcde4cd37776f0ea12470b0b4b374a3' `
  -ExpectedHelperSha256 '3ddfd52a7271a3dc52616db50e71ff39878865571bb65c5e444db9bff7d99398'
```

The script revalidates the live exact VM/checkpoint/NIC conditions, accepts guest credentials only in the owner's local Get-Credential prompt, and creates one scoped PSD session. It copies only the pinned helper to fixed drive C / `BESHStatNG04A48v15/controller/guest-targeted-boundary-gap-probe-v2.ps1`, CreateNew only. No G1 invocation, XLL transfer, Excel launch or inventory is part of Deploy.

Completion requires all of the following actual evidence:

- Console summary `Status=EXACT_NEW_METADATA_TRANSFER_COMPLETED`, `Mode=Deploy`, `CommandExit=0`, `SessionCreated=true`, `SessionRemoved=true`, `CredentialValuesLogged=false`, `GuestInventoryInvoked=false`, `XllLoads=0`, `MayRunNative=false`.
- The new excluded host receipt at `evidence/04A48/v17/local-only.tmp/metadata-transfer-state/deploy-attempt01-private.json` has CommandExit0, no errors, correct source/helper hashes, exact VM/checkpoint IDs and a successful host NIC count0.
- Its file list contains exactly the one named helper,22,395 bytes and the required helper SHA-256. The reviewed source checks host source/transport bytes, the actual guest copy and host source again; no overwrite is permitted.
- The owned session's removal is verified in finally. A session teardown gap is a failure even when a copy succeeded.

Keep credentials and raw receipt contents local. Stop on every policy/identity/path/ACL/hash/output mismatch, partial write, unexpected effect or teardown failure. Preserve partial evidence; do not automatically retry, overwrite, repair, widen privilege or enable a channel. The script's credential value and any raw token/path details must not enter chat or a public package. Actual Deploy evidence and the guest copy hash must be authenticated before advancing to the already-approved interactive G1 step. PSD must never substitute for G1's guest-console execution.

Current operation states: H1 **OWNER_EXECUTED / PHYSICAL_METADATA_ACCEPTED**; Deploy **OWNER_AUTHORIZED / OWNER_TERMINAL_HANDOFF / NOT_ATTEMPTED_BY_CODEX**; G1 and Collect **OWNER_AUTHORIZED / NOT_ATTEMPTED**. No guest action was performed by Codex or B in this continuation.

`S0_UNPROVEN; S1_UNPROVEN; S2_DENY; MayRunNative=False` remains unchanged. There is no bootstrap or native lease; N1/N2 remain0 attempted/0 executed with802/13 blocked and empty released ID lists. Six accepted sources,955 protected pins,638 copied inputs,30 predecessor ZIP/receipt inputs, the historical index and empty staging were freshly checked. All1,111/161/1,169 exits remain OPEN, sixteen charter votes null, original genuine failures preserved and original suites NOT_RERUN. No product/test/project/guard edit, stage, commit, merge, push, rollback, rebaseline, scientific acceptance or Phase04A.49 activity occurred. This local checkpoint creates no ZIP or external delivery receipt; current scoped privacy results are recorded separately.
