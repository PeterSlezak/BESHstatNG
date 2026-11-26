# Phase 04A.48 v13 next owner action

**Certify whether the existing Win10 guest is disposable.** Host Hyper-V access now works through narrow command approvals; another generic Excel or preparation approval would not resolve the current blocker.

For VMId `59b08d88-bc7a-4dcf-9f26-6b6e4f23d071`, the missing owner statement is: it is test-only, contains no personal/production workbooks or irreplaceable data, has no other attached user workload, and a fresh recovery checkpoint is safe with owner-approved recovery feasibility. If that statement is false or uncertain, keep the guest untouched and native DENY. The text question is pending; no certification is inferred from silence.

After affirmative certification, the next operation would be a separately approved exact host command to create a uniquely named `BESHStatNG-04A48-PreNative-[date/session]` checkpoint on this VM only, preceded by VM/state revalidation. Existing checkpoint `6b63ae31-97d1-42f6-887e-9e9c0423bf52` is observed but is not an approved safe baseline. No restore, deletion or replacement VM is proposed.

Then use the reviewable owner-operated helper `evidence/04A48/v13/environment/owner-interactive-guest-inventory-v1.ps1`, SHA-256 `f396ad6c9389a4251d804bc9fbe40220815d921fb604af58eb0e4eced84a99fb`, only under its exact reviewed scope. It requires the fresh checkpoint ID and explicit disposable/credential-rotation switches. The owner must rotate any previously disclosed guest password before test access and enter the new credential only into `Get-Credential` in an interactive owner terminal. Do not paste credentials into chat, command arguments, environment variables or files. The helper uses one memory-only PowerShell Direct session and closes it in `finally`; no agent, network enablement, installation, file transfer, Excel or XLL load is included. It writes raw evidence only into excluded owner-local storage and emits a sanitized receipt for independent authentication. Its preparation/syntax review is not execution clearance.

Guest inventory must still establish actual Excel x64 executable identity/license usability, private profiles, shares/redirections, alternate paths and topology. Zero host virtual NICs is genuine new evidence but is not boundary containment. Safe guest-owned IPv4/IPv6 canaries and an independent positive control/boundary observation, plus source-derived enforced write/process/network/UI monitoring through delayed updater completion and teardown, remain separate unperformed work. No external updater probe is permitted. Actual runtime dependency resolution remains a post-ALLOW observation for the exact accepted XLL.

No existing generic Windows Excel permission, v11b acceptance or PREPARATION_ONLY proposal approval needs repetition. Only fresh same-scope S0_PASS, S1_PASS and independent S2_ALLOW could authorize a bounded exclusive native lease. Current allowed case lists are empty: N1 0/802 and N2 0/13 executed. All 104 high-risk contexts and 1111/161/1169 exits remain open; C2 UNMET, C3 UNAPPROVED/NOT_GOLDEN and all 16 charter votes null.

`MayRunNative=False; S2_DENY`

`NOT_READY_04A48_RESTRICTED_EXIT_REVIEW`

`P=NO; N1=NO GO; N2=NO; C2=UNMET; C3=UNAPPROVED; NOT_GOLDEN; 04A49_NOT_AUTHORIZED`
