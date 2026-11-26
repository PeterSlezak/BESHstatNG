# Phase04A.48 v12 next owner action

The owner has already accepted v11b and approved the exact preparation proposal. Generic Windows Excel permission remains YES. The two new decisions do not grant S2 load clearance or any native/product/scientific exit.

The first actual blocker is S0_BLOCKED_REQUIRES_OWNER_HOST_PROVISIONING: Hyper-V guest inventory returns Access denied under the current token. No accessible guest, snapshot or guest Excel was observed; no environment was created. The smallest next action is to provide/delegate least-privilege access to one preprovisioned disposable guest. Required host administration must be performed by the owner, not inferred or bypassed by Codex.

1. Provide one disposable Windows guest under an already approved hypervisor. Existing Hyper-V is the first available host facility, but the current Codex token cannot enumerate its guests. The owner must provision/delegate access outside this bounded run if host administration is needed. Required evidence: Owner-local VM ID/name, guest OS/version, isolated guest session and least-privilege management/control surface; no credentials in repository or chat
2. Provide genuine Excel x64 already installed and properly licensed inside that guest. Do not assume or copy the primary-host Office installation/license. Required evidence: Guest executable byte length/SHA256/PE x64, Office version/channel/installation identity and permitted usability
3. Create a recoverable baseline snapshot before testing and demonstrate owner-approved restore feasibility for this test-only guest. Required evidence: Snapshot/recovery ID/time tied to exact VM and confirmation no personal workload/data is part of rollback
4. Disconnect every guest network and alternate forwarding/integration path; remove or constrain host-folder/workbook mounts, clipboard, printers, shared user profiles and OneDrive integration within the disposable boundary. Required evidence: NIC/switch/IPv4/IPv6/DNS/proxy/VPN/ICS/guest-agent inventories and independent host-boundary deny evidence; no primary-host network/security changes by Codex
5. Provide private disposable guest APPDATA/temp/log/settings/update-state locations and restricted authenticated-input/output directories with an exact allowlist. Required evidence: Guest-local path and ACL identities, no shared-user state, source-derived startup writes matched to the allowlist; no shipping updater bypass
6. Provide a safe isolated instrumentation/control channel with narrowly scoped guest process/file/network/UI visibility, snapshot control and cleanup authority. Required evidence: Observed IPv4/IPv6 negative probes with positive control/boundary verification and proof alternate paths cannot escape; no external updater request during probing
7. After guest preparation, rerun S0/S1 independently and require B safety signoff plus current source/XLL binding before any Excel/XLL construction. Required evidence: Signed/sealed scope-specific S0_PASS/S1_PASS/S2_ALLOW with current hashes, test-owned session, case list and teardown plan; existing generic Excel permission is already YES

The accepted-source test XLL static chain is now proven for its exact bytes, but actual guest-loaded dependencies and runtime resolution are unobserved. It remains subject to new S0/S1 and independent S2_ALLOW. No shipping updater bypass or source fix is selected.

The exact action, artifact hashes, all16 null charter votes and unselected N1/N2/C3/C2/phase choices are in decision/consolidated-owner-next-action-v1.json. Scientific preparation is read-only; the ROC mirror is not an independent oracle. No approval of 143 documentary-only candidates,21 extraction designs, alpha fix, original-control discharge or phase advance is implied.

S0_S1_BLOCKED_NO_XLL_LOAD

NOT_READY_04A48_RESTRICTED_EXIT_REVIEW

P=NO; N1=NO GO; N2=NO; C2=UNMET; C3=UNAPPROVED; NOT_GOLDEN; 04A49_NOT_AUTHORIZED
