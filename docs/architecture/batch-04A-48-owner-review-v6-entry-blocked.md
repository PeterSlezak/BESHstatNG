# Phase 04A.48 v6 entry stopped: malformed v5 ZIP authority pin

Overall: `NOT_READY_04A48_RESTRICTED_EXIT_REVIEW`. Entry: `NOT_AUTHENTICATED_V6_PROMPT_V5_ZIP_SHA256_MISMATCH`.

The 17 November 2026 v6 prompt supplies a 63-character v5 ZIP digest:
`13e685f5604273d94dcffd587af3fc5df125411e8ac4cbd20818b58581d6224`.
The actual 2,777,811-byte local archive hashes to:
`13e685f5604273d94dcffd587af3fc5dfd125411e8ac4cbd20818b58581d6224`.
It matches the authenticated prior separate receipt and the preceding v5 delivery, but that agreement does not silently replace this prompt's exact pin. The other eight specified authority pins match. No archive corruption is established; the current instruction's digest is malformed.

The authentic unmodified v5 standard-library reader was executed with all six actual paths. Exit 0 and separate_receipts_authenticated=true establish the older package's internal integrity and preserved nonpasses. They do not establish a v6 prompt-authority PASS. Original v4c owner_choice=null remains unchanged.

Branch, HEAD/main/merge-base, empty staged index, index SHA, diff-check, approved SPC postimages, original SPC21 test, plan/charter, original scanners and all predecessor candidate bytes remain exact. The source-review and generic-profile authorities are byte-pinned and unchanged. New additions are limited to this bounded entry-stop evidence and review document.

| Preserved result group | Count/status | v6 execution |
|---|---|---|
| New managed source-guard failures | 6 FAIL, unwaived | NOT_RERUN |
| Original Python audit failures | 2 FAIL, unwaived | NOT_RERUN |
| Adapted portable/legacy verifiers | 2 nonpasses, exit 1 each | NOT_RERUN |
| Inherited managed failures | 14 Debug / 10 selected Release | NOT_RERUN |

There are zero new semantic executions, zero new per-member proofs and zero clearances. All 320 queue IDs, 1,111 OPEN current exits and 161 unresolved historical IDs remain unchanged. The six unavailable queue records and one historical/eleven-current missing-whole-file limitation remain untouched; no search or reconstruction occurred. Four generic-profile proposals remain pending owner acceptance. No new source-owner overlay is fabricated.

Option A remains accepted only for the ten-method SPC safe-software checkpoint. Debug 21,878 PASS/17 FAIL, selected Release 15,882 PASS/13 FAIL, original audits 65 PASS/2 FAIL, 268 exports/configuration and 29,424 frozen comparisons/configuration remain inherited, not fresh tests. Original 1,169 issues, 1,514 obligations, 802 controls, 2,967 mappings and zero discharges remain. No production/test/project, vector-tail proposal, prior evidence or original source pin was edited.

No v6 ZIP or external receipt was published. Publication scans/adverse controls and heavy campaigns are NOT_RUN/NOT_RERUN because entry authentication stopped the task. The only fresh execution was predecessor integrity readback. Correct/confirm the v5 ZIP authority digest before continuing; do not reapprove Option A, supply the prohibited missing original, or authorize a production patch as part of that correction.

P=NO; N1=NO GO; N2=NO; C2=UNMET; C3=UNAPPROVED; NOT_GOLDEN; MayRunNative=False; 04A49_NOT_AUTHORIZED.
No staging, commit, merge, push, native/scientific work, 04A.49 or 04A.75 occurred.
