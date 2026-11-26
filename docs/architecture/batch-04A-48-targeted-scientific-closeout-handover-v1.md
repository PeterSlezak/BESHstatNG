# Phase 04A.48 targeted scientific closeout — final handover

The scientific review package is finished and its actual ZIP bytes have passed independent integrity and scoped privacy review.
Scientific acceptance remains restricted: **C2 UNMET; C3 UNAPPROVED / NOT_GOLDEN; NOT_READY_04A48_RESTRICTED_EXIT_REVIEW**.
All 23 original scientific issues and 13 advanced contracts remain OPEN. No new owner vote, compatibility waiver or source baseline was created.
This external handover records the finished delivery; it is deliberately outside the immutable ZIP and does not modify it.

## Finished deliverable and independent seals

| Item | Finished identity |
|---|---|
| Archive | [BESHStatNG_04A48_TargetedScientificCloseout_Review_v1.zip](../../evidence/04A48/scientific-acceptance/targeted-closeout-v1/BESHStatNG_04A48_TargetedScientificCloseout_Review_v1.zip) |
| Size | **373,858,741 bytes** |
| Entries | **12,873** |
| SHA-256 | `aa16c07559e98a1906776f17a70583da53b92c2ad970ddc852828a4324f08358` |
| Root verifier | [final-archive-root-verification-v1.json](../../evidence/04A48/scientific-acceptance/targeted-closeout-v1/final-archive-root-verification-v1.json): actual exit **0**, `PASS_INTERNAL_CONSISTENCY` |
| Independent finished-byte review | [independent-finished-targeted-archive-integrity-v1.json](../../evidence/04A48/scientific-acceptance/targeted-closeout-v1/independent-b/independent-finished-targeted-archive-integrity-v1.json): full CRC/SHA/member/source/numerical-index PASS |
| Finished-byte review receipt SHA-256 | `534c0749743b0dc8313e4caedfee7ac1a53274c541cba3b00aba87bb3f0dca7e` |
| External final binding receipt | [independent-final-targeted-delivery-bindings-v1.json](../../evidence/04A48/scientific-acceptance/targeted-closeout-v1/independent-b/independent-final-targeted-delivery-bindings-v1.json) |
| External binding receipt SHA-256 | `b06c6b7c43c64a9fb99fd0d53b5fd6b916224ea507e93d4f2b964f5e7b78681f` |

The finished-archive review checked all 12,873 entries, all 12,872 payloads excluding the manifest's self-hash entry, safe unique paths, sizes and CRCs.
It verified the nine source pairs, recomputed 65 numerical CSV views, confirmed all three null policy ballots and authenticated 12,857 previously sealed substantive members.
The archive's `FILE_MANIFEST.json` SHA-256 is `f309f4db1cd9acd07f619309af73efa05a2219052f86defbd508ea8536de8980`.
The whole-archive identity receipt is external because placing the finished ZIP's own hash inside it would be self-referential.
Earlier enclosed README PENDING labels describe their authoring time; the final binding receipt resolves delivery status without changing scientific residuals.

## Governing evidence and implemented source scope

The package is self-contained for the selected scientific delta, authenticated baseline, source custody and review evidence.
Start with its archive-root README, dossier, numerical index, test index, exact case dispositions and source manifest.
Repository authorities are [final dossier v2](../../evidence/04A48/scientific-acceptance/targeted-closeout-v1/FINAL_SCIENTIFIC_DOSSIER-v2.json), [source manifest](../../evidence/04A48/scientific-acceptance/targeted-closeout-v1/SOURCE_CHANGE_MANIFEST.json), [numerical index v2](../../evidence/04A48/scientific-acceptance/targeted-closeout-v1/NUMERICAL_COMPARISON_INDEX-v2.json) and [coverage addendum v2](../../evidence/04A48/scientific-acceptance/targeted-closeout-v1/METHOD_OPTION_COVERAGE_ADDENDUM-v2.json).
The entry snapshot already contained earlier owner-approved corrections; the following hashes are that snapshot's preimages and this continuation's final postimages.
Eight existing production files changed and one internal helper was added. Two new focused test files were added; original tests were not changed.

| Production path, relative to BESHStat.Core | Entry SHA-256 | Final SHA-256 |
|---|---|---|
| src/BaseStat/Distributions.vb | `95896688fc67bede98cdb9303e6f4de7e8a7287e1b0113e9e30a817a0cddadb0` | `4e2d050011a1bd3fa9bc4d617ac1d714439291843eabb5296e5af35a7bda40a1` |
| src/StatTests/Parametric.vb | `e0b950692ba15f06ccf4a7169fdd81fd38be47f96a7aeeef9c1659250276daa8` | `ca193548957f6d0aa0c8d2e89d544d2c76c5e25f6a721bf381fb526a95412f10` |
| src/BaseStat/StatisticalSpecialFunctions.vb | `017590928e891c83785431388f300170a64cfed29b23a9d59a66155cc7666ca2` | `e7fcadbd8c4dac7e6ff8cea5687f187f2fa9e8156a658a4b950cf9284b7e5c64` |
| src/WorksheetFunctions/UdfNumericPreparation38.vb | `ff770934d75a41817fe22d5952ffb03ff133bcb9f356c7b6f53494c71a4d22eb` | `a15ba346b0c8f51ba93e2bea39e309094809bfc35f2b5e2b47302961416b3f8d` |
| src/BaseStat/StudentizedRangeIntegration.vb | New file | `90a83da097200cfef11a3e7b3c177e0939d44e39da58aea2f6e76e09d40c7442` |
| src/RegModels/GLM.vb | `e5ddd8081046cd1a86fb7b7a971eb407b10e61c98407169d538d50f6d72ba589` | `4ba176bdd88801494e228f6b88c61b0ddf802eeee303fadd64e568c1dbb77d6b` |
| src/RegModels/GEE.vb | `6473fbd24b5d5931235c962d6a9136b92cd205dc070a073fc08c9dd310b20676` | `538329ec2f7ead9520e5475af8928e51327925d4380eb50589afe9a0f3e9b712` |
| src/RegModels/GLM_NB.vb | `cf53924c4f71c6460e7403c0fb6fbc299fd38a0d6ad3684a34680602a3970298` | `60731032ca648dd27a84ca54982eb2709e54a8290dc996485f1436bf3c4a425c` |
| src/RegModels/Family.vb | `6acf0093e1583ae629ec83eb8367b0c49cc7ebe07a93c39af374e10bdbb4b26e` | `cfbc443cefd641f23365a8b4671acb2e9599a382164316c9fe680a956349e24a` |

`SCI-STUDENTIZED-RANGE-PRECISION` and `SCI-STUDENTIZED-FINITE-DF-INTEGRATION` cover the first five paths.
Finite degrees use their defining distribution; positive infinity alone selects the infinite-degree limit. Direct survival avoids 1-CDF cancellation.
Existing MCP alpha routes use direct alpha, while public QTRNG's probability domain, signatures/defaults and fault ordering remain preserved.
`ADV-POWER2-GLM-FEASIBLE-START` applies to GLM; `ADV-POWER2-GEE-FEASIBLE-START` and `ADV-GAMMA-GEE-AUXILIARY-INDEPENDENCE-INFORMATION` apply to GEE.
These address feasible starts and the measured Gamma working-equation auxiliary regression without implementing a reporting policy.
`SCI-NB2-WARM-START-PRECISION`, `SCI-NB2-CONVERGENCE-FLAG-HONESTY` and `SCI-NB2-NEAR-POISSON-FINITE-ALPHA` apply to GLM_NB.
Family also implements `SCI-NB2-NEAR-POISSON-FINITE-ALPHA` and `SCI-NB2-TINY-FACTORIAL-IDENTITY` for stable finite-alpha calculations.
Exact proposed bytes received preimplementation B approval; final builds and public/export identities are separately bound. No public-policy ballot was implemented.

## Scientific results and precision limits

All original 54 candidate files, tolerances, 250-target statuses, accepted 58-metric evidence and earlier seven advanced cases with 85 passing metrics remain preserved.
The original 250-target view retains 224 PASS / eight FAIL among 232 returned fields and 18 NOT_RUN targets. It was not replaced by new gold.
Historical convention mismatches, six original SPC numerical/guard failures and the prior narrow Wilcoxon approval remain visible.

Studentized-range comparison views are **per configuration**, with identical Debug/Release actual strings and statuses:

| Reference view | Rows | PASS | Strict FAIL | R unavailable |
|---|---:|---:|---:|---:|
| Original studentized | 198 | 168 | 12 | 18 |
| Earlier independent finite mathematical cases | 23 | 23 | 0 | 0 |
| Independent df=1 cases | 12 | 12 | 0 | 0 |
| Original boundary and historical limit views | 50 | 12 | 38 | 0 |
| Alternative B three-group authority | 132 | 132 | 0 | 0 |
| Adversarial and separate qualified successor | 15 | 14 | 1 | 0 |
| Extreme/direct tails | 42 | 42 | 0 | 0 |
| Qualified finite successor v2 | 60 | 60 | 0 | 0 |
| Hard inverse / real-group / Cauchy cases | 10 | 10 | 0 | 0 |
| **Total** | **542** | **473** | **51** | **18** |

All 69 original nonpasses have separate passing mathematical authorities; original strict failures/unavailable-reference statuses remain unchanged.
All 130 affected public cases match 1,206 exposed fields/configuration; 478 independently calculated intermediates remain NOT_EXPOSED.
Four existing MCP methods at alpha .001/.2/.9 add 207 exposed PASS and 81 NOT_EXPOSED/configuration.
See [studentized report](../../evidence/04A48/scientific-acceptance/targeted-closeout-v1/studentized/REPORT-v2.md) and its immutable manifest for individual identities, errors and tolerance lineage.
Analytic truncation bounds and posterior quadrature estimates are distinct; the latter are not rigorous interval enclosures or an all-binary64 accuracy guarantee.
Release hard quantiles took about .62 seconds at df5/r10 and .52 seconds at df10/r20; ordinary three-group quantiles were about 3.5 ms.
Full 10-/20-group Games–Howell exceeded an intentional ten-second window and correctly propagated cancellation. Many-pair interactive performance remains limited.
The old direct-tail-versus-1-CDF bit assertion retains its one-ULP failure; no old assertion or oracle was weakened.

Main model reference views are also **per configuration**, not Debug/Release sums or algorithm totals:

| Reference view | PASS | FAIL | NOT_RUN |
|---|---:|---:|---:|
| Foundation original base80 | 2,678 | 358 | 0 |
| Foundation isolation48 / successor14 | 2,814 | 2 | 0 |
| Foundation stationary Power2 | 663 | 0 | 0 |
| Fixed-alpha original | 1,145 | 25 | 0 |
| Fixed-alpha stationary Power2 | 130 | 0 | 0 |
| Estimated-NB2 independent view | 807 | 0 | 164 |
| Near-Poisson original-budget / strict tiny-mode-count-cap | 1,010 | 0 | 0 |
| **Total** | **9,247** | **385** | **164** |

The 358 original negative-power reference misses, two nonstationary coefficient-reference misses and 25 boundary/conditioning misses remain explicit.
Four zero-heavy Power2 fits remain unqualified: two GLM Converged=False results and two GEE nonpositive-definite-bread failures; failed independent optimization is not proof of infeasibility.
The 164 structural NOT_RUN fields are four unexposed weighted likelihoods and 160 intentionally disabled residual outputs, never reconstructed as product output.
Current estimated-NB2 default268 / alternate108 / tight268 / original-advanced163 exposed metrics pass/configuration; the original nine advanced metrics are a subset of163.
Conditional information at actual means/input alpha passes27/27, while current joint scores are reported rather than called exact joint stationarity.
Balanced GEE controls pass328, tiny-interior controls18 and Gamma working-equation checks24/configuration; these do not certify all correlations or positive-support Gamma likelihoods.
Near-Poisson checks retain earlier tiny-density and reference-adapter failed attempts, clipping definitions, low-cap warnings and boundary qualifications.
For340 historical GLM/GEE cases,338 have compared fields and two expose handles only with separately matched Core evidence:36,672 numeric PASS and70 formatted-upper-bound PASS/configuration.
All19,542 changed numeric leaves are referenced. Overlapping views are not independent algorithms or whole-method acceptance.
See [model closeout summary](../../evidence/04A48/scientific-acceptance/targeted-closeout-v1/models/model-closeout-summary-v1.json); the dossier and numerical index are the complete authoritative entry points.

Eight ZIP header/import cases have234 PASS fields and224 changed numeric fields referenced/configuration; two ZIP fit-precision obligations remain blocked.
Eight nested header/culture cases use one four-row dataset:32 conditional probabilities,208 QR fields and48 declared guard/output fields pass across both configurations.
The original nested output changed from7x7 with SW Not Applicable to11x7 with a populated section; previous/current typed operations are exact.
That reproduces the declared approximation, not negative-weight suitability, variance-component theory or calibration. Exact A39 extreme-roundtrip and C06 host/state obligations remain OPEN.
The full method/contract residuals are in [residual obligations v2](../../evidence/04A48/scientific-acceptance/targeted-closeout-v1/RESIDUAL_OBLIGATIONS-v2.json).

## Frozen compatibility and uncast owner decisions

All29,424 frozen cases/configuration retain original references and input identities: **28,470 EXACT /954 strict NONPASS**, with zero input-hash changes.
The old1,520 partition remains724 H /786 other numerical /ten narrow prior Wilcoxon cases.
Transitions are588 restored originals,660 unchanged prior typed values,272 third typed values and22 new strict differences.

| Group, per configuration | Listed cases | Proposed unapproved exceptions | Remaining disposition |
|---|---:|---:|---|
| H | 724 | 0 | 586 exact;138 scientifically blocked |
| S1 shared distributions/dependencies | 190 | 178 | 12 blocked |
| S2 GLM | 188 | 188 | Named field/option qualifications |
| S3 GEE | 152 | 150 | Two exact |
| S4 studentized | 130 | 130 | Strict differences retained |
| S5 mixed/covariance/shared distributions | 90 | 90 | Partial-field/inference limits |
| S6 F density | 34 | 34 | Strict differences retained |
| S7 Cornfield | 2 | 2 | Strict differences retained |
| N new strict differences | 22 | 22 | Exact changed-field qualifications |
| W previously approved Wilcoxon | 10 | 0 new | Prior narrow approval; still strict NONPASS |

The954 nonpasses therefore comprise **794 proposed/unapproved +138 H blocked +12 other blocked +10 prior-approved Wilcoxon**.
The12 other blocked cases are two inherited log-rank defects, two ZIP fit-precision discrepancies and eight nested cases with full inference unqualified.
Handle order/normalization evidence is diagnostic, not a waiver of H's remaining scientific obligations.
Use [all-case v4](../../evidence/04A48/scientific-acceptance/targeted-closeout-v1/COMPATIBILITY_CASE_DISPOSITION-v4.csv) and [owner groups v4](../../evidence/04A48/scientific-acceptance/targeted-closeout-v1/OWNER_COMPATIBILITY_GROUPS_PENDING-v4.json) for exact IDs, fields and conditions.
The three [policy ballots v2.1](../../evidence/04A48/scientific-acceptance/targeted-closeout-v1/OWNER_POLICY_DECISIONS_PENDING-v2.1.json) remain null/unapproved/unimplemented; preferred choices are **C / A / A**.
C versions independently specified weighted reporting while retaining legacy fields; A qualifies unsupported boundary-NB uncertainty; A rejects singular/indefinite or undefined image domains explicitly.
Exposure counts are not exact future changed-case counts where policy thresholds/contracts remain unselected. No recommendation casts an owner vote.

## Actual managed verification and test limitations

| Suite | Debug PASS / FAIL | Debug exit | Release PASS / FAIL | Release exit |
|---|---:|---:|---:|---:|
| Core | 1,394 /4 | 1 | 1,394 /4 | 1 |
| Common | 9,433 /102 | 1 | 9,433 /102 | 1 |
| Safe managed Legacy | 10,357 /109 | 1 | 10,357 /109 | 1 |
| ControlMitigation | 61 /0 | 0 | 61 /0 | 0 |
| Focused prior81 + new37 | 118 /0 | 0 | 118 /0 | 0 |

The [test index v2](../../evidence/04A48/scientific-acceptance/targeted-closeout-v1/TEST_EXECUTION_INDEX-v2.json) links each complete TRX, actual command receipt and source/build binding.
Fresh [Debug build](../../evidence/04A48/scientific-acceptance/targeted-closeout-v1/tests/targeted-final-Debug/build-receipt.json) and [Release build](../../evidence/04A48/scientific-acceptance/targeted-closeout-v1/tests/targeted-final-Release/build-receipt.json) record nine successful child build exits each.
Independent full suites used `run_managed_verification.py Debug full` and `Release full`; focused runs used the corresponding `focused` mode and preserved original test definitions.
The original `powershell -NoProfile -ExecutionPolicy Bypass -File scripts/verify-beshstatng.ps1` returned1: [portable receipt](../../evidence/04A48/scientific-acceptance/targeted-closeout-v1/tests/repository-verifier-portable/receipt.json).
Its `-Legacy -VisualStudio 2026 -PythonExe` invocation, with the exact resolved executable recorded in the [Legacy receipt](../../evidence/04A48/scientific-acceptance/targeted-closeout-v1/tests/repository-verifier-legacy/receipt.json), also returned1 before reaching its Legacy branch.
Separately completed safe managed Legacy runs are reported above; they do not replace either original verifier outcome.
Core has three exact-message inherited failures and one new failure identity; Common90 exact-message and12 changed-message identities; Legacy99 exact-message, eight changed-message and two new identities.
[Complete reconciliation v2](../../evidence/04A48/scientific-acceptance/targeted-closeout-v1/tests/final-reconciliation-v2/complete-summary.json) preserves identities, full messages and duplicate multiplicities; diagnostic matching slots do not identify indistinguishable data rows.
Python's original selector reports67 tests/two failures; the broader audit reports745 tests/196 failures/eight errors. Arithmetic residuals65/541 are not independently enumerated root-test PASS sets; subtest/traceback limits remain explicit.
No old test assertion was edited or suppressed. Live Excel/WASM smoke and formal native N1/N2 were not executed.

## Privacy, publication lineage and preservation

Final scoped privacy review covers all12,873 members: **both policy13 and policy14 each record120 raw findings,120 precisely resolved and zero unresolved**.
See [final privacy v14](../../evidence/04A48/scientific-acceptance/targeted-closeout-v1/independent-b/independent-resolved-targeted-privacy-v14.json) and the final delivery binding receipt; the private complete composition proof corroborates the exact member set.
This is curated-payload clearance, not whole-repository clearance or an absolute secret-absence guarantee; additional changes would require additive review.
Administrative passes include14 review files/48,087 exact case-variant identity substitutions,31 log aliases/1,793 reference substitutions, and146 later custody successors/304 recorded actions.
The later pass includes14 TestRun.name-only changes,85 exact baseline custody string fields/96 occurrences,12 proposal-diff header paths with no hunk edits, and observed nonproduction Program Files prefixes.
Raw governed source, oracles, test definitions and scientific results remain unchanged; per-field/raw-to-successor custody mappings are retained.
All scientific Core/Common/Windows/test VB material and full current TRX payloads remain selected, subject to those declared custody mappings.
Fifty old TRXs retain essential results/failures in compact successors; only passing StdOut is omitted under per-omission hashes. Current full payloads were not compacted into failure-only reports.
Twenty optional DLL payloads are omitted because of embedded local PDB/path custody; hashes, builds and sources remain, but this is not a complete dependency/binary build kit.
Sixteen unrelated private native owner/operator/checkpoint context files are omitted by exact publication lineage; omission is not a native-test or scientific-contract waiver.
The public About-UI byline in unchanged HEAD source remains public product context. The predecessor ZIP is not nested inside the new ZIP; its complete8,570-member mapping remains recorded.

Independent B is a separately assigned reviewer in the shared agent workspace, not external institutional or human certification.
Reviews bound exact preimplementation bytes, actual assemblies, references, numerical errors, source/caller joins, tests, privacy custody and finished archive bytes, with their explicit scope limits.
[Preservation v2](../../evidence/04A48/scientific-acceptance/targeted-closeout-v1/PRESERVATION_REPORT-v2.json) retains12,935 prior scientific pins,1,982 unchanged existing sources, eight approved existing changes and one new helper.
Generated VersionAttributes drift and two historical graphics-pin observations remain unresolved and unrepaired.
All23 original issues,13 advanced contracts,1,111 current /161 historical /1,169 canonical OPEN exits and16 original null charter votes remain preserved.
Core/Common remain netstandard2.0; source-oracle rebaselining and unapproved public/default changes did not occur.
`S0_UNPROVEN; S1_UNPROVEN; S2_DENY; MayRunNative=False` remains; formal N1/N2 and Phase04A.49 remain unauthorized.
Final read-only Git checks returned0 for diff-check and status; staged paths remained0 and index SHA-256 `e97572529a96506b558858488f7eeb300338b142e3ccaa8802032869ea081618` remained unchanged.
No staging, commit, merge, push, install, signing or deployment was performed. The finished archive is unchanged; this external handover adds no archive member.
