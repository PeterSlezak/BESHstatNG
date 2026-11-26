# Phase 04A.48 scientific correction handover

**Correction candidate ready for independent review; scientific acceptance remains NOT READY. C2=UNMET; C3=UNAPPROVED/NOT_GOLDEN.**

The 20 November owner authorization was executed in two coherent source checkpoints. Ten production files changed. All four exact replacements and the new numerical designs were independently reviewed by B; failed proposals, failed builds, failed tests and original references remain. No owner vote, compatibility waiver, reference rebaseline, commit, install or native run occurred.

## Source identity

| Production file | Correction IDs | Before SHA-256 | Final SHA-256 |
|---|---|---|---|
| BESHStat.Core/src/BaseStat/Distributions.vb | SCI-POISSON-RECURSIVE-CDF, SCI-POISSON-GAMMA-TAIL, SCI-POISSON-INVERSE, SCI-BETA-F-INVERSION, SCI-CHISQUARE-INVERSION, SCI-T-INVERSION, SCI-F-DENSITY-ENDPOINT, SCI-STUDENTIZED-RANGE-PRECISION | dd0e9c18d270e737cb0f04be9d5ab35d5812c5fdb2d60aee4c6f36183c427859 | 95896688fc67bede98cdb9303e6f4de7e8a7287e1b0113e9e30a817a0cddadb0 |
| BESHStat.Core/src/BaseStat/StatisticalSpecialFunctions.vb | SCI-POISSON-GAMMA-TAIL, SCI-GAMMA-TINY-SHAPE-TAIL | 1ff54e1aa0de4762fde78917bf4f583656981d31b4cd651ee7a003e4718af7fd | 017590928e891c83785431388f300170a64cfed29b23a9d59a66155cc7666ca2 |
| BESHStat.Core/src/RegModels/CoxPH.vb | ADV-D04-COX-EFRON-SCORE | e5c62952adf3e8e6e9105f11b037a827a2217f54b53442760b37d6a2402fe5ac | 432da677cc4d5527e662119737e308dd61cef250a01591e590d2feb6a8956c6b |
| BESHStat.Core/src/RegModels/GEE.vb | ADV-D02-GEE-SUPPLIED-START-QIC, ADV-D03-GEE-DOUBLE-OFFSET-DERIVATIVE, ADV-D05-GEE-ASYMMETRIC-CHOLESKY, SCI-GEE-REPEATED-FIT-QL, SCI-GEE-INDEPENDENCE-BREAD-PRECISION | 94e54c22d788a43113a4c7a96d986cf42e802ac2258e4fe3d22dbff1a702925d | 6473fbd24b5d5931235c962d6a9136b92cd205dc070a073fc08c9dd310b20676 |
| BESHStat.Core/src/RegModels/GLM.vb | ADV-D07-GLM-WEIGHTED-OBJECTIVE, ADV-D08-GLM-WEIGHTED-UNIT-DISPERSION-SE, SCI-GLM-FINAL-INFORMATION, SCI-FIXED-ALPHA-NB-FINAL-INFORMATION-PRECISION | 7ae9e489a1dd0c5c689ba439f712c89dd38e3df1c09f28a38564958f50a4ce4d | e5ddd8081046cd1a86fb7b7a971eb407b10e61c98407169d538d50f6d72ba589 |
| BESHStat.Core/src/RegModels/MixedModels/MixedModelRStruct.vb | ADV-D01-R-TOEPLITZ-PACF | 4ae4be4a085624989a6f68de8536aa9a60f40109df00cd416468d79707d35eaa | 8b5d6ef7040775b9dba787060a419d5d3e77a5e10887ec25fe3f8be0a8d3a69a |
| BESHStat.Core/src/RegModels/Multivariate/FactorAnalysis.vb | SCI-IMAGE-COVARIANCE | 95db0be527c4e18686d38d69b35d9e517e327a8074120c29c65f753c6907711d | 578048b49840da3f07514b29f0bee767ea54275a8bae3ae915aebdd449cabb19 |
| BESHStat.Core/src/StatTests/Assumptions.vb | SCI-SHAPIRO-REFERENCE-PRECISION | c4a8f192b005e74652f608f0f1c7c077d5d70a6b98c7d32b70767c7b7098792b | 109648cbda7ee74fbd28b341c1bdc54d667888ed0eaac6e50eb562b23c403cf9 |
| BESHStat.Core/src/StatTests/ContingencyTable.vb | CORNFIELD-PRECISION | 96765d51276ccb802f5105029b30e002f7cc49664a5ae23bed2cbffd8798d345 | 400d08bfe6a316e4975430ce33bdf83b0dc41fbc851d68a58070d2f379fa50f6 |
| BESHStat.Core/src/StatTests/Nonparametric.vb | SCI-SIGN-PROBABILITY-RANGE | 16afafa40f156ae06cde497cb4fa479af31dbd4724a89a4ffff3a83c1589317e | 0b50eb10a6971ec832d4e40e8255e7e251322cc0ec492d8907eeb06d3e098829 |

The ZIP contains complete before/after Core sources, dependency context, new tests and unified patches. Approval/postimage chains are under `evidence/current/independent-b`; `SOURCE_CHANGE_MANIFEST.json` is the source entry point. Public metadata preserves all14,251 compared signature/parameter/default/constant records and268originalUDF exports.

## Independently verified numerical results

Version2 makes configuration/reused-binary scope explicit. Version1 is retained as the earlier report; no numerical values or original comparison statuses were rewritten.

| Family | Fresh result in each configuration unless stated | Qualification |
|---|---|---|
| Image/Toeplitz/sign |899PASS; before372PASS527FAIL|Independent R projections/eigen, ARMAacf, binomial tails; image singular policy unqualified.|
| Distribution strict grid |1828PASS24FAIL12boundary14endpoint-policy54definitionNC,1932rows|24strict inverse-reference disagreements separately resolved by independently justified reference successors; no originalFAIL rewritten.|
| Studentized range |101PASS79FAIL18R-unavailable of198; independentdf1integral3PASS9FAIL|23finitegenericquadraturemisses confirmed independently; >120approximation retained; family not accepted.|
| Broad standard replay |3106PASS43FAIL9boundary13unreferenced of3171|All3010oldPASS retained;96oldFAIL improve,1oldFAIL becomes boundary. NonconvergedFA not qualified.|
| GLM/OLS foundations128calls |5373PASS40FAIL52NOT_RUN of5465|Two weightedPoissonPower2 default-start exceptions. The5465 product/reference fields execute in Debug and Release;1202 independent score/information diagnosticPASS on118 convergedGLM calls were separately calculated in Debug only. Scores are independently derived diagnostics, not fabricated public outputs.|
| GEE/Cox39cases |4297PASS5oldreferenceprecisionFAIL; separately stationary680/680PASS|4302raw metrics equal Debug/Release; sixCoxcases2982PASS. Exact old failures preserved.|
| Fixed-alphaNB |Debug1073PASS25oldreferenceFAIL72NOT_RUN; Release selected124PASS6FAIL|Debug conditional36/36 and independentboundarycomputations130/130PASS; selectedRelease conditional6/6PASS and selected actual parity are documented separately. No full40-case Release scientific audit is claimed; boundaryWald calibration not proved.|
| Shapiro |1200/1200PASS; before900PASS300FAIL|n3exactp,n4/5coefficientnormalization; n>=6branch unchanged; installedRauthority/recoveredweights included.|
| Cornfield |480/480PASS; before212PASS268FAIL|Unchanged positive-cell continuity-corrected score roots; zero cells/largeintegeroverflow remain.|
| Dependent estimatedNB2 (Debug only) |Originalnine9/9PASS before/current; conditionalcov/SE27/27PASS; tighteroption268/268PASS|Executed Debug Core5ba195df7e75828e1b7aee00b533eff1ab1e1adb23b174b5d48ec037cfbfc4bc. Default137 and alternate55 precision nonpasses remain; no default change. Release Common first-failure agreement does not qualify all268 scientific fields.|
| Mixed/PSMprecision |Mixed200/200PASS reuse checkpoint-I/after-exact Debug fits; PSM3SE qualified before/after|Mixed product Core0e28ec93801caf1799f4f571d35d9f4253a08d6bc3e6f4b27d258ad050e2cb47; the200 comparisons use separately stationary references and are not a fresh finalDebug/Release mixed-model pair. Reference precision issues; no mixed optimizer/PSM-specific source edit or oldFAIL erasure.|

GLM fitting now minimizes prior-weight deviance, recomputes final Fisher information and uses weighted continuous coefficient dispersion with unit dispersion for count/binomial/fixedNB families. Direct weighted-design SVD avoids squaring conditioning. Public row-sum likelihood/deviance/GOF/AIC and zero-weight row-df policies remain unqualified reporting conventions; iteration-change reporting now follows the corrected fit objective. The first GLM candidate introduced continuous-SE regressions; that source/output attempt is retained and the final successor restores weighted dispersion.

GEE preserves supplied starts while initializing independence information, resets repeated-fit QL, avoids double offsets and solves nonsymmetric Mancl systems with explicit unavailable handling. The final independence-only bread path reuses existing SVD left-inverse helpers with full-rank guards; custom subclasses and other correlations retain their prior path. Cox uses proper Efron fractional tied-risk score contributions. Breslow/modelcov/baseline/Schoenfeld preservation is separately verified.

## Regression and strict compatibility

| Fresh suite | PASS | FAIL | Exit |
|---|---:|---:|---:|
|Core Debug|1358|3|1|
|Core Release|1358|3|1|
|Common Debug|9433|102|1|
|Common Release|9433|102|1|
|Legacy Debug|10359|107|1|
|Legacy Release|10359|107|1|
|Control Debug|61|0|0|
|Control Release|61|0|0|

All81focused correction/priorWilcoxon tests pass. Original unchanged tests and verifier failures remain; both required repository verifier commands exit1 at Core. Common and safe managed Legacy/control execution were invoked separately. OriginalPython67selector65PASS2FAIL; broader745-test audit545PASS192FAIL8ERROR. These are separate scopes; all raw artifacts and exact commands/exits are indexed.

Frozen compatibility in EACH configuration: **27,904exact /1,520strictnonpasses of29,424**. Ten are the earlier owner-approved Wilcoxon cases;1,510newcases have no owner waiver.724changes are capture-handle-ordinal-only cascades and remain strict nonpasses.348recorded input hashes also include those ordinals; the unchanged input line plus original/current argumentSnap reproduces both hashes exactly. AllcaseIDs/schema/order/inputfiles/originaloracles are preserved. Initial v2 adapter guard failures and the unchanged strict recorder results remain; the v3 read-only consolidation changes no raw row.

## Residual obligations and dispositions

| Obligation | Missing evidence / smallest action | Status |
|---|---|---|
|STUDENTIZED-GENERIC|Confirmed23finite generic-quadrature precision misses and nine of12 independent df1 r3/r5 integral checks fail; >120 intentionally uses infinite-df approximation. Develop and independently review an error-controlled finite-df integration/quantile algorithm; retain all original strict rows.|NUMERICAL_DESIGN_NOT_ESTABLISHED|
|LARGE-SHAPE-GAMMA|Very-large gamma shapes may exhaust bounded series and return unavailable. Derive a stable uniform large-shape method with error/convergence evidence.|NUMERICAL_DOMAIN_UNQUALIFIED|
|POWER2-STARTS|Two weighted Poisson Power2 default starts fail; fixed-alpha NB GEE Power2 auto starts and four zeroheavy independent-reference attempts remain unqualified. Independent feasible-start and safeguarded line-search design across offsets/no-intercept/sparse data.|IMPLEMENTATION_DOMAIN_POLICY_UNRESOLVED|
|DEFAULT-NB2-PRECISION|Exact Common NB2 default137 and alternate55 scientific nonpasses remain; supported tighter setting qualifies268availablemetrics. Qualify supported tolerance settings; any default termination change requires exact design/review, not snapshot changes.|DEFAULT_ACCURACY_UNQUALIFIED|
|BOUNDARY-NB-INFERENCE|Fixed-alpha NB Identity active zero-mean boundary numerical covariances match stable conditional/limit references, but normal-Wald calibration is unproved. Define and independently validate constrained/boundary inference and availability policy.|INFERENCE_OWNER_POLICY_NEEDED|
|WEIGHTED-REPORTING|Public GLM deviance/likelihood/AIC/GOF/LR reporting remains on historical unweighted row sums; fitting and coefficient dispersion use prior weights. Owner reporting-definition decision, followed by exact source/reference/interface validation.|PUBLIC_REPORT_POLICY_NEEDED|
|ZERO-WEIGHT-RIDGE|Existing n-p counts zero-weight rows; positive-ridge line acceptance omits ridge penalty and its covariance retains existing information convention. Separate weight/df and penalized-objective/inference qualification.|UNVERIFIED_MATERIAL_OPTIONS|
|IMAGE-SINGULAR|Singular/indefinite image inputs can return huge/asymmetric correlations with Converged=True; nonfinite Toeplitz parameters propagate NaNs. Owner input-domain policy; independently validate rejection or defined singular limit before correction.|INPUT_POLICY_NEEDED|
|PSM-MIXED-REFERENCE|PSMSE discrepancies were R lagged-information precision; mixed200separately stationary comparisons pass with unchanged tolerances. Use versioned certified references; continue exact general mixed inference and default-boundary contracts.|REFERENCE_QUALIFIED_PARTIAL_GENERAL_COVERAGE|
|SPC-FITS|d3(n19) rounded-table observation and default distribution-fit precision nonpasses remain. Resolve table authority/default accuracy separately; no silent source/table/default replacement.|CONVENTION_OR_DEFAULT_REVIEW|
|COX-PH|PH correlation surrogate is not survival::cox.zph. Specify and independently validate the intended PH test.|INFERENCE_UNQUALIFIED|
|OUTSIDE-SOURCE-SCOPE|Rosenbaum, Mann-Whitney exact tails, Mauchly, Anderson-Darling, DAgostino, general factor convergence, Mantel-Haenszel, large-count odds-ratio overflow remain. Consolidated future exact correction ballots using preserved v3 defects.|NOT_AUTHORIZED_IN_THIS_SOURCE_SCOPE|
|ORIGINAL-CONTRACTS|All23originalissues and13advancedcontracts remain OPEN, including alpha/default, source-oracle and interface obligations. Complete exact outstanding evidence under each authoritative requirement, then owner acceptance.|C2_UNMET_C3_UNAPPROVED|

All exact23original issues and13advanced contracts are included with their original requirements and current evidence links. Every one remains OPEN; no related passing example closes an original issue. The full original method/option inventory is retained with a correction delta and explicit semantic completeness NOT_PROVEN. No accepted58metric or original250target status was rewritten.

## B review, preservation and privacy

Independent B authenticated exact source proposals before implementation, recomputed numerical rows/errors and verified source/output/compatibility consequences. The substantive review is included; final B review/seal and exact package-scoped privacy/integrity receipts accompany it. B objections and qualifications are retained, including studentized precision, nonregular inference, public reporting and unavailable paths.

All9,237prior scientific files and54original candidate files are byte exact. Of1,983entry source files,1,973are unchanged and exactly10have authorized corrections. Eight original governance ledgers remain byte exact; OPEN1111/161/1169and16nullchartervotes persist. HEAD/branch/index unchanged, staging empty, diff--check0. GeneratedVersionAttributes and two graphics-pin observations remain unresolved at their unchanged entry bytes.

The review ZIP is a curated scientific review scope, not repository-wide publication approval. Private custody/tool/host paths in logs and metadata use mapped sanitized successors; exact modified sources and new test code remain byte authentic. The only workbook included is the authenticated deterministic synthetic reference workbook, with innerXML exposed for privacy review. No private worksheets/signing material/build caches are included. Binary hashes/MVIDs document executed provenance; DLLs are omitted and independent rebuild-identical proof is not claimed.

Restrictions remain S0_UNPROVEN;S1_UNPROVEN;S2_DENY;MayRunNative=False; formalN1/N2 not executed;04A49_NOT_AUTHORIZED. Suggested syntheticExcel and WASM routing smoke checks were not executed; no native approval is inferred.

## Review order and reproduction

1. Read this handover, `SOURCE_CHANGE_MANIFEST.json` and the actual owner authorization excerpts.
2. Inspect exact before/after sources, patches, B preimplementation decisions and failed attempt records.
3. Use `NUMERICAL_COMPARISON_INDEX.json`, included R/math scripts, fixtures, raw product/reference rows and prespecified tolerances; counts can be reproduced without product reruns.
4. Read `TEST_EXECUTION_INDEX.json`, original/current typed compatibility pairs and the recorded-input-hash audit.
5. Review original23/13/method matrices, residuals and the consolidated owner packet.
6. Run `python verify_review_package.py ARCHIVE.zip` to verify membership, CRC, every payload SHA and numerical counts. Installed R/toolchain paths in sanitized orchestration copies require local tool resolution; portable reference-generation sources and complete datasets are supplied.

The final ZIP ownSHA/size/entrycount and full outer integrity result are delivered in the external `package-outer-integrity.json` receipt and handover message. This avoids circular ZIP/self-manifest hashes. No unexecuted plan is counted as a test result.
