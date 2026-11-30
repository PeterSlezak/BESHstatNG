# 04A.77 — direct consumption of portable contracts

30 November 2026. Standalone owner-authorized batch on `04A.77`, based on verified main `5085a6caa634b03d06ea47d02e240293351b6be6`. All seven required reviewed ancestors were present. Root and nested-instruction discovery, clean index/status, worktrees, refs and Revision 2.31 Section D/detailed 77 scope were checked before branching. The owner master plan remains unchanged. No other batch is implemented.

## Scope and count

The actual six Debug compiler inputs were reconstructed with installed SDK Roslyn VB, including options, symbols, implicit VB SDK references, generated/linked sources and inactive/conditional physical-file inventories. Both baseline and final compilations have zero semantic errors. The fixed denominator counts authored Function/Sub declarations, each overload once; there are no authored Declare statements in the Windows denominator. Generated declarations, constructors/operators, properties/accessors, delegates and lambdas are separate.

| Authored production Function/Sub declarations | Before | After | Reduction |
|---|---:|---:|---:|
| Windows | 3,000 | 2,780 | 220 (7.3333%) |
| Core | 3,380 | 3,380 | 0 |
| Excel.Common | 1,472 | 1,472 | 0 |
| Combined | 7,852 | 7,632 | 220 (2.8018%) |

Also removed: the identical read/write `AppGlobals.gLogger` property and its two accessors; seven empty facade types and five private constructors; three whole files (`CumulativeDistributionPlot.vb`, `DumbbellPlot.vb`, `SankeyPlot.vb`). Windows constructors are 157→152, properties 970→969, explicit accessors 98→96. Operators 0, delegates 2, lambdas 447 and generated Function/Sub declarations 66 remain unchanged. No authored production callable was added or moved to another assembly. The only Core change grants the existing legacy test assembly access to Friend owners, without making them public.

All 1,348 original forwarding-looking overload/accessor candidates reconcile: 222 removed (220 Function/Sub overloads plus two accessors), 772 required adapters, 345 Excel/public boundaries, nine test-required contracts, zero unresolved. The final rescan introduces no new forwarding candidate. Seven remaining strictly pure SPC forwards are explicitly test-required: `IsAttributeChart`, `IsSubgroupChart`, `IsTimeWeightedChart`, `ChartCanUseSpecificationLines`, `ParseRuleKind`, `ParseRuleSide`, `ParseRuleScope`. Their historical source pins are unchanged. Stateful `PolarPlot.Compute` and the tested closed-generic MMRM native-DTO description specialization also remain. Read-only host settings projections retain their narrower mutation/ByRef contract.

The complete host routine census, per-overload assembly-qualified candidate ledger, original bodies/signatures/chains, caller migration map, test coverage map, retained reasons, counts and reproducible scanner are delivered privately under `.beshstat-review/04A77/run-20261130/`. The public CLR deletions are intentional internal Windows route changes; no search of every third-party CLR consumer is claimed.

## Implementation and ownership

The Matrix checkpoint is commit `7ecfeae40cd3e2321c510883065638ec5cb1894c`: 43 verified forwards removed, retaining six result/host adapters and seven local helpers. Arithmetic, factorization, decomposition and statistics calls now use their actual existing Core owners. Generic ranks, named argument ordinals, optional ByRef defaults/copy-back, mutation and error behavior are preserved.

The remaining sweep covers graphics preparation, row/array utilities, regression/GEE report composition, input/options/result policies and UDF helpers. Qualified direct calls preserve overloads and argument order. There are 629 actual rewritten expression sites: 398 production and 231 test sites. The compiler records 633 migrated references because four logger property sites have both property and accessor records. Two reviewed List-to-IEnumerable report substitutions preserve the same object/Nothing and standard widening conversion at ten sites.

Tests retain fixtures, method identities, substantive assertions, exceptions, aliases, culture cases and tolerances. Expected-side facade/Core comparisons use independent literal or formula expectations rather than comparing the same owner call twice. Ninety-three fidelity edits cover 17 test files; three structural DataRow identities map to actual remaining shipping consumers. Ten new Matrix contract tests were first run against the original facade. No tests are deleted, ignored or retired.

Independent cumulative semantic verification passes: 633 intended targets, 36,135 unaffected edited-file references, 10,114 unchanged scopes, and exact total-reference reconciliation. Property/constructor references and original UTF-16 spans are included. The scanner's reference universe is methods/properties/constructors in the three production assemblies; external/field/type/reflection/string contexts have separate bounded dependency review. All 58 removed-forward owner types and 18 retained type initializers were reviewed using source and reflection-only IL, with no unresolved initialization contract. No host initializer was executed for that review.

## Verification

Installed .NET SDK 10.0.404 and VS2026 Developer PowerShell were used, Debug/NoRestore only. Actual Core/Common netstandard2.0, Windows/legacy net48 and both portable test assemblies compiled. OfficeAddin and WasmSmoke managed `Compile` targets also passed offline; no browser/WASM launch occurred. Frameworks, namespaces, assembly names, Ribbon/resources, acquisition and chart lifecycle contracts remain unchanged.

The wrapper was `scripts/verify-beshstatng.ps1 -Configuration Debug -NoRestore -Legacy -VisualStudio 2026 -TestFilter <frozen filter> -ResultsDirectory <run-local results>`, with the authenticated prior C14 omission and packaging/debugger/signing/postbuild exclusions. Exact commands, full filters, target arguments, exits, timing and TRX are retained. Wrapper fail-fast failures remain recorded; remaining suites ran separately with the same settings. The original Matrix pilot test-build ambiguity introduced by test-only Friend access was corrected by explicit qualification and rerun successfully.

| Final unique runtime-qualified cases, excluding overlapping reruns | PASS | FAIL |
|---|---:|---:|
| Core / net10.0 | 514 | 1 |
| Common / net10.0 | 908 | 40 |
| Legacy / net48 | 1,489 | 42 |
| Total | 2,911 | 83 |

All 2,994 baseline/final case identities, outcomes and failure messages match exactly. The important 595-case previous selection passes before and after (Core 127, Common 82, legacy 386), and is a subset, not 595 additional passes. The frozen 2,795-case impact selection retains exactly 2,712 passes/83 failures. Matrix final selection is 339 passes (Core 140, Common 34, legacy 165). Some Nothing/empty-string DataRows share MSTest display/IDs; distinct raw execution witnesses and display-occurrence identities preserve both without adding reruns. Unexecuted historical failures are not asserted reproduced.

Seventeen original managed fixtures match exactly: 508 scalar cells, types/order/arrays and binary64 values, including histogram/overlay/violin geometry. Independent installed Python stdlib/Fraction Matrix references and the existing Gaussian fixture formula pass under the unchanged budgets. These are compatibility checks, not new scientific golden baselines.

All 274 attributed Excel exports retain exact names, attributes, parameters/defaults, shape and metadata. Both protected two-argument histogram CLR delegates and both three-argument exports remain. Ribbon IDs/callbacks and canonical method metadata are unchanged. Catalog/generator/Windows Help/routes/UDF-doc checks pass; Node resolver 71/71; strict latest and versioned MkDocs builds pass. Help has 53 passes and the same four exact baseline failures: 272 vs 274, 268 vs 274, 13 vs 14, and missing explicit violin `Checked=False`. No guard was removed or weakened. Canonical LF/no-BOM/no-final-newline bytes and all five generated checksum occurrences across four outputs match physical/index/committed identity.

Preliminary review-tool diagnostics for four generated AssemblyInfo files were overwritten during verifier development; the retrospective verification-history note states that limitation explicitly. Actual final PASS reruns are retained. Exact baseline hash reconstruction proves the generated changes are only the Matrix commit informational revision and, in two files, one CodeDOM runtime-version comment. Authored source and actual test/build receipts remain preserved.

## Owner review and limits

Private delivery: `delivery/BESHStatNG_04A77_private_review.zip`, `FEATURE_REPORT.md` and external `archive-integrity.json` under the run directory. Manifest/member/SHA/size/CRC checks, exact pre/postimages and modes/blob IDs, per-commit/cumulative diffs, tested/physical/committed source identities, preserved refs/owner bytes and reproducible evidence are included.

Native Excel/COM/UIA/RefEdit/F5/debugger/browser/WASM execution, Release, restore/install, signing, packaging, publishing, deployment, merge and push are NOT_RUN. Owner checks remain: representative GUI analyses and linear-algebra-heavy regression/GEE/MMRM/PCA models; UDF values/errors/defaults/spills; paired missing/swapped/whole-vs-bounded inputs; ordinary/categorical pretty/raw bins and overlays; MW/KS/Q-Q/Grubbs/forest/paired chart-first visibility, positioning and cleanup; nondefault output, overwrite decline/fault/retry and Help. Managed recorders establish commands and ownership, not native pixels.

04A.48 remains STOPPED_BY_OWNER_INCOMPLETE; P=NO, N1=NO GO, N2=NO, C2 UNMET, C3 UNAPPROVED/NOT_GOLDEN, S0/S1 UNPROVEN, S2 DENY, MayRunNative=False, N1/N2 NOT_RELEASED_NOT_EXECUTED. No Campaign 15, historical census replay, new historical golden or formal phase/scientific acceptance. Stop for owner software review; do not merge or begin 78.
