# Post-acceptance 04A.52 visual follow-up

Bounded Option A style replacement, 27 November 2026; not a new roadmap batch
or statistical method. No 04A.53 work, owner/native/phase acceptance or release.

## Verified baseline and scope

Actual repository: `C:\Users\peter\source\repos\BESHstatNG`. Clean merged main
and 04A.52 were `9e139e1a4c9ce45caf2a9bd595bc5cf438d4bb75` on entry, including
the canonical-LF metadata correction. Created local `04A.52-style-refresh` from
that exact main, with no later owner commits or other work present. Main and
04A.49/50/51/52 refs remain unchanged; no merge/push. Root AGENTS.md and live
master-plan 04A.52 row were read. The original 226 roadmap IDs are untouched.

Changed only appearance/layout, associated fixtures/tests/oracle, Help/metadata
and this follow-up record. Core inference, FriedmanPlotSpec52 and its grouping
algorithm, typed result/serialization contracts, report builders/tables, UDF
source/export contracts and actual UI controls/dispatch remain unchanged.
Owner textual guidance supplied the style direction; no attached screenshot
was available or treated as a data source. No new theme option was added.

## Visual replacement and meaning

- Shared scene: left labels, filled dark radius-5 markers, Arial typography,
  light gray rank grid, bottom horizontal rank axis, thinner group bars and
  prominent **Critical Difference** label/ruler. White background; no significance
  shading or color-only distinctions. CD labels round for reading only.
- Mean-rank rows have a visual span from `MeanRank - CD/2` to `MeanRank + CD/2`.
  Its full width is the stored CD in mean-rank units. These are reference guides,
  **not confidence intervals, rank SEs or simultaneous CIs**. Span overlap never
  replaces stored Reject decisions or the separate maximal group representation.
- The scene display domain retains complete spans even beyond ranks 1..k, and
  keeps ticks only 1..k. No extra possible treatment ranks or jitter are implied.
  CD rulers and markers use unrounded stored values; no probabilities or CD
  are recalculated in renderers. Overlapping maximal groups remain separate;
  non-rejection is neither transitive nor equivalence.
- Single `FriedmanPublicationStyle52` policy drives SVG and Windows styling.
  The actual Windows `ApplyPrimitiveAppearance52` boundary runs against managed
  recording shapes in tests. Creation, stacking (24-point gaps), resize ownership,
  error/cancel cleanup, output-origin/table placement and both unchecked options
  remain as accepted. Both off and unavailable inference preserve prior behavior.
- Existing limits remain: portable k<=200 / 16000x12000 points; Excel initial
  drawing k<=60 / 6000x6000 points. The 200-treatment layout remains available
  portably with all identities/groups retained; native renderer unavailability
  is explicit. Native font/layout/resize behavior remains NOT_RUN.

## Actual focused Debug and independent evidence

External bounded evidence: `%TEMP%\BESHStatNG-04A52-style-refresh-20261127`.
Installed tools/cached dependencies only; VS2026/.NET 10, Core/Common netstandard2.0,
Windows net48 unchanged. Existing byte-authenticated private-config omission
target reused; no private app.config/settings or `.vs`/`.vibe` contents read/copied.
Packaging/debugger setup/signing disabled using existing supported build settings.

| Check | Actual result |
|---|---|
| Pre-edit focused wrapper | Core 123 / Common 98 / Windows 108 PASS; exit 0 |
| Final focused Debug wrapper and actual net48 host/test compile | Core 123 / Common 100 / Windows 109 PASS, **332/332**; exit 0 |
| New style tests | 2 Common culture cases + 1 Windows appearance case PASS, included above |
| Disjoint Common UDF/style/layout guards | 98 PASS / 2 inherited FAIL; exit 1 |
| Final distinct runtime/project-qualified managed IDs | **430 PASS / 2 inherited FAIL**, 432 total; repeated attempts excluded |
| Seven legacy captures | Exact 28 statistics, 252 MCP cells, 406 report cells, IEEE/type/format metadata |
| Twelve Nemenyi captures / enhanced reports | Exact 48 pairs and 72 tables / 1632 cells, including 828 Nemenyi cells |
| 22 baseline-to-successor typed inference/spec payloads | Exact source IDs, alpha/CD, ranks/order, groups/lanes/members, decisions, p-values, diagnostics, limits |
| Independent geometry oracle | **22 cases PASS**; exhaustive small-graph maximal cliques, large-case coverage/maximality, CD/spans/markers/SVG styles; exit 0 |
| Actual managed Windows recording | 3 stacked containers at (314,987), **84 primitives** exactly match portable geometry; actual font/fill/stroke styling boundary verified |
| Catalog + four generator/UDF-doc checks | PASS, all exits 0 |
| Affected metadata/catalog/Help metadata tests | 20 PASS |
| Strict MkDocs latest and v1.2.6.0 builds | PASS, both exits 0 |
| Help tests | 27 PASS / 4 inherited FAIL, 31 total; exit 1 |

Exact commands/child build arguments, exits, TRX identities, capture inputs,
comparison/oracle scripts, all SVG scenes and recording receipts are in the
private delivery. The normal focused wrapper/filter is the accepted 04A.52 one
(`Friedman`, nonparametric reference, paired-block and relevant 04A.34 guards).
New checks cover span width/centering/full visibility, left labels, marker styles,
CD labels, culture, scene bounds, actual Windows style application and unchanged
stack/fault behavior. Existing equality/adjacent-boundary/p-CD disagreement,
ties/no-information, missing blocks, duplicate labels and k=200 cases remain.
Off-screen previews of actual SVG primitives were inspected; no native screenshots.

Inherited Common failures remain FAIL with exact prior identities/messages:
`UdfPreparation38Tests.ScalarChoicesRetainTruncationAndDistinctBooleanRules`
(`Assert.IsTrue failed.`), and ANOVA `OutputLayoutPlannerTests` golden layout
(`anova-all-posthoc`: expected R33/5x6, actual R34/6x6). No repair or tolerance
change. The four inherited Help FAILs remain 272/274 exports, 268/274 exports,
13/14 pages and the missing explicit violin Checked=False designer guard.
Historical ROC/scatter and all prior preservation records remain retained.

## Documentation and canonical metadata guard

Friedman Help, implementation notes, data-selection and What's New explain the
replacement, spans/ruler, separate overlapping groups and non-equivalence.
Actual shared-scene SVGs replace the old portable illustrations; existing native
screenshots remain identified as pre-feature. Authored methods.yml describes the
style; normal generators update Common metadata, HelpContext/HelpLinks and routes.
Canonical LF source SHA-256:
`cdb0f28c062456c772ca3452dc0c4053d9aee3112c15c6583cd05c374bdf2ef1`.
All generated annotations match. Successor-blob reads, exact physical/normalized
identities and repeat read-only generator checks are authenticated in delivery.
No generator algorithm, attribute or persistent Git configuration change.

## NOT_RUN and retained gates

Manual checklist: both options off/alone/together at .05/.01; compare rulers and
row spans to the tables; mixed/overlapping groups, ties/duplicate labels; optional
box/descriptives, non-default origin, resize/repeat/fault cleanup, unavailable
inference and actual Help navigation. All native Excel/COM/UIA/RefEdit, browser/WASM,
Release, Mac/Online, installer/signing/deployment/publication checks are NOT_RUN.

`04A48_STOPPED_BY_OWNER_INCOMPLETE`; C2 UNMET; C3 UNAPPROVED/NOT_GOLDEN;
S0/S1 UNPROVEN; S2 DENY; MayRunNative=False;
N1/N2 NOT_RELEASED_NOT_EXECUTED. No campaigns, retention/cleanup action,
restricted-control reopening, scientific solver work or 04A.53 implementation.
