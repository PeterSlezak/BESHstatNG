# Typed output transport

The opt-in `PortableOutputCodec` transports existing Common output objects. It does
not replace `AnalysisResultDocument.ToContractSnapshot`, the Office output plans,
raw DataContract XML/JSON, or an analysis-specific inference object. Callers must
choose a profile explicitly. No runtime handler or Office command is added.

| Profile | Existing object | Version | Read result |
| --- | --- | ---: | --- |
| beshstat.plot.histogram | HistogramBinningData | 1 | Typed bins, edges, theoretical width and rule diagnostics |
| beshstat.plot.categorical-histogram | CategoricalHistogramResult | 1 | Options, identities, counts, density vectors and optional original partition |
| beshstat.plot.kaplan-meier | KaplanMeierPlotData | 1 | All ten renderer-input properties, including independent empty/missing matrices |
| beshstat.plot.spc-panel | SpcPanelPresentation | 1 | Ordered control/specification/target and other series intents, gaps and style flags |
| beshstat.plot.correspondence | CorrespondencePlotSnapshot | 1 | Completed CA/MCA display facts, axes/provenance and per-view availability |
| beshstat.plot.components | ComponentPlotSnapshot | 1 | Completed PCA display matrices, percentages, identities and biplot facts |
| beshstat.plot.violin-connections | ViolinConnectionSpec | 1 | Lossless selected connector facts; separate from preserved raw DataContract |
| beshstat.plot.paired-differences | PairedDifferencePlotData | 1 | Completed differences/source rows and full stored one-group box geometry |
| beshstat.plot.friedman | FriedmanPlotSpec | 1 | Published ranks, groups, identities and unavailable partial facts |
| beshstat.result.intervals | ConfidenceIntervalSnapshot collection | 1 | Method IDs, labels, stored endpoints/SE/alpha, diagnostics and availability |
| beshstat.result.metrics | AnalysisMetricArtifact collection | 1 | Exact stored values, names, roles and units |
| `beshstat.output.document` | `OutputDocument` | 1 | Existing ordered table, diagnostic and opaque plot-reference artifacts |
| `beshstat.plot.scatter` | `StatisticalPlotSpec` | 1 | Existing validated scatter specification |
| `beshstat.plot.mcp` | `MultipleComparisonPlotData` | 1 | Existing MCP renderer input; see the coverage matrix for sidecars |
| `beshstat.plot.normal-detrended` | `DetrendedNormalPlotSpec` | 1 | Stored residual/zero-line geometry and source permutation |
| `beshstat.plot.ks` | `KolmogorovSmirnovPlotSpec` | 1 | Stored fixed/refitted statistic, calibration, fit and series |
| `beshstat.plot.grubbs` | `GrubbsPlotSpec` | 1 | Stored result, observation provenance and scatter payload |
| `beshstat.plot.cochran` | `CochranVarianceSpec` | 1 | Stored variance inference, scale, captions and availability |

### Agreement worksheet documents

The agreement workflows use the existing typed output document and scatter
profiles. Passing–Bablok binds the recorded fit and identity lines to the two
reported coefficients and the ordered observation series. The X bounds follow
the native scaling policy. The Office renderer supplies explicit Y bounds
around the captured series. ICC transports estimates, confidence limits,
repeatability and SEM as typed table values. Unavailable limits have blank cells and a reason. A Passing–Bablok unbounded limit uses a directional status with the other finite limit retained. An ICC pole can make its interval unavailable while the ICC point, repeatability or SEM remain available. Neither workflow assigns p-value roles to these values.

The paired series retains worksheet row and column labels. Source freshness,
active range identity and write permission come from the captured workbook
lease. A detached document check can corroborate stored table and geometry
fields. The check does not refit either method.

The profile ID is independent of CLR names and assemblies. Every envelope contains
`schema`, integer `version`, and `textEncoding: "utf16le-base64"`. Unsupported
profiles/versions, missing required fields, invalid unions/shapes, duplicate keys,
`__type` hints and trailing data are rejected. Ordinary unknown metadata is ignored
for additive compatibility; its content is not retained on rewrite. This is a new
opt-in policy, not a change to any older reader's policy.

Structural JSON integers use exactly `0`, `[1-9][0-9]*`, or
`-[1-9][0-9]*`, within signed Int32 range before conversion. This applies to
versions, dimensions, counts, ordinals, indices, enum integers and numeric array
members; each field also retains its existing narrower domain/shape limits.
`1.0`, `1e0`, `-0`, near-integer fractions such as `1.0000000000000001`,
underflow aliases such as `1e-400`, and overflow are rejected. The writer already
emits this canonical grammar; valid emitted bytes do not change. Unsigned KS
seeds and typed scalar integers retain their separate canonical **string**
grammars/ranges. Scientific floating values remain bit strings.

Both managed readers (net48/net10) and the shared passive JavaScript parser
validate the original numeric lexeme for declared integer fields before a
rounded binary64 value can satisfy a shape check. A numeric spelling is associated
with its owning field/array element, not merely its name: ordinary unknown
metadata still accepts strict JSON fractions and arbitrarily large exponents,
including nested members named `version` or `rows`. That metadata is ignored
and dropped on rewrite as before. Duplicate and escaped-duplicate keys, `__type`,
wrong token types, trailing roots and the existing resource limits still reject.
Nested Grubbs scatter JSON passes through the same declared-field validation.

Semantic text uses canonical base64 of little-endian UTF-16 code units, including
empty text, controls and unmatched surrogates. No Unicode normalization occurs.
Null cells have a separate `null` tag and null data. Strings remain strings.
Booleans use a Boolean tag with canonical `true`/`false` data. Signed/unsigned
integer tags retain their original widths and invariant decimal strings.
`double` and `single` data are respectively 16 and 8 uppercase hexadecimal IEEE
bits, most significant byte first. This retains tiny probabilities, subnormals,
negative zero, infinities and NaN payload bits without invalid JSON numeric tokens.
Decimal data contains four consecutive eight-digit `Decimal.GetBits` limbs,
preserving sign and scale. The wire is a typed representation, not formatted output.

Table cells are row-major. Zero-sized dimensions remain distinct. All section
counts, result flags and p-value annotations retain their order and original
values, including duplicate or out-of-range annotations already admitted by the
existing model. Plot series and point order, labels, axis values, logarithmic flag,
availability, diagnostics and styles are retained. The full existing constructors
validate decoded objects; unavailable scatter axes are not silently replaced.
Opaque plot references remain opaque: they contain no geometry or native handles.

The public codec limits are 8,388,608 JSON characters and UTF-8 bytes, depth 32,
1,024 artifacts/series, and 100,000 aggregate cells or points. Metadata and decoded
text have additional bounded budgets in the implementation. Reads of malformed
wire throw `FormatException`; null API arguments throw `ArgumentNullException`.
Write-time unsupported values/resource excess throw `ArgumentException`. No CLR
type resolution, arbitrary polymorphism, filesystem access or statistical
calculation occurs in the codec.

```csharp
var produced = SharedAnalysisApplicationService.Run(AnalysisIds.OneWayAnova, groups);
var source = OutputDocument.FromResult(produced);
var wire = PortableOutputCodec.WriteDocument(source);
var restored = PortableOutputCodec.ReadDocument(wire);
var semantics = OutputSemanticPlanner.Create(restored, null, .05);
var metricWire = PortableOutputCodec.WriteMetrics(produced.Document.Metrics);
```

This example transports the actual presentation tables and diagnostics. Metrics,
typed detail and statistical source sidecars are not members of `OutputDocument`.
The older structural snapshot continues to describe table shape and metric
markers; it is not a lossless table-cell format. Raw DataContract JSON can lose
negative zero and uses nonstandard nonfinite tokens; those historical profiles
are preserved, not certified as this new lossless profile. Existing pinned
Violin/Friedman wire names and namespaces remain unchanged after CLR migration.

The passive WASM smoke module `portableOutputContracts.mjs` reads the new document
and basic plot payloads without loading a runtime or host. Its companion
`portableStatisticalContracts.mjs` maps the statistical profiles. JavaScript integer values
are BigInt; decimals remain tagged limbs; float bits remain available alongside
their Number projection. Consumers must retain tags/bits when forwarding values.
The managed execution tests pass emitted data into the existing semantic/layout/
Office plan adapters. These are CLR/Node contract checks, not browser, WASM runtime,
rendering, accessibility or cross-host certification. Core/Common stay
`netstandard2.0`; actual development consumers stay `net10.0`.

KS transport includes the four compensated fit parameters and their derived mean
and SD, Monte Carlo replicate count, seed/version, exceedances, uncertainty and
availability. It preserves whether the fitted result shares the root statistic.
It carries stored CDF coordinates and witnesses, never a CDF delegate or live
simulation session/cache. The trusted Common assembly can restore Core's internal
immutable snapshots; the one new internal summary constructor assigns stored
facts. The original calculating constructor remains unchanged. Grubbs transports
the ten actual observation-source fields; source error records are a separate
contract. Its nested scatter JSON uses the same explicit scatter profile and
budgets. MCP transports its existing field contract; native decision-marker
sidecars and resize/lifecycle state remain separate. Cochran captions are captured
explicitly; missing-source unavailable objects have null derived captions.

All arrays use zero-based bounds. A nonzero CLR lower bound is rejected instead
of being silently discarded. Empty dimensions and null arrays remain distinct
where the owning contract supports them. Enum values/tokens are closed to the
explicit version-one sets; they never resolve a CLR type. Maintain these wire
tokens when changing a CLR identifier in future work.

The paired decoder restores copied box facts, flags, source permutations,
whiskers, jitter coordinates and both axes. It does not sort, compute quartiles,
test the pairs or reconstruct differences. The existing box-series axis
calculation remains unchanged for existing instances; decoded instances return
their stored axis. Physical paired source rows differ from violin input
observation ordinals. Neither is guessed from the other.

The multivariate display snapshots are the missing aggregate display boundary,
not partially reconstructed fitted CA/PCA models. Individual and cumulative
percentages remain separate. MCA's legacy category/report row-label array is
retained separately from hidden individual row coordinates; it is not assigned
as individual or physical-row identity. Three-dimensional coordinates are data;
native camera/render state is excluded. Generic tables travel through the typed
document profile alongside these snapshots.

KM's mutable renderer-input model does not itself certify drawability. Missing
arrays and unequal independent matrix shapes retain the existing per-phase
consumer exceptions; no new available flag is invented. Source slots -2
(padding) and -1 (synthetic origin) remain existing geometry conventions, not
worksheet rows. SPC transport covers completed panel intent, including the
distinction between control and specification limits. It does not serialize a
fitted engine, native band/camera objects or workbook ownership.

The codec is deterministic for the same object. Hsu's existing report stopwatch
cell varies between calculations; its first fixture value and every subsequent
raw capture are retained, with exact field/bit variation receipts. No timing is
removed or normalized. Raw old profiles, prospective new fixtures, actual
producer comparisons and controlled storage/negative fixtures are separately
identified in the review.

See the machine-readable contract coverage matrix for actual producer routes,
fixtures, consumers, verified tests, missing portable representations and deferred
host work. A table round trip does not prove that its specialized scene, inference
object or source-row sidecar has a complete transport. Only the existing
`anova.oneway` and `nonparametric.kruskal-wallis` runtime IDs remain activated.
