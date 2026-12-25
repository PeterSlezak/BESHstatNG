# Portable chart documents

Common can describe selected prepared charts, transport their geometry and decide whether a host-declared route can represent them. Core owns the calculations and prepared geometry. Common owns validation and selection. Host code owns API detection, actual chart insertion, placement, consent and cleanup.

## Prepare and bind

The managed composite test follows this path with typed Passing–Bablok and Kaplan–Meier results. The source document contains their prepared plot artifacts alongside tables and a warning.

~~~vb
Dim plan = CompositeOutputPlanner.Create("prepared-results", resultDocument, items, targetDecision)
Dim bound = ChartDocumentProjection.Prepare(plan, capabilities, renderRequest, outputExtract)
Dim restored = PortableOutputCodec.ReadChartDocument(PortableOutputCodec.WriteChartDocument(bound.Document))
Dim choice = ChartRendererSelector.SelectRenderer(restored.Charts(0), currentCapabilities, currentRequest)
~~~

Use `ChartDocumentProjection.Capture` when no worksheet plan is needed. A future analysis with already-prepared geometry can construct a `ChartDocument` directly. Construction validates and snapshots collections. `Prepare` keeps the supplied plan and associates each chart decision with the original placement using the source artifact ID. Notes, diagnostics and tables keep their placement. A planned placeholder continues to describe an unrendered placeholder even when a route is eligible.

Chart and document IDs are ordinal keys, as are the source artifact and reference IDs. A chart has one X axis and one numeric Y axis. XY charts use numeric X. Categorical charts use an ordered axis catalog whose keys bind the series' X values. Labels may repeat. Numeric axes accept linear or logarithmic scaling, optional bounds and major units, forward or reverse order, original units and a title. Explicit bounds must include all supplied data. Automatic bounds and intervals are expressed by absence. Legend membership uses an ordered list of series IDs and separate labels. A series with an empty legend label still has an entry.

A series uses detached points, straight segments or right-continuous steps. The step convention holds the previous ordinate until the new X and changes vertically there. Repeated X vertices retain their order, including a vertical segment already present in the input. A missing Y ends the stroke at that position. The series adds semantic roles, marker, dash, emphasis and color information. Observations may carry captured row and observation keys. Confidence bounds can be per point or paired lower and upper series with the same group key and coordinate sequence. Reference, centre and control-limit series have explicit roles. Captions, descriptions, labels, warnings and annotation text are inert.

An available chart needs a drawable data element somewhere in its series. A finite observation with a visible marker or nonblank point label qualifies. A connected series needs two distinct consecutive positions within one uninterrupted run. Horizontal segments and repeated-X vertical jumps qualify. A per-point interval qualifies when it spans a nonzero distance, using the observation as the endpoint on an unspecified side. Empty or whitespace-only labels, isolated unmarked and unlabeled vertices without intervals, and repeated identical vertices supply no geometry. A chart whose series provide no drawable element raises `chart.empty-geometry`.

Control limits pair by `LowerControl` and `UpperControl` roles within the same ordinal group key, including the ungrouped key. One-sided groups are valid. A group with both roles requires exactly one series per role, matching line connection and identical ordered numeric X values or category keys. Repeated positions are compared by occurrence and gaps by the existing positions. The lower limit must be at most the upper limit whenever both ordinates are present. Ambiguity, mismatched grids or inverted bounds raise `chart.invalid-interval`. The centre line remains independent.

| Prepared artifact | Mapping |
|---|---|
| Passing–Bablok | The existing scatter supplies axes, vertices, labels and styles. The typed producer attaches series roles and detached row provenance before flattening to the legacy scatter. Fit and unity lines have no observation row. A legacy v1 scatter alone cannot recover the optional typed roles or provenance. |
| Kaplan–Meier | The existing prepared artifact supplies ordered groups, exact repeated times, probabilities, confidence gaps and censor points. Common captures the existing presentation options, units and role-specific styling. Curve vertices summarize risk sets and have no unique observation row. |
| Reference-only, unavailable or other profiles | The document carries the artifact ID, reference, description, availability and reason. A reference-only item from the old document remains readable. A profile whose prepared meaning has no mapping remains explicit. |

## Frame schema

`beshstat.output.chart-document` version 1 uses one JSON frame per chart, in order. Each frame has the schema, version, `textEncoding`, document ID, zero-based index, declared count, `required` array and chart. An empty document has one frame with count zero and a null chart. As an example the header of the first frame uses `"documentId":"cAByAGUAcABhAHIAZQBkAC0AcgBlAHMAdQBsAHQAcwA="`, `"index":0` and `"count":4`. The golden frames in [the contract fixtures](../../tests/office-contracts/fixtures/chart-document/) are complete examples.

Each chart contains its identity and text, availability, axes, ordered series and legend, warnings, annotations and any result-cell dependencies. Series coordinates use aligned vectors of exact binary64 bit strings. In a numeric vector the empty string is missing. In optional text vectors the empty string is missing, while a leading plus declares present text encoded from its UTF-16 code units. A zero in the row vector means absent row identity. Structural integers are canonical signed Int32 JSON tokens. Other semantic text uses canonical little-endian UTF-16 base64. No normalization or formula interpretation occurs. Required semantics are closed tokens. This version recognizes an empty `required` array. Future optional metadata can be ignored and drops on re-encoding. Duplicate keys, runtime type hints, malformed frames, incompatible versions and unknown required semantics fail validation.

Coordinates are self-contained. A table dependency declares a table ID and one-based inclusive result-matrix rectangle. It carries no worksheet address. Worksheet planning verifies that the exact source result is associated with the existing extract and that the required cells survive the prefix. A detached worksheet choice with dependencies requires binding to the current plan. Preview and export may use the contained geometry directly. Where the source diagnostic includes a field path, the original output document continues to carry that path alongside the projected chart's warning code and message.

The existing 8 MiB codec frame and depth limits apply per frame. The document allows up to 1,024 charts, 1,024 series per chart and 100,000 points across a chart's series. Axis categories use the point limit. Large arrays are counted during managed frame validation before allocating decoded geometry. Cancellation interrupts capture, validation, codec traversal and assessment. These defensive budgets are independent of worksheet Input and Output limits, and there is no aggregate wire frame size across charts. Existing grouped transport and Office writer limits continue to apply on their original routes.

## Choose a route

| Candidate | Eligibility |
|---|---|
| Editable native | Matching current context, operation, destination and all derived chart features within renderer limits |
| Vector | Same eligibility, with vector permitted and editability optional |
| Image | Same eligibility, with images permitted and editability optional |
| Unavailable | No eligible route, invalid or unavailable report, stale context, unavailable geometry or omitted required result data |

Within a route kind the ordinal renderer ID breaks ties. The selector checks geometry, axes, labels, intervals, legend, annotations and styles. An Office native scatter implementation can declare its own size limits. A route declaration concerns fidelity for a specific operation such as preview, worksheet insertion or export. It does not substitute for workbook preflight or write consent. A host or destination change calls for fresh capabilities, planning and consent. Changing only Output reuses the already-fitted result.

`chart.renderer-selected` and `chart.renderer-unavailable` describe the route outcome. Individual assessments list missing features, unsupported operations or destinations, editability and fallback restrictions, and renderer size limits. `host.unavailable` and `chart.capabilities-stale` describe the supplied observations. `chart.scientific-unavailable`, `chart.transport-unavailable`, `chart.reference-only`, `chart.projection-unsupported` and `chart.invalid-prepared-data` describe the artifact. A reference with no known chart family uses `Unspecified`. Worksheet binding distinguishes `chart.dependency-unverified`, `chart.dependency-omitted` and `chart.extract-omitted`. Invalid documents raise `ChartContractException` with a stable code and location such as `chart.invalid-binding`, `chart.duplicate-id`, `chart.invalid-count`, `chart.log-domain`, `chart.invalid-interval`, `chart.invalid-pages`, `chart.unsupported-version` or `chart.resource-limit`.

The existing Excel renderers and options remain the available product routes. These opt-in APIs have no production renderer registration. Native Office adapters, additional fallbacks and broader chart-family coverage are later work.
