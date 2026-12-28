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
| Prepared XY curves | A typed plot carries one chart-document frame with matching document, plot and chart identities. The frame holds the full numeric geometry, including observation provenance, steps, separate reference or fitted lines, and explicit unavailable states. Optional report tables can have a smaller or sparser grid. |
| Normality KS | The stored normality result supplies empirical and theoretical values and the retained discrepancy segments. Projection requires no additional simulation. |
| Reference-only, unavailable or other profiles | The document carries the artifact ID, reference, description, availability and reason. A reference-only item from the old document remains readable. A profile whose prepared meaning has no mapping remains explicit. |

## Frame schema

`beshstat.output.chart-document` version 1 uses one JSON frame per chart, in order. Each frame has the schema, version, `textEncoding`, document ID, zero-based index, declared count, `required` array and chart. An empty document has one frame with count zero and a null chart. As an example the header of the first frame uses `"documentId":"cAByAGUAcABhAHIAZQBkAC0AcgBlAHMAdQBsAHQAcwA="`, `"index":0` and `"count":4`. The golden frames in [the contract fixtures](../../tests/office-contracts/fixtures/chart-document/) are complete examples.

Each chart contains its identity and text, availability, axes, ordered series and legend, warnings, annotations and any result-cell dependencies. Series coordinates use aligned vectors of exact binary64 bit strings. In a numeric vector the empty string is missing. In optional text vectors the empty string is missing, while a leading plus declares present text encoded from its UTF-16 code units. A zero in the row vector means absent row identity. Structural integers are canonical signed Int32 JSON tokens. Other semantic text uses canonical little-endian UTF-16 base64. No normalization or formula interpretation occurs. Required semantics are closed tokens. The empty `required` array identifies the established semantics. The
`distribution-geometry` feature is required for interval bars, category
columns, closed polygons, group-position axes and diamond markers. Existing
readers reject those frames before interpreting coordinates. Established frames
keep their existing bytes. Future optional metadata can be ignored and drops on re-encoding. Duplicate keys, runtime type hints, malformed frames, incompatible versions and unknown required semantics fail validation.

Coordinates are self-contained. A table dependency declares a table ID and one-based inclusive result-matrix rectangle. It carries no worksheet address. Worksheet planning verifies that the exact source result is associated with the existing extract and that the required cells survive the prefix. A detached worksheet choice with dependencies requires binding to the current plan. Preview and export may use the contained geometry directly. Where the source diagnostic includes a field path, the original output document continues to carry that path alongside the projected chart's warning code and message.

The existing 8 MiB codec frame and depth limits apply per frame. The document allows up to 1,024 charts, 1,024 series per chart and 100,000 points across a chart's series. Axis categories use the point limit. Large arrays are counted during managed frame validation before allocating decoded geometry. Cancellation interrupts capture, validation, codec traversal and assessment. These defensive budgets are independent of worksheet Input and Output limits, and there is no aggregate wire frame size across charts. Existing grouped transport and Office writer limits continue to apply on their original routes.

## Choose a route

A self-contained prepared XY or KS artifact can be considered after an optional table is shortened, subject to the remaining helper allowance and image permission.

| Candidate | Eligibility |
|---|---|
| Editable native | Matching current context, operation, destination and all derived chart features within renderer limits |
| Vector | Same eligibility, with vector permitted and editability optional |
| Image | Same eligibility, with images permitted and editability optional |
| Unavailable | No eligible route, invalid or unavailable report, stale context, unavailable geometry or omitted required result data |

Within a route kind the ordinal renderer ID breaks ties. The selector checks geometry, axes, labels, intervals, legend, annotations and styles. An Office native scatter implementation can declare its own size limits. A route declaration concerns fidelity for a specific operation such as preview, worksheet insertion or export. It does not substitute for workbook preflight or write consent. A host or destination change calls for fresh capabilities, planning and consent. Changing only Output reuses the already-fitted result.

`chart.renderer-selected` and `chart.renderer-unavailable` describe the route outcome. Individual assessments list missing features, unsupported operations or destinations, editability and fallback restrictions, and renderer size limits. `host.unavailable` and `chart.capabilities-stale` describe the supplied observations. `chart.scientific-unavailable`, `chart.transport-unavailable`, `chart.reference-only`, `chart.projection-unsupported` and `chart.invalid-prepared-data` describe the artifact. A reference with no known chart family uses `Unspecified`. Worksheet binding distinguishes `chart.dependency-unverified`, `chart.dependency-omitted` and `chart.extract-omitted`. Invalid documents raise `ChartContractException` with a stable code and location such as `chart.invalid-binding`, `chart.duplicate-id`, `chart.invalid-count`, `chart.log-domain`, `chart.invalid-interval`, `chart.invalid-pages`, `chart.unsupported-version` or `chart.resource-limit`.

## Office publication

Passing–Bablok retains its typed observation, fit and unity roles before legacy
table serialization. Kaplan–Meier comes from the existing typed survival payload
on the worker result. The pane captures the retained output, binds the chart to
the composite placement and worksheet prefix, and uses Common to select a route.
The worksheet target probe checks ExcelApi 1.7 for range setters and formatting,
1.9 for drawing inspection and PNG shapes, and 1.15 for XY readback and range link
verification. Optional members are checked on the actual worksheet or chart
object when it becomes available. The manifest minimum is unchanged.

The native adapter uses actual worksheet ranges for the XY series, starting
from the chosen worksheet. It writes the approved helper block before creating
the new chart, then removes any inferred seed series and binds the prepared
series. Kaplan–Meier gaps split into separate straight XY runs. The adapter
retains pre/post-step vertices and repeated times, inserts corners for implicit
steps, and uses one legend entry per group. The public Chart object has no
documented alt-text property. The chart description is readable in the helper
block. The existing Office writer checks occupancy, placement, source and
consent and reads back the series links. A stale route requires a fresh plan.

The Office planner associates each decision with its ordered composite artifact.
Eligible legacy chart adapters still contribute previews to the same placement.
The table prefix takes priority. Native backing ranges consume a shared
remaining allowance in document order. The writer computes the full rectangle
from the actual bound runs and verifies the planned dimensions. A series that
can link to a verified retained table requires no extra positions. Before
consent a local rejection carries the artifact ID to managed code. Affected
routes may be downgraded or omitted, then the writer inspects a new intent
covering the revised set of tables, drawings and helper ranges. Current and
new worksheet transactions use the same ordering and limits.

On chart-bearing mixed writes the writer verifies the tables first, then
publishes and verifies drawings in order. Its recovery record ties each
attempt to the pinned document and sheet, the expected name and geometry,
any confirmed drawing ID, the exact helper range and the last mutation phase.
A created drawing is identified by its recorded ID independent of its current
name. Cleanup requires agreement with the name, original geometry, links and
observed formatting. After deletion the writer reloads the drawing inventory,
sheet and helper cells before clearing the exact block. It preserves any
changes, including formulas that return the expected value. Unconfirmed
allocation or cleanup retains affected data and reports an interrupted write.
Previously verified siblings and tables are outside that artifact’s recovery.

The passive SVG renderer also handles categorical keys, numeric scaling,
intervals, labels and gaps for bounded portable documents. The pane uses
SVG directly and the worksheet image adapter rasterizes locally to PNG only
with explicit permission. ImageCoercion 1.2 SVG insertion lacks Excel for the
web support. A rejected or unavailable chart can leave the retained tables as
the only worksheet output. Export and additional chart families are out of
scope for this implementation.


## Shared vector layout

Portable chart frames continue to carry prepared data and identity. The managed and independent readers use the same v1 contract, including the existing `distribution-geometry` feature. The layout is generated locally after validation. Reference-only documents remain readable.

`ChartVectorGeometry.Runs` supplies Office linked XY and the vector renderer with the same ordered path runs. A missing ordinate terminates a run. Repeated X, true zero, explicit corners and source-point ordinals survive. An implicit right-continuous corner has no source-point ordinal. The renderer draws markers and intervals from the original observations. ECDF, survival, cumulative incidence and confidence limits keep their producer conventions. Leaders and interval caps use directed connectors. A cubic connector has two finite explicit controls and exact endpoints. SVG can express it directly without flattening. Prepared scientific steps always use straight segments.

Prepared box bodies and violin outlines use the same run traversal as open strokes. The existing contract requires an explicitly closed ring without missing vertices. Each series is painted and clipped independently in its original stacking order. The vector renderer uses the nonzero fill rule. Repeated or collinear vertices retain their order. A collapsed box retains its stroke and has no invented area. Self-intersections use the same winding rule, without automatic repair. The validated data-space points remain available for inspection.

`ChartVectorAxis` maps original units to each directed plotting interval, including reversed and logarithmic axes. The host sets the margins, swaps screen coordinates for horizontal histograms and uses one rectangular mark clip. Marks outside the rectangle are clipped as paths. A requested viewport uses a uniform centered scale. SVG coordinates round to 0.001 drawing units and the viewport transform to 0.000001. Displayed decimal commas affect tick text only.

`ChartLabelPlacement` uses stable series and point IDs, host-provided sizes, permitted regions and deterministic candidates in semantic order. CDF callouts and visible point labels reserve their original anchors. The CDF renderer also supplies projected strokes, intervals and marker footprints from the actual mark pass. Common clips these obstacles against the mark viewport and tests each segment against the padded panel. Large diagonal marks leave the free space on either side available. The search uses bounded candidates around the anchor and across the plot, preserves displayed order and can retry with narrower wrapping at the original font size.

CDF leaders use oblique, short dotted strokes with stable label bindings. The layout favors close panels with fewer crossings, rejects long near-parallel overlaps and keeps leaders clear of other panels. Leaders are drawn under the scientific marks to keep the curve visible at a crossing. A swatch and the full caption identify each group. Legends share the bounds and collision pass and have separate aligned slots below axes. Long entries wrap to additional lines and retain their literal captions, including duplicate captions. The Office renderer estimates Arial widths conservatively per grapheme, with extra allowance for wide characters. It uses 14-unit callout and 13-unit legend text with 17-unit line spacing. If the required labels do not fit, the pane gives a localized notice and retains the available tables. Preview and worksheet PNG consume this same layout, while the actual canvas is bounded independently.

The ordinary drawing allowance is 5,000 prepared points. Violin retains the 10,000-point, 24-group and 160-series allowance. The Office renderer also bounds required label count, candidate rounds, SVG bytes, and raster dimensions. The rasterizer admits the fixed SVG tags and attributes it uses, including an explicit cubic connector, nonzero polygon fill and preserved text whitespace. Worksheet publishing follows the existing capability, dependency and consent checks.

## Prepared distributions

A numeric histogram series carries two exact X edges per prepared bin and
its display height on both vertices. Adjacent edges, shared group grids and
mirrored signs are validated. Stacked densities also carry the previous
group's cumulative height. A discrete frequency series binds each count to
the keyed category catalog in order. Closed polygon runs carry the original
filled boundaries. Box summaries use separate series for the observed whisker
stems and caps, median, mean and outliers. A group-position axis places the
ordered label catalog at integer centers.

The Office renderer permits equally spaced bins in a linked column or bar
chart. It verifies the category and value sources after binding. Unequal widths,
overlays sharing a numeric axis and closed filled profiles require the SVG
route. Worksheet PNG publication uses the existing permission and placement
checks. If chart ownership is uncertain after mutation, keep the drawing and
its linked helper cells. The writer accounts for one shared rectangle per
column chart, including the category column, series columns and description.

## Principal component analysis

The retained component, score and loading tables drive the Office PCA plots. The score and loading series use disconnected numeric XY coordinates. Each point carries a stable source key and literal provenance for its retained worksheet row or variable column. The native renderer binds coordinate ranges and writes the associated provenance in the charged helper rectangle. The full prepared spectrum supplies the component numbers and explained percentages for the scree plot.

Changing the two displayed components projects the retained scores and coefficients. When a selected axis exceeds the resolved numerical rank, the tables and prepared spectrum remain available. The worksheet planner assigns allowance to report tables before chart helpers. SVG preview, permitted PNG publication and editable-only publication use the existing capability and dependency checks.
