# Principal Coordinates Analysis (PCoA)

PCoA, also called classical metric multidimensional scaling, places objects in a coordinate system based on their pairwise dissimilarities. Choose PCA to explain variation in measured columns and interpret loadings. Choose PCoA when object dissimilarity is your starting point or when the distance metric is part of the question. With unweighted Euclidean distances, the positive PCoA axes agree with the corresponding centered PCA scores up to signs and rotations. The eigenvalues are the PCA sample-covariance eigenvalues multiplied by n−1.

## Choose input and options

- **Distance matrix**, the default, accepts a square block of unsquared, finite, nonnegative dissimilarities. Choose the exact heading layout, including both headings if the block contains a corner and a leading ID column. IDs on both axes must be unique and match in order and value type. The diagonal must be zero and the triangles must agree. The fit reports any averaging and diagonal zeroing within 10⁻¹² of the largest off-diagonal distance. Off-diagonal zeros and dissimilarities that fail the triangle inequality are allowed.
- **Raw observations** uses one row per object. Choose disjoint feature, ID, weight and group roles. Group is for display. Euclidean is the default. Manhattan adds absolute changes and maximum takes the largest absolute change. Minkowski takes a finite power p ≥ 1 and defaults to 2. Canberra sums |x−y|/(|x|+|y|), omits zero/zero terms and scales by total features divided by contributing features. Pairs without contributing features are undefined. Binary Jaccard uses nonzero as present and returns zero for two empty sets. Bray–Curtis requires nonnegative data and divides total absolute difference by the sum of both rows. A zero denominator is undefined.
- **Condensed distances** accepts one row or column of exactly n(n−1)/2 entries. Select it without headings. Use order (1,2), (1,3), …, (1,n), (2,3), …, (n−1,n), the lower triangle by columns in R.

Sample column z-scores give each raw feature the same sample scale. A constant feature makes that transformation undefined. Binary and Bray–Curtis use the original feature scale. PCoA normally requires every selected feature value. Raw listwise omission drops rows with blank features and subsets aligned IDs, weights, groups and descriptors. The summary records each excluded object once, with its input ordinal, the number of blank features and the first missing selection column. The worksheet row is shown when the source provides it. Errors and malformed values still require correction, including in an excluded row.

Case weights must be positive finite numbers. They change the ordination center, coordinates and eigenvalues. The distance definition and preprocessing use the original raw data. Multiplying all weights by the same factor scales the eigenvalues by that factor and preserves coordinates and goodness-of-fit ratios.

The default dimension count is min(2, n−1). Request a whole count from 1 through n−1, all positive axes, or the smallest count reaching a specified fraction of positive inertia, such as 0.8. The result states the requested and achieved count. A fit with one positive axis has a coordinate table and an unavailable 2D map. If requested, its cumulative inertia plot shows a single visible point.

## Interpret the report

Positive roots contribute real coordinate axes. A negative root describes a signed part of a non-Euclidean geometry. The summary includes positive inertia P, the magnitude N of negative inertia, and the magnitude of the most negative root relative to the largest positive root. The default warning ratio is 0.01 and applies to the original spectrum. Effective spectra and fitted coordinates reflect any correction.

- **Lingoes** uses a constant c in squared-distance units. It adds 2c to each off-diagonal squared dissimilarity before taking its square root.
- **Cailliez** uses a constant c in distance units. It adds c to each off-diagonal distance. Both corrections estimate c in the original unweighted geometry and apply it to off-diagonal zeros as well.

For retained positive inertia L, GOF1 is L/(P+N) and GOF2 is L/P. Positive axis shares use P. A map displays two chosen axes, and apparent closeness can change when additional axes are used. A Shepard plot compares effective distances on its horizontal axis with fitted Euclidean distances on its vertical axis. Residuals are effective minus fitted distances. The identity line marks exact reproduction.

Isolated axis signs follow a deterministic orientation. Repeated eigenvalues allow rotations within the tied subspace. The fit warns when selection splits that subspace. Compare tied solutions using distances or the Gram matrix. Supplementary vectors describe weighted Pearson correlations between descriptors and positive coordinate axes. The map multiplies each correlation by the largest absolute object coordinate on the two displayed axes. The table gives the unscaled correlations and distinguishes constant descriptors from unresolved variance. The map can display up to 24 descriptor rays with a legend. With more eligible descriptors, it keeps the objects and the full correlation table and identifies the overlay limit. Supply a smaller descriptor range to show rays.

## Worked examples

| Data | Selection and settings | Expected results |
| --- | --- | --- |
| [Raw rectangle CSV](../assets/data/pcoa/rectangle-raw.csv) | A2:B5, raw Euclidean, two axes | Roots 16 and 9 with shares 64% and 36%. Coordinate magnitudes 2 and 1.5 along the two rectangle directions. Both GOFs equal 1. |
| [Square rectangle CSV](../assets/data/pcoa/rectangle-square.csv) | A1:E5, distance, both headings | Same rectangle. An equal-unit map shows side lengths 4 and 3. |
| [Condensed rectangle CSV](../assets/data/pcoa/rectangle-condensed.csv) | A2:A7, condensed | 4, 3, 5, 5, 3, 4 gives the same rectangle. |
| [Indefinite triangle CSV](../assets/data/pcoa/indefinite-triangle.csv) | A1:D4, distance, both headings | Roots 4.5, 0, −5/6. One positive axis, GOF1 27/32, GOF2 1. |
| [Weighted line CSV](../assets/data/pcoa/weighted-line.csv) | Position A2:A4, weights B2:B4, raw | Weighted center 1.25. Coordinates −1.25, −0.25, 1.75 up to sign. Positive root 4.75. |

For the triangle, Lingoes gives c = 5/6, adds 5/3 to squared off-diagonals and gives a positive root of 16/3. Cailliez gives c = 1, effective distances 2, 4, 2 and a positive root of 8. The corrected points lie on one axis.

## Run in Excel

In Excel-DNA, open **Multivariate Analysis → Principal Coordinates Analysis (PCoA)**. On **Input**, select the contiguous data block and choose the mode, layout and roles. Use **Model** for the distance and dimension settings. Under **Output**, select tables, plots and a destination. **Validate** previews the fit summary. **Run** calculates and writes using the worksheet output allowance. After **Validate**, **Write results** can reuse the retained fit. Use **Cancel** while a calculation is active. Review changed source and destination ranges before retrying.

In the Office development pane, select **Principal Coordinates Analysis (PCoA)** in **Multivariate Analysis**. Set the input mode and layout before reading the range. For a raw weighted fit using the weighted CSV, select A2:B4, set the weight role to selection column 2 and use column 1 as the feature. Set chart and table options before running. Preview the report and confirm the worksheet destination. Expand **Optional aligned ranges** to pass separate IDs, weights and descriptors. In the retained map view, choose two distinct positive axes to update the chart.

## Worksheet formulas

All eight functions are available in Excel-DNA and in the Office development manifest with its local Custom Functions runtime. Office formulas can start that runtime without opening the task pane. Use one provider for these names in a workbook. Excel-DNA and Office register the same worksheet names, and enabling both providers can cause a name conflict.

FIT returns a transient handle that is valid only in its workbook and provider. Each running handle store retains up to 16 published results for up to 30 minutes from publication. Publishing another result at capacity evicts the oldest one. Getters such as SUMMARY and SCORES read the retained result. For an evicted, expired or foreign handle, they return `#N/A`. Only FIT can refresh the result. Point dependents at the FIT cell so they receive its replacement handle.

In Excel-DNA, the first recalculation of an unchanged FIT whose handle was evicted or expired starts the replacement automatically. A FIT cell may briefly show `#N/A` while that asynchronous calculation is pending. Wait for it to complete. If a getter still shows `#N/A`, verify the reference points to the FIT cell in the same workbook and recalculate FIT. Recalculate it after reopening a workbook or restarting the add-in.

In Office, a failed startup or one that reaches the 45-second deadline prompts a fresh initialization on the next invocation. Retry the affected FIT or one-call formula and let it finish. Cancelling or timing out an individual request after startup leaves unrelated handles available. The worker may finish a calculation already in progress internally. Excel discards the cancelled result before it can spill or publish a handle.

Unlabeled formula IDs are the one-based input-object ordinals. Heading rows are outside this count. Listwise omissions leave gaps in the ordinals. Embedded or separately supplied IDs retain their value types, including the distinction between numeric 1 and text "1". Worksheet row positions are provenance when available. They are separate from formula IDs.

With A2:B5 holding the raw rectangle, place FIT in H2. Place the other formulas in separate empty spill areas. On another sheet, qualify H2 with its sheet name.

```excel
=BESH.MULTI.PCOA_FIT(A2:B5,"raw",2,"none","euclidean")
=BESH.MULTI.PCOA_SUMMARY(H2)
=BESH.MULTI.PCOA_EIGEN(H2)
=BESH.MULTI.PCOA_SCORES(H2)
=BESH.MULTI.PCOA_MATRIX(H2,"fitted")
=BESH.MULTI.PCOA_PAIRS(H2)
=BESH.MULTI.PCOA_VECTORS(H2)
=BESH.MULTI.PCOA(A2:B5,"raw",0.8)
```

With the triangle or weighted example on separate sheets, try:

```excel
=BESH.MULTI.PCOA_FIT(A1:D4,"distance","all","lingoes",,,"both")
=BESH.MULTI.PCOA_FIT(A1:D4,"distance","all","cailliez",,,"both")
=BESH.MULTI.PCOA_FIT(A2:A4,"raw",1,,,,,,B2:B4)
```

Slovak Excel can use a semicolon argument separator and a decimal comma, such as 0,8. Function names and text option tokens are invariant.

| Argument | Options |
| --- | --- |
| FIT and one-call | `data, [inputMode], [dimensions], [correction], [metric], [standardize], [layout], [labels], [weights], [minkowskiP], [missing], [warnNegative]` |
| `inputMode` | `distance`, `raw`, `condensed` |
| `dimensions` | omitted for default, 0 or `all` for all positive axes, fixed integer, or fraction strictly between 0 and 1 |
| `metric` | `euclidean`, `manhattan`, `maximum` or `chebyshev`, `minkowski`, `canberra`, `binary` or `jaccard`, `bray-curtis` |
| `standardize`, `missing` | raw only. `TRUE` or `FALSE` for scaling, `fail` or `listwise` for blank features |
| `layout` | `none`, `columns`, `rows`, `both`. Use `none` for condensed input |
| `labels`, `weights` | separate aligned vectors without headers. Leave labels blank for embedded row IDs |
| `correction`, `warnNegative` | `none`, `lingoes`, `cailliez`. `TRUE` warns for any material negative, `FALSE` disables the warning, and a number sets the warning ratio |
| EIGEN | `handle, [stage]`, stage `effective` or `original` |
| SCORES | `handle, [axisKind], [headers]`, axis kind `positive` or `negative`, headings default to `TRUE` |
| MATRIX | `handle, matrixKind, [labels]`, kinds `original`, `effective`, `b`, `s`, `centered` (−2B), `weighted-centered` (−2S), `fitted`, `residuals` |
| VECTORS | `handle, [descriptors], [headers]`, set the external input heading flag (default `TRUE`). Omit the descriptor range for retained raw features |

For diagnostics alongside a score-only spill, use FIT and query SUMMARY or EIGEN. Malformed arguments return `#VALUE!`. Capacity refusals and unrepresentable numerical results return `#NUM!`. Unknown, expired and foreign handles return `#N/A`. Native worksheet errors propagate from formula inputs, including the handle cell. If you request an oversized getter spill, the existing handle remains available for a narrower query or a retry with a higher allowance.

The exact eigensolve allows up to 128 objects, or 48 with Cailliez, and up to 512 raw features. Individual formula projections allow up to 70,000 output cells. Office formula transport allows up to 8,388,608 packet characters. The Shepard chart is eligible for up to 5,000 plotted points. The active renderer and worksheet allowance also govern chart backing. PCoA refuses to write a partial report under a smaller worksheet allowance. The pair table remains available when the complete pair set is over the chart limit. Use a fitted or residual matrix when you need to inspect particular objects.

## References

The full signed eigensolve retains the numerical spectrum and classifies roots with scale-relative tolerances. R and Python are reference tools and are unnecessary at runtime.

- Classical scaling and distance definitions in R. [cmdscale](https://stat.ethz.ch/R-manual/R-devel/library/stats/html/cmdscale.html) · [dist](https://stat.ethz.ch/R-manual/R-devel/library/stats/html/dist.html)
- Weighted scaling, additive corrections and community distances in R. [vegan wcmdscale](https://vegandevs.github.io/vegan/reference/wcmdscale.html) · [vegan vegdist](https://vegandevs.github.io/vegan/reference/vegdist.html) · [ape pcoa](https://rdrr.io/cran/ape/man/pcoa.html)
- Python APIs for ordination and classical scaling. [scikit-bio pcoa](https://scikit.bio/docs/latest/generated/skbio.stats.ordination.pcoa.html) · [scikit-learn ClassicalMDS](https://scikit-learn.org/stable/modules/generated/sklearn.manifold.ClassicalMDS.html)
