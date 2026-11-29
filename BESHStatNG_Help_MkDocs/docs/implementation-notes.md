# Implementation notes

## Dunnett 04A.53–54

`Dunnett53` in portable Core adds isolated, deterministic common-control
finite-df mixing; existing ANOVA and distribution routines are unchanged.
Direct conditional union probabilities preserve positive tiny tails. Nested
Gauss-Kronrod integration uses standardized log radius, |Z|<=12 and
chi-square Chernoff omitted-mass bounds exp(-85) on each side. Estimated
quadrature error includes explicit truncation allowances; it is not a formal
interval proof. The critical bracket stops when integration accuracy prevents
further refinement. Work exhaustion yields whole-family unavailability.
Marginal-tail bounds allocate absolute quadrature error without over-resolving
negligible pieces. Skipped log-radius density contributes at most `1e-12`
times the marginal tail; this allowance is recorded explicitly. A finite-df
tail that underflows, or an integrated positive tail no larger than its error
allowance, is unavailable rather than reported as exact zero.

Common snapshot-bound control identities and `DunnettPrepared54` share one typed
inference result with numeric reports. Pooled df/MSE are read from the actual
already-computed ANOVA result; admitted within-group SSE/df must agree within
the explicit floating-point accumulation bound before the exact ANOVA MSE is
used. Material disagreement is diagnosed. Windows performs no statistical
recalculation. No public UDF or serialization contract is replaced. See the
[method's assumptions, domain and worked example](methods/one-way-anova.md#dunnett-multiple-comparisons-versus-a-prespecified-control-04a53).

### Dunnett simultaneous intervals and rendering (04A.55)

`DunnettPlotScene55` holds the exact report inference and immutable measured
primitives. A normalized finite affine transform includes every endpoint and
zero, supporting very small/large representable measurement units without
changing signs or intervals. Publication-style labels, restrained grid, dark
markers and non-color decision encodings remain in the portable SVG scene.
Limits/unavailable geometry are explicit; no
arbitrary truncation, independent CI calculator or jitter is used.

Windows ANOVA now adapts stored Dunnett estimates/endpoints to
`MultipleComparisonPlotData` and shares the existing `MultipleComparisonPlotExcel`
MCP pipeline with Tukey–Kramer. Actual managed recordings execute native-chart
commands for blue circles, capped custom X error bars, labels, axes, title and
zero series, plus cancellation and owned-chart cleanup. Portable geometry and its
Python oracle remain independent supported contracts, not the active Windows renderer.
Native font rendering, chart resize events and workbook/Help navigation remain
NOT_RUN, alongside browser/WASM, Mac/Online and Release.
The tested unequal-count 20-treatment case takes minutes near the declared
limit. The actual ANOVA route analyzes its immutable capture on the execution
worker when Dunnett is enabled, passing the cancellation token into numerical
checkpoints. Acquisition, lifecycle revalidation, report writes and drawing
remain on the owning UI thread. Managed worker/cancellation checks pass; the
native modeless interaction remains on the manual checklist.

The owner's Designer defines `ckDunnett`, `cmbDunnettControl` and
`btDunnettChoices`; initialization uses these instances without creating controls
or changing their layout. Dunnett starts unchecked. Its button clears identities
before input-only validation/acquisition, validates all admitted choices before
population and leaves no preselection or partial list after a fault. Expected
input faults receive a diagnostic; unexpected faults follow the existing error
reporter. Changing ranges/layout or disabling Dunnett clears choices. Run rejects
and clears stale snapshots before output. The Windows GUI requests both tables
and one available CI chart automatically; there is no plot checkbox. The public
Common `DunnettOptions54` optional plot flag still defaults to false for callers.
The accepted portable scene keeps its centered tick/zero/caption alignment.
The old public Windows vector adapter is retained as non-active compatibility
support for existing callers/tests; ANOVA no longer constructs it or attaches
its resize overlay. Standard MCP charts use ordinary Excel series/error-bar/label
resizing. Windows availability diagnostics are separate from portable scene
availability and from inference. The common pipeline owns only the newly created
chart, deleting it on creation/drawing/cancellation failure without rolling back
numeric tables or touching existing charts. Dunnett height grows for wrapped
identity labels; legacy MCP sizing/appearance stays unchanged.

Whole-column input handling captures resolved coordinates rather than passing
Excel's `B:B` display address into a cell-only A1 parser. The parser's output and
bounded-cell contracts remain unchanged. The existing physical importer bounds
whole columns using selected-column `Find` with explicit formulas/search options,
then reads through the same lossless transport and admission policies. ID/value
columns share their effective last row before physical intersection; no independent
compaction or shifted pairing occurs. Formatting-only UsedRange cannot enlarge
the read. Existing 10,000-cell acquisition/response limits remain in force and are
checked before payload acquisition. Explicit worksheet/workbook qualifiers and
escaped apostrophes are preserved. Malformed input gets a typed validation fault;
this does not change general output anchors or the scientific admission policy.

This page gives a high-level overview of *how BESHStatNG is implemented*, so you can better understand performance, numerical stability, and what is (and isn’t) inside the `.xll`.

## Design goals

- **Self-contained and lightweight.** Core statistical and numerical routines are implemented in-house (no heavy external numeric libraries), keeping the add-in small and easy to deploy.
- **Excel-native workflow.** Inputs come directly from worksheets and outputs are written back as tables and charts.
- **Deterministic results.** For the same inputs you should get the same outputs (no hidden randomness unless a method explicitly needs it).

## “No external libraries” — what that means here

BESHStatNG does **not** depend on large third-party numerical toolkits.  
It *does* use Excel-DNA for the add-in hosting, but the statistics, matrix algebra, and application logging are implemented within the project.

## Numerical building blocks used across the add-in

### Matrix algebra and linear algebra

Many methods (regression, PCA, survival models) rely on shared linear-algebra utilities, including:

- **Matrix inversion / solving systems**
  - Uses stable methods such as **Cholesky** when the matrix is symmetric positive definite.
  - Falls back to more general approaches when needed.

- **SVD (singular value decomposition)**
  - Used to handle **rank-deficient** or ill-conditioned problems and to compute **pseudo-inverses** where appropriate.
  - Also supports PCA and several regression routines.

### Iterative model fitting

For models that don’t have closed-form solutions, the add-in uses standard iterative optimizers:

- **IRLS / Newton-style iterations** for GLM-type models (with user-configurable max iterations and tolerance `ε`).
- **EM-style iterations** for Zero-Inflated Poisson (ZIP), where a Poisson count process is combined with a logistic “excess zero” process.
- **Partial likelihood iterations** for Cox proportional hazards regression, with multiple tie-handling strategies.

### Exact and small-sample calculations (when available)

Where it makes sense, BESHStatNG includes exact or small-sample methods, for example:

- Exact p-values for **Fisher’s exact test** (2×2 and also RxC)
- Exact p-values for some **rank-based tests** (when sample sizes allow)

## Output formatting pipeline

Internally, most analyses:

1. Import and validate the selected worksheet ranges.
2. Compute the test/model results.
3. Convert outputs into a set of **ResultTable** objects.
4. Write tables (and optional charts) back to Excel in a consistent layout.

## Friedman rank summaries (04A.50 development source)

Core's `Friedman.SumRanks` copies the existing accumulator of ascending,
within-block average ranks. Common's `FriedmanReportPolicy` supplies the shared
report used by managed Windows. The treatment table gains numeric **Sum Rank**
after **Mean Rank**; inference and existing UDF spill layouts are unchanged.
See the [worked tied/missing-block example](methods/friedman-test.md#worked-example-ties-and-an-excluded-block).
Core/Common retain `netstandard2.0`; Windows retains `net48`. This is portable
report support, not a released Mac or Excel Online feature. Native Excel,
browser/WASM, manual Help navigation and Release validation are **NOT_RUN**.

## Classical blocked Nemenyi (04A.51 development source)

`Friedman.Nemenyi(alpha)` consumes immutable copies of the completed rank
snapshot. The existing infinite-df normal-range evaluator supplies a direct
upper tail and inverse; legacy distribution outputs are unchanged. The full
range convention uses `s = sqrt(k*(k+1)/(12*b))`, `q = abs(D)/s` and
`CD = qcritical*s`, with signed mean-rank difference `D=(S_i-S_j)/b`.
No extra tie variance or multiplicity adjustment is applied.

The per-call q cache reuses equal contrasts without mutable global state. The
implementation caps k at 200 and cumulative quadrature evaluations at 4 million
(an individual existing evaluator invocation also has its own 4-million bound).
An unresolved/subnormal positive tail gives an explicit unavailable result,
without partial comparisons. Decisions use the strict stored CD; reported
inverse uncertainty only diagnoses near-boundary p/CD disagreements.

Common appends a separate summary and pair table through `CreateWithNemenyi`.
Legacy callers and UDF spills retain `Create`. The managed Windows report seam
is exercised with recording writers, without constructing a form or native
Excel objects. Portable Core/Common support and managed net48 tests do not
establish native, Mac/Online or WASM availability. Native/manual Help, browser/WASM
and Release validation remain **NOT_RUN**. See the
[assumptions, numerical limits and reproducible example](methods/friedman-test.md#classical-friedmannemenyi-all-pairs-inference).

## Diagram preparation and rendering (04A.52 development source)

`FriedmanReportPolicy.Prepare` returns a `FriedmanPreparation52` containing one
immutable Core inference object, its existing tables and requested plot spec.
`Create` stays the legacy/UDF route; `CreateWithNemenyi` delegates to preparation
with plots off. The GUI captures global alpha once. No Core solver, ranking,
admission or inference arithmetic changes for diagrams.

`FriedmanPlotSpec52` copies rank identities and creates maximal contiguous
non-rejection windows using stored `Reject` decisions. It verifies every
internal pair and complete coverage; an inconsistent graph is unavailable.
Overlapping groups have deterministic separate lanes, and equal coordinates
are not jittered. The version-1 DataContract retains exact numeric ranks, CD,
alpha, group memberships and a source snapshot fingerprint. Arrays are copied.

`FriedmanPlotScene52` measures shared vector primitives for Excel and SVG. It
reuses 04A.34 `BulletMeasuredGeometryCore.MapX` and
`ComparisonCoordinatesCore.OrdinalY`, extending the domain for a long CD ruler
while retaining rank ticks 1..k. SVG examples are generated from this actual
scene, not screenshots. Portable bounds are 200 treatments/16000×12000 points;
Excel initial drawings additionally require ≤60 treatments/6000×6000 points.

The **post-acceptance 04A.52 visual follow-up** changes scene layout and appearance,
leaving `FriedmanPlotSpec52`, its version-1 typed contract, source fingerprint,
group builder, Core result and all report tables unchanged. Left label lanes,
filled markers and a bottom numeric axis replace the former leaders. Mean-rank
rows have full `mean rank ± CD/2` **visual CD spans**, not confidence intervals.
Only the scene's display domain extends to include their endpoints; neither
the stored mean ranks nor rank ticks are altered. CD group bars still use the
exact maximal memberships/endpoints/lanes from the accepted spec. Overlapping
groups remain separate; non-rejection is not equivalence.

`FriedmanPublicationStyle52` supplies the single Arial/monochrome appearance
policy to SVG and Windows. The actual Windows `ApplyPrimitiveAppearance52`
boundary is exercised with managed recording shapes, including fonts, point
fills, group/span/grid stroke styles and weights. Scene/SVG snapshots and the
independent maximal-clique oracle check the new spans and unchanged science.
The renderer limits, unchecked controls, stacking/overwrite and cleanup policy
are retained; native Excel, browser/WASM and Release remain **NOT_RUN**.

`FriedmanPlotRenderer52` dispatches those scenes through
`IFriedmanPlotSurface52` only after a successful report write/overwrite choice.
The actual Excel surface uses chart-contained vector shapes and resize events,
following the 04A.34 bullet overlay convention without adding an Office.Core
reference. Owned chart containers are stacked below tables, optional box last;
rollback removes only current-run creations. Managed recordings test placement,
primitives, controls and failure cleanup; native execution is **NOT_RUN**.
The [method page](methods/friedman-test.md#critical-difference-diagram-and-mean-rank-plot-04a52)
documents rank direction, nominal alpha, ties, unavailable states and limitations.

## Performance notes

- **Large ranges:** iterative models (Cox/GLM/GEE) will naturally take longer on large datasets.
- **Stability vs speed:** decomposition-based approaches (like SVD) are used when stability matters, even if they’re slower than a naïve inverse.


## About Excel worksheet functions (and why BESHStatNG avoids them)

BESHStatNG intentionally does **not** rely on Excel’s built-in worksheet functions (e.g. `NORM.*`, `T.*`, `CHISQ.*`, `F.*`, `BETA.*`) for statistical computation. Instead it evaluates distributions using VB.NET + internal numerical routines designed for **tail stability** and reproducibility. Excel’s internal implementations are not publicly documented in detail, so the project explicitly follows **published, peer-reviewed algorithms** that are also widely used in statistical software (including R and SciPy).

> **Note on degrees of freedom in Excel:** several Excel distribution functions document that **non-integer** degrees of freedom are **truncated to an integer** (see Microsoft docs for [T.DIST](https://support.microsoft.com/en-us/office/t-dist-function-4329459f-ae91-48c2-bba8-1ead1c6c21b2), [T.INV.2T](https://support.microsoft.com/en-us/office/t-inv-2t-function-ce72ea19-ec6c-4be7-bed2-b9baf2264f17), [F.DIST](https://support.microsoft.com/en-us/office/f-dist-function-a887efdc-7c8e-46cb-a74a-f884cd29b25d), and [CHISQ.DIST](https://support.microsoft.com/en-us/office/chisq-dist-function-8486b05e-5c05-4942-a9ea-f6b341518732)).  
> BESHStatNG consistently supports **non-integer df** where the underlying mathematics allows it (e.g. Welch/Satterthwaite-style approximations).

### Standard normal quantile (inverse CDF): AS241 + Newton refinement
- **Code:** `src/BaseStat/Distributions.vb` → `NormSInv(p)`
- **Method:** Wichura’s **Algorithm AS 241** rational approximation for the initial `z`, followed by a **Newton refinement step** using `PNorm` + `DNorm`. This “high accuracy + refinement” pattern improves stability in the tails.
- **Reference (paper):**
  - Wichura (1988), *Algorithm AS 241: The Percentage Points of the Normal Distribution*  
    PDF: https://csg.sph.umich.edu/abecasis/gas_power_calculator/algorithm-as-241-the-percentage-points-of-the-normal-distribution.pdf  
    Journal page: https://academic.oup.com/jrsssc/article/37/3/477/6985522
- **Comparable functions:**
  - **R:** `dnorm/pnorm/qnorm` → https://stat.ethz.ch/R-manual/R-devel/library/stats/html/Normal.html
  - **Python (SciPy):** `scipy.stats.norm` → https://docs.scipy.org/doc/scipy/reference/generated/scipy.stats.norm.html

### Studentized range (Tukey Q): AS190 (CDF + inverse)
- **Why it matters:** Excel provides Tukey-style procedures only indirectly; it does **not** provide a native worksheet distribution for the **Studentized range (Q)** (needed for Tukey Q critical values). BESHStatNG includes it explicitly.
- **Code:** `src/BaseStat/StatFunc.vb`
  - `PRTRNG(q, V, r, iFault)` implements **AS190** (CDF / probability)
  - `QTRNG(p, V, r, iFault)` and `QTRNG0(...)` implement **AS190.1 / AS190.2** (quantiles / initial approximation)
- **Reference (paper):**
  - Lund & Lund (1983), *Algorithm AS 190: Probabilities and Upper Quantiles for the Studentized Range*  
    https://rss.onlinelibrary.wiley.com/doi/10.2307/2347300  (alt: https://www.jstor.org/stable/10.2307/2347300)
- **Comparable functions:**
  - **Python (SciPy):** `scipy.stats.studentized_range` → https://docs.scipy.org/doc/scipy/reference/generated/scipy.stats.studentized_range.html  
    Tutorial page: https://docs.scipy.org/doc/scipy/tutorial/stats/continuous_studentized_range.html

### Incomplete beta + inverse incomplete beta: continued fraction + AS109-style start + Newton
These are the numerical “engines” behind **t**, **F**, and **beta-family** distributions.
- **Code:** `src/BaseStat/Distributions.vb`
  - `RegularizedIncompleteBeta(x, a, b)` uses **log-gamma prefactor** + **continued fraction** (Lentz-style stable evaluation)
  - `InverseRegularizedIncompleteBeta(p, a, b)` uses an **AS109-style initial approximation** followed by **Newton refinement**, plus symmetry handling for stable convergence.
- **Reference (AS109 implementation notes):**
  - https://people.sc.fsu.edu/~jburkardt/c_src/asa109/asa109.html
- **Comparable functions:**
  - **R (Beta):** `dbeta/pbeta/qbeta` → https://stat.ethz.ch/R-manual/R-devel/library/stats/html/Beta.html
  - **Python (SciPy):** `scipy.stats.beta` → https://docs.scipy.org/doc/scipy/reference/generated/scipy.stats.beta.html

### Incomplete gamma (regularized) for chi-square CDF: series/continued fraction split (ASA239-style)
- **Code:** `src/BaseStat/StatFunc.vb` → `LowerIncompleteGamma(a, x)`
- **Method:** switches between **series expansion** and **continued fraction** depending on the region (`x < a+1` vs. `x ≥ a+1`) and uses log-space terms to avoid overflow/underflow.
- **Reference (ASA239 implementation notes):**
  - https://people.sc.fsu.edu/~jburkardt/c_src/asa239/asa239.html
- **Comparable functions:**
  - **R (Chi-square):** `dchisq/pchisq/qchisq` → https://stat.ethz.ch/R-manual/R-devel/library/stats/help/pchisq.html
  - **Python (SciPy):** `scipy.stats.chi2` → https://docs.scipy.org/doc/scipy/reference/generated/scipy.stats.chi2.html

### Student-t quantile (inverse CDF): Hill (1970) approximation + Newton
- **Code:** `src/BaseStat/Distributions.vb` → `T_Inv(p, df)`
- **Method:** Hill-style initial approximation (polynomial correction terms) + **Newton refinement** via `T_CDF` and `T_PDF`.
- **Reference (paper):**
  - Hill (1970), *Algorithm 396: Student’s t-Quantiles* (Communications of the ACM)  
    https://dl.acm.org/doi/10.1145/355598.355600
- **Comparable functions:**
  - **R (t):** `dt/pt/qt` → https://stat.ethz.ch/R-manual/R-devel/library/stats/html/TDist.html
  - **Python (SciPy):** `scipy.stats.t` → https://docs.scipy.org/doc/scipy/reference/generated/scipy.stats.t.html

### F distribution (built on incomplete beta)
- **Comparable functions:**
  - **R (F):** `df/pf/qf` → https://stat.ethz.ch/R-manual/R-devel/library/stats/html/Fdist.html
  - **Python (SciPy):** `scipy.stats.f` → https://docs.scipy.org/doc/scipy/reference/generated/scipy.stats.f.html


## Hsu MCB 04A.56–58

Core uses isolated one-sided common-factor quadrature and conservative critical
brackets, leaving Dunnett53 and every legacy solver unchanged. Common options
preserve prior constructor signatures and default-off behavior. The grouped
workflow admits once, calculates ANOVA once, reads its pooled MSE/df and prepares
one immutable MCB result for report/plot consumers. Its unequal-n method is the
explicit candidate gap-box partition projection documented in the method Help,
not a claim of parity with proprietary unequal-size variants. See the
[derivation, bounds and reference downloads](methods/one-way-anova.md#hsu-multiple-comparisons-with-the-best-mcb).

Designer ckHsuMcb/cmbHsuMcbBest use one named event handler; no runtime controls,
control loader or separate chart checkbox are created. Existing Dunnett control
positions are preserved; one extra row expands only the MCP group within its
existing tab. UI-thread options and immutable admitted capture enter the same
cancellable worker as Dunnett; COM/WinForms stay on the owning thread. Public
Common chart opt-in remains false by default, independently of Windows policy.

Hsu MCB automatically requests the **standard Excel MCP bound chart** on a
successful available Windows Run, with the same circles, capped horizontal
errors, point labels and zero reference as Tukey/Dunnett. Its constrained bounds
all include zero; candidate status is not ordinary interval-excludes-zero
significance. Chart-only unavailability retains tables. Common's programmatic
plot flag stays optional/default false. Native Excel, browser/WASM, Mac/Online
and Release remain NOT_RUN. The Help SVG is a portable illustration.

The two-group MCB calibration also stores a resolved conservative Student
critical bracket. Its 5e-9 relative tail allowance covers the observed high-df
rounding of the unchanged shared Student helper; fixed acceptance budgets are
unchanged. R checks use qt(alpha, df, lower.tail=FALSE), avoiding cancellation
from forming 1-alpha. All exact zero-bound attaining partitions are recorded,
including ties. No accepted shared distribution/ANOVA/Dunnett source is changed.
Portable label row bands reserve complete wrapped-line height and conservative
UTF-16 em widths; wide Latin, Unicode/surrogate, 20-row and scale cases are
checked independently. Actual native font/DPI/resize behavior remains NOT_RUN.


### 04A.59 source-to-chart contract

`nonparametric.MannWhitney.Compute` clears the new snapshot before work and publishes `MannWhitneyRankHistogram59` only at successful completion, using its existing sorted ranks and group membership. Legacy rank/U/exact/asymptotic/shift arithmetic remains unchanged. `ICategoricalHistogramData`/`ICategoricalHistogramSeries` are minimal renderer inputs without invented density/bin widths. Existing `CategoricalHistogramResult` implements this additive interface. The old public `AddChart` and new `AddRankChart` both delegate to `CategoricalHistogramExcel.Render`; comparative-vertical commands, palette, gap 30, overlap 100 and symmetric percentage axes are shared. `MannWhitneyRankSvg59` is portable illustration support only. No UDF/export shape changes or native execution claim.


### 04A.60 numerical contract

`parametric.CochranC60` computes one immutable equal-replication upper-tail family result with original group IDs, variances/shares, all maximum identities, strict decision, separate tail/critical exact-disjoint versus conservative calibration and captured full-sample variance. `CochranCPreparation60` maps the existing admitted `AssumptionReportInput` to ordinal stable IDs matching the ANOVA context. Counts/IDs are validated; no second importer/admission or old enum/schema/UDF change. Existing `variance()` and every legacy solver are unchanged. The Cochran-local helper accumulates exact binary64 sufficient statistics as framework BigInteger integers in units of 2^-1074, compares equal-n variance numerators exactly, and rounds the rational variance once to binary64 (nearest, ties to even). Row/group permutations and distinct-multiset exact ties therefore retain coherent maximum/share/flag identities. Distinct maxima that round to the same stored variance are explicitly unavailable, rather than called ties. The beta calibration design/tolerances are unchanged; nonfinite inverse residuals are explicitly rejected. Existing direct lower-beta at the stable complement and inverse-beta symmetry supply direct upper-tail calibration. Numerical diagnostics are computational checks, not formal interval proofs. Independent base-R beta/F references, Python Fraction and n=3 Dirichlet identities are the precision evidence; simulation is a coarse check only.


### 04A.61 source-to-report-to-chart crosswalk

`AssumptionReportOptions` and `AnovaGroupedWorkflowOptions` gain explicit `CochranCOptions61` overloads, keeping all old constructor signatures and `HomogeneityMethods.All=15`. `AssumptionReportPolicy.Build` / `AnovaWorkflowPolicy.RunGrouped` prepare one `CochranCPrepared61` from the original immutable admitted input. Ineligible C never removes other valid analysis tables. `CochranCReport61` stores numeric summary/group cells and p-bound formatting; `CochranVarianceSpec61.Source` is that identical result. Original squared-unit group variance, full-sample variance and Ccrit×raw variance sum are carried once; Windows performs no statistical recomputation. `CochranVarianceExcel61.Render` uses a standard marker-only Excel line/category series and two horizontal line series, plus identified maximum/flag markers. Portable SVG uses the same source values. No bars or custom vector surface in Windows.

Designer `ckCochranC` is off and enabled only for standalone homogeneity / independent ANOVA. The former MW histogram checkbox is removed; every eligible Windows MW GUI run requests the same rank payload automatically. All other controls and resources are retained, with homogeneity group width extended to fit the additive checkbox. Actual legacy MW and standalone homogeneity Run delegate approval/write/box/draw sequencing to `OptionalChartOutput61`; ANOVA uses its accepted shared writer/transaction. `WindowsMannWhitney59.Prepare` exposes the actual managed MW report producer for exact cell/type/format comparisons with plot off/on. Both full/bounded MW inputs now use `WindowsInputRanges55` and the accepted selected-column Find/physical-row import seam, preserving other consumers and limits. All native/platform/release checks remain NOT_RUN; software evidence is managed only. Historical 04A.48 remains stopped incomplete, with no discharge or scientific-golden claim.


Every MW GUI run and selected standalone Cochran route uses an operation-owned `OptionalChartInputGuard61` established before acquisition. It rejects reentry and source/selection/UI option changes, including around progress events. `FreezeInput` detaches only finalized source observations; an independent output-only `WindowsDocumentLifecycle` retains explicit destination identity/retirement checks through consent/write/box/chart and observes the actual newly created target. Destination creation uses the captured workbook/context, not an arbitrary active workbook. Own writes/focus changes cannot invalidate the frozen source. There is no Cancel button on these synchronous routes, and no claim of interrupting synchronous COM: close/disposal/staleness is detected at reachable boundaries. Chart-only drawing faults produce a distinct notice after successful numeric writing. No new chart means no unnecessary report-bottom read. Internal programmatic MW no-plot and Cochran default-off remain available; there is no GUI MW chart-off setting. Independent wide MW samples retain their separate selected sheet/workbook contexts and row spans; metadata-only selected-column Find bounding and the existing `InputAcquisitionBudget` validate both rectangles/combined 10,000-cell limit before either value read. Actual values still use `ExcelGroupedRangeReader55` / `ExcelDnaDataImporter`; the accepted ANOVA/Dunnett/Hsu reader/parser is unchanged. The Cochran result carries a SHA-256 fingerprint of admitted IDs/labels/exact binary64 values; it is explicitly not a fabricated physical workbook identity.


### 04A.59–61 correction: series API and single-result routing

The owner reported Excel HRESULT 0x800A03EC during categorical `AddColumnSeries`, after successful MW calculation. The delivered late-bound code requested index `Count-1` (zero after first creation), masked by an inaccurate zero-based fake. The correction uses the exact object returned by [`SeriesCollection.NewSeries`](https://learn.microsoft.com/en-us/office/vba/api/excel.seriescollection.newseries); Excel collections are [one-based](https://learn.microsoft.com/en-us/office/vba/api/excel.series(object)). The managed strict fake returns that Series, rejects Item(0), models deletion, and exercises the actual shared `Render` for every original mode and MW rank payload. It reproduces the original indexing exception without executing Excel. Native owner corrective retest is NOT_RUN; no claim of native verification follows these tests.

`AnovaWorkflowPolicy.RunGrouped` validates Cochran eligibility before dispatch, then prepares once in the successful detail branch. Standalone `AssumptionReportPolicy.Build` likewise prepares once. Internal per-invocation delegates measure counts without a global counter or public ABI change. Both consumers reuse the same typed result for report/plot. The owner-observed failure does not imply a rank/U/shift calculation defect; all original MW arithmetic remains unchanged.


### Shared categorical data initialization correction v5 — 29 November 2026

Following the owner's unsuccessful v3 retest, the deferred redraw approach was reverted to reviewed C1–C5 v2 before this change. The shared ordinary/Mann–Whitney renderer now creates the final chart type, clears auto-created series on that newly owned chart, and retains each `NewSeries` return object. It assigns every series' numeric Values before assigning the complete common numeric XValues arrays. Names, fill/border settings and chart/axis formatting follow successful readback verification. Both series are checked again after formatting; ordinary inline Refresh remains. No deferred redraw is used.

Verification checks owned identity/order, series/point counts, type, primary axis group, and complete numeric category/value arrays, including zeros and half-integer midranks. Numeric SAFEARRAY lower bounds and row/column containers may differ; scalars, placeholders, missing/truncated/coerced data and formatting invalidation fail chart-only creation. Valid statistical tables remain. The existing comparative vertical appearance, opposite signs, absolute percent labels, symmetric scale, overlap 100, gap/defaults and 24-point placement remain.

Optional owner diagnostics: set process environment variable `BESHSTAT_CATEGORICAL_TRACE=1` before starting the owner's Excel session to record bounded binding stages through the existing diagnostic logger. Records contain only series order/count, getter data types/ranks/lengths, match/placeholder flags, chart type/axis group and phase/failure. They omit measurements, ranks, labels, formulas, workbook names and range addresses. Without that setting, only safe failure metadata is logged. Getter-shape failures are reported explicitly. Remove the setting after the retest.

Microsoft documents numeric constant arrays for [Values](https://learn.microsoft.com/en-us/office/vba/api/excel.series.values) and [XValues](https://learn.microsoft.com/en-us/office/vba/api/excel.series.xvalues), and the typed [Series properties](https://learn.microsoft.com/en-us/dotnet/api/microsoft.office.interop.excel.series?view=excel-pia). These APIs do not guarantee that assignment order cures native visibility. Managed ordering/readback tests are contract evidence, not painted pixels. Native visibility is NOT_VERIFIED; Excel/COM/UIA/RefEdit execution remains NOT_RUN by Codex, MayRunNative=False. The actual first-series Formula/XValues in the owner's workbook have not been read back by Codex.

Owner retest: rebuild/load the exact corrected commit's XLL; repeat Eggs/Milk and q/c with box off/on, then standalone Categorical Histogram comparative vertical. Bars and labels must appear immediately after Compute returns without opening Select Data. If still blank, retain safe stage diagnostics and Excel build/bitness; optionally compare first/second series Edit categories/values or selected-series formula bars before and after the triggering action. No workbook or raw values are needed. Valid readbacks with a blank chart mean native visibility remains unresolved.
