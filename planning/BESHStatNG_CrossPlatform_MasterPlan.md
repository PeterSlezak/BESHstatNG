# BESHStatNG cross-platform master plan

**Phase 08 underway · 190 of 240 batches accepted (79.2%) · 48 planned · 2 historical closures**

[Progress](#progress) · [Phase 07](#phase-07) · [Next work](#next-work) · [Planned batches](#planned-batches) · [Delivery checks](#delivery-checks) · [Earlier batches](#earlier-batches)

The goal is to bring BESHStatNG analyses to Excel on Windows, the web and Mac while keeping one statistical implementation. Windows Excel-DNA is the supported product. The private 08.07 Office.js candidate has 68 runnable analysis IDs, 128 typed Run registrations and zero review-only methods. Factor Analysis and Discriminant Analysis each offer optional input review. The native inventory has 274 worksheet exports, 1,006 argument identities and 81 Help topics. Deployment and live cross-platform qualification remain ahead.

## Progress

Each numbered batch counts once, regardless of effort. **50** entries fall outside the accepted total. Of these, **48** are planned batches including pending 08.07, and **2** are historical closures. Maintenance corrections and extensions stay with their original batches.

| Phase | Scope | Accepted | Pending or planned | Closed without a pass |
|---|---|---:|---:|---:|
| 00 | Architecture and compatibility | 8/8 | 0 | 0 |
| 01 | Spreadsheet input | 11/11 | 0 | 0 |
| 02 | Result documents and output | 8/8 | 0 | 0 |
| 03 | Shared services and lifecycle | 6/6 | 0 | 0 |
| 04 | Office task pane and ribbon | 7/7 | 0 | 0 |
| 04A | Windows migration and enhancements | 86/88 | 0 | 2 |
| 05 | Statistical workflows | 31/31 | 0 | 0 |
| 06 | Regression and categorical models | 11/11 | 0 | 0 |
| 07 | Survival and mixed models | 11/11 | 0 | 0 |
| 08 | Multivariate analysis | 6/7 | 1 | 0 |
| 09 | Process control and propensity scores | 0/6 | 6 | 0 |
| 10 | Charts, rendering and export | 5/15 | 10 | 0 |
| 11 | Excel Custom Functions | 0/19 | 19 | 0 |
| 12 | Deployment and versioning | 0/6 | 6 | 0 |
| 13 | Cross-platform release verification | 0/6 | 6 | 0 |
| **Total** | **15 phases including 04A** | **190/240** | **48** | **2** |

Phase 04A remains closed by owner decision. **04A.48** stopped incomplete. **04A.74** was closed administratively. Neither counts as a verified pass or pending implementation. Existing limitations, historical failed checks and scoped exceptions retain their original status.

## Phase 07

**11/11 complete (100%).** The Windows and Office workflows use shared model results. Feature availability still depends on the selected model, fit quality and host.

| Batch | Delivered capability | Boundary to preserve |
|---|---|---|
| 07.01 | Kaplan–Meier and log-rank analysis | Preserve censoring, tie handling and group identities. |
| 07.02 | Cox proportional hazards regression | Preserve fit defaults, coefficient ordering, strata and tie choices. |
| 07.03 | Mixed models for repeated measures (MMRM) | Preserve subject and visit alignment and covariance structure. |
| 07.04 | Linear mixed models (LMM) | Keep fit and inference availability explicit. |
| 07.05 | Survival and mixed-model post-estimation | Bind predictions, comparisons and diagnostics to the fitted data. |
| 07.06 | MMRM contrasts, covariance and inference | Retain qualified REML inference and the safeguards on unsupported ML or unstable fits. |
| 07.07 | LMM random effects and fit summaries | Preserve optimizer restrictions and comparison eligibility. |
| 07.08 | Aalen–Johansen estimates | Include undisplayed competing causes in risk accounting. Uncertainty for these curves is unavailable. |
| 07.09 | Fine–Gray regression | Preserve the point fit, baseline, profile predictions and explicit refusal of unsupported fits. |
| 07.10 | Competing-risk interfaces, Gray’s test, eligible Fine–Gray coefficient inference and shared worksheet limits | Windows has editable cumulative incidence charts. 10.04 added Office observed and predicted cumulative incidence curves. |
| 07.11 | Optional Cox proportional hazards score tests | Depends on 07.02 and 07.05. Identity, log, rank and pooled Kaplan–Meier time transforms. Joint GLOBAL inference with coefficient and authored term tests. Preserve Cox fits and residual definitions. |

The accepted 07.10 changes are integrated through commit `9f2215dd3e661068bc8f6e699f6d18c92c44582a`, including the shared I/O and worker paging changes and the owner's Cox options-tab guards. The archived 1,551-row ASCII-stratum paging check passed with PH enabled. A heavier Unicode-stratum case with residual output timed out both before and after the PH correction.

### Scientific checks to retain

- **MMRM** — preserve all 136 denominator-df comparisons at absolute tolerance 0.0005. On incomplete panels, retain qualified REML inference for unstructured Kenward–Roger or Satterthwaite and homogeneous AR(1) Satterthwaite. ML Satterthwaite in those cases keeps estimates and ordinary variances only. A Kenward–Roger request converted to REML follows REML eligibility.
- **Office LMM** — compare fits only on the same captured rows. Simple correlated REML requires Projected BFGS. Preserve the expanded Kenward–Roger restrictions and the documented random-effect and residual precision differences.
- **Competing risks** — retain Fine–Gray point results when group-specific censoring adjustments prevent qualified coefficient inference. Baseline and prediction uncertainty remain unavailable.
- **Cox** — compare transformed times, test statistics, degrees of freedom and p-values with a pinned `survival::cox.zph` reference. Recheck ties, censoring, strata, robust fits, exact ties and singular designs. Preserve explicit limits on unsupported cases.
- **Earlier methods** — retain the Fisher–Freeman–Halton ordering limitation. Ill-conditioned zero-inflated Poisson fits may be unstable even after reported convergence. With nonunit Gaussian prior weights, preserve the native summary convention and Office restrictions on tests, likelihood criteria and Cook’s distance.

**Workbook behaviour.** Read and write limits are independent. Windows defaults to Unlimited and the Office pane to 100,000 positions each. Input truncation requires review before fitting. Output truncation preserves the fitted result. Plan worksheet values and drawings before creating destinations. Keep native placement checks, chart dependencies, result reuse and paged Office transfers intact.

## Next work

Complete Phase 08 before resuming Phase 10. Peter Slezák accepted corrected 08.06 including DL3 and FA1–FA7 at tree `a0e3ce3b1a58bb23449a86fc233900c796444337`. The historical FA1–FA4 patch start was `83d090f21b0705ddb227720ad1c994cda15b2b5d`. The earlier acceptances were `62263a3f392894ee6c0fc73378399a2c47c3d6d1` for DL3 and FA1–FA4, `0c9b5b9162a1c82b2667e32da243d151f8f6b715` for FA5 and `ba0600557c6fedf201cebe7ff1428538e78d612f` for FA6.

Local main integrates the accepted 08.06 tree in `d8843b219c1af6e7e712b2a5601c62f93e05246c`. The local tracking ref agrees. The noninteractive GitHub query could not reach port 443, so live remote reconciliation remains an integration gate. Corrected 08.05 including DL1 and DL2 remains integrated in `5bbdeb588336b270459ed4c040523377efbb8bbb` at tree `4a60fd924dca4cf0dda7ebb97f07aaedddf2c577`.

The private 08.07 candidate adds Office discriminant fitting and keeps input review for both multivariate methods. Both graphical interfaces share retained-sample K-fold feasibility, typed class collision checks and explicit prior validation. 08.07 remains pending owner review. Each batch requires separate approval. Before starting 10.06, verify the integration of Phase 08, 09.04 and 10.02.

`FULL_REGRESSION_DEFERRED_BY_OWNER_TO_PHASE_08_CLOSE`. For 08.04 through 08.07, including corrections, use only unit tests directly affected by the current implementation. Carry the changed areas and deferred checks through each private handoff. After 08.07 and its corrections, run the established complete Debug verification once on the final combined Phase 08 candidate. Include managed, Node, Python, both strict Help editions, catalogue, graphics, historical numerical, worker, Chromium, browser, end-to-end, large-PCA and cross-batch checks. Compare raw managed and Node identities with the historic corrected 08.03 evidence of 32,394 and 2,146 passes respectively, plus later additions. Track inherited Python and Ribbon findings independently.

| Workstream | Practical order |
|---|---|
| Multivariate analysis | Follow 08.03 clustering, 08.04 factor and discriminant inputs, 08.05 diagnostics and plot labels, 08.06 factor extraction and rotation, then 08.07 discriminant classification. |
| Process control and matching | 09.01 and 09.03 have their prerequisites in place. Matching in 09.03 unlocks overlap options in 09.06 and balance and inference in 09.04. |
| Worksheet formulas | 11.01 can start independently. Reconcile all 274 current Windows exports before defining the Office conversion layer. |
| Distribution | 12.01 can start independently. Keep development sideloading separate from production distribution. |

MV4 preserves captured workbook names and the explicit unavailable fallback. The isolated large-PCA case completed under the existing deadline. Phase 08 close and 13.05 carry the concurrent large-PCA worker timeout and the MV3, CA4 and CL4 timing, memory and cancellation checks.

## Planned batches

The following 50 entries retain the original identifiers, dependencies and risk ratings. A range includes both endpoints. Existing work in a host can supply a starting implementation for a future batch. Acceptance still requires the listed result.

### 08 · Multivariate analysis

| ID | Deliverable | Depends on | Risk | Acceptance check |
|---|---|---|---|---|
| 08.07 | Discriminant classification with DA1–DA3 accepted and DA4 pending owner review | 08.04 | High | Verify class-order-stable LDA decisions, translated and distant predictions, canonical scatter ratios, prior probabilities, scores, validation and misclassification. |

### 09 · Process control and propensity scores

| ID | Deliverable | Depends on | Risk | Acceptance check |
|---|---|---|---|---|
| 09.01 | Shewhart charts | 01.08, 10.01 | High | Match X-bar and range limits, sample order and rule flags. |
| 09.02 | Multivariate and time-weighted charts | 09.01 | High | Verify T², CUSUM, covariance and rule diagnostics. |
| 09.03 | Nearest-neighbour propensity matching | 01.08, 06.02, 03.03 | High | Retain source rows, fitted scores and reproducible seeded matches. |
| 09.04 | Matching inference and balance | 09.03, 10.02 | High | Check weights, strata, bootstrap inference, sensitivity and Love plot data. |
| 09.05 | Process capability and univariate variants | 09.01 | High | Preserve process limits, phase boundaries and each rule flag. |
| 09.06 | Matching options and overlap | 09.03 | High | Reproduce calipers, trimming, common support and match identities. |

### 10 · Charts, rendering and export

| ID | Deliverable | Depends on | Risk | Acceptance check |
|---|---|---|---|---|
| 10.06 | Multivariate, SPC, agreement and comparison plots | 08.05, 09.04, 10.02 | High | Verify intervals, panels and labels, including PCA, CA and Love plots. |
| 10.07 | Preview and fallback choices | 10.02 | High | Explain the selected renderer and any fidelity limits before insertion. |
| 10.08 | Insertion, resize and export | 10.03–10.07 | High | Verify dimensions and fidelity for SVG, PNG and the PDF provider. |
| 10.09 | Sankey diagrams | 10.05 | High | Preserve flow totals and ribbon geometry. |
| 10.10 | Polar charts | 10.05 | Medium | Verify angular axes and radial scaling. |
| 10.11 | Scatter matrices and XYZ plots | 10.07 | High | Check performance and identify static 3D fallbacks. |
| 10.12 | Dumbbell and ladder plots | 10.09 | Medium | Align pairs, connectors and labels. |
| 10.13 | Bullet charts | 10.09 | Medium | Verify thresholds, bands, targets and captions. |
| 10.14 | Convex hulls | 10.10 | Medium | Preserve polygon orientation, grouping and scaling. |
| 10.15 | Kite charts | 10.10 | Medium | Verify category order, widths and axes. |

### 11 · Excel Custom Functions

| ID | Deliverable | Depends on | Risk | Acceptance check |
|---|---|---|---|---|
| 11.01 | Function inventory | 00.02B | Medium | Classify each Windows export, alias and migration status. Reconcile documentation with `methods.yml`. |
| 11.02 | Typed worksheet input | 11.01, 01.02 | High | Match optional arguments, missing data, errors, ranges and spill shapes. |
| 11.03 | JavaScript and WASM runtime | 04.01, 11.02 | High | Test recalculation, metadata, asynchronous results, faults and warm startup. |
| 11.04 | Scalar functions | 11.03 | Medium | Verify distributions and tests, locale, errors and cold/warm latency. |
| 11.05 | Vector, matrix and table output | 11.04 | High | Verify dimensions, dynamic spills and blocked destinations. |
| 11.06 | Model handles and cache | 11.03, 06.01 | High | Invalidate stale references across workbooks, reopening and sessions. |
| 11.07 | Linear model functions | 11.06, 07.05 | High | Demonstrate fit, coefficient queries and invalidation from Excel formulas. |
| 11.08 | Advanced model results | 11.06, 08.05, 09.04 | High | Share handles and array conversion across model families. |
| 11.09 | Performance and release audit | 11.04–11.08 | High | Exercise 100 and 1,000 calls, cancellation, memory use and task pane responsiveness. |
| 11.10 | GLM and GEE functions | 11.07 | High | Reuse valid handles for fit queries and covariance output. |
| 11.11 | Survival and mixed-model handles | 11.07 | High | Define reusable typed handles and results for these models. |
| 11.12 | PCA functions | 11.08 | High | Preserve score and loading arrays across cached queries. |
| 11.13 | Propensity matching functions | 11.08 | High | Verify match weights, effects and source rows. |
| 11.14 | Cox functions | 11.11 | High | Verify fit and post-estimation tables. |
| 11.15 | LMM and MMRM functions | 11.11 | High | Check contrasts, inference and session lifetimes. |
| 11.16 | Correspondence analysis functions | 11.12 | High | Match CA and MCA axes, labels and matrices. |
| 11.17 | Clustering functions | 11.12 | High | Preserve seeded results, cluster labels and arrays. |
| 11.18 | Factor and discriminant functions | 11.12 | High | Check loadings, classifications and result dimensions. |
| 11.19 | Chart data functions | 11.13 | Medium | Map and test the source tables for every advertised plot. |

### 12 · Deployment and versioning

| ID | Deliverable | Depends on | Risk | Acceptance check |
|---|---|---|---|---|
| 12.01 | Local HTTPS and sideloading | 04.07 | Medium | Reproduce setup and diagnose origin, certificate and host issues. |
| 12.02 | Production manifest | 11.03, 12.01 | High | Validate commands, functions and versioned endpoints. Remove development URLs. |
| 12.03 | Static deployment and rollback | 12.02 | High | Verify asset hashes, stale caches and recovery across upgrades. |
| 12.04 | Office distribution | 12.03 | High | Document centralized or Marketplace deployment, permissions and host requirements. |
| 12.05 | Windows release lifecycle | 12.03 | Medium | Test signed MSI and both Excel architectures with shared assemblies. |
| 12.06 | Mac and Windows Office integration | 12.04 | High | Publish a host-by-feature capability matrix backed by live checks. |

### 13 · Cross-platform release verification

| ID | Deliverable | Depends on | Risk | Acceptance check |
|---|---|---|---|---|
| 13.01 | Core and Common references | 05.08–11.09 | Medium | Cover every handler, serialized result, warning and repeated operation. |
| 13.02 | Office integration tests | 04.07, 12.02 | High | Exercise selections, commands, options and invalid input in browser and adapter tests. |
| 13.03 | Cross-host comparison | 13.01, 13.02 | High | Report numerical tolerances, table, chart and metadata differences by feature. |
| 13.04 | Language, access and security | 13.02 | Medium | Test English and Slovak, keyboard use, culture handling and hostile input. |
| 13.05 | Performance and recovery | 13.03 | High | Stress large ranges, repeated formulas, cancellation and memory limits. |
| 13.06 | Release acceptance | 12.05, 12.06, 13.03–13.05 | High | Verify each promised host in Excel, all release artifacts, Help links, screenshots, signing and deployment instructions. |

## Delivery checks

1. **Agree on scope.** Verify prerequisites against integrated source. Give each approved batch its own branch and record the entry commit. A planned row does not authorize implementation.
2. **Preserve boundaries.** Core owns statistics. Common owns typed requests and results. Hosts own selection, UI, rendering and publication. Keep the .NET Standard 2.0 boundary while Windows requires .NET Framework 4.8.
3. **Prove the calculation.** Match inputs, coding, estimator and conventions to an independent reference. Cover edge cases, refusals and unavailable output. Preserve historical comparisons and justify any new expectations.
4. **Prove the workflow.** Check source identity, consent, cancellation, limits and result reuse. Report managed, simulated workbook and live Excel evidence separately. A release claim requires testing on the named host.
5. **Deliver and record.** Run the [verification suites](../scripts/README.md), update Help and examples, and preserve the original outcomes. Record the owner’s decision and integration before advancing a count. Keep the Windows installer and Office deployment independent.

## Earlier batches

The index below preserves every earlier ID. Open a phase to look up a feature. For historical evidence and batch-specific decisions, use the [planning index](README.md) and the corresponding source revision. Original test and audit records retain their historical meaning.

<details>
<summary>00 · Architecture and compatibility (8 entries)</summary>

| ID | Scope |
|---|---|
| 00.01 | Stage 3.04 snapshots |
| 00.02 | Stable analysis IDs and descriptors |
| 00.02A | Method catalog validation |
| 00.02B | Generated Common metadata |
| 00.03 | Typed handler registry |
| 00.04 | Results, faults and warnings |
| 00.05 | Transitional Office helpers |
| 00.06 | Host capability checks |

</details>

<details>
<summary>01 · Spreadsheet input (11 entries)</summary>

| ID | Scope |
|---|---|
| 01.01 | Workbook and range identity |
| 01.02 | Cells, dates, missing values and errors |
| 01.03 | Header, orientation and validation policy |
| 01.04 | Scalar, vector, paired and grouped input |
| 01.05 | Data frames and contingency tables |
| 01.05A | Range and source safeguards |
| 01.06 | Survival and repeated observations |
| 01.07 | Formula and design compilation |
| 01.08 | Matrix, matching, SPC and chart sources |
| 01.09 | Worksheet acquisition adapters |
| 01.10 | Bounded reads and quotas |

</details>

<details>
<summary>02 · Result documents and output (8 entries)</summary>

| ID | Scope |
|---|---|
| 02.01 | Result documents |
| 02.02 | Cell roles and probability formatting |
| 02.03 | Placement and overlap |
| 02.04 | Windows output plans |
| 02.05 | Office output plans |
| 02.06 | Destination capabilities |
| 02.07 | Combined tables, charts and notes |
| 02.08 | Overwrite and write outcomes |

</details>

<details>
<summary>03 · Shared services and lifecycle (6 entries)</summary>

| ID | Scope |
|---|---|
| 03.01 | Preferences |
| 03.02 | Diagnostics and privacy |
| 03.03 | Execution and cancellation |
| 03.04 | Error presentation |
| 03.05 | Versioned Help |
| 03.06 | Source and destination lifetime |

</details>

<details>
<summary>04 · Office task pane and ribbon (7 entries)</summary>

| ID | Scope |
|---|---|
| 04.01 | Task pane foundation |
| 04.02 | Workbook adapter |
| 04.03 | Method navigation |
| 04.04 | Grouped input and presentation |
| 04.05 | Model and role editors |
| 04.06 | Options, language and Help |
| 04.07 | Ribbon and shared commands |

</details>

<details>
<summary>04A · Windows migration and enhancements (88 entries)</summary>

| ID | Scope |
|---|---|
| 04A.01 | Windows member inventory |
| 04A.02 | ANOVA and Kruskal–Wallis fixtures |
| 04A.03 | Univariate and grouped roles |
| 04A.04 | Paired and blocked alignment |
| 04A.05 | Categorical and proportion reports |
| 04A.06 | Assumptions and descriptive summaries |
| 04A.07 | ANOVA and rank comparisons |
| 04A.08 | Model terms and references |
| 04A.09 | Regression requests |
| 04A.10 | Linear, Gaussian and binomial models |
| 04A.11 | Count, ordinal and multinomial models |
| 04A.12 | GEE options and contrasts |
| 04A.13 | Survival requests and curves |
| 04A.14 | Mixed-model inputs |
| 04A.15 | Covariance and optimizers |
| 04A.16 | Mixed-model contrasts |
| 04A.17 | Multivariate requests |
| 04A.18 | PCA and correspondence coordinates |
| 04A.19 | Clustering and dendrograms |
| 04A.20 | Factor and discriminant results |
| 04A.21 | Univariate SPC rules |
| 04A.22 | Univariate control charts |
| 04A.23 | Multivariate SPC inputs |
| 04A.24 | Multivariate control charts |
| 04A.25 | Matching and balance |
| 04A.26 | Planning and agreement |
| 04A.27 | Physical row provenance |
| 04A.28 | Output cell roles |
| 04A.29 | Graphics inventory |
| 04A.30 | ROC and Q–Q foundations |
| 04A.31 | ROC and Q–Q geometry |
| 04A.32 | Box, histogram and violin data |
| 04A.33 | XYZ and scatter matrices |
| 04A.34 | Specialized chart geometry |
| 04A.35 | Comparison and agreement plots |
| 04A.36 | Survival and control chart geometry |
| 04A.37 | Multivariate plots |
| 04A.38 | Worksheet function extraction |
| 04A.39 | Function argument policy |
| 04A.40 | Model functions |
| 04A.41 | Classical statistical functions |
| 04A.42 | Multivariate and plot functions |
| 04A.43 | Model handle lifetime |
| 04A.44 | Settings and errors |
| 04A.45 | Ribbon and RefEdit |
| 04A.46 | Grouped analysis dialogs |
| 04A.47 | Model dialogs |
| 04A.48 | Migration exit review — stopped incomplete |
| 04A.49 | Violin connections |
| 04A.50 | Friedman rank sums |
| 04A.51 | Nemenyi comparisons |
| 04A.52 | Rank diagrams |
| 04A.53 | Dunnett inference |
| 04A.54 | Dunnett controls |
| 04A.55 | Dunnett charts |
| 04A.56 | Hsu comparisons with the best |
| 04A.57 | Hsu options |
| 04A.58 | Hsu charts |
| 04A.59 | Mann–Whitney histogram |
| 04A.60 | Cochran C inference |
| 04A.61 | Cochran C reports |
| 04A.62 | Fixed-distribution KS |
| 04A.63 | Fitted-normal KS |
| 04A.64 | KS charts |
| 04A.65 | Grubbs correction and plot |
| 04A.66 | 2×2 interval plots |
| 04A.67 | R×C association plots |
| 04A.68 | Detrended Q–Q data |
| 04A.69 | Q–Q options |
| 04A.70 | Paired difference plot |
| 04A.71 | Chart accessibility |
| 04A.72 | Help reconciliation |
| 04A.73 | Result and chart serialization |
| 04A.74 | Phase exit — administratively closed |
| 04A.75 | Histogram break choices |
| 04A.76 | Dunnett and Hsu performance |
| 04A.77 | Forwarding code cleanup |
| 04A.78 | Portable namespaces |
| 04A.79 | Descriptive code names |
| 04A.80 | Obsolete test review |
| 04A.81 | Whole-column input |
| 04A.82 | Anderson–Darling calibration |
| 04A.83 | GEE fit state |
| 04A.84 | NB2 references |
| 04A.85 | Model reconciliation |
| 04A.86 | Chart and numerical precision |
| 04A.87 | Test consolidation |
| 04A.88 | GEE weights, intercept and diagnostics |

</details>

<details>
<summary>05 · Statistical workflows (31 entries)</summary>

| ID | Scope |
|---|---|
| 05.01 | ANOVA and Kruskal–Wallis supplements |
| 05.02 | Descriptive statistics |
| 05.03 | Independent t-tests |
| 05.04 | Mann–Whitney |
| 05.05 | Blocked inputs |
| 05.06 | Contingency input |
| 05.07 | Agreement protocol |
| 05.08 | Sample-size framework |
| 05.09 | Normality |
| 05.10 | Outliers |
| 05.11 | Variance and symmetry |
| 05.12 | Paired t-tests |
| 05.13 | Spearman |
| 05.14 | Wilcoxon signed-rank |
| 05.15 | Repeated-measures ANOVA |
| 05.16 | Friedman |
| 05.17 | Fisher and proportions |
| 05.18 | R×C and Mantel–Haenszel |
| 05.19 | Passing–Bablok |
| 05.20 | Intraclass correlation |
| 05.21 | Mean and proportion planning |
| 05.22 | Advanced planning inputs |
| 05.23 | Deming |
| 05.24 | Bland–Altman |
| 05.25 | Weighted kappa |
| 05.26 | Lin concordance |
| 05.27 | Log-rank and Cox planning |
| 05.28 | ICC and agreement planning |
| 05.29 | Kendall |
| 05.30 | Theil–Sen |
| 05.31 | Cochran Q and Skillings–Mack |

</details>

<details>
<summary>06 · Regression and categorical models (11 entries)</summary>

| ID | Scope |
|---|---|
| 06.01 | Linear model design |
| 06.02 | Poisson regression |
| 06.03 | GLM options and registration |
| 06.04 | GEE |
| 06.05 | Multinomial and ordinal logit |
| 06.06 | Diagnostics and predictions |
| 06.07 | Gaussian identity |
| 06.08 | Negative binomial NB2 |
| 06.09 | Zero-inflated Poisson, restored workflow |
| 06.10 | Binomial links and contrasts |
| 06.11 | Gamma regression |

</details>

### Multivariate analysis

| Batch | Integrated scope |
|---|---|
| 08.06 | Factor extraction and rotation, including DL3 and FA1–FA7. Peter Slezák accepted tree `a0e3ce3b1a58bb23449a86fc233900c796444337`. Local main integrates it in `d8843b21`. Live remote reconciliation remains pending. |
| 08.05 | Multivariate diagnostics and plot labels, including DL1 and DL2. Peter Slezák accepted tree `4a60fd924dca4cf0dda7ebb97f07aaedddf2c577`. Local main integrates it in `5bbdeb58`. |
| 08.04 | Factor and discriminant input review, including FD1–FD3. Peter Slezák accepted tree `f8329092ce3d26518b16cb4b147064803b85565a`. Local main integrates it in `fdf606ac`. |
| 08.03 | Hierarchical and k-means clustering. Peter Slezák accepted corrected CL1–CL5. Local main integrates accepted tree `777ddd9b9b4aef1a2e31efab4e2a2d99e8ca21ee` in `b5be0164`. Capacity and performance checks carry to 08.05. |
| 08.02 | Correspondence analysis and multiple correspondence analysis. Peter Slezák accepted corrected CA1–CA4 at tree `0c2977f36455c1a6667665f77c03918f6cc8f832`. MV4 remains accepted. Local main integrates that exact tree in `8da8d022`. |
| 08.01 | Correlation and covariance PCA with source-linked scores and loadings, plus one-sample, paired and pooled independent Hotelling T² with simultaneous intervals. Office provides basic XY and scree plots. Windows covariance PCA retains exact constant variables when total variance is positive, displays `N/A` for their undefined standardized values and draws advanced views when the fitted directions support them. Integrated in `38a65caf`. |

### Charts

| Batch | Integrated scope |
|---|---|
| 10.01 | Portable chart document, geometry validation, transport and renderer capability selection |
| 10.02 | Native Office charts, SVG preview, permitted PNG fallback and recovery for mixed worksheet reports. Verified in software with simulated Office interop. Live Excel qualification remains pending. |
| 10.03 | Histograms, categorical histograms, box-and-whisker plots and violin plots in Office, with editable charts or permitted PNG fallback where eligible. Integrated in `6a129752`. |
| 10.04 | Office CDF, ECDF, ROC, normal Q–Q, Kaplan–Meier, Cox and observed and predicted cumulative incidence plots. Includes the Dunnett Help example. Integrated in `a27a14c7`. |
| 10.05 | Shared vector chart geometry and CDF callout placement that preserves nearby curve jumps in SVG previews and PNG output. Integrated in `deea9225`. |
