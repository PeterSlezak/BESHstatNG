# BESHStatNG cross-platform master plan

**1 January 2027 · 207 of 276 batches accepted (75.0%) · 67 planned · 2 historical closures**

**Current roadmap** — The owner closed [Phase 10](#phase-10) with **15/15 accepted**. [Phase 10A](#phase-10a) follows under its existing prerequisites.

[Progress](#progress) · [Acceptance history](#acceptance-history) · [Phase 10](#phase-10) · [Next work](#next-work) · [Planned batches](#planned-batches) · [Phase 10A · PK/PD](#phase-10a) · [Phase 11A · Meta-analysis and forecasting](#phase-11a) · [Delivery checks](#delivery-checks) · [Earlier batches](#earlier-batches) · [Phase 07](#phase-07) · [Phase 09](#phase-09)

The goal is to bring BESHStatNG analyses to Excel on Windows, the web and Mac while keeping one statistical implementation. Windows Excel-DNA is the supported product. Phase 09 adds the Office workflows for Control Charts, Multivariate Control Charts and Propensity Score Matching alongside the Windows workflows. Factor Analysis and Discriminant Analysis each offer optional input review. The earlier native inventory recorded 274 worksheet exports, 1,006 argument identities and 81 Help topics. Deployment and live cross-platform qualification remain ahead.

## Progress

Each numbered batch counts once, regardless of effort. The **66** entries outside the accepted total comprise **64** pending or planned batches and **2** historical closures. Maintenance corrections and extensions stay with their original batches.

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
| 08 | Multivariate analysis | 7/7 | 0 | 0 |
| 09 | Process control and propensity scores | 6/6 | 0 | 0 |
| 10 | Charts, rendering and export | 15/15 | 0 | 0 |
| 10A | Pharmacokinetics, pharmacodynamics and bioequivalence | 3/20 | 17 | 0 |
| 11 | Excel Custom Functions | 0/19 | 19 | 0 |
| 11A | Meta-analysis, time-series forecasting and seasonal decomposition | 0/16 | 16 | 0 |
| 12 | Deployment and versioning | 0/6 | 6 | 0 |
| 13 | Cross-platform release verification | 0/6 | 6 | 0 |
| **Total** | **17 phases including 04A, 10A and 11A** | **210/276 (76.1%)** | **64** | **2** |

The original plan contained 240 batches. Phase 10A added 20 PK/PD batches and Phase 11A added 16 meta-analysis and time-series batches. At the time of expansion, the 191 accepted batches represented 79.6% of 240, then 73.5% of 260. Phase 09 added six acceptances. The owner subsequently accepted 10.06–10.15, including corrections within their original batches.

**Software acceptance.** The progress table records owner decisions. Phase 10 is closed with the verification and live qualification limits recorded below.

Phase 04A remains closed by owner decision. **04A.48** stopped incomplete. **04A.74** was closed administratively. Neither counts as a verified pass or pending implementation. Existing limitations, historical failed checks and scoped exceptions retain their original status.

## Acceptance history

All 11 [Phase 07](#phase-07) batches and all seven [multivariate analysis](#multivariate-analysis) batches are accepted. The owner closed [Phase 09](#phase-09) after accepting all six batches and corrections P9C1–P9C10. The owner closed [Phase 10](#phase-10) after accepting all fifteen batches, including CF1–CF3, PL1–PL2 and GC1–GC5 within their original batches.

## Phase 10

**Charts, rendering and export · 15/15 accepted (100%) · closed by owner decision.** Batches 10.01–10.15 are accepted. See the [accepted chart batches](#charts) for the scope of each batch.

### Corrected 10.06 · Multivariate, SPC, agreement and comparison plots

The owner accepted the software on 31 December 2026, including CF1–CF3. The prerequisites were 08.05, 09.04 and 10.02. This high-risk batch covered intervals, panels and labels, including PCA, CA and Love plots.

- **Multivariate plots.** Office can switch the retained PCA loading view to a 2D biplot at scaling 0, 0.5 or 1. CF3 links each loading ray and its tip to the same editable X/Y coordinates. Preserve equal physical units, typed groups and worksheet links.
- **Process control.** Paired panels share the point axis. Traces break at phase and stage boundaries. A point can show both an exclusion and a signal.
- **Agreement and comparisons.** Passing–Bablok retains editable links. Eligible Bland–Altman and Deming charts use native XY output. CF2 distinguishes lower-only, upper-only, missing and unbounded limits. A zero-width interval has one visible cap. Static worksheet images require permission.
- **Propensity scores.** CF1 displays each Love plot row caption once. Zero retains a marker and an undefined standardized mean difference has none. Declining the image preserves the table and eligible editable score distribution.

**Accepted tree** — `c99304222b2d74771bf15ffee9e2295f7d4f9422` on private branch `10.06-cf-1e42cc`. At handoff the changes were unstaged, uncommitted and unpushed. Verify the accepted tree or its integrated equivalent before continuing. The branch HEAD alone did not contain the accepted changes.

**Verification.** The initial 10.06 candidate passed 58 focused Debug cases. The correction passed eight managed and eight Node cases with no final failures or skips. These were separate runs. Worksheet behavior was simulated. Browser, live Excel-DNA, desktop Office.js, Excel Online and real workbook save/reopen checks remain unrun. Mac remains unobserved. Live appearance, recalculation, resizing and persistence still require qualification.

### Closure · 10.07–10.15

The owner accepted the renderer review and fallback choices (10.07), insertion, resize and export (10.08), Sankey (10.09), and corrected Polar including PL1–PL2 (10.10). The owner accepted Kite Chart (10.15) and then corrected 10.11–10.14 with GC1–GC5. Each numbered batch counts once.

- **10.11.** Scatter Plot Matrix uses the two-sided Pearson test with the admitted sample count and preserves the directed fits. XYZ suppresses numeric ticks on a collapsed projected axis. A consented picture captures the selected XYZ view.
- **10.12.** Dumbbell honors independent primary and observation headings. Eligible numeric views keep editable XY bindings. Ladder preserves paired positions and display jitter separately.
- **10.13.** A Bullet target with a contrasting edge remains visible over the actual bar. The marker height and axis value are preserved.
- **10.14.** Windows Hull retains bottom axis placement and distinct typed captions. Office retains equal plot units and explains when a differentiation mode reaches its supported group count. Tables remain available.
- **10.15.** Kite preserves category order, shared widths, measured zeros and missing-value gaps. The accepted Kite implementation carries into the closure.

The closure verification uses only directly affected Debug units. Worksheet and chart command behavior was checked with mocks where relevant. Browser, live Excel-DNA, desktop Office.js, Excel Online and real workbook save/reopen were `NOT_RUN`. Mac was `UNOBSERVED`. Live appearance, recalculation, resizing and persistence still require qualification.

## Next work

[Phase 10A · PK/PD](#phase-10a) continues with 10A.04 pending software owner acceptance.

| Workstream | Practical order |
|---|---|
| Multivariate analysis | Closed by the owner with recorded limitations. Retain the accepted behavior and verification evidence for all seven batches. |
| Process control and matching | Closed by the owner. Preserve the accepted behavior and evidence for all six batches. |
| Charts and PK/PD | Phase 10 is closed. Work on 10A.01–10A.20 follows its existing prerequisites and approvals. |
| Worksheet formulas | Follow 10A with Phase 11. Reconcile the original 274 Windows exports, later additions and PK/PD functions against the actual catalogue. Reuse the Office formula support delivered in 10A. |
| Meta-analysis and forecasting | After Phase 11, deliver the meta-analysis and time-series suites in 11A, then verify both together before production registration. |
| Distribution | 12.01 can start independently. Keep development sideloading separate from production distribution. |

## Planned batches

The 64 pending or planned batches comprise 31 from the original schedule, 17 in Phase 10A and 16 in Phase 11A. A range includes both endpoints. Existing work can supply a starting implementation. Acceptance still requires the listed result.

### 10 · Charts, rendering and export

All fifteen batches are accepted. This table retains prerequisites and acceptance checks for the final nine batches.

| ID | Deliverable | Depends on | Risk | Acceptance check |
|---|---|---|---|---|
| 10.07 | Preview and fallback choices | 10.02 | High | Explain the selected renderer and any fidelity limits before insertion. |
| 10.08 | Insertion, resize and export | 10.03–10.07 | High | Verify dimensions and fidelity for SVG, PNG and the PDF provider. |
| 10.09 | Sankey diagrams | 10.05 | High | Preserve flow totals and ribbon geometry. |
| 10.10 | Polar charts | 10.05 | Medium | Verify angular axes and radial scaling. |
| 10.11 | Scatter matrices and XYZ plots | 10.07 | High | Check performance and identify static 3D fallbacks. |
| 10.12 | Dumbbell and ladder plots | 10.09 | Medium | Align pairs, connectors and labels. |
| 10.13 | Bullet charts | 10.09 | Medium | Verify thresholds, bands, targets and captions. |
| 10.14 | Convex hulls | 10.10 | Medium | Preserve polygon orientation, grouping and scaling. |
| 10.15 | Kite charts | 10.10 | Medium | Verify category order, widths and axes. |

### Phase 10A

**Pharmacokinetics, pharmacodynamics and bioequivalence**

**In progress · 3/20 accepted.** This phase follows Phase 10 and precedes Phase 11. Users can work from worksheet observations through a reproducible pharmacokinetic (PK), pharmacodynamic (PD) or crossover bioequivalence (BE) report in Excel. The initial scope covers individual profiles, batches of profiles and conventional two-treatment crossover studies. Simulation describes model scenarios and does not recommend doses.

The owner accepted 10A.01, 10A.02 and 10A.03, including NCA1–NCA7 within those batches. Their accepted effective tree is `79c7cd070d14f48c91a61c81e1057eb44849722b`. This is a software acceptance record. Integration and live host qualification are separate. Batch 10A.04 is pending owner acceptance.

[Reference coverage](#reference-coverage) · [Worksheet functions](#worksheet-functions) · [Scientific checks](#scientific-checks) · [Example workbooks](#example-workbooks) · [Phase acceptance](#phase-acceptance)

Each feature batch includes portable calculations, typed reports, both Excel interfaces, its applicable formulas, English and Slovak Help, worked examples and automated tests. The final batches verify the combined workflows. They do not defer ordinary feature documentation or tests. Each row remains subject to separate owner approval.

| ID | Deliverable | Depends on | Risk | Acceptance check |
|---|---|---|---|---|
| 10A.01 | PK/PD inventory, input contract and reference cases | 10.01–10.15, 01.05, 01.10, 03.06 | High | Map all 24 modules and 20 scalar functions to equations, inputs, outputs, independent references and test IDs. Import and validate profiles in both hosts. Demonstrate dose, units, row identity and invalid-data diagnostics. |
| 10A.02 | Noncompartmental analysis (NCA) for extravascular dosing and IV bolus | 10A.01 | High | Deliver modules 101–102 with all three integration methods, time-zero rules, manual and automatic terminal fits, observed and predicted tails. Reproduce workbook case 1 and an independent IV decay example. |
| 10A.03 | Infusion NCA and multi-profile summaries | 10A.02 | High | Deliver 103. Handle infusion end, terminal eligibility and infusion-adjusted residence time. Match case 7 and produce one keyed row per subject, period, treatment and analyte with endpoint-specific availability. |
| 10A.04 | NCA worksheet functions and shared Office formula support | 10A.03, 04A.43 | High | Deliver module 400, all 20 scalar equivalents and NCA handles in Excel-DNA and Office Custom Functions. Verify Figure 5, spills, recalculation, errors and cache scope. Establish reusable registration and transport for later functions. |
| 10A.05 | Nonlinear fitting, weighting and diagnostics | 10A.01, 03.03 | High | Implement a portable constrained solver with verified derivatives, automatic and manual starts, fixed parameters, cancellation and reproducible fit reports. Test recovery, rank loss and refusal on synthetic curves. |
| 10A.06 | IV bolus compartment models | 10A.05 | High | Deliver 205–207 for one, two and three compartments. Check concentrations, exposure, distribution and elimination parameters against analytic controls and the paper's Table 2 where data permit. |
| 10A.07 | Constant IV infusion models | 10A.06 | High | Deliver 208–210 for one, two and three compartments. Verify dose versus rate, concentration during and after infusion, continuity at infusion end and the short-infusion limit. |
| 10A.08 | Extravascular compartment models | 10A.06 | High | Deliver 201–204 for one and two compartments, each with and without absorption lag. Check case 2, the zero-lag limit, nearly equal rates and absorption/elimination ambiguity. |
| 10A.09 | Multiple absorption sites (MAS) | 10A.08 | High | Deliver 211. Fit immediate and delayed absorption fractions. Check the paper's Table 3, independent two-peak profiles, collapse to one peak and unstable peak separation. |
| 10A.10 | Enterohepatic circulation (EHC) | 10A.08 | High | Deliver 212. Verify biliary accumulation, timed release and reabsorption against independent mass-balance calculations. Check zero recycling, the release boundary and secondary peaks. |
| 10A.11 | Stimulatory and inhibitory Emax models | 10A.05 | High | Deliver 301–308. Match cases 3–6 and independent controls for all eight forms. Check zero concentration, asymptotes, response direction, baseline constraints and Hill slope equal to one. |
| 10A.12 | Fitted-model handles, predictions and diagnostic spills | 10A.04, 10A.06–10A.11 | High | Use a single fit for parameter, prediction, residual and diagnostic queries in cells on both hosts. Prove supported predictions, correct units and refusal of wrong-family, stale or foreign handles. |
| 10A.13 | Dosing schedules and linked PK/PD simulation | 10A.12 | High | Support new time grids, repeated boluses, finite infusions and oral schedules for qualified models. Verify event boundaries, superposition and optional concentration-to-effect mapping without refitting. |
| 10A.14 | Model comparison and Akaike weights | 10A.12 | High | Compare eligible fits on identical observations and compatible likelihoods. Deliver AIC, BIC, ΔAIC, weights and ranking. Check one-, two- and three-compartment IV examples, ties and ineligible candidates. |
| 10A.15 | Residual bootstrap confidence intervals | 10A.12, 03.03 | High | Provide seeded 95% parameter intervals for eligible PK and PD models. Validate centering, weighting, reproducibility, failed refits, interval availability and cancellation against an independent implementation. |
| 10A.16 | Conventional 2 × 2 crossover BE toolkit | 10A.03, 10A.04, 07.04, 05.03 | High | Run from NCA output or imported metrics. Validate TR/RT allocation and reproduce adjusted test/reference ratios, 90% confidence intervals, both one-sided tests and endpoint decisions against an independent analysis. |
| 10A.17 | Native PK/PD diagnostics and subject plots | 10A.13–10A.16, 10.06–10.08 | High | Verify editable, linked linear and semi-log overlays, weighted residual diagnostics, subject spaghetti plots and BE interval plots. Check true numeric axes, filtering, gaps, legends and chart lifecycle on both hosts. |
| 10A.18 | Batch processing and integrated reports | 10A.17, 02.07–02.08 | High | Produce reusable detail, summary and exception tables, selected charts and a consolidated Word-compatible report. Verify per-profile failures, bounded publication, table links, cancellation and repeat export without refitting. |
| 10A.19 | Worked tutorials, formula catalogue and reproducible examples | 10A.18, 03.05 | Medium | Reconcile every method, option, UDF and example across both interfaces and languages. Run the seven reference cases plus new examples for the missing models, BE, bootstrap, comparison, simulation and plots. |
| 10A.20 | Phase qualification and handoff | 10A.01–10A.19 | High | Reconcile all reference and extension cases, run the final full Debug regression, verify the host and formula matrix, record unresolved live checks and hand shared components to Phase 11. |

#### Reference coverage

The [PK/PD traceability matrix](BESHStatNG_PKPD_Traceability.md) records the opening candidate's reference coverage and the planned worksheet contracts.

The functional baseline is Zhang, Huo, Zhou and Xie, [PKSolver, 2010](https://doi.org/10.1016/j.cmpb.2010.01.007), particularly Table 1, Figures 1–5 and Tables 2–3, together with the supplied PKSolver 2.0 add-in and workbook. The 24 modules consist of three NCA workflows, twelve compartmental or special PK models, eight PD models and one worksheet-function group. The 20 functions together form group 400.

| Paper IDs | Required behavior |
|---|---|
| 101, 102, 103 | Extravascular, IV bolus and constant IV infusion NCA, respectively. |
| 201, 202, 203, 204 | Extravascular one compartment, one with lag, two compartments, two with lag, respectively. Use first-order absorption and state the bioavailability convention. |
| 205–207, 208–210 | One through three compartments in order for IV bolus, then one through three for constant IV infusion. |
| 211, 212 | Distinguish delayed absorption at a second site from biliary recycling. Estimate both peak times and concentrations only when the fitted curve supports two distinct maxima. |
| 301–304 | Simple Emax, simple with E0, sigmoid Emax, sigmoid with E0. |
| 305–308 | Inhibitory versions in the same order. State the actual response equations, baseline and limiting response for every choice. |
| 400 | Twenty callable PK scalar calculations under the BESHStatNG namespace. Publish a migration table showing original name, signature, defaults, supported differences and formula example. |

Use an independent implementation in BESHStatNG. No runtime dependency on the XLA, VBA, Excel Solver, Word automation or a remote calculation service. Keep the supplied files as private reference material. Use the first 12 SHA-256 digits to identify the supplied versions of `sdarticle.pdf` (`4936f402569b`), `mmc2.xla` (`147d73758c92`) and `pharmacokinetics.xlsx` (`400d958363b0`). Record full hashes in the reference register. Use original documentation and redistributable examples. Trace discrepancies among the article, add-in behavior, saved workbook and mathematical reference, and document the resolution before changing an expected result.

#### Architecture and delivery on both hosts

- **Core** owns PK/PD equations, fitting, numerical qualification, NCA, resampling, likelihood calculations and crossover contrasts. Keep the portable VB.NET and .NET Standard 2.0 boundary. Inspect the existing mixed-model engine, `EquivalenceNoninferiorityMethods.vb` and `ResamplingBootstrapRunner.vb`. Verify suitability for each estimator. An independent-samples equivalence calculation cannot supply a crossover standard error.
- **Excel.Common** owns typed profile, regimen, unit, option, warning, fit and report contracts. Reuse `UdfModelHandlePolicy.vb`, shared chart preparation and output planning. Host-specific acquisition, range addresses, session ownership and workbook publication stay outside Core.
- **Excel-DNA** adds a PK/PD ribbon group, fixed Designer controls, range selectors, options, linked outputs, worksheet functions and contextual Help. Retain the .NET Framework 4.8 and x86/x64 installation contracts.
- **Office add-in** provides equivalent task-pane selection, input validation, run, cancel, preview, publication and Help through the Debug WASM worker. Implement callable Office Custom Functions in 10A.04 and 10A.12, extended by the later batches. Bring forward only the shared runtime components needed for PK/PD. A pane action or pasted value cannot satisfy a worksheet-formula check.
- **Both hosts** accept paired columns and keyed long-format profiles with explicit subject, analyte, treatment, period, sequence and dose-event roles where applicable. Keep actual sample times, source rows and units. Validate nonfinite values, nonpositive doses, duplicate times, ordering, missing observations, below-quantification values and predose measurements. Make any sorting, exclusion or substitution explicit. Never infer that a truncated profile is complete.
- Respect global Input and Output settings and independent resource safeguards. Keep default Windows acquisition unlimited. Preserve eligible retained results after output denial or truncation. Page large results, recheck source identity and block stale writes. Progress must reflect completed work. Keep cancellation, restart, workbook replacement, chart-helper accounting and privacy testable.

#### Worksheet functions

Use the following public names as the target formula contract. Settle argument order, optional values, spill layouts, error types, numeric precision, metadata, localization and coexistence of installed add-ins in 10A.01 and 10A.04. Validate [Office function naming](https://learn.microsoft.com/en-us/office/dev/add-ins/excel/custom-functions-naming) and actual host registration. Record any required alias explicitly and test it before advertising parity.

| Worksheet expression | Result and checks |
|---|---|
| `=BESH.PK.NCA(A2:A14,B2:B14,825,"EV")` | Return an opaque NCA handle for a time/concentration profile. Expose optional units, integration method and terminal-window choices. |
| `=BESH.PK.FIT(A2:A14,B2:B14,"EV2",825)` | Return a qualified PK fit handle. Support named models, route-specific input, fixed parameters, starts and weights. |
| `=BESH.PD.FIT(A2:A14,B2:B14,"EMAX")` | Fit effect as a function of concentration. Return a PD handle with the explicit model definition. |
| `=BESH.PK.PARAMS(E2)` | Spill named NCA metrics or fitted parameters with units, availability and eligible uncertainty. Supply the corresponding PD query. |
| `=BESH.PK.PREDICT(E2,G2:G25)` | Return predictions in input order from a fitted PK handle. PD prediction takes concentrations. An NCA-only handle has no compartment model. |
| `=BESH.PK.SIMULATE(E2,J2:M8,G2:G25)` | Reuse the fit with an explicit dosing-event table and requested times. Document the event-table columns and supported route combinations. |

Provide corresponding typed queries for residuals, fit diagnostics, model comparison, bootstrap intervals and BE results. All worksheet functions are free of workbook-writing side effects. Spill values only into Excel-managed output areas. Key caches by workbook/session, model family, normalized inputs, options and version. Test changed dependencies, recalculation, concurrent calls, eviction, invalidation, blocked spills, close/reopen and independent workbooks. A missing or stale handle must never return another fit.

For the 20 scalar functions, map each original `PK_<suffix>` name to a documented `BESH.PK.<suffix>` equivalent. Preserve observed and predicted tail choices. Test each individual argument contract and result against Figure 5 and analytic cases.

| Group | Original suffixes | Count |
|---|---|---:|
| Observed extrema and last sample | `Cmax`, `Tmax`, `Clast`, `Tlast` | 4 |
| Observed moments | `AUCt`, `AUMCt`, `MRTt` | 3 |
| Terminal decline | `Lambdaz`, `Thalf` | 2 |
| Observed-last extrapolation | `AUCi`, `AUMCi`, `MRTi`, `CL`, `Vd` | 5 |
| Fitted-last extrapolation | `Clast_pre`, `AUCi_pre`, `AUMCi_pre`, `MRTi_pre`, `CL_pre`, `Vd_pre` | 6 |

#### Scientific checks

**NCA.** Provide linear, log-linear and linear-up/log-down integration for AUC and AUMC. Use stable limits for equal concentrations and an explicit fallback for nonpositive endpoints. Show interval contributions. Support supplied, back-extrapolated and first-sample IV C0, extravascular lag and infusion duration. Offer user-selected terminal points and automatic adjusted-R² comparison of eligible trailing windows with at least three distinct positive samples. Document peak and infusion-end eligibility, slope sign and tie rules. Return the actual selected rows, λz, half-life, fit quality and extrapolated fraction. Preserve observed metrics if a tail is unestimable.

For end time t and observed or fitted last concentration C, add C/λz to AUC and C × (t/λz + 1/λz²) to AUMC. Report the corresponding MRT, clearance, terminal volume and applicable steady-state volume with infusion correction. Distinguish CL/F and V/F from absolute quantities. Validate dimensional conversions. Include partial AUC and prespecified truncation times for studies that require them.

**Fitting.** Implement curve-stripping starts where applicable, manual starts including MAS and EHC, transformed bounds, parameter constraints and convergence diagnostics. Support unit weights, reciprocal observed or predicted concentrations and their squares with explicit zero/invalid-weight behavior. Specify the objective and when predicted weights update. Return primary and derived parameters, predicted values, residuals, weights, SS/WSS, residual SE, correlation and fit summaries. Provide Jacobian covariance and intervals only when justified. Flag local minima, ill-conditioning, active bounds and non-identifiability. Verify derivatives, finite limiting cases, dose conservation and predictions independently. Keep unavailable estimates distinct from genuine zeros.

**Comparison.** Retain the paper's historical scores n ln(WSS) + 2p and n ln(WSS) + p ln(n) as explicitly labelled compatibility results. For selection, compute AIC = −2 log L + 2k and BIC = −2 log L + k ln(n) with declared likelihood and parameter count including estimated variance. Compare identical retained responses, rows, scales and compatible error models. Show Δᵢ = AICᵢ − min(AIC) and wᵢ = exp(−Δᵢ/2) / Σⱼ exp(−Δⱼ/2). Exclude failed, nonfinite or incomparable candidates with reasons. Test tied fits, extreme differences, normalization, zero WSS and insufficient candidates. An arbitrary weighted objective alone does not establish a likelihood.

**Simulation.** Allow a new dose, time, route and infusion duration per event within the fitted model’s supported inputs. Compare one event with the original prediction and two overlapping events with independently summed profiles when linear superposition applies. For linked PD, combine the concentrations before applying the nonlinear effect curve. Reject incompatible analytes, units or routes and unsupported nonlinear, recycling or steady-state assumptions.

**Bootstrap.** Resample centered residuals on the fitted error scale, account for weighting, reconstruct responses and refit the same model with the same constraints. Use an explicit reproducible seed, replicate count and prespecified minimum valid replicates. Report 95% percentile limits, attempted/successful counts, failure reasons and the uncertainty method. Verify repeatability across scheduling and hosts. Withhold unsupported intervals for dependence, invalid variance models or inadequate refits. Keep subject-level resampling distinct from within-profile residual resampling.

**Crossover BE.** Start with conventional randomized, non-replicate two-sequence, two-period studies. Accept raw positive metrics or explicitly identified natural-log inputs and transform exactly once. Preserve treatment direction and planned endpoint roles. Verify within-subject pairing, sequence consistency, evaluability, predose flags, exclusions and missing periods. Fit sequence, subject within sequence, period and formulation by a specified crossover ANOVA or equivalent mixed model with random subject within sequence. Document error strata, contrast coding, denominator degrees of freedom and estimability.

For log test-minus-reference contrast d, model standard error SE and denominator degrees of freedom ν, report the geometric mean ratio 100 exp(d), its 90% interval 100 exp(d ± t₀.₉₅,ν × SE), both one-sided p-values at 5%, decision, subject counts, variance and within-subject CV where supported. Show the default 80.00%–125.00% interval for applicable conventional comparisons. Prespecify endpoint, precision and boundary rules. Distinguish a missing estimate from failure to demonstrate equivalence. Require all designated primary endpoints for an overall conclusion. Verify balanced and unequal-sequence cohorts, reversed labels, zero variance, mismatched rows and just-inside/on/outside limits against independent fitted contrasts.

Use [ICH M13A, sections 2.2.3–2.2.4](https://database.ich.org/sites/default/files/ICH_M13A_Step4_Final_Guideline_2024_0723.pdf) and the [EMA implementation page](https://www.ema.europa.eu/en/ich-guideline-m13a-bioequivalence-immediate-release-solid-oral-dosage-forms-scientific-guideline) for the applicable single-dose immediate-release context. Cmax and AUC0–t are the usual primary measures there. Include AUC0–∞ as a selectable additional endpoint. Record protocol-specific alternatives explicitly. Do not silently generalize these limits or claim regulatory validation for replicate, scaled, highly variable or narrow-therapeutic-index designs.

**Charts and reports.** Offer automatic observed/fitted XY overlays on linear and logarithmic concentration axes, weighted residuals versus time and fitted values with zero line, multi-subject spaghetti plots grouped by treatment or period, and BE ratio intervals with reference lines. Preserve time spacing, nonpositive observations in tables, explicit log omissions, missing-data gaps and subject boundaries. Prefer native editable charts linked to worksheet ranges. Test shared previews, helper edits, resize, safe removal and permitted fallback. Support per-profile and consolidated worksheet and Word-compatible exports from the retained report, with settings, units, warnings, tables and plots. Formula recalculation must never create a report or chart automatically.

#### Example workbooks

Use all seven input/result pairs from the supplied `pharmacokinetics.xlsx` as private regression cases. Treat saved values as comparators. Require independently calculated references, stated tolerances and explanations for alternative fits. Do not publish analyst metadata or third-party workbook contents without permission.

| Worksheet pair | Control |
|---|---|
| Data 1 → Result 1 | Extravascular NCA, 825 mg. With a zero origin, linear AUC0–t = 83.94 µg·h/mL, Cmax = 24.76 µg/mL at 0.5 h and a five-point λz ≈ 0.08870752 h⁻¹. |
| Data 2 → Result 2 | Extravascular two-compartment fit. Compare the saved macroparameters, derived rates, predictions, residuals and WSS ≈ 5.40549126. |
| Data 3 → PKResult | Inhibitory Emax with E0 near its lower bound. Verify boundary diagnostics and predictions. Preserve the nonstandard result sheet name. |
| Data 4 → Result 4 | Inhibitory Emax without E0. Compare with case 3 on identical observations and explain the extra parameter. |
| Data 5 → Result 5 | Sigmoid Emax. Check the fitted Hill slope near 5.30655 and the predicted effect curve. |
| Data 6 → Result 6 | Simple Emax on the same input as case 5. Compare residuals and eligible model weights. |
| Data 7 → Result 7 | Constant IV infusion over 1.5 h. Linear-up/log-down AUC0–t ≈ 942.77130626 µg·h/mL, Cmax = 72 µg/mL at 5 h and a three-point λz ≈ 0.08548450 h⁻¹. |

Keep Figure 5 separate from Data 1. Its different time/concentration pairs give linear AUCt = 98.11 and AUMCt = 559.7575 with a four-point terminal window. The paper's Tables 2 and 3 supply rounded comparisons for a 100 mg IV bolus and MAS. If underlying observations are missing, record that limitation and use separately labelled synthetic references. Do not infer missing data from fitted results.

Publish original downloadable examples with inputs, exact formula cells, GUI steps, expected outputs, independent calculation notes and interpretation. Include a multi-subject TR/RT dataset, an intentionally inconclusive BE case, a seed-replay bootstrap, an IV model comparison, a repeated-dose simulation and an editable spaghetti chart. Include uncertainty and common error examples. Verify all examples through both hosts and the English and Slovak Help builds.

#### Phase acceptance

1. Maintain one traceability matrix linking every module, UDF and extension to Core tests, Common contracts, Windows controls, Office pane and formula routes, downloadable examples, bilingual Help and verification status. Keep method metadata, ribbon callbacks, worksheet registrations and generated catalogue counts synchronized.
2. Run directly affected Debug unit tests during development. Include independent numerical fixtures, refusal tests, serialization, input/output limits, model-handle lifetime and chart-source tests. Preserve tolerances and test identities. Use the complete integrated Debug regression at 10A.20, including managed, Node, Python, strict Help, served examples, graphics and compiled Office worker checks.
3. Distinguish software verification, simulated workbook interaction and live host observations. Record Windows Excel-DNA, Windows Office.js, Excel Online in Edge, Mac, formula recalculation, save/reopen, stale handles and real chart editing separately. An unobserved host stays unqualified. Carry unresolved host checks into 12.06 and 13.03–13.06.
4. Phase 11 inventories and generalizes the PK/PD registration, typed arguments, asynchronous runtime, spills and handle lifecycle. Retain the PK/PD formulas and regression cases throughout. Phase 10A has no dependency on a later Phase 11 batch.

### 11 · Excel Custom Functions

| ID | Deliverable | Depends on | Risk | Acceptance check |
|---|---|---|---|---|
| 11.01 | Function inventory | 00.02B, 10A.20 | Medium | Classify every export, alias and migration status, including the PK/PD functions already delivered. Reconcile metadata with `methods.yml` and actual registrations. |
| 11.02 | Typed worksheet input | 11.01, 01.02 | High | Match optional arguments, missing data, errors, ranges and spill shapes. |
| 11.03 | JavaScript and WASM runtime | 04.01, 11.02 | High | Generalize the 10A.04 runtime. Test recalculation, metadata, asynchronous results, faults and warm startup across families. |
| 11.04 | Scalar functions | 11.03 | Medium | Verify distributions and tests, locale, errors and cold/warm latency. |
| 11.05 | Vector, matrix and table output | 11.04 | High | Verify dimensions, dynamic spills and blocked destinations. |
| 11.06 | Model handles and cache | 11.03, 06.01 | High | Reuse 10A.12 handle tests. Invalidate stale references across model families, workbooks, reopening and sessions. |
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
| 11.19 | Chart data functions | 11.13 | Medium | Map and test source tables for every advertised plot, including PK/PD diagnostics, simulation and BE. |

### Phase 11A

**Meta-analysis, time-series forecasting and seasonal decomposition**

**Planned · 0/16 accepted.** Schedule this phase after Phase 11 and before Phase 12. The two suites share the Phase 11 worksheet-function runtime and the Phase 10 chart infrastructure. Each can proceed independently once its prerequisites have been met. Existing deployment preparation in 12.01 remains independent.

[Meta-analysis suite](#meta-analysis-suite) · [Time-series suite](#time-series-suite) · [Shared delivery and verification](#shared-delivery-and-verification)

Each feature batch delivers its calculations, typed results, Excel-DNA interface, Office add-in workflow, applicable worksheet functions, English and Slovak Help, worked examples and directly affected unit tests. The last two batches verify the combined product. A planned entry does not authorize implementation.

#### Meta-analysis suite

Users can enter study estimates with standard errors or derive effects from two independent treatment arms. The report shows each included study, its contribution to the pooled estimate, the uncertainty around that estimate and the extent of between-study variation.

| ID | Deliverable | Depends on | Risk | Acceptance check |
|---|---|---|---|---|
| 11A.01 | Study input and effect sizes | 11.01–11.19, 05.03, 05.17 | High | Accept generic estimates with SE or variance, binary events and totals, or continuous means, SDs and group sizes. Verify direction, units, labels, source rows, study independence, exclusions and duplicate detection. |
| 11A.02 | Fixed-effect pooling and heterogeneity | 11A.01 | High | Verify inverse-variance weights, pooled estimate, SE, confidence interval, Cochran’s Q, degrees of freedom, heterogeneity p-value and I². Check a hand calculation and homogeneous studies. |
| 11A.03 | DerSimonian–Laird random effects | 11A.02 | High | Verify the nonnegative between-study variance, revised weights, pooled effect and confidence interval. A zero variance estimate must recover the common-effect weights. |
| 11A.04 | REML random effects and uncertainty | 11A.03 | High | Verify intercept-only restricted maximum likelihood, the zero boundary, convergence, interval method and eligible prediction intervals. Report failed estimation explicitly. |
| 11A.05 | Native forest plots | 11A.02–11A.04, 10.06 | High | Draw study estimates, intervals, weight-scaled squares, a labelled null line and a pooled diamond. Check ratio and difference scales, ordering, clipping, chart links and agreement with the numerical table. |
| 11A.06 | Funnel plots and Egger’s regression test | 11A.02, 06.01, 10.06 | High | Match plotted studies to the model, verify precision orientation and reference limits, and independently reproduce the regression intercept, SE, t statistic, degrees of freedom and two-sided p-value. Test unsuitable inputs. |
| 11A.07 | Integrated meta-analysis report and formulas | 11A.04–11A.06 | High | Compare fixed effect, DL and REML on the same eligible studies. Reconcile effect scales, weights, heterogeneity, plots and worksheet queries. Publish a reproducible workbook with both eligible and unavailable diagnostics. |

**Study definitions.** Support mean difference, standardized mean difference with Hedges’ small-sample correction, risk difference, risk ratio and odds ratio. For a ratio, fit on the log scale and exponentiate the summary and interval endpoints for display. Declare whether incoming estimates and SEs are on the analysis scale. Preserve treatment order and identify which direction favors which arm. Document the sampling-variance estimator and any continuity correction. Flag zero cells and double-zero studies by effect measure. Show included, omitted and adjusted studies with reasons. Require an explicit independent contrast for repeated outcomes or shared controls. Do not silently duplicate a control group.

**Pooling.** For independent effects yᵢ with positive sampling variance vᵢ, use wᵢ = 1/vᵢ, μ = Σwᵢyᵢ/Σwᵢ and SE = √(1/Σwᵢ). With k eligible studies, report Q = Σwᵢ(yᵢ − μ)² and df = k − 1. Label the Q-based I² = 100 × max(0, (Q − df)/Q), with zero for Q = 0 when k ≥ 2. If a variance-based I² is offered, distinguish the convention in reports and reference comparisons. One study can be displayed but cannot establish heterogeneity or a random-effects variance.

For DL, use C = Σwᵢ − Σwᵢ²/Σwᵢ and τ² = max(0, (Q − df)/C) when estimable. For REML, optimize over τ² ≥ 0, compare the boundary with the interior solution and record tolerances and convergence. Never substitute DL silently. Use 1/(vᵢ + τ²) for random-effects pooling. Report τ² and τ, normalized weights, the interval method, and the difference between uncertainty in the pooled mean and a prediction interval for a new study. Specify the critical value, degrees of freedom and availability rule for each interval. Keep model choice independent of the Q-test result.

**Plot and asymmetry conventions.** Use a null of 0 for differences and 1 for ratios. Preserve the existing single-table `ContingencyForestPlot` behavior. Reuse its compatible chart primitives while keeping study weights and pooled estimates explicit. In a funnel plot, put the analysis-scale estimate on the horizontal axis and SE on a reversed vertical axis, with smaller SEs at the top. Label the center and any approximate 95% limits. Keep study IDs available for inspection.

For the original Egger test regress yᵢ/SEᵢ on 1/SEᵢ with an intercept and test that intercept against zero using k − 2 degrees of freedom. Default to an eligible continuous mean-difference example with at least ten independent studies and varying precision. Explain low power, equal precision, degeneracy and possible effect–SE coupling. Withhold the original test for odds ratios and standardized mean differences. An unavailable diagnostic must leave valid pooled results intact. Describe asymmetry as possible small-study effects. The test alone cannot establish publication bias.

**Reference cases.** For effects 0, 1, 2 with SE 0.5 each, expect μ = 1, Q = 8, df = 2, Q-based I² = 75%, DL and REML τ² = 0.75, and conventional random-effects SE = √(1/3). Add unequal-variance cases that distinguish the estimators, a zero-heterogeneity boundary, orientation reversal, a sparse binary table, and a 12-study example with unequal SEs for Egger and the funnel plot. Compare with independently configured R `metafor` fits, recording the exact estimator, interval method and effect conventions. Use the Cochrane Handbook guidance on [meta-analysis](https://www.cochrane.org/authors/handbooks-and-manuals/handbook/current/chapter-10) and [small-study effects](https://www.cochrane.org/authors/handbooks-and-manuals/handbook/current/chapter-13).

#### Time-series suite

Users can select a dated or regularly indexed worksheet series, inspect its seasonal pattern, fit a model and publish forecasts with prediction intervals. The initial scope covers univariate series with one regular seasonal period. Manual model specification and transparent defaults take priority over automatic order searches.

| ID | Deliverable | Depends on | Risk | Acceptance check |
|---|---|---|---|---|
| 11A.08 | Time index, frequency and reference forecasts | 11.01–11.19, 01.02 | High | Validate dates or integer periods, sorting, missing periods, duplicates, frequency, seasonal length and forecast horizon. Preserve source rows. Verify naïve and seasonal-naïve forecasts and future dates. |
| 11A.09 | Seasonal decomposition | 11A.08 | High | Deliver classical additive and multiplicative decomposition plus seasonal-trend decomposition using LOESS (STL). Verify component alignment, seasonal normalization, endpoint gaps, reconstruction and robust STL settings. |
| 11A.10 | Exponential smoothing and Holt trend | 11A.08 | High | Fit simple exponential smoothing and Holt’s linear and damped trends. Expose initial states, smoothing parameters, estimation method, fitted values and multi-step forecasts. Check fixed-parameter recursions. |
| 11A.11 | Seasonal ETS and Holt–Winters | 11A.10 | High | Deliver additive and multiplicative seasonality, explicit error, trend and seasonal choices, supported damping and model-based prediction intervals. Verify state updates, positive-data restrictions and full seasonal cycles. |
| 11A.12 | Basic nonseasonal ARIMA | 11A.08 | High | Fit user-specified ARIMA(p,d,q). Include AR, MA, ARMA and random-walk cases. Check differencing, intercept or drift, likelihood, coefficient signs, root conditions, forecasts and uncertainty. |
| 11A.13 | Seasonal ARIMA | 11A.12 | High | Fit SARIMA(p,d,q)(P,D,Q) with period m. Verify seasonal differencing, multiplicative lag interactions, inverse differencing, initial values and horizons beyond one season. Refuse underidentified specifications clearly. |
| 11A.14 | Forecast comparison, diagnostics and native charts | 11A.09–11A.13, 10.06 | High | Publish observations, fitted values, residuals, components and forecast bands. Verify ACF/PACF, Ljung–Box diagnostics, chronological holdout and rolling-origin MAE, RMSE and MASE against reference forecasts. |

**Input and decomposition.** Keep calendar month, quarter and year steps distinct from fixed elapsed-day intervals. Test leap years, month-end alignment and both Excel date systems. Show gaps before fitting. Reject unsupported irregular or incomplete input and offer an explicit preparation step rather than silently compressing time, inserting zeros or interpolating. Record actual training rows, frequency, forecast origin, horizon and the first forecast date. Require adequate complete cycles and enough usable data after differencing. Fit models on the original analysis series unless a transformation is explicitly selected.

Verify observed = trend + seasonal + remainder for additive methods and observed = trend × seasonal × remainder for classical multiplicative decomposition, wherever defined. Require positive observations for multiplicative decomposition. Center even-period moving averages correctly, preserve unavailable endpoints, and distinguish a descriptive decomposition from a fitted forecasting model. Expose the STL period, smoothing spans and robustness option.

**Model specifications.** For ETS, name the supported error/trend/seasonal combinations, validate initialization and parameter constraints and expose the final states. Reject unsupported combinations explicitly. For ARIMA and SARIMA, identify the estimation method, innovation variance convention, stationarity and invertibility checks, deterministic terms and seasonal period. Make mean and drift choices explicit for the selected differencing orders. Report convergence and identifiability. Preserve valid observations and diagnostics when parameter uncertainty is unavailable. Never silently replace a failed fit with a different model.

**Forecasts and evaluation.** Produce future periods, point forecasts and selectable prediction intervals, including 80% and 95%. State the interval method and scale. Where simulation is needed, expose seed, replicate count and reproducibility. Only compare information criteria for compatible likelihoods on the same data. For out-of-sample comparisons use common origins and horizons, fit every transformation and model exclusively on its training window, and display excluded or failed origins. Compute MASE denominators on training data and flag a zero denominator. Show residual lag conventions, fitted-parameter adjustments and unavailable diagnostic degrees of freedom.

**Reference cases.** A drift-free random walk ending at 10 with known innovation variance 4 forecasts 10 at every horizon and has horizon-four forecast SE 4. A previous level of 10 updated by an observation of 14 at α = 0.5 becomes 12. Add a constant series, deterministic monthly seasonality, a trend with additive and multiplicative cycles, a seeded ARMA series, and a seasonal integrated series. Verify forecasts beyond the first seasonal cycle and an intentionally invalid time index. Compare against R `stats::arima`, `stats::stl`, `stats::decompose`, `stats::HoltWinters` and `forecast::ets` with matched initialization, objectives and parameterization. Use [decomposition](https://otexts.com/fpp3/decomposition.html), [exponential smoothing](https://otexts.com/fpp3/expsmooth.html) and [ARIMA](https://otexts.com/fpp3/arima.html) in *Forecasting: Principles and Practice* as methodological references.

#### Shared delivery and verification

| ID | Deliverable | Depends on | Risk | Acceptance check |
|---|---|---|---|---|
| 11A.15 | Formula, workflow and example reconciliation | 11A.07, 11A.14 | Medium | Reproduce the two suites from worksheet cells and both graphical interfaces. Match outputs, examples, units, chart data, error messages, localized Help links and registration metadata. |
| 11A.16 | Integrated Debug verification and release handoff | 11A.01–11A.15 | High | Reconcile all methods, independent numerical references, host and formula parity, performance, capacity and cancellation. Record live evidence separately and hand the verified inventory to Phases 12 and 13. |

**Implementation boundaries.** Core owns estimation, decomposition, inference and forecasting. Excel.Common owns typed study and time-series inputs, validation, warnings, reports, model-query contracts and chart series. Excel-DNA supplies ribbon entries and fixed Designer dialogs. Office supplies the task pane, cancellable WASM work and worksheet Custom Functions. Reuse existing cache-lifetime, source verification, limits and result-retention policies. Keep formulas free of worksheet-writing side effects. Preserve row identity and disallow silently incomplete studies or truncated series.

**Proposed formula families.** Settle public names and argument order against the Phase 11 catalogue before registration. One fit should supply multiple queries without refitting.

| Family | Proposed names | Worksheet result |
|---|---|---|
| Meta-analysis | `BESH.META.FIT`, `BESH.META.SUMMARY`, `BESH.META.STUDIES`, `BESH.META.EGGER` | Handle, pooled estimates and heterogeneity, study-level effects and weights, eligible asymmetry results. |
| Time-series models | `BESH.TS.ARIMA`, `BESH.TS.SARIMA`, `BESH.TS.ETS` | Typed model handles with explicit order or smoothing specification. |
| Time-series results | `BESH.TS.FORECAST`, `BESH.TS.DIAGNOSTICS`, `BESH.TS.DECOMPOSE` | Dated forecasts with interval columns, diagnostics from retained fits, or aligned decomposition components from the original series. |

Prefer editable native Excel charts linked to visible or managed helper ranges. Verify study and time ordering, axis labels, interval endpoints, exported previews, source edits, resize and safe removal. Explain any static fallback. Test chart and spill behavior when output limits bind. A permission denial must leave the workbook unchanged and the eligible fit available.

Deliver original downloadable workbooks and CSV inputs with cell-by-cell formulas, GUI steps, expected values, plot interpretation and intentionally invalid examples. Cover aggregate continuous and binary studies, a funnel plot with Egger’s test, a seasonal monthly series and comparative forecasts. Maintain English and Slovak instructions, method metadata and contextual Help. Record software versions, data, seeds and numerical tolerances for every independent reference.

Run directly affected Debug unit tests during development, followed by one full Debug regression on the frozen 11A.16 candidate. Include managed, Node, Python, strict Help, formula, graphics and compiled Office worker checks. Verify invalidation, blocked spills, workbook replacement, cancellation and save/reopen. Distinguish simulated workbook tests from live Windows Excel-DNA, desktop Office.js, Excel Online and Mac observations. Carry outstanding live checks into 12.06 and 13.03–13.06.

### 12 · Deployment and versioning

| ID | Deliverable | Depends on | Risk | Acceptance check |
|---|---|---|---|---|
| 12.01 | Local HTTPS and sideloading | 04.07 | Medium | Reproduce setup and diagnose origin, certificate and host issues. |
| 12.02 | Production manifest | 11.03, 11A.16, 12.01 | High | Validate commands, worksheet functions and versioned endpoints against the full inventory, including PK/PD, meta-analysis and forecasting. Remove development URLs. |
| 12.03 | Static deployment and rollback | 12.02 | High | Verify asset hashes, stale caches and recovery across upgrades. |
| 12.04 | Office distribution | 12.03 | High | Document centralized or Marketplace deployment, permissions and host requirements. |
| 12.05 | Windows release lifecycle | 12.03 | Medium | Test signed MSI and both Excel architectures with shared assemblies. |
| 12.06 | Mac and Windows Office integration | 12.04 | High | Publish a host-by-feature capability matrix backed by live checks. |

### 13 · Cross-platform release verification

| ID | Deliverable | Depends on | Risk | Acceptance check |
|---|---|---|---|---|
| 13.01 | Core and Common references | 05.08–11.09, 10A.20, 11A.16 | Medium | Cover every handler, serialized result, warning and repeated operation. Retain PK/PD references, BE contrasts, seeded intervals, study weights, heterogeneity, decomposition and forecast checks. |
| 13.02 | Office integration tests | 04.07, 12.02 | High | Exercise selections, commands, options and invalid input in browser and adapter tests. |
| 13.03 | Cross-host comparison | 13.01, 13.02 | High | Report numerical tolerances, table, chart and metadata differences by feature. |
| 13.04 | Language, access and security | 13.02 | Medium | Test English and Slovak, keyboard use, culture handling and hostile input. |
| 13.05 | Performance and recovery | 13.03 | High | Stress large ranges, repeated formulas, cancellation and memory limits, including large study sets and long seasonal series. |
| 13.06 | Release acceptance | 12.05, 12.06, 13.03–13.05 | High | Verify each promised host in Excel, all release artifacts, Help links, screenshots, signing and deployment instructions. |

## Delivery checks

1. **Agree on scope.** Verify prerequisites against integrated source. Give each approved batch its own branch and record the entry commit. A planned row does not authorize implementation.
2. **Preserve boundaries.** Core owns statistics. Common owns typed requests and results. Hosts own selection, UI, rendering and publication. Keep the .NET Standard 2.0 boundary while Windows requires .NET Framework 4.8.
3. **Prove the calculation.** Match inputs, coding, estimator and conventions to an independent reference. Cover edge cases, refusals and unavailable output. Preserve historical comparisons and justify any new expectations.
4. **Prove the workflow.** Check source identity, consent, cancellation, limits and result reuse. Report managed, simulated workbook and live Excel evidence separately. A release claim requires testing on the named host.
5. **Deliver and record.** Follow the owner’s verification scope for each batch using the [verification suites](../scripts/README.md). Update Help and examples, and preserve the original outcomes. Record owner acceptance and integration separately. Advance the integrated count only after both are confirmed. Keep the Windows installer and Office deployment independent.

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
| 08.07 | Discriminant analysis with separate validation and fitting, including DA1–DA4. The owner accepted tree `330f354055e4a0ad410a26ed9884b4a06a866cba`. Local main integrates it in `1817c03c`. |
| 08.06 | Factor extraction and rotation, including DL3 and FA1–FA7. The owner accepted tree `a0e3ce3b1a58bb23449a86fc233900c796444337`. Local main integrated it in `d8843b21`. |
| 08.05 | Multivariate diagnostics and plot labels, including DL1 and DL2. The owner accepted tree `4a60fd924dca4cf0dda7ebb97f07aaedddf2c577`. Local main integrates it in `5bbdeb58`. |
| 08.04 | Factor and discriminant input review, including FD1–FD3. The owner accepted tree `f8329092ce3d26518b16cb4b147064803b85565a`. Local main integrates it in `fdf606ac`. |
| 08.03 | Hierarchical and k-means clustering. The owner accepted corrected CL1–CL5. Local main integrates accepted tree `777ddd9b9b4aef1a2e31efab4e2a2d99e8ca21ee` in `b5be0164`. Capacity and performance checks carry to 08.05. |
| 08.02 | Correspondence analysis and multiple correspondence analysis. The owner accepted corrected CA1–CA4 at tree `0c2977f36455c1a6667665f77c03918f6cc8f832`. MV4 remains accepted. Local main integrates that exact tree in `8da8d022`. |
| 08.01 | Correlation and covariance PCA with source-linked scores and loadings, plus one-sample, paired and pooled independent Hotelling T² with simultaneous intervals. Office provides basic XY and scree plots. Windows covariance PCA retains exact constant variables when total variance is positive, displays `N/A` for their undefined standardized values and draws advanced views when the fitted directions support them. Integrated in `38a65caf`. |

<details>
<summary>Multivariate acceptance history and verification limits</summary>

The owner accepted corrected 08.06 including DL3 and FA1–FA7 at tree `a0e3ce3b1a58bb23449a86fc233900c796444337`. The historical FA1–FA4 patch start was `83d090f21b0705ddb227720ad1c994cda15b2b5d`. The earlier acceptances were `62263a3f392894ee6c0fc73378399a2c47c3d6d1` for DL3 and FA1–FA4, `0c9b5b9162a1c82b2667e32da243d151f8f6b715` for FA5 and `ba0600557c6fedf201cebe7ff1428538e78d612f` for FA6.

Local main integrates the accepted 08.06 tree in `d8843b219c1af6e7e712b2a5601c62f93e05246c`. At the time, the local tracking ref agreed and the noninteractive GitHub query could not reach port 443. Corrected 08.05 including DL1 and DL2 remains integrated in `5bbdeb588336b270459ed4c040523377efbb8bbb` at tree `4a60fd924dca4cf0dda7ebb97f07aaedddf2c577`.

The owner accepted DA4 and corrected 08.07 at tree `330f354055e4a0ad410a26ed9884b4a06a866cba`. All seven Phase 08 batches are accepted. Local main integrates that exact tree in `1817c03ce04b3a24f32b8b09865eb28c5c5e8b`. At the time, the local tracking ref pointed to the same commit and the live remote query was blocked on port 443.

08.07 adds Office discriminant fitting and keeps optional input review for Factor Analysis and Discriminant Analysis. Both graphical interfaces share retained-sample K-fold feasibility, typed class collision checks and explicit prior validation.

The owner accepted P8C1–P8C19 and closed Phase 08 with recorded limitations. The accepted corrections cover PCA streaming and concurrency, hierarchical clustering, CA and MCA fitting and retained worksheet output, bilingual diagnostics, generated Help and verification tools. All seven batches remain accepted. The corrections add no batch credit, and the original 26 Excel-DNA release-note entries are retained.

The closing campaign passed 32,798 of 32,823 managed tests, 2,165 Node tests and all 526 active Scripts checks. The Debug wrapper stopped after Common. The owner accepted the recorded ANOVA and Common chart-cutoff failures, two Help Python source-literal failures, numeric differences in 15 Windows recordings and the historical Python and Ribbon findings. The full simulated CA and MCA workflows passed with high latency at extreme inputs. Live Excel-DNA, desktop Office.js, Excel Online and real workbook save/reopen were unrun. Mac was unobserved.

MV4 preserves captured workbook names and the explicit unavailable fallback. P8C6 resolved the measured large-PCA overlap timeout. Retain the successful PCA and hierarchical controls during 13.05, alongside CA/MCA capacity, memory, cancellation and recovery checks.

</details>

### Charts

| Batch | Accepted scope and integration status |
|---|---|
| 10.01 | Portable chart document, geometry validation, transport and renderer capability selection |
| 10.02 | Native Office charts, SVG preview, permitted PNG fallback and recovery for mixed worksheet reports. Verified in software with simulated Office interop. Live Excel qualification remains pending. |
| 10.03 | Histograms, categorical histograms, box-and-whisker plots and violin plots in Office, with editable charts or permitted PNG fallback where eligible. Integrated in `6a129752`. |
| 10.04 | Office CDF, ECDF, ROC, normal Q–Q, Kaplan–Meier, Cox and observed and predicted cumulative incidence plots. Includes the Dunnett Help example. Integrated in `a27a14c7`. |
| 10.05 | Shared vector chart geometry and CDF callout placement that preserves nearby curve jumps in SVG previews and PNG output. Integrated in `deea9225`. |
| 10.06 | Multivariate, SPC, agreement and comparison plots, including CF1–CF3. [Accepted software and verification limits](#phase-10). |
| 10.07 | Preview and renderer review, with worksheet consent for supported picture routes. |
| 10.08 | Chart insertion, resize and local SVG, PNG and raster PDF export. |
| 10.09 | Sankey diagrams with staged flows, retained values and ribbon geometry. |
| 10.10 | Polar charts including PL1 typed legend captions and the PL2 dropdown contract. |
| 10.11 | Scatter Plot Matrix and XYZ 3D Scatterplot, including GC1 and GC2. |
| 10.12 | Dumbbell and Ladder, including GC3 independent Dumbbell headings. |
| 10.13 | Bullet Chart, including GC4 target visibility. |
| 10.14 | Convex Hull Plot, including GC5 group differentiation limits and retained tables. |
| 10.15 | Kite Chart with shared scale, source order and missing-value gaps. |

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

## Phase 09

**Process control and propensity scores.** The owner closed Phase 09 on 2026-12-31 with all six batches and P9C1–P9C10 accepted. At closure, 197/276 batches were integrated. The six batches and their corrections were committed, pushed and synchronized at `4a68308ed9ea64818a162c754915f5aaf36f7b83`, tree `8b27483a0aaa91c7eab10934098c518996c69a54`. Corrections add no batch credit.

All 13 directly affected Debug tests, both Debug builds and four generator consistency checks passed at integration. Browser, live Excel-DNA, desktop Office.js, Excel Online and real workbook save/reopen were unrun. Mac remains unobserved.

| ID | Deliverable | Depends on | Risk | Acceptance check |
|---|---|---|---|---|
| 09.01 | Shewhart charts | 01.08, 10.01 | High | Match X-bar and range limits, sample order and rule flags. |
| 09.02 | Multivariate and time-weighted charts | 09.01 | High | Verify T², CUSUM, covariance and rule diagnostics. |
| 09.03 | Nearest-neighbour propensity matching | 01.08, 06.02, 03.03 | High | Retain source rows, fitted scores and reproducible seeded matches. |
| 09.04 | Matching inference and balance | 09.03, 10.02 | High | Check weights, strata, bootstrap inference, sensitivity and Love plot data. |
| 09.05 | Process capability and univariate variants | 09.01 | High | Preserve process limits, phase boundaries and each rule flag. |
| 09.06 | Matching options and overlap | 09.03 | High | Reproduce calipers, trimming, common support and match identities. |
