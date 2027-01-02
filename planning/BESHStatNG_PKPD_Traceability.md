# PK/PD traceability

Phase 10 remains closed at 15/15. The master plan records owner acceptance through 10A.03. This register distinguishes implementation, independent numerical controls, planned contracts and unresolved legacy behavior. The 10A.04 worksheet candidate is pending owner acceptance and native qualification.

## Units and conventions

Use concentration C, elapsed time t and single dose D. The normalized worksheet report uses mg/L, h and mg. Mass, volume and time dimensions are kept through normalization. AUC has units mg·h/L and AUMC has units mg·h²/L. MRT is h, clearance is L/h, volume is L and terminal rate is h⁻¹. Fractional extrapolation is dimensionless. EV uses CL/F and Vz/F with unknown bioavailability F. A positive measured C defines a quantifiable sample in the absence of an entered LLOQ.

For planned compartment models, the unit IV bolus disposition kernel is K(t) = Σ aⱼ exp(−λⱼt), with λⱼ > 0 and aⱼ in L⁻¹. It is zero before the dose. Bolus uses D K(t). Infusion uses (D/T) ∫ max(0,t−T) to t K(u) du. EV uses convolution with kₐ exp(−kₐt), after any specified lag. Normalize absorbed fractions to one and report apparent parameters if F is unknown. A fit must expose macro/micro parameter availability, residuals, fit eligibility and diagnosed nonidentifiability. With repeated or nearly equal poles, evaluate continuous limits rather than dividing a small difference. Workbook references alone cannot resolve flip-flop kinetics or weakly identified compartments.

For planned PD models let H₁(C,K) = C/(K+C) and Hγ(C,K) = C^γ/(K^γ+C^γ), where K > 0, γ > 0 and C ≥ 0. K has the same units as C. E₀, Emax and Imax use the response unit, and γ is dimensionless. For saved inhibitory workbook responses, K = EC50 and Emax is the response at zero concentration. For 305 the lower asymptote is zero. For 306 it is the parameter E₀. Signed change relative to Emax is −Imax H₁, with Imax = Emax for 305 and Imax = Emax − E₀ for 306. The analogous Hγ mappings for 307–308 are provisional until 10A.11.

## Modules

Opening host routes are **PK/PD → Noncompartmental analysis** in Windows and the Office development pane. Both link [English](../BESHStatNG_Help_MkDocs/docs/methods/pk-nca.md) and [Slovak](../BESHStatNG_Help_MkDocs/docs/methods/pk-nca-sk.md) Help and the original downloads therein. Planned modules have prospective equation/test IDs and future Help and examples. They have no active menu or formula route in this candidate.

| Module | Batch and status | Equation, inputs and outputs | Qualification, independent reference and test ID |
|---|---|---|---|
| 101 EV NCA | 10A.02 implemented | Single D, aligned t and C, constructed zero where eligible; observed moments plus terminal exponential tails; CL/F and Vz/F; observed lag bracket. | Fig. 3–4 workflow, Data 1/Result 1, EV original example; `EV_LinearLagTiedPeakAndDifferentLastTails`, `Case1ManualAndAutomatic`. Preserve t and source row. Refuse origin/interval/terminal independently. |
| 102 IV bolus NCA | 10A.02 implemented | Single D, t and C; measured/supplied/first-sample/back-extrapolated C0; exponential tail; CL and Vz; Vss = CL×MRT. | Analytic IV decay and original bolus example; `Bolus_AnalyticExponentialMeasuredOrigin`, `Bolus_OriginExplicitStrategiesAndRefusals`. Origin refusal blocks connected moments. |
| 103 Infusion NCA | 10A.03 implemented | D, t and C, duration T or rate R = D/T; tail after both end and latest peak; raw ratio minus T/2 gives MRT; Vss = CL×MRT. | Data 7/Result 7, original infusion and interleaved examples; `Case7ManualAndAutomatic`, `Infusion_AnalyticQuadratureAfterEndAndResidenceCorrection`, `Infusion_UnsampledEndAndLatePeakRestrictTerminalWindow`. Vz survives an unavailable adjusted MRT. |
| 201 EV one compartment | 10A.08 planned | D times K₁ convolved with first-order absorption; kₐ, kₑ, V/F; C, apparent CL = kₑV/F, exposure. | PK-201 oral analytic curve and equal kₐ/kₑ limit; avoid assuming the slowest pole is elimination. |
| 202 EV one compartment with lag | 10A.08 planned | 201 evaluated at t−lag for t > lag; lag in h and profile metrics. | PK-202 delayed analytic profile and zero-lag recovery; early samples identify lag. |
| 203 EV two compartments | 10A.08 planned | D times K₂ convolved with absorption; kₐ, ordered λ₁,₂ and positive disposition amplitudes subject to physiological mapping. Recover apparent volumes and clearance when identifiable. | PK-203 analytic convolution and Data 2/Result 2; compare weights and starting values explicitly. |
| 204 EV two compartments with lag | 10A.08 planned | 203 translated by lag; units as 203 plus time lag. | PK-204 delayed convolution, continuity and collapse to 203 at zero lag; weakly identified rates. |
| 205 IV bolus one compartment | 10A.06 planned | D K₁ with a₁ = 1/V, λ₁ = CL/V; C, V, CL and half-life. | PK-205 analytic bolus and rounded Table 2; distinguish rounded coefficients from predictions. |
| 206 IV bolus two compartments | 10A.06 planned | D K₂; central and peripheral V with intercompartmental clearance; macro-rate and transfer outputs. | PK-206 two-exponential analytic control and Table 2; near-equal rates and a vanishing component. |
| 207 IV bolus three compartments | 10A.06 planned | D K₃; central V, two peripheral V and two intercompartmental clearances; ordered macro-rates. | PK-207 three-exponential analytic control and Table 2; weak third term and ordering. |
| 208 IV infusion one compartment | 10A.07 planned | R∫K₁ over infusion window, D=RT; C, V, CL and half-life; end at T. | PK-208 loading/washout analytic control; continuity and T→0 holding D fixed. |
| 209 IV infusion two compartments | 10A.07 planned | R∫K₂ with the same disposition parameters as 206; concentration while and after infusion. | PK-209 two-term analytic convolution; sample coverage on both sides of end. |
| 210 IV infusion three compartments | 10A.07 planned | R∫K₃ with the same disposition parameters as 207. | PK-210 three-term analytic convolution; end continuity and component collapse. |
| 211 Multiple absorption sites | 10A.09 planned | D times K₁ convolved with a mixture of immediate kₐ₁ absorption, fraction f, and delayed kₐ₂ absorption, fraction 1−f, with delay in h. Report f, rates and peak times/concentrations when supported. | PK-211 independent convolution, Fig. 1 and rounded Table 3. Require two interior maxima with a resolved intervening minimum and stable separation. |
| 212 Enterohepatic circulation | 10A.10 planned | Oral absorption transfers mass from gut to central; biliary transfer from central to storage, followed by timed release into gut and reabsorption. Rates in h⁻¹, release schedule in h; mass and C follow compartment balance. | PK-212 independent mass balance and Fig. 2. Require two resolved, stable maxima. Zero recycling reduces to the oral model. Apply exact release boundary. |
| 301 Simple Emax | 10A.11 planned | Emax H₁; baseline 0, limit Emax. | PD-301 analytic and Data 6/Result 6; finite C near saturation. |
| 302 Simple Emax with E₀ | 10A.11 planned | E₀ + Emax H₁; baseline E₀, limit E₀+Emax. | PD-302 analytic baseline recovery; insufficient low-C observations. |
| 303 Sigmoid Emax | 10A.11 planned | Emax Hγ; baseline 0, limit Emax. | PD-303 analytic and Data 5/Result 5; γ=1 matches 301. |
| 304 Sigmoid Emax with E₀ | 10A.11 planned | E₀ + Emax Hγ; baseline E₀, limit E₀+Emax. | PD-304 analytic saturating curve; γ=1 matches 302. |
| 305 Inhibitory Emax | 10A.11 planned | Emax × (1 − H₁); baseline Emax, limit 0, with H₁(C,EC50). | PD-305 analytic, monotonic decrease and 13 cached predictions in Data 4/Result 4. Private reference check `Module305SavedResponseScale`. |
| 306 Inhibitory Emax with E₀ | 10A.11 planned | Emax − (Emax − E₀) × H₁; baseline Emax, limit E₀, with H₁(C,EC50). | PD-306 analytic, distinguish signed change from response, and 13 cached predictions in Data 3/PKResult. Private reference check `Module306SavedResponseScale`. |
| 307 Inhibitory sigmoid | 10A.11 planned | Provisional Emax × (1 − Hγ); baseline Emax, limit 0. | PD-307 analytic slope and γ=1 agreement with 305; check γ and K identifiability. |
| 308 Inhibitory sigmoid with E₀ | 10A.11 planned | Provisional Emax − (Emax − E₀) × Hγ; baseline Emax, limit E₀. | PD-308 analytic response direction and γ=1 agreement with 306; check poorly sampled baseline. |
| 400 Worksheet NCA group | 10A.04 candidate | Twenty scalar calls, a single-profile NCA producer and a typed parameter spill. Both hosts select Core metrics by stable identity through the Common catalogue and worksheet preparation path. | UDF-PK-01–20, UDF-PK-NCA and UDF-PK-PARAMS. Figure 5, analytic controls, host registration and lifetime tests below. |

## Scalar worksheet contracts

All 20 legacy identifiers were visible in the pinned XLA bytes. Full source signatures, argument defaults, coercion/error handling and metadata remain **unverified**. The pinned source was inspected statically. Article Figure 5 on publisher page 312 uses 14 paired observations and a four-point terminal window, with linear AUCt 98.11 and AUMCt 559.7575. Data 1 is a separate profile. The legacy article describes linear worksheet moments, observed-last and predicted-last selections. The scalar route returns full binary64 precision. Units are h, mg/L and mg. The [English](../BESHStatNG_Help_MkDocs/docs/methods/pk-nca.md#worksheet-functions) and [Slovak](../BESHStatNG_Help_MkDocs/docs/methods/pk-nca-sk.md#funkcie-harka) worked examples use original downloadable profiles.

The common profile call is `P(time,conc,[route],[integration],[term],[Tinf])` with EV, LINEAR and automatic terminal selection as defaults. Routes are EV, BOLUS and INFUSION. Integration options are LINEAR, LOG-LINEAR and LINEAR-UP/LOG-DOWN. Time and concentration ranges are aligned one-column inputs without headings, relative to a zero dose time. A genuinely blank concentration at a numeric time remains a gap. Manual term is an aligned Boolean/0/1 mask and infusion requires a positive duration in hours. Dose-dependent functions take dose third, followed by these options. Invalid argument type, shape or units produce `#VALUE!`. Unavailable numeric endpoints produce `#N/A`. Invalid numeric domains and overflow produce `#NUM!`. Native precedents propagate where the host can return their error codes. Office maps input-only errors to native `#VALUE!`. The `_pre` suffix uses fitted Clast at the same Tlast as the observed branch.

| Contract ID | Legacy → BESHStatNG | Argument order and result | Formula example |
|---|---|---|---|
| UDF-PK-01 | `PK_Cmax` → `BESH.PK.Cmax` | P. Measured peak magnitude, mg/L. | `=BESH.PK.Cmax(A2:A5,B2:B5)` |
| UDF-PK-02 | `PK_Tmax` → `BESH.PK.Tmax` | P. Earliest time of the measured peak, h. | `=BESH.PK.Tmax(A2:A5,B2:B5)` |
| UDF-PK-03 | `PK_Clast` → `BESH.PK.Clast` | P. Last quantifiable measured concentration, mg/L. | `=BESH.PK.Clast(A2:A5,B2:B5)` |
| UDF-PK-04 | `PK_Tlast` → `BESH.PK.Tlast` | P. Time of the last quantifiable sample, h. | `=BESH.PK.Tlast(A2:A5,B2:B5)` |
| UDF-PK-05 | `PK_AUCt` → `BESH.PK.AUCt` | P. Observed integrated concentration through Tlast, mg·h/L. | `=BESH.PK.AUCt(A2:A5,B2:B5)` |
| UDF-PK-06 | `PK_AUMCt` → `BESH.PK.AUMCt` | P. Observed integrated time times concentration through Tlast, mg·h²/L. | `=BESH.PK.AUMCt(A2:A5,B2:B5)` |
| UDF-PK-07 | `PK_MRTt` → `BESH.PK.MRTt` | P. AUMCt/AUCt, h. | `=BESH.PK.MRTt(A2:A5,B2:B5)` |
| UDF-PK-08 | `PK_Lambdaz` → `BESH.PK.Lambdaz` | P. Negative terminal log concentration slope, h⁻¹. | `=BESH.PK.Lambdaz(A2:A5,B2:B5,"EV","LINEAR")` |
| UDF-PK-09 | `PK_Thalf` → `BESH.PK.Thalf` | P. ln 2/λz, h. | `=BESH.PK.Thalf(A2:A5,B2:B5)` |
| UDF-PK-10 | `PK_AUCi` → `BESH.PK.AUCi` | P. AUCt + observed Clast/λz, mg·h/L. | `=BESH.PK.AUCi(A2:A5,B2:B5)` |
| UDF-PK-11 | `PK_AUMCi` → `BESH.PK.AUMCi` | P. AUMCt + observed tail first moment, mg·h²/L. | `=BESH.PK.AUMCi(A2:A5,B2:B5)` |
| UDF-PK-12 | `PK_MRTi` → `BESH.PK.MRTi` | P. Observed-tail moment ratio, adjusted by Tinf/2 for infusion, h. | `=BESH.PK.MRTi(A2:A5,B2:B5)` |
| UDF-PK-13 | `PK_CL` → `BESH.PK.CL` | time, conc, dose, then P options. Dose/observed-tail AUC∞, L/h; apparent for EV. | `=BESH.PK.CL(A2:A5,B2:B5,825)` |
| UDF-PK-14 | `PK_Vd` → `BESH.PK.Vd` | time, conc, dose, then P options. CL/λz using observed tail, L; terminal volume, apparent for EV. | `=BESH.PK.Vd(A2:A5,B2:B5,825)` |
| UDF-PK-15 | `PK_Clast_pre` → `BESH.PK.Clast_pre` | P. Fitted terminal concentration at the same Tlast, mg/L. | `=BESH.PK.Clast_pre(A2:A5,B2:B5)` |
| UDF-PK-16 | `PK_AUCi_pre` → `BESH.PK.AUCi_pre` | P. AUCt + fitted Clast/λz, mg·h/L. | `=BESH.PK.AUCi_pre(A2:A5,B2:B5)` |
| UDF-PK-17 | `PK_AUMCi_pre` → `BESH.PK.AUMCi_pre` | P. AUMCt + fitted tail first moment, mg·h²/L. | `=BESH.PK.AUMCi_pre(A2:A5,B2:B5)` |
| UDF-PK-18 | `PK_MRTi_pre` → `BESH.PK.MRTi_pre` | P. Fitted-tail moment ratio, adjusted by Tinf/2 for infusion, h. | `=BESH.PK.MRTi_pre(A2:A5,B2:B5)` |
| UDF-PK-19 | `PK_CL_pre` → `BESH.PK.CL_pre` | time, conc, dose, then P options. Dose/fitted-tail AUC∞, L/h; apparent for EV. | `=BESH.PK.CL_pre(A2:A5,B2:B5,825)` |
| UDF-PK-20 | `PK_Vd_pre` → `BESH.PK.Vd_pre` | time, conc, dose, then P options. CL/λz using fitted tail, L; terminal volume, apparent for EV. | `=BESH.PK.Vd_pre(A2:A5,B2:B5,825)` |

The Excel-DNA public export and Office managed dispatch comparisons cover all 20 IDs using the Figure 5 mask at 8, 12, 16 and 24 hours. `Figure5PublicExportsMatchIndependentReference` invokes the compiled Windows wrappers. `OfficePkPrivateFigure5MatchesAllScalarAndSpillValues` invokes the managed dispatcher. `Figure5ManualThroughCommonScalarsAndSpill` checks the same contract at the shared boundary. The separate Office association mock checks metadata and the JavaScript argument/result path. The owner packet records per-function values and errors for each compiled path.

## Handle and spill contracts

| Contract ID | Active candidate call | Named Common checks |
|---|---|---|
| UDF-PK-NCA | `=BESH.PK.NCA(A2:A14,B2:B14,825,"EV")` | `BolusUsesLinearDefaultsAndDoseFreeLogMoments`, `WorksheetValuesPreserveGapsErrorsAndNumericalDomains`, `ProducerBindingsTrackEditsReuseLimitsAndWorkbookEpochs` |
| UDF-PK-PARAMS | `=BESH.PK.PARAMS(E2)` | `InfusionSpillUsesAdjustedResidenceAndBoundaryMetrics`, `UnresolvedNca7FitKeepsObservedEndpointsAndEmptyTails`, `ProducerBindingsTrackEditsReuseLimitsAndWorkbookEpochs` |

The Windows tests `WindowsExportsResolveAndMatchAnalyticBolus`, `WindowsHandlesStayWithProducerAndWorkbookEpoch` and `WindowsUnqualifiedTerminalKeepsMixedSpill` exercise compiled exports with Excel-DNA values and simulated callers. The Office tests `OfficePkAllScalarsMatchIndependentBolusAndSpill`, `OfficePkInvalidateEditedProducersAndFenceWorkbookAndWorker` and `OfficePkSpillsUnresolvedTailAndRetainsObservedResults` exercise the managed wire dispatcher. Node tests use the development registration script and worker listener with mocked Office and workers.

NCA order is `time, conc, dose, route, [timeUnit], [concUnit], [doseUnit], [integration], [terminalMask], [infusionDuration], [ivOrigin], [suppliedC0], [lloq], [cutoff], [partialStart], [partialEnd]`. The default units are h, mg/L and mg, with LINEAR integration and AUTO terminal. Bolus without a measured time-zero concentration requires a supported explicit origin choice. Infusion requires an explicit positive duration. PARAMS returns a snapshot with headers `Endpoint, Value, Unit, Status, Tail`. Unavailable values display as empty strings in Excel alongside their status, and numeric zero remains numeric. Excel manages any blocked spill. Worksheet calls return their own values or arrays.

`BESH.PK.FIT` and `BESH.PD.FIT` are planned fit-family handles with explicit model IDs, weights, starts and fixed parameters. `PREDICT` consumes a compatible fit and requested times or concentrations, returning input order and typed availability. An NCA handle has no compartment prediction. `BESH.PK.SIMULATE` will take a compatible fit, an event table with event time, route, dose and infusion duration, plus a time grid. Supported route/model pairs and event validation belong to 10A.13. Linked PD effect requires a qualified compatible PD fit.

Each host supplies a verified workbook and session scope. The NCA store compares complete typed inputs for reusable producer bindings and issues independent handles for distinct producers. Changed or invalid inputs revoke the previous binding. Explicit invalidation, bounded eviction and lifetime changes remove entries. Wrong-family and malformed handles give `#VALUE!`. Stale and foreign handles give `#N/A`. The 04A.43 policy supplied lifecycle vocabulary. The new NCA family has a separate store and leaves legacy handles on their existing path. Excel-DNA registration and the development manifest resolve the same invariant `BESH.PK.*` names in compiled and mocked checks. Native registration, live recalculation, coexistence and workbook reopening require the host-by-host retest. [Microsoft function names and localization](https://learn.microsoft.com/en-us/office/dev/add-ins/excel/custom-functions-naming).

### NCF1–NCF4 correction coverage

| Correction | Contract and affected evidence |
|---|---|
| NCF1 | A measured zero at the IV bolus dose time remains an audit value. It makes exposure from dose time unavailable and yields `#NUM!` in the 13 dependent scalars and NCA. Independent measurements, qualified terminal metrics and supported local intervals remain available. Verified in Core, Common reports and formulas, compiled Windows wrappers and the Office managed dispatcher. |
| NCF2 | Office producer order is assigned at invocation, including while Office initializes. A late older request cannot overwrite or revive a binding. The Node tests cover pending, completed and invalid replacements, native cancellation and worker/session fencing with a stateful mock. |
| NCF3 | The managed snapshot carries route and partial/cutoff presence for Office wire validation. Office checks the complete five-column table for the stored variant before translating missing cells for display. Complete EV, bolus and infusion responses from the managed dispatcher are compared in both managed and Node tests. |
| NCF4 | Windows retires old bindings before close and verifies a surviving workbook through deferred owner-thread observation. A producer can acquire a fresh token after a cancelled close without activating or saving the workbook. Windows lifecycle mocks cover cancellation, actual close, reopen and shutdown. |

These are focused Debug software checks. Native host behavior and the remaining Office sheet-edit observability limits are recorded separately in the private owner packet.

## Reference cases

The [article](https://doi.org/10.1016/j.cmpb.2010.01.007) Table 1 supplied the module numbering. Figures 1 and 2 distinguish MAS and EHC. Figures 3 and 4 identify the legacy menu and workflow. Figure 5 is the separate scalar control.

| Private input | SHA-256 observed |
|---|---|
| sdarticle.pdf | `4936f402569b63847cf22813d460885e75c7d7c830cf5c210da392428318bdeb` |
| mmc2.xla | `147d73758c925aeef391d177ffaa7657f6af49e1ee3d710722d557172e24fd50` |
| pharmacokinetics.xlsx | `400d958363b03f53d411416b52e1e6af48d20aa04929123d56e160b0c6f98419` |

| Workbook pair | Module and check |
|---|---|
| Data 1 / Result 1 | 101. A2:B14, 825 mg, EV, linear. Manual physical rows 10–14. Independent Decimal calculation and automated comparator recorded in the private review. |
| Data 2 / Result 2 | 203. EV two-compartment planned. |
| Data 3 / PKResult | 306. Saved response decreases from Emax to the lower asymptote E₀. Verify the 13 entries in C9:C21 against A9:A21 using Emax and EC50 from I9:I10 and E₀ from I11 on PKResult. The fitting engine is planned. |
| Data 4 / Result 4 | 305. Saved response decreases from Emax to zero. Verify the 13 entries in C9:C21 against A9:A21 using Emax and EC50 from I9:I10 on Result 4. The fitting engine is planned. |
| Data 5 / Result 5 | 303. Sigmoid Emax. Planned. |
| Data 6 / Result 6 | 301. Simple Emax. Planned. |
| Data 7 / Result 7 | 103. A2:B18, 825 mg, IV constant infusion 1.5 h, linear-up/log-down. Manual physical rows 16–18. Independent Decimal calculation and automated comparator recorded in the private review. |

Rounded article controls for 10A.06 and 10A.09, in order WinNonlin, Scientist, PKSolver. For Table 2, one-compartment bolus A in g/L is 1.4028, 1.4029, 1.4029 and terminal rate in min⁻¹ is 0.0079 in all three suites. Two-compartment PKSolver A and B in g/L are 1.0578 and 0.0478, α and β in min⁻¹ are 0.7832 and 0.0033. Three-compartment PKSolver A, B and C in g/L are 0.6649, 0.0876 and 0.6386, with rates 0.6261, 0.0217 and 0.0025 min⁻¹. For Table 3, absorption fraction is 0.5147 for all three and the delays in h are 2.2962, 2.2862 and 2.2862. The PKSolver rate estimates in h⁻¹ are 7.6226, 1.0587 and 0.0888 and V/F is 20.6145 L. These are rounded result comparisons for planned model fitting. No missing observations are inferred from the fitted summaries.

## Planned extension cross-reference

| Batch | Contract and qualification ID |
|---|---|
| 10A.05 | PK-FIT. Bounded nonlinear fitting, derivative validation, weights, eligible starts, rank loss and cancellation. |
| 10A.12 | PK-HANDLE. Workbook/session, family and output lifecycle, predictions/residuals/diagnostic spills. |
| 10A.13 | PK-SIM. Exact event boundaries, superposition for supported linear PK models and linked PD. |
| 10A.14 | PK-COMPARE. Common likelihood and data, AIC/BIC, ΔAIC, Akaike weights and ties. |
| 10A.15 | PK-BOOT. Seeded residual bootstrap, centered residual/weight policy, failed refits and eligibility. |
| 10A.16 | PK-BE. Keyed NCA endpoints or imports, conventional 2×2 TR/RT crossover, contrast, interval and TOST. |
| 10A.17 | PK-CHART. Native linked diagnostic charts and subject displays after fit/simulation infrastructure. |
| 10A.18 | PK-REPORT. Batch detail and exceptions, bounded publication and consolidated reusable outputs. |
| 10A.19 | PK-TUTORIAL. Reconcile all seven workbooks, original examples, bilingual Help and callable metadata. |
| 10A.20 | PK-QUALIFY. Integrated Debug regression, live-host observations and Phase 11 handoff. |
