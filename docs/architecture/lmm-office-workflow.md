# Linear mixed models in Office

The Office catalog registers `regression.lmm` for `SpreadsheetRangeSetData`
and `PreparedLmmInput`. Both shapes use the shared fixed-design compiler and
the native LMM request and fitter. The engine is shared by the Windows dialog,
worksheet functions and the Office WASM worker.

The pane captures one long-format source rectangle. Response, fixed predictors,
random predictors, subject and any selected visit use a joint analysis sample.
The prepared design records the expanded X and Z names, original column and row
identities, subject keys and exclusions. Fixed and random intercepts are
independent. The same predictor may contribute to X and Z. The shared native
promotion policy determines the effective simple G choice during preparation.
Identity R allows repeated visit labels, gaps, and incomplete subjects. A
selected numeric visit orders observations within a subject. A singleton may
contribute when the design as a whole supports the variance parameters.

| Capability | Windows dialog | Shared engine and worksheet functions | Office task pane |
|---|---|---|---|
| Random intercept and Identity R | Default G and R, both intercepts selected | `V = ZGZᵀ + R` within each subject, with `Z` a column of ones | Same starting choice. Fixed intercept may be toggled. |
| Random slopes | Random slope terms and covariance are selectable | The typed design compiler expands ordered coefficients and the native fitter estimates G | Separate random terms and intercept controls with expanded coefficient preview. Correlated and independent intercept–slope fits use the existing G implementations. |
| Expanded G families | Identity, VC, CS, CSH, AR1, ARH1, TOEP, TOEPH and Unstructured with their dimension constraints | Native constructors consume the ordered Z design | Same families with Identity R and shared data checks. VC can fit slope-only models and unequal coefficient variances. Factor and interaction terms expand through the same compiler as native model syntax. |
| Visit-indexed R | Native selectable structures | Existing visit indexing and block evaluation | Identity only. A fixed visit predictor and an ordering role are independent. |
| ML and REML | Kenward–Roger with ML selects REML and informs the user | The LMM worksheet fit declines ML with Kenward–Roger | The pane discloses requested ML and effective REML before the run. The report retains both. |
| Normal | Large-sample normal | Ordinary covariance and normal tails | Available for ML and REML. |
| Residual df | Residual DF | Ordinary covariance and (n-p) denominator df | Available for ML and REML. |
| Kenward–Roger | Default with REML | Native adjusted covariance, contrast df and term-test scaling where available | The original intercept-only path checks requested inference before worksheet output. Expanded designs retain REML descriptive estimates and ordinary covariance with a hold on KR inference and writing. |
| Satterthwaite and between-within | Satterthwaite appears in the dialog | The worksheet accepts both tokens. The LMM engine resolves both to Wald normal. | Both are declined. Dedicated LMM methods require a separate scientific decision. |
| Predictions and diagnostics | Subject effects, fitted values, residuals, class information and covariance tables | Core publishes subject-keyed random effects and an observation ID axis | The result joins physical source rows and subject keys. Its tables distinguish marginal and conditional values. |

With a random intercept, free compound symmetry and free unstructured R can
absorb the random-intercept covariance. Identity G assigns one variance to all
random coefficients. VC/Diag assigns each coefficient its own variance and
zero covariances. Random Intercept + Slope estimates two variances and a
correlation. G follows the expanded Z column order and R follows observations.
Natural-scale covariance tables and optimizer parameter tables use separate
labels. Conditional diagnostics multiply each row of Z by its subject's full
BLUP vector. The population view uses only X and the estimated fixed effects.

The simple correlated intercept–slope model requires an explicit Projected
BFGS optimizer under REML in Office. In an exact interior control the
Average Information fit terminated at an objective of 45.91560, versus the
verified 45.82523 reached by the existing BFGS modes. The guard applies to the
effective REML choice, including the REML requested by Kenward–Roger.

The pane validates the capture before starting the cancellable .NET WASM
worker. The returned document records the completed fit, availability and
write status. Destination changes retire the pending inspection and consent
while retaining the completed fit. The existing workbook adapter rechecks the
source and exact target immediately before a consented write.

The post-fit selector uses that completed document to focus on keyed fitted
values, requested subject BLUPs or a fixed-effect population mean over the
retained profiles. [Shared fitted artifact lifecycle](fitted-model-artifacts-office.md)

The pane can retain one explicitly selected comparator while the user changes
the current model and deliberately runs a new fit. The shared comparison
checks the captured row, response, group and visit axes and the effective
likelihood. REML also requires an identical fixed design, including its
parameterization. Both models must have successful fits before criterion
differences are available. The comparison preserves each model's settings and
uses the native objective and penalty. ML counts fixed coefficients and
covariance parameters, REML counts covariance parameters, and BIC uses the
retained observation count. Deltas are current minus comparator and carry
no p-value. Selection, destination changes, inspection and writing use
completed results without another fit.

See the [LMM Help and worked examples](../../BESHStatNG_Help_MkDocs/docs/methods/linear-mixed-models-lmm.md)
for the model, editor steps and reproducible worksheet data.
