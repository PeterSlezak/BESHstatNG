# Linear mixed models in Office

The Office catalog registers `regression.lmm` for `SpreadsheetRangeSetData`
and `PreparedLmmInput`. Both shapes use the shared fixed-design compiler and
the native LMM request and fitter. The engine is shared by the Windows dialog,
worksheet functions and the Office WASM worker.

The pane captures one long-format source rectangle. Response, fixed predictors,
subject and any selected visit are screened together. The prepared design
captures expanded coefficient names, original column and row identities,
subject keys and exclusions. LMM uses a separate ones column for the random
intercept. The fixed intercept is an independent choice. A selected numeric
visit can order observations inside a subject. Identity R allows repeated visit
labels, gaps and incomplete subjects. A subject can contribute a single row
when the overall design still identifies both variance components.

| Capability | Windows dialog | Shared engine and worksheet functions | Office task pane |
|---|---|---|---|
| Random intercept and Identity R | Default G and R, both intercepts selected | `V = ZGZᵀ + R` within each subject, with `Z` a column of ones | Same starting choice. Fixed intercept may be toggled. |
| Random slopes and other G structures | Supported where dimensions and design permit | Existing typed designs and covariance implementations | Random slopes and extended G requests are rejected. |
| Visit-indexed R | Native selectable structures | Existing visit indexing and block evaluation | Identity only. A fixed visit predictor and an ordering role are independent. |
| ML and REML | Kenward–Roger with ML selects REML and informs the user | The LMM worksheet fit declines ML with Kenward–Roger | The pane discloses requested ML and effective REML before the run. The report retains both. |
| Normal | Large-sample normal | Ordinary covariance and normal tails | Available for ML and REML. |
| Residual df | Residual DF | Ordinary covariance and (n-p) denominator df | Available for ML and REML. |
| Kenward–Roger | Default with REML | Native adjusted covariance, contrast df and term-test scaling where available | Requested inference is checked before worksheet output. The report separates ordinary covariance and available adjustment. |
| Satterthwaite and between-within | Satterthwaite appears in the dialog | The worksheet accepts both tokens. The LMM engine resolves both to Wald normal. | Both are declined. Dedicated LMM methods require a separate scientific decision. |
| Predictions and diagnostics | Subject effects, fitted values, residuals, class information and covariance tables | Core publishes subject-keyed random effects and an observation ID axis | The result joins physical source rows and subject keys. Its tables distinguish marginal and conditional values. |

With a random intercept, free compound symmetry and free unstructured R can
absorb the random-intercept covariance. Office admits the identifiable
two-component Random Intercept G plus Identity R parameterization. Both
variance labels use the response variance scale. If an optimizer-scale value
is present in diagnostic output, it is labelled separately.

The pane validates the capture before starting the cancellable .NET WASM
worker. The returned document records the completed fit, availability and
write status. Destination changes retire the pending inspection and consent
while retaining the completed fit. The existing workbook adapter rechecks the
source and exact target immediately before a consented write.

The post-fit selector uses that completed document to focus on keyed fitted
values, requested subject BLUPs or a fixed-effect population mean over the
retained profiles. [Shared fitted artifact lifecycle](fitted-model-artifacts-office.md)

See the [LMM Help and worked examples](../../BESHStatNG_Help_MkDocs/docs/methods/linear-mixed-models-lmm.md)
for the model, editor steps and reproducible worksheet data.
