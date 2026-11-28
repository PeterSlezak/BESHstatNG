# 04A.57 — typed Hsu MCB ANOVA integration

Additive `HsuMcbOptions57` and `HsuMcbPrepared57` reuse the admitted input,
existing one-way ANOVA calculation and its actual pooled MSE/df. Prior public
workflow constructor signatures remain; off remains the original legacy route.
Dunnett's explicit control is independent. Neither/either/both options work.
Unavailable MCB retains available ANOVA/Dunnett results; invalid explicitly
enabled options fail before output. No UDF/export/spill or solver changes.

Separate summary, all-group bound table and calibration/driver audit follow
Dunnett and precede existing supplements. Numeric values remain numeric, labels
include identities, exact tied references are retained, all constrained bounds
contain zero and candidate/boundary/only-retained meanings are stated. No fake
p, nonlinear-estimand SE or ordinary zero-exclusion rejection is introduced.

Actual Designer `ckHsuMcb` and `cmbHsuMcbBest` occupy one additional row in
`grpANOVA1MCP`; only that group's height grows. Existing Dunnett positions and
all unrelated controls are preserved. MCB is initially unchecked, highest is
visibly selected, direction is disabled when off and the controls are gated to
one-way ANOVA. One named checkbox handler performs no analysis. Windows captures
direction/alpha on the UI thread and requests the automatic bound plot; the
existing cancellable snapshot/worker/lifecycle route also handles MCB alone.
Common's separate plot request defaults false. 04A.58 supplies the shared MCP
chart implementation in this same task.

Managed tests exercise real Designer initialization/events/options, immutable
capture, grouped workflow, actual whole/bounded screenshot-fixture acquisition
in both layouts and directions, old ANOVA/Tukey parity, simultaneous optional
Dunnett, report types/rows and recording-writer offsets/dimensions. The first
new layout assertion assumed unscaled Designer pixels; managed WinForms font
autoscaling demonstrated otherwise. The corrected test checks actual alignment
and bounds, while the source receipt pins original Designer assignments. No
production layout was changed to accommodate that test. Final unique counts,
commands and receipts are in the consolidated FEATURE_REPORT.

Actual method/data-selection/implementation/What's New Help and canonical
option metadata are updated; generated checksums follow the canonical LF source.
Historical 04A.48 restrictions and inherited failures remain; native Excel,
browser/WASM, Mac/Online, Release and all manual acceptance are NOT_RUN.
