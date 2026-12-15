# Scalar sample-size execution

The scalar sample-size framework supports thirteen variants in eight families. The four registered Office families cover paired and unpaired t-tests and single and independent proportions. Log-rank, both Cox designs, ICC planning and Bland–Altman precision share the scalar execution path for internal consumers. Advanced public navigation and worksheet output belong to their later batches.

## Shared contracts

1. Use `SampleSizeScalarSchemas.Describe(method)` for the stable variant key, family, active field roles, labels, units, defaults and alpha convention. `ResultFields` gives the ordered result roles and types before execution. The Cox enrollment and event-proportion descriptors require the overall event proportion to be supplied. Beta applies to power-based designs. Bland–Altman uses a desired limit-of-agreement interval half-width and has no beta role.
2. Assemble a `SampleSizeScalarDraft` from the host editor. Host-aware parsing resolves decimal syntax before creating a typed value. `SampleSizeAnalysisInput` captures the raw role values and effective alpha context without an Excel range. `SampleSizeWorkflow.Compile` validates the active roles and creates an immutable `SampleSizeScalarRequest`. Diagnostics target the role or cross-field relation that failed.
3. Use `SampleSizeWorkflow.Prepare(input)` for raw input that still needs validation, or `SampleSizeWorkflow.Prepare(request)` after a successful compile. Both paths use `SampleSizeScalarExecution` and the existing planning policy. Cancellation and ownership of the current draft revision remain at the host boundary.
4. Inspect the returned `SampleSizePreparedResult` for detached fields, typed availability and units. `ToPassiveTables()` represents the established passive projection for internal inspection. The four registered Office families build separate assumptions and result tables, then bind explicit write consent to their inspected output and workbook destination.

The draft distinguishes a defaulted value, a user-supplied value and an explicitly omitted role. For example, omitted Cox R-squared uses zero in the calculation and retains its omission marker. Supplying zero is valid with distinct provenance. Omitting the overall event proportion yields an event requirement and an unavailable enrollment result. Supplying zero for that proportion fails validation. Roles from a different variant fail validation, even when they could occupy the same native textbox.

The public calculators enforce the Windows control range of .001 through .999 for alpha and beta. The shared scalar validator retains the existing numerical domains for internal callers, including the additional one-sided t bound. No conversion between percentages and fractions occurs at the adapter.

The shared Core t sizing calculation checks the strict integer criterion beginning at an estimable design. Paired designs require at least two complete pairs. Independent designs use the implied allocation degrees of freedom and report the control count using the entered ratio rounded down after multiplication. The reported counts must represent nonempty arms, positive pooled degrees of freedom and an integer total. Equivalence evaluates each signed margin distance with the component target and reports the maximum of the component requirements in each arm. The sizing-specific critical-value evaluation is local to these calculations. Capacity and numerical failures remain typed errors in the scalar adapter, so an unsuccessful calculation cannot reach inspection or writing.

The native form uses `Ui12SampleSizeTtestSingleProp` and its own manual Save command. Its mode switches reuse nonblank **positions** in the textbox layout. For example, the fresh binary Cox hazard ratio of .75 can remain .75 on a switch to continuous, where the box is labelled hazard ratio per unit. That positional behavior remains native. Fresh scalar drafts use semantic defaults, including 1.25 for the continuous Cox hazard ratio per unit. The public Office mode switch carries edits only for shared roles and clears the previous margin, dormant values and results. Its reset restores the family defaults.

### Example for an internal consumer

The binary Cox defaults with inherited alpha .05, beta .20, hazard ratio .75, equal allocation and zero R-squared require 380 events. The default event proportion of .40 yields 950 subjects. Omitting the event proportion leaves the same 380 events and makes enrollment unavailable.

```vb
Dim draft As New SampleSizeScalarDraft(SampleSizePlanningMethod.CoxEventCountBinaryCovariate)
draft.Omit("overallEventProportion")
Dim input As New SampleSizeAnalysisInput(draft.Schema.Method, draft.Values, effectiveDefaultAlpha:=0.05R)
Dim compiled = SampleSizeWorkflow.Compile(input)
If Not compiled.Success Then Return
Dim prepared = SampleSizeWorkflow.Prepare(compiled.Request)
If Not prepared.Success Then Return
Dim fields = prepared.Data.Fields
```

In the original scalar framework a host built and compiled a draft and invoked `SampleSizeScalarExecution` directly. The shared workflow adds the detached raw input boundary and common raw/prepared adapter used by the registered basic families. It does not duplicate the calculation, infer analysis identity from cell labels, or convert the legacy text report back into numeric values.

## Public activation boundaries

| Future batch | Internal calculation and checks available | Public host work |
|---|---|---|
| 05.27 | Log-rank event sizing, control/experimental allocation, integer arm sum. Binary and continuous Cox event sizing preserve optional enrollment and R-squared. | Register the public calculators, add native-equivalent editors for the active roles, and bind their reviewed output to destination consent. The Windows dialog fixes the two-sided convention. Existing worksheet functions retain their additional one-sided option. |
| 05.28 | ICC one-way F-test sizing keeps its one-sided alpha, integer ratings per subject and achieved power. Bland–Altman compares the approximate LoA interval half-width with the requested precision and returns a pair count. | Register the public calculators, distinguish sizing from estimation in navigation, and add mode-specific presentation and consent. The Bland–Altman precision editor has no power input. |

The advanced variant keys do not appear in the public Office catalog or its dispatch. The existing passive document shape is available to an internal consumer. It carries no workbook destination or permission to write. Keep public routes restricted to their registered families when creating a result document or a destination plan.

## Verification

`SampleSizeScalarFrameworkTests` covers the thirteen original variants, input presence and ownership, integer and tail conventions, independent search checks, and native text parity. `SampleSizeWorkflowTests` exercises both adapter overloads, validates the schema before execution, and rejects public dispatch of deferred variants. `SampleSizeAdvancedAdapterTests` checks nondefault counts, Cox omission and explicit zero, and role-specific overflow and bracket diagnostics against independently derived constants. `SampleSizeOfficeWorkflowTests` exercises the registered editors and consent lifecycle. Run the focused Debug filter `FullyQualifiedName~SampleSize` for the Common and Office sample-size contracts. The private evidence includes a base R reference and compiled fixture replay covering log-rank arm direction and asymmetric ceilings, Cox enrollment omission, ICC integer and domain bounds, Bland–Altman scale and precision, and the existing bounded refusals. The native control capture uses the compiled Windows form with a locale proxy. It does not instantiate Excel.
