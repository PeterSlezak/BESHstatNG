using BESHStatNG.Core.regression;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public abstract class RegressionModelOptionDraft : AnalysisOptionDraft
{
    private bool capturing;
    private int weight = -1;
    private string? sourceIdentity;
    private bool fittedOutput, diagnosticPlots;

    protected RegressionModelOptionDraft(double alpha) : base(alpha)
    {
        Specification = new() { Response = -1, Missing = SpreadsheetIncompleteObservationPolicy.Skip };
        Selection = new(NotifySelectionChanged);
        Specification.Changed += NotifySpecificationChanged;
    }

    public SpecificationDraft Specification { get; }
    public StepwiseOptionDraft Selection { get; }
    internal RegressionEffectModel? ManualSelectionModel => StepwiseTermChoice.ManualModel(Specification, Columns);
    internal bool HasAuthoredTerms => Specification.ManualFormula
        ? !string.IsNullOrWhiteSpace(Specification.FormulaText) : Specification.Terms.Count > 0;
    public IReadOnlyList<StepwiseTermChoice> SelectionTerms => SelectionPreview?.Model.Effects
        .Select(effect => new StepwiseTermChoice(effect.Key, effect.Spec.DisplayNameForCoef ?? effect.Key)).ToArray() ?? [];
    internal RegressionCandidateScope? SelectionPreview { get; private set; }
    internal ArgumentException? SelectionPreviewError { get; private set; }
    public override bool IsValid => base.IsValid && Selection.IsValid && SelectionPreviewError is null;
    public IReadOnlyList<SpecificationColumn> Columns { get; private set; } = [];
    public IReadOnlyList<SpreadsheetModelCategoricalColumn> Levels { get; private set; } = [];
    private long levelsRevision = -1;
    internal IReadOnlyList<SpreadsheetModelCategoricalColumn> PreviewLevels => levelsRevision == Specification.Revision ? Levels : [];
    public int Weight { get => weight; set => SetChoice(ref weight, value); }
    public bool FittedOutput { get => fittedOutput; set => SetFlag(ref fittedOutput, value); }
    public bool DiagnosticPlots { get => diagnosticPlots; set => SetFlag(ref diagnosticPlots, value); }
    protected SpreadsheetAnalysisOptions WithDiagnosticOutput(RegressionSpreadsheetAnalysisOptions options) =>
        options.WithDiagnostics(new(FittedOutput, DiagnosticPlots)).WithSelection(Selection.Snapshot());
    internal override bool PreviewValues => true;
    internal override bool RequiresObservationBinding => true;

    internal void Discover(SpreadsheetRangeData source, SpreadsheetHeaderMode header, IReadOnlyList<SpecificationColumn> columns)
    {
        var identity = (source.WorkbookId, source.WorksheetId, source.Address, header,
            string.Join("\n", columns.Select(c => $"{c.WorksheetColumn}:{c.Name.Length}:{c.Name}"))).ToString();
        if (identity != sourceIdentity)
        {
            capturing = true;
            try
            {
                Specification.ResetRoles();
                Specification.Header = header;
                weight = -1;
                ClearAdditionalRoles();
                Levels = [];
                if (sourceIdentity is not null) Selection.Reset();
                sourceIdentity = identity;
            }
            finally { capturing = false; }
        }
        Columns = columns;
        RefreshSelectionPreview();
    }

    internal void CaptureLevels(IReadOnlyList<SpreadsheetModelCategoricalColumn> levels)
    {
        Levels = levels;
        levelsRevision = Specification.Revision;
    }

    protected void NotifySpecificationChanged()
    {
        if (capturing) return;
        RefreshSelectionPreview();
        NotifyChanged();
    }

    private void NotifySelectionChanged()
    {
        RefreshSelectionPreview();
        NotifyChanged();
    }

    private void RefreshSelectionPreview()
    {
        SelectionPreview = null;
        SelectionPreviewError = null;
        if (!Selection.Enabled || ManualSelectionModel is not { } manual) return;
        try
        {
            var generation = Selection.Generation(manual, HasAuthoredTerms);
            var authored = HasAuthoredTerms || !Selection.Pairs && !Selection.Powers
                ? manual : new RegressionEffectModel(includeIntercept: manual.IncludeIntercept);
            SelectionPreview = RegressionCandidateScope.Create(authored, generation);
            Selection.RememberGeneration(SelectionPreview);
            Selection.Reconcile(SelectionPreview.Model.Effects.Select(effect => effect.Key).ToArray());
        }
        catch (ArgumentException ex) { SelectionPreviewError = ex; }
    }

    internal void ConfigureSelection(SpreadsheetModelParseOptions config)
    {
        if (SelectionPreviewError is { } error) throw error;
        var manual = ManualSelectionModel;
        config.PrepareSelection(Selection.Snapshot(), manual is null ? null : Selection.Generation(manual, HasAuthoredTerms));
    }

    protected virtual void ClearAdditionalRoles() { }

    protected void ResetSpecification()
    {
        Selection.Reset();
        sourceIdentity = null;
        Columns = [];
        Levels = [];
        Specification.ResetRoles();
        Specification.IncludeIntercept = true;
        Specification.Missing = SpreadsheetIncompleteObservationPolicy.Skip;
        Specification.IgnoreCase = false;
        Weight = -1;
        FittedOutput = false;
        DiagnosticPlots = false;
        ClearAdditionalRoles();
    }
}

public sealed class LinearModelOptionDraft : RegressionModelOptionDraft
{
    private readonly LinearModelAnalysisOptions defaults;
    private bool residuals, covariance;
    private LinearModelSumOfSquares sumOfSquares;
    private LinearModelWeightMethod weightMethod;
    private LinearModelWeightScaling scaling;
    private LinearModelCovariance coefficientCovariance;
    private bool auxiliaryIntercept = true, outputObservationWeights;
    private int[] weightingPredictors = [];


    public LinearModelOptionDraft(LinearModelAnalysisOptions options) : base(options.Alpha)
    {
        defaults = options;
        residuals = options.Residuals;
        covariance = options.Covariance;
        sumOfSquares = options.SumOfSquares;
        weightMethod = options.Weighting.Method;
        scaling = options.Weighting.Scaling;
        coefficientCovariance = options.CoefficientCovariance;
        auxiliaryIntercept = options.Weighting.IncludeAuxiliaryIntercept;
        outputObservationWeights = options.OutputObservationWeights;
        weightingPredictors = options.Weighting.Predictors.ToArray();
        Specification.Changed += ClearResponseFromWeightingPredictors;
    }

    public bool Residuals { get => residuals; set => SetFlag(ref residuals, value); }
    public bool Covariance { get => covariance; set => SetFlag(ref covariance, value); }
    public LinearModelSumOfSquares SumOfSquares { get => sumOfSquares; set => SetChoice(ref sumOfSquares, value); }

    public LinearModelWeightMethod DisplayedWeightMethod
    {
        get => weightMethod == LinearModelWeightMethod.FromSelection
            ? Weight < 0 ? LinearModelWeightMethod.Ordinary : LinearModelWeightMethod.Supplied
            : weightMethod;
        set
        {
            if (value == DisplayedWeightMethod) return;
            weightMethod = value;
            scaling = LinearModelWeightScaling.MethodDefault;
            auxiliaryIntercept = true;
            weightingPredictors = [];
            if (value != LinearModelWeightMethod.Supplied) Weight = -1;
            NotifyChanged();
        }
    }

    public LinearModelWeightScaling DisplayedScaling
    {
        get => scaling == LinearModelWeightScaling.MethodDefault
            ? DisplayedWeightMethod >= LinearModelWeightMethod.AbsoluteResidualSd ? LinearModelWeightScaling.MeanOne : LinearModelWeightScaling.Original
            : scaling;
        set => SetChoice(ref scaling, value);
    }

    public bool RequiresWeightingPredictors => LinearModel.RequiresWeightPredictors(DisplayedWeightMethod);
    public IReadOnlyList<int> WeightingPredictors => Array.AsReadOnly(weightingPredictors);
    public void SetWeightingPredictors(int[] predictors)
    {
        weightingPredictors = predictors.ToArray();
        NotifyChanged();
    }

    private void ClearResponseFromWeightingPredictors()
    {
        if (weightingPredictors.Contains(Specification.Response))
            SetWeightingPredictors(weightingPredictors.Where(index => index != Specification.Response).ToArray());
    }

    public bool AuxiliaryIntercept { get => auxiliaryIntercept; set => SetFlag(ref auxiliaryIntercept, value); }
    public event Action? ObservationPresentationChanged;

    public bool OutputObservationWeights
    {
        get => outputObservationWeights;
        set
        {
            if (outputObservationWeights == value) return;
            outputObservationWeights = value;
            ObservationPresentationChanged?.Invoke();
        }
    }
    public LinearModelCovariance CoefficientCovariance { get => coefficientCovariance; set => SetChoice(ref coefficientCovariance, value); }
    internal LinearModelWeightOptions WeightingSnapshot() => new(weightMethod, scaling, weightingPredictors, AuxiliaryIntercept);

    protected override void ClearAdditionalRoles()
    {
        weightMethod = LinearModelWeightMethod.FromSelection;
        scaling = LinearModelWeightScaling.MethodDefault;
        weightingPredictors = [];
        auxiliaryIntercept = true;
    }

    public override SpreadsheetAnalysisOptions Snapshot() =>
        WithDiagnosticOutput(new LinearModelAnalysisOptions(ValidAlpha, SumOfSquares, Residuals, Covariance,
            WeightingSnapshot(), CoefficientCovariance, OutputObservationWeights));

    public override void Reset()
    {
        ResetSpecification();
        SumOfSquares = defaults.SumOfSquares;
        Residuals = defaults.Residuals;
        Covariance = defaults.Covariance;
        CoefficientCovariance = defaults.CoefficientCovariance;
        OutputObservationWeights = defaults.OutputObservationWeights;
        RestoreInheritedAlpha();
    }
}
