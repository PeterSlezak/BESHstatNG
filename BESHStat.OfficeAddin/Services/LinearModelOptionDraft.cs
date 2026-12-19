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
        Specification.Changed += NotifySpecificationChanged;
    }

    public SpecificationDraft Specification { get; }
    public IReadOnlyList<SpecificationColumn> Columns { get; private set; } = [];
    public IReadOnlyList<SpreadsheetModelCategoricalColumn> Levels { get; private set; } = [];
    public int Weight { get => weight; set => SetChoice(ref weight, value); }
    public bool FittedOutput { get => fittedOutput; set => SetFlag(ref fittedOutput, value); }
    public bool DiagnosticPlots { get => diagnosticPlots; set => SetFlag(ref diagnosticPlots, value); }
    protected SpreadsheetAnalysisOptions WithDiagnosticOutput(RegressionSpreadsheetAnalysisOptions options) =>
        options.WithDiagnostics(new(FittedOutput, DiagnosticPlots));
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
                sourceIdentity = identity;
            }
            finally { capturing = false; }
        }
        Columns = columns;
    }

    internal void CaptureLevels(IReadOnlyList<SpreadsheetModelCategoricalColumn> levels) => Levels = levels;

    protected void NotifySpecificationChanged()
    {
        if (!capturing) NotifyChanged();
    }

    protected virtual void ClearAdditionalRoles() { }

    protected void ResetSpecification()
    {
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

    public LinearModelOptionDraft(LinearModelAnalysisOptions options) : base(options.Alpha)
    {
        defaults = options;
        residuals = options.Residuals;
        covariance = options.Covariance;
        sumOfSquares = options.SumOfSquares;
    }

    public bool Residuals { get => residuals; set => SetFlag(ref residuals, value); }
    public bool Covariance { get => covariance; set => SetFlag(ref covariance, value); }
    public LinearModelSumOfSquares SumOfSquares { get => sumOfSquares; set => SetChoice(ref sumOfSquares, value); }

    public override SpreadsheetAnalysisOptions Snapshot() =>
        WithDiagnosticOutput(new LinearModelAnalysisOptions(ValidAlpha, SumOfSquares, Residuals, Covariance));

    public override void Reset()
    {
        ResetSpecification();
        SumOfSquares = defaults.SumOfSquares;
        Residuals = defaults.Residuals;
        Covariance = defaults.Covariance;
        RestoreInheritedAlpha();
    }
}
