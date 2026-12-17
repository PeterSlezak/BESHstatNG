using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed class LinearModelOptionDraft : AnalysisOptionDraft
{
    private readonly LinearModelAnalysisOptions defaults;
    private bool capturing;
    private bool residuals, covariance;
    private LinearModelSumOfSquares sumOfSquares;
    private int weight = -1;
    private string? sourceIdentity;

    public LinearModelOptionDraft(LinearModelAnalysisOptions options) : base(options.Alpha)
    {
        defaults = options;
        residuals = options.Residuals;
        covariance = options.Covariance;
        sumOfSquares = options.SumOfSquares;
        Specification = new() { Response = -1, Missing = SpreadsheetIncompleteObservationPolicy.Skip };
        Specification.Changed += () => { if (!capturing) NotifyChanged(); };
    }

    public SpecificationDraft Specification { get; }
    public IReadOnlyList<SpecificationColumn> Columns { get; private set; } = [];
    public IReadOnlyList<SpreadsheetModelCategoricalColumn> Levels { get; private set; } = [];
    public int Weight { get => weight; set => SetChoice(ref weight, value); }
    public bool Residuals { get => residuals; set => SetFlag(ref residuals, value); }
    public bool Covariance { get => covariance; set => SetFlag(ref covariance, value); }
    public LinearModelSumOfSquares SumOfSquares { get => sumOfSquares; set => SetChoice(ref sumOfSquares, value); }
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
                Levels = [];
                sourceIdentity = identity;
            }
            finally { capturing = false; }
        }
        Columns = columns;
    }

    internal void CaptureLevels(IReadOnlyList<SpreadsheetModelCategoricalColumn> levels) => Levels = levels;

    public override SpreadsheetAnalysisOptions Snapshot() => new LinearModelAnalysisOptions(ValidAlpha, SumOfSquares, Residuals, Covariance);

    public override void Reset()
    {
        sourceIdentity = null;
        Columns = [];
        Levels = [];
        Specification.ResetRoles();
        Specification.IncludeIntercept = true;
        Specification.Missing = SpreadsheetIncompleteObservationPolicy.Skip;
        Specification.IgnoreCase = false;
        Weight = -1;
        SumOfSquares = defaults.SumOfSquares;
        Residuals = defaults.Residuals;
        Covariance = defaults.Covariance;
        RestoreInheritedAlpha();
    }
}
