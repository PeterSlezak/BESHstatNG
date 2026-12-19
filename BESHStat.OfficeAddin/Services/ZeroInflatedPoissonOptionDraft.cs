using System.Globalization;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed class ZeroInflatedPoissonOptionDraft : RegressionModelOptionDraft
{
    private readonly ZeroInflatedPoissonAnalysisOptions defaults;
    private string iterations, emIterations, epsilon, countStarts, zeroStarts;
    private bool residuals, covariance, iterationDetails;
    private int offset = -1;

    public ZeroInflatedPoissonOptionDraft(ZeroInflatedPoissonAnalysisOptions options) : base(options.Alpha)
    {
        defaults = options;
        iterations = options.MaximumIterations.ToString(CultureInfo.InvariantCulture);
        emIterations = options.EmIterations.ToString(CultureInfo.InvariantCulture);
        epsilon = Format(options.Epsilon);
        countStarts = FormatStarts(options.CountInitialValues);
        zeroStarts = FormatStarts(options.ZeroInitialValues);
        residuals = options.Residuals;
        covariance = options.Covariance;
        iterationDetails = options.IterationDetails;
        ZeroSpecification.Changed += NotifySpecificationChanged;
    }

    public SpecificationDraft ZeroSpecification { get; } = new() { Response = -1 };
    public IReadOnlyList<SpreadsheetModelCategoricalColumn> ZeroLevels { get; private set; } = [];
    public string Iterations { get => iterations; set => SetChoice(ref iterations, value); }
    public string EmIterations { get => emIterations; set => SetChoice(ref emIterations, value); }
    public string Epsilon { get => epsilon; set => SetChoice(ref epsilon, value); }
    public string CountStarts { get => countStarts; set => SetChoice(ref countStarts, value); }
    public string ZeroStarts { get => zeroStarts; set => SetChoice(ref zeroStarts, value); }
    public bool Residuals { get => residuals; set => SetFlag(ref residuals, value); }
    public bool Covariance { get => covariance; set => SetFlag(ref covariance, value); }
    public bool IterationDetails { get => iterationDetails; set => SetFlag(ref iterationDetails, value); }
    public int Offset { get => offset; set => SetChoice(ref offset, value); }
    public bool HasValidIterations => TryIterations(Iterations, out _);
    public bool HasValidEmIterations => TryIterations(EmIterations, out _);
    public bool HasValidEpsilon => TryTolerance(Epsilon, out _);
    public bool HasValidCountStarts => TryStarts(CountStarts, out _);
    public bool HasValidZeroStarts => TryStarts(ZeroStarts, out _);

    public override bool IsValid => base.IsValid && HasValidIterations && HasValidEmIterations &&
        HasValidEpsilon && HasValidCountStarts && HasValidZeroStarts;

    public override SpreadsheetAnalysisOptions Snapshot()
    {
        var alpha = ValidAlpha;
        TryIterations(Iterations, out var maximum);
        TryIterations(EmIterations, out var em);
        TryTolerance(Epsilon, out var tolerance);
        TryStarts(CountStarts, out var count);
        TryStarts(ZeroStarts, out var zero);
        return WithDiagnosticOutput(new ZeroInflatedPoissonAnalysisOptions(alpha, maximum, em, tolerance,
            Residuals, Covariance, IterationDetails, count, zero));
    }

    internal SpreadsheetModelParseOptions ZeroModelOptions(IReadOnlyList<SpecificationColumn> columns)
    {
        var options = ZeroSpecification.ModelOptions(columns);
        options.ResponseColumnIndex = Specification.Response;
        options.Header = Specification.Header;
        options.Missing = Specification.Missing;
        return options;
    }

    internal void CaptureZeroLevels(IReadOnlyList<SpreadsheetModelCategoricalColumn> levels) => ZeroLevels = levels;

    protected override void ClearAdditionalRoles()
    {
        offset = -1;
        ZeroSpecification.ResetRoles();
        ZeroLevels = [];
    }

    public override void Reset()
    {
        ResetSpecification();
        ZeroSpecification.IncludeIntercept = true;
        ZeroSpecification.IgnoreCase = false;
        Iterations = defaults.MaximumIterations.ToString(CultureInfo.InvariantCulture);
        EmIterations = defaults.EmIterations.ToString(CultureInfo.InvariantCulture);
        Epsilon = Format(defaults.Epsilon);
        CountStarts = FormatStarts(defaults.CountInitialValues);
        ZeroStarts = FormatStarts(defaults.ZeroInitialValues);
        Residuals = defaults.Residuals;
        Covariance = defaults.Covariance;
        IterationDetails = defaults.IterationDetails;
        RestoreInheritedAlpha();
    }

    private static string Format(double value) => value.ToString("R", CultureInfo.InvariantCulture);
    private static string FormatStarts(IEnumerable<double>? values) =>
        values is null ? "" : string.Join(", ", values.Select(Format));

    private static bool TryIterations(string text, out int value) =>
        int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out value) && value > 0;

    private static bool TryTolerance(string text, out double value) =>
        double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out value) && double.IsFinite(value) && value > 0;

    private static bool TryStarts(string text, out double[]? values)
    {
        values = null;
        if (text.Length > 2048) return false;
        if (string.IsNullOrWhiteSpace(text)) return true;
        var parts = text.Split(',');
        var starts = new double[parts.Length];
        for (var index = 0; index < parts.Length; index++)
            if (!double.TryParse(parts[index], NumberStyles.Float, CultureInfo.InvariantCulture, out starts[index]) ||
                !double.IsFinite(starts[index])) return false;
        values = starts;
        return true;
    }
}
