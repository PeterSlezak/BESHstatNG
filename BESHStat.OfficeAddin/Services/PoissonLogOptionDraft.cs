using System.Globalization;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed class PoissonLogOptionDraft : RegressionModelOptionDraft
{
    private readonly PoissonLogAnalysisOptions defaults;
    private int offset = -1;
    private bool residuals, covariance, iterationDetails;
    private string iterations, epsilon, starts;

    public PoissonLogOptionDraft(PoissonLogAnalysisOptions options) : base(options.Alpha)
    {
        if (options.Family != RegressionFamily.Poisson ||
            GlmFamilyRegistry.OfficeFault(GlmFamilyRegistry.PoissonId, options.Link) is not null)
            throw new ArgumentException("This workflow accepts only the Poisson family with a log link.", nameof(options));
        defaults = options;
        residuals = options.Residuals;
        covariance = options.Covariance;
        iterationDetails = options.IterationDetails;
        iterations = options.MaximumIterations.ToString(CultureInfo.InvariantCulture);
        epsilon = Number(options.Epsilon);
        starts = string.Join(", ", options.InitialValues?.Select(Number) ?? []);
    }

    public int Offset { get => offset; set => SetChoice(ref offset, value); }
    public bool Residuals { get => residuals; set => SetFlag(ref residuals, value); }
    public bool Covariance { get => covariance; set => SetFlag(ref covariance, value); }
    public bool IterationDetails { get => iterationDetails; set => SetFlag(ref iterationDetails, value); }
    public string Iterations { get => iterations; set => SetChoice(ref iterations, value); }
    public string Epsilon { get => epsilon; set => SetChoice(ref epsilon, value); }
    public string Starts { get => starts; set => SetChoice(ref starts, value); }
    public bool HasValidIterations => int.TryParse(iterations, NumberStyles.None, CultureInfo.InvariantCulture, out var value) && value is >= 1 and <= 10000;
    public bool HasValidEpsilon => TryNumber(epsilon, out var value) && value > 0;
    public bool HasValidStarts => starts.Length <= 2048 && (string.IsNullOrWhiteSpace(starts) || StartTokens.All(token => TryNumber(token, out _)));
    public override bool IsValid => base.IsValid && HasValidIterations && HasValidEpsilon && HasValidStarts;

    internal bool StartsMatch(int columns) => string.IsNullOrWhiteSpace(starts) || StartTokens.Length == columns;
    private string[] StartTokens => starts.Split(',', StringSplitOptions.TrimEntries);
    protected override void ClearAdditionalRoles() => offset = -1;

    public override SpreadsheetAnalysisOptions Snapshot() => WithDiagnosticOutput(new PoissonLogAnalysisOptions(ValidAlpha,
        int.Parse(iterations, CultureInfo.InvariantCulture), double.Parse(epsilon, CultureInfo.InvariantCulture),
        Residuals, Covariance, IterationDetails, string.IsNullOrWhiteSpace(starts) ? null :
            StartTokens.Select(token => double.Parse(token, CultureInfo.InvariantCulture))));

    public override void Reset()
    {
        ResetSpecification();
        Residuals = defaults.Residuals;
        Covariance = defaults.Covariance;
        IterationDetails = defaults.IterationDetails;
        Iterations = defaults.MaximumIterations.ToString(CultureInfo.InvariantCulture);
        Epsilon = Number(defaults.Epsilon);
        Starts = string.Join(", ", defaults.InitialValues?.Select(Number) ?? []);
        RestoreInheritedAlpha();
    }

    private static string Number(double value) => value.ToString("R", CultureInfo.InvariantCulture);
    private static bool TryNumber(string input, out double value) =>
        double.TryParse(input, NumberStyles.Float, CultureInfo.InvariantCulture, out value) && double.IsFinite(value);
}
