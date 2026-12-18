using System.Globalization;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public abstract class GlmOptionDraft : RegressionModelOptionDraft
{
    private readonly (int Iterations, double Epsilon, bool Residuals, bool Covariance, bool History, string Starts) defaults;
    private int offset = -1;
    private bool residuals, covariance, iterationDetails;
    private string iterations, epsilon, starts;

    protected GlmOptionDraft(double alpha, int maximumIterations, double tolerance, bool showResiduals, bool showCovariance,
        bool showHistory, IReadOnlyList<double>? initialValues) : base(alpha)
    {
        defaults = (maximumIterations, tolerance, showResiduals, showCovariance, showHistory,
            string.Join(", ", initialValues?.Select(Number) ?? []));
        residuals = defaults.Residuals;
        covariance = defaults.Covariance;
        iterationDetails = defaults.History;
        iterations = defaults.Iterations.ToString(CultureInfo.InvariantCulture);
        epsilon = Number(defaults.Epsilon);
        starts = defaults.Starts;
    }

    public int Offset { get => offset; set => SetChoice(ref offset, value); }
    public bool Residuals { get => residuals; set => SetFlag(ref residuals, value); }
    public bool Covariance { get => covariance; set => SetFlag(ref covariance, value); }
    public bool IterationDetails { get => iterationDetails; set => SetFlag(ref iterationDetails, value); }
    public string Iterations { get => iterations; set => SetChoice(ref iterations, value); }
    public string Epsilon { get => epsilon; set => SetChoice(ref epsilon, value); }
    public string Starts { get => starts; set => SetChoice(ref starts, value); }
    protected virtual int MinimumIterations => 1;
    protected virtual int MaximumIterations => 10000;
    public bool HasValidIterations => int.TryParse(iterations, NumberStyles.None, CultureInfo.InvariantCulture, out var value)
        && value >= MinimumIterations && value <= MaximumIterations;
    public bool HasValidEpsilon => TryNumber(epsilon, out var value) && value > 0;
    public bool HasValidStarts => starts.Length <= 2048 && (string.IsNullOrWhiteSpace(starts) || StartTokens.All(token => TryNumber(token, out _)));
    public override bool IsValid => base.IsValid && HasValidIterations && HasValidEpsilon && HasValidStarts;

    internal bool StartsMatch(int columns) => string.IsNullOrWhiteSpace(starts) || StartTokens.Length == columns;
    private string[] StartTokens => starts.Split(',', StringSplitOptions.TrimEntries);
    protected override void ClearAdditionalRoles() => offset = -1;

    public override SpreadsheetAnalysisOptions Snapshot() => WithDiagnosticOutput(CreateOptions(ValidAlpha,
        int.Parse(iterations, CultureInfo.InvariantCulture), double.Parse(epsilon, CultureInfo.InvariantCulture),
        Residuals, Covariance, IterationDetails, string.IsNullOrWhiteSpace(starts) ? null :
            StartTokens.Select(token => double.Parse(token, CultureInfo.InvariantCulture))));

    protected abstract RegressionSpreadsheetAnalysisOptions CreateOptions(double alpha, int iterations, double epsilon,
        bool residuals, bool covariance, bool history, IEnumerable<double>? starts);

    public override void Reset()
    {
        ResetSpecification();
        Residuals = defaults.Residuals;
        Covariance = defaults.Covariance;
        IterationDetails = defaults.History;
        Iterations = defaults.Iterations.ToString(CultureInfo.InvariantCulture);
        Epsilon = Number(defaults.Epsilon);
        Starts = defaults.Starts;
        RestoreInheritedAlpha();
    }

    private static string Number(double value) => value.ToString("R", CultureInfo.InvariantCulture);
    private static bool TryNumber(string input, out double value) =>
        double.TryParse(input, NumberStyles.Float, CultureInfo.InvariantCulture, out value) && double.IsFinite(value);
}

public sealed class PoissonLogOptionDraft : GlmOptionDraft
{
    public PoissonLogOptionDraft(PoissonLogAnalysisOptions options)
        : base(options.Alpha, options.MaximumIterations, options.Epsilon, options.Residuals, options.Covariance,
            options.IterationDetails, options.InitialValues)
    {
        if (options.Family != RegressionFamily.Poisson ||
            GlmFamilyRegistry.OfficeFault(GlmFamilyRegistry.PoissonId, options.Link) is not null)
            throw new ArgumentException("This workflow accepts only the Poisson family with a log link.", nameof(options));
    }

    protected override RegressionSpreadsheetAnalysisOptions CreateOptions(double alpha, int iterations, double epsilon,
        bool residuals, bool covariance, bool history, IEnumerable<double>? starts) =>
        new PoissonLogAnalysisOptions(alpha, iterations, epsilon, residuals, covariance, history, starts);
}

public sealed class GaussianIdentityOptionDraft : GlmOptionDraft
{
    public GaussianIdentityOptionDraft(GaussianIdentityAnalysisOptions options)
        : base(options.Alpha, options.MaximumIterations, options.Epsilon, options.Residuals, options.Covariance,
            options.IterationDetails, options.InitialValues)
    {
        if (options.Family != RegressionFamily.Gaussian ||
            GlmFamilyRegistry.OfficeFault(GlmFamilyRegistry.GaussianId, options.Link) is not null)
            throw new ArgumentException("This workflow requires Gaussian with an identity link.", nameof(options));
    }

    protected override RegressionSpreadsheetAnalysisOptions CreateOptions(double alpha, int iterations, double epsilon,
        bool residuals, bool covariance, bool history, IEnumerable<double>? starts) =>
        new GaussianIdentityAnalysisOptions(alpha, iterations, epsilon, residuals, covariance, history, starts);
}

public sealed class NegativeBinomial2OptionDraft : GlmOptionDraft
{
    public NegativeBinomial2OptionDraft(NegativeBinomial2AnalysisOptions options)
        : base(options.Alpha, options.MaximumIterations, options.Epsilon, options.Residuals, options.Covariance,
            options.IterationDetails, options.InitialValues)
    {
        if (options.Family != RegressionFamily.NegativeBinomial ||
            GlmFamilyRegistry.OfficeFault(GlmFamilyRegistry.NegativeBinomial2Id, options.Link) is not null)
            throw new ArgumentException("This workflow requires estimated-dispersion NB2 with a log link.", nameof(options));
    }

    protected override int MinimumIterations => 8;
    protected override int MaximumIterations => int.MaxValue;

    protected override RegressionSpreadsheetAnalysisOptions CreateOptions(double alpha, int iterations, double epsilon,
        bool residuals, bool covariance, bool history, IEnumerable<double>? starts) =>
        new NegativeBinomial2AnalysisOptions(alpha, iterations, epsilon, residuals, covariance, history, starts);
}
