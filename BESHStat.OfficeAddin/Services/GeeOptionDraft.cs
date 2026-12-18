using System.Globalization;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed class GeeOptionDraft : RegressionModelOptionDraft
{
    private readonly GeeAnalysisOptions defaults;
    private int cluster = -1, visit = -1, offset = -1;
    private RegressionFamily family;
    private RegressionLink link;
    private GeeWorkingCorrelation correlation;
    private GeeStandardError standardError;
    private bool useP, residuals, iterationDetails;
    private string iterations, tolerance, starts, power, dispersion, scaling;

    public GeeOptionDraft(GeeAnalysisOptions options) : base(options.Alpha)
    {
        defaults = options;
        family = options.Family;
        link = options.Link ?? GeeAnalysisOptions.FamilySpecification(family).DefaultLink!.Value;
        correlation = options.Correlation;
        standardError = options.StandardError;
        useP = options.UseP;
        Specification.IncludeIntercept = options.IncludeIntercept;
        residuals = options.Residuals;
        iterationDetails = options.IterationDetails;
        iterations = options.MaximumIterations.ToString(CultureInfo.InvariantCulture);
        tolerance = Number(options.Epsilon);
        starts = string.Join(", ", options.InitialValues?.Select(Number) ?? []);
        power = Number(options.Power ?? 1);
        dispersion = options.Dispersion is { } fixedValue ? Number(fixedValue) : "";
        scaling = Number(options.ScalingFactor);
    }

    public int Cluster { get => cluster; set => SetChoice(ref cluster, value); }
    public int Visit { get => visit; set => SetChoice(ref visit, value); }
    public int Offset { get => offset; set => SetChoice(ref offset, value); }
    public RegressionFamily Family
    {
        get => family;
        set
        {
            if (family == value || GeeAnalysisOptions.FamilySpecification(value) is not { } spec) return;
            family = value;
            if (!spec.SupportedLinks.Contains(link)) link = spec.DefaultLink!.Value;
            power = "1";
            dispersion = "";
            starts = "";
            NotifyChanged();
        }
    }
    public RegressionLink Link
    {
        get => link;
        set
        {
            if (value == link) return;
            link = value;
            power = "1";
            starts = "";
            NotifyChanged();
        }
    }
    public IReadOnlyList<RegressionLink> Links => GeeAnalysisOptions.FamilySpecification(Family).SupportedLinks;
    public GeeWorkingCorrelation Correlation { get => correlation; set => SetChoice(ref correlation, value); }
    public GeeStandardError StandardError { get => standardError; set => SetChoice(ref standardError, value); }
    public bool UseP { get => useP; set => SetFlag(ref useP, value); }
    public bool Residuals { get => residuals; set => SetFlag(ref residuals, value); }
    public bool IterationDetails { get => iterationDetails; set => SetFlag(ref iterationDetails, value); }
    public string Iterations { get => iterations; set => SetChoice(ref iterations, value); }
    public string Tolerance { get => tolerance; set => SetChoice(ref tolerance, value); }
    public string Starts { get => starts; set => SetChoice(ref starts, value); }
    public string Power { get => power; set => SetChoice(ref power, value); }
    public string Dispersion { get => dispersion; set => SetChoice(ref dispersion, value); }
    public string Scaling { get => scaling; set => SetChoice(ref scaling, value); }
    public bool FitControlsValid => int.TryParse(iterations, NumberStyles.None, CultureInfo.InvariantCulture, out var value) &&
        value is >= 1 and <= 10000 && Positive(tolerance) && Positive(scaling) &&
        (Link != RegressionLink.Power || (TryNumber(power, out var exponent) && exponent != 0)) &&
        (Family != RegressionFamily.NegativeBinomial || string.IsNullOrWhiteSpace(dispersion) || Positive(dispersion)) &&
        starts.Length <= 2048 && (string.IsNullOrWhiteSpace(starts) || Starts.Split(',').All(x => TryNumber(x, out _)));
    public override bool IsValid => base.IsValid && FitControlsValid && Links.Contains(Link);

    public override SpreadsheetAnalysisOptions Snapshot() => WithDiagnosticOutput(new GeeAnalysisOptions(Family, Link, Correlation, StandardError,
        ValidAlpha, int.Parse(iterations, CultureInfo.InvariantCulture), Parse(tolerance), UseP, Specification.IncludeIntercept,
        Link == RegressionLink.Power ? Parse(power) : null,
        Family == RegressionFamily.NegativeBinomial && !string.IsNullOrWhiteSpace(dispersion) ? Parse(dispersion) : null,
        Parse(scaling), Residuals, IterationDetails, string.IsNullOrWhiteSpace(Starts) ? null : Starts.Split(',').Select(Parse),
        Cluster, Visit, Weight, Offset));

    protected override void ClearAdditionalRoles() => cluster = visit = offset = -1;

    public override void Reset()
    {
        ResetSpecification();
        Family = defaults.Family;
        Link = defaults.Link ?? GeeAnalysisOptions.FamilySpecification(Family).DefaultLink!.Value;
        Specification.IncludeIntercept = defaults.IncludeIntercept;
        Correlation = defaults.Correlation;
        StandardError = defaults.StandardError;
        UseP = defaults.UseP;
        Residuals = defaults.Residuals;
        IterationDetails = defaults.IterationDetails;
        Iterations = defaults.MaximumIterations.ToString(CultureInfo.InvariantCulture);
        Tolerance = Number(defaults.Epsilon);
        Starts = string.Join(", ", defaults.InitialValues?.Select(Number) ?? []);
        Power = Number(defaults.Power ?? 1);
        Dispersion = defaults.Dispersion is { } fixedValue ? Number(fixedValue) : "";
        Scaling = Number(defaults.ScalingFactor);
        RestoreInheritedAlpha();
    }

    private static double Parse(string text) => double.Parse(text, NumberStyles.Float, CultureInfo.InvariantCulture);
    private static string Number(double value) => value.ToString("R", CultureInfo.InvariantCulture);
    private static bool Positive(string value) => TryNumber(value, out var number) && number > 0;
    private static bool TryNumber(string input, out double value) =>
        double.TryParse(input, NumberStyles.Float, CultureInfo.InvariantCulture, out value) && double.IsFinite(value);
}
