using System.Globalization;
using BESHStatNG.Core.regression;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public abstract class CategoricalLogitOptionDraft : RegressionModelOptionDraft
{
    private readonly CategoricalLogitOptions defaults;
    private int offset = -1;
    private string iterations, tolerance, starts;
    private bool covariance, residuals, iterationDetails;

    protected CategoricalLogitOptionDraft(CategoricalLogitOptions options) : base(options.Alpha)
    {
        defaults = options;
        Specification.IncludeIntercept = options.IncludeIntercept;
        iterations = options.MaximumIterations.ToString(CultureInfo.InvariantCulture);
        tolerance = options.Epsilon.ToString("R", CultureInfo.InvariantCulture);
        starts = string.Join(", ", options.InitialValues?.Select(value => value.ToString("R", CultureInfo.InvariantCulture)) ?? []);
        covariance = options.Covariance;
        residuals = options.Residuals;
        iterationDetails = options.IterationDetails;
    }

    public int Offset { get => offset; set => SetChoice(ref offset, value); }
    public string Iterations { get => iterations; set => SetChoice(ref iterations, value); }
    public string Tolerance { get => tolerance; set => SetChoice(ref tolerance, value); }
    public string Starts { get => starts; set => SetChoice(ref starts, value); }
    public bool Covariance { get => covariance; set => SetFlag(ref covariance, value); }
    public bool Residuals { get => residuals; set => SetFlag(ref residuals, value); }
    public bool IterationDetails { get => iterationDetails; set => SetFlag(ref iterationDetails, value); }
    public IReadOnlyList<CategoricalLogitLevel> OutcomeLevels { get; private set; } = [];
    internal void CaptureOutcome(PreparedCategoricalLogitInput input) => OutcomeLevels =
        input.Options is OrdinalLogitOptions { ReverseOrder: true } ? input.Levels.Reverse().ToArray() : input.Levels;

    public override bool IsValid => base.IsValid && FitControlsValid;
    public bool FitControlsValid => int.TryParse(iterations, NumberStyles.None, CultureInfo.InvariantCulture, out var value) &&
        value is >= 1 and <= 10000 && TryNumber(tolerance, out var epsilon) && epsilon > 0 &&
        starts.Length <= 2048 && (string.IsNullOrWhiteSpace(starts) || Starts.Split(',').All(x => TryNumber(x, out _)));

    protected int IterationLimit => int.Parse(Iterations, CultureInfo.InvariantCulture);
    protected double Epsilon => Parse(Tolerance);
    protected double[]? InitialValues => string.IsNullOrWhiteSpace(Starts) ? null : Starts.Split(',').Select(Parse).ToArray();
    private static double Parse(string value) => double.Parse(value, NumberStyles.Float, CultureInfo.InvariantCulture);
    private static bool TryNumber(string value, out double result) =>
        double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out result) && double.IsFinite(result);

    protected override void ClearAdditionalRoles()
    {
        offset = -1;
        OutcomeLevels = [];
        ClearOutcomeSelection();
    }

    protected abstract void ClearOutcomeSelection();

    public override void Reset()
    {
        ResetSpecification();
        Specification.IncludeIntercept = defaults.IncludeIntercept;
        Iterations = defaults.MaximumIterations.ToString(CultureInfo.InvariantCulture);
        Tolerance = defaults.Epsilon.ToString("R", CultureInfo.InvariantCulture);
        Starts = string.Join(", ", defaults.InitialValues?.Select(value => value.ToString("R", CultureInfo.InvariantCulture)) ?? []);
        Covariance = defaults.Covariance;
        Residuals = defaults.Residuals;
        IterationDetails = defaults.IterationDetails;
        RestoreInheritedAlpha();
    }
}

public sealed class MultinomialLogitDraft : CategoricalLogitOptionDraft
{
    private const string First = "first", Last = "last";
    private string baselineChoice;

    public MultinomialLogitDraft(MultinomialLogitOptions options) : base(options) =>
        baselineChoice = options.BaselineKey ?? (options.Reference == ReferenceCategory.First ? First : Last);

    public string BaselineChoice { get => baselineChoice; set => SetChoice(ref baselineChoice, value); }
    protected override void ClearOutcomeSelection() => baselineChoice = Last;
    public override SpreadsheetAnalysisOptions Snapshot() => WithDiagnosticOutput(new MultinomialLogitOptions(
        baselineChoice == First ? ReferenceCategory.First : ReferenceCategory.Last,
        baselineChoice is First or Last ? null : baselineChoice, Specification.IncludeIntercept,
        ValidAlpha, IterationLimit, Epsilon, Covariance, Residuals, IterationDetails, InitialValues, Weight, Offset));
}

public sealed class OrdinalLogitDraft : CategoricalLogitOptionDraft
{
    private string[]? order;
    private bool reverse;

    public OrdinalLogitDraft(OrdinalLogitOptions options) : base(options)
    {
        order = options.LevelOrder?.ToArray();
        reverse = options.ReverseOrder;
    }

    public bool Reverse { get => reverse; set => SetFlag(ref reverse, value); }
    public bool HasCustomOrder => order is not null;
    public IReadOnlyList<CategoricalLogitLevel> OrderedLevels => order is null ? OutcomeLevels :
        order.Select(key => OutcomeLevels.FirstOrDefault(level => level.Value.Key == key)).OfType<CategoricalLogitLevel>().ToArray();

    public void Move(string key, int delta)
    {
        var reordered = order?.ToArray() ?? OutcomeLevels.Select(level => level.Value.Key).ToArray();
        var index = Array.IndexOf(reordered, key);
        if (index < 0 || index + delta < 0 || index + delta >= reordered.Length) return;
        (reordered[index], reordered[index + delta]) = (reordered[index + delta], reordered[index]);
        order = reordered;
        NotifyChanged();
    }

    public void AutomaticOrder()
    {
        if (order is null) return;
        order = null;
        NotifyChanged();
    }

    protected override void ClearOutcomeSelection() => order = null;
    public override void Reset() { base.Reset(); Reverse = false; }
    public override SpreadsheetAnalysisOptions Snapshot() => WithDiagnosticOutput(new OrdinalLogitOptions(order, Reverse, ValidAlpha,
        IterationLimit, Epsilon, Covariance, Residuals, IterationDetails, InitialValues, Weight, Offset));
}
