using System.Globalization;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

/// <summary>Localized entry for a public family. Only the active typed roles enter Common.</summary>
public sealed class SampleSizeOptionDraft : AnalysisOptionDraft
{
    private const double MinProbability = .001;
    private const double MaxProbability = .999;
    private sealed record Entry(string Text, string Culture, object? Value)
    {
        public string Display(CultureInfo culture) => Value is IFormattable value && Culture != culture.Name
            ? value.ToString("G", culture) : Text;
    }

    private readonly SampleSizeScalarDraft scalar;
    private readonly Dictionary<string, Entry> edits = new(StringComparer.Ordinal);
    private Entry? alpha;
    private Entry? beta;
    private double effectiveAlpha = .05;

    public SampleSizeOptionDraft(SampleSizeFamily family) : base(.05)
    {
        Family = family;
        Methods = Array.AsReadOnly<SampleSizePlanningMethod>(family switch
        {
            SampleSizeFamily.PairedT => new[] { SampleSizePlanningMethod.PairedTTest },
            SampleSizeFamily.UnpairedT => [SampleSizePlanningMethod.UnpairedTTest,
                SampleSizePlanningMethod.NonInferiorityUnpairedTTest, SampleSizePlanningMethod.EquivalenceUnpairedTTest],
            SampleSizeFamily.SingleProportion => [SampleSizePlanningMethod.SingleProportion],
            SampleSizeFamily.IndependentProportions => [SampleSizePlanningMethod.IndependentProportions,
                SampleSizePlanningMethod.NonInferiorityIndependentProportions, SampleSizePlanningMethod.EquivalenceIndependentProportions],
            SampleSizeFamily.LogRank => [SampleSizePlanningMethod.LogRankSampleSize],
            SampleSizeFamily.Cox => [SampleSizePlanningMethod.CoxEventCountBinaryCovariate,
                SampleSizePlanningMethod.CoxEventCountContinuousCovariate],
            SampleSizeFamily.Icc => [SampleSizePlanningMethod.IccHypothesisTestSampleSize],
            SampleSizeFamily.BlandAltman => [SampleSizePlanningMethod.BlandAltmanLoASampleSize],
            _ => throw new ArgumentOutOfRangeException(nameof(family))
        });
        scalar = new(Methods[0]);
    }

    public SampleSizeFamily Family { get; }
    public IReadOnlyList<SampleSizePlanningMethod> Methods { get; }
    public SampleSizeScalarSchema Schema => scalar.Schema;
    public SampleSizePlanningMethod Method => Schema.Method;
    public bool UsesPower => Schema.Description.BetaVisible;
    public double? TargetPower => !UsesPower ? null : beta is null ? .8 : beta.Value is double value ? 1 - value : null;
    internal override bool PreviewValues => true;
    public override SpreadsheetAnalysisOptions Snapshot() => new SampleSizeAnalysisOptions();

    public void SelectMethod(SampleSizePlanningMethod method)
    {
        if (method == Method) return;
        if (!Methods.Contains(method)) throw new ArgumentOutOfRangeException(nameof(method));
        scalar.Reset(method);
        var active = Schema.Fields.Select(field => RoleKey(field.Role)).ToHashSet(StringComparer.Ordinal);
        foreach (var role in edits.Keys.Where(role => !active.Contains(role) || role == "marginAbsolute").ToArray())
            edits.Remove(role);
        foreach (var field in Schema.Fields)
            if (edits.TryGetValue(RoleKey(field.Role), out var entry)) Store(field.Role, entry);
        NotifyChanged();
    }

    private static string RoleKey(string role) => role switch
    {
        "diff" => "expectedDifference",
        "sdSuperiority" => "sd",
        "kappaSuperiority" => "kappa",
        _ => role
    };

    private static string Format(object? value, CultureInfo culture) => value is IFormattable number
        ? number.ToString("G", culture) : "";

    public string FieldText(SampleSizeScalarField field, CultureInfo culture) =>
        edits.TryGetValue(RoleKey(field.Role), out var entry) ? entry.Display(culture) : Format(field.DefaultValue, culture);

    public string LocalAlpha(CultureInfo culture) => alpha?.Display(culture) ?? Format(effectiveAlpha, culture);
    public string LocalBeta(CultureInfo culture) => beta?.Display(culture) ?? Format(.2, culture);

    public void SetField(string role, string? text, CultureInfo culture)
    {
        var field = Schema.Fields.SingleOrDefault(field => field.Role == role)
            ?? throw new ArgumentException("The field is inactive for this sample-size variant.", nameof(role));
        var entry = Parse(text, culture, field.Kind == SampleSizeScalarKind.ExactInteger);
        edits[RoleKey(role)] = entry;
        Store(role, entry);
        NotifyChanged();
    }

    private void Store(string role, Entry entry)
    {
        if (entry.Value is { } value) scalar.SetValue(role, value);
        else scalar.Omit(role);
    }

    public void SetLocalizedAlpha(string? text, CultureInfo culture)
    {
        alpha = ParseProbability(text, culture);
        SetAlpha(alpha.Value is double value ? value.ToString("G", CultureInfo.InvariantCulture) : "");
    }

    public void SetLocalizedBeta(string? text, CultureInfo culture)
    {
        if (!UsesPower) throw new InvalidOperationException("Beta is inactive for precision planning.");
        beta = ParseProbability(text, culture);
        NotifyChanged();
    }

    internal override void FollowGlobalAlpha(double value)
    {
        effectiveAlpha = Math.Clamp(value, MinProbability, MaxProbability);
        base.FollowGlobalAlpha(effectiveAlpha);
    }

    public void UseGlobalAlpha()
    {
        alpha = null;
        RestoreInheritedAlpha();
    }

    public override void Reset()
    {
        edits.Clear();
        beta = null;
        scalar.Reset(Methods[0]);
        UseGlobalAlpha();
        NotifyChanged();
    }

    public string FieldLabel(string role) => role switch
    {
        "diff" or "expectedDifference" => Family == SampleSizeFamily.PairedT ? "SizingPairedDifference" : "SizingDifference",
        "sd" or "sdSuperiority" => Family == SampleSizeFamily.PairedT ? "SizingPairedSd" : "SizingSharedSd",
        "kappa" or "kappaSuperiority" => "SizingKappa",
        "controlProp" => "SizingControlProportion",
        "experimentalProp" => "SizingExperimentalProportion",
        "prop" => "SizingPlannedProportion",
        "H0Prop" => "SizingNullProportion",
        "marginAbsolute" => Family == SampleSizeFamily.IndependentProportions ? "SizingFractionMargin" : "SizingMargin",
        "hazardRatio" => "SizingHazardRatio",
        "hazardRatioPerUnit" => "SizingHazardRatioUnit",
        "controlEventProportion" => "SizingControlEvent",
        "experimentalEventProportion" => "SizingExperimentalEvent",
        "rSquaredWithOtherCovariates" => "SizingRSquared",
        "overallEventProportion" => "SizingOverallEvent",
        "covariateSd" => "SizingCovariateSd",
        "nullIcc" => "SizingNullIcc",
        "alternativeIcc" => "SizingAlternativeIcc",
        "observationsPerSubjectValue" => "SizingMeasurements",
        "sdDifference" => "SizingPairedSd",
        "desiredHalfWidth" => "SizingHalfWidth",
        "loaMultiplier" => "SizingLoAMultiplier",
        _ => role
    };

    internal (SampleSizeScalarRequest? Request, SpreadsheetValidationReport Validation) Compile()
    {
        var issues = new List<SpreadsheetValidationIssue>();
        foreach (var field in Schema.Fields)
            if (edits.TryGetValue(RoleKey(field.Role), out var entry) && entry.Value is null)
            {
                var blank = string.IsNullOrWhiteSpace(entry.Text);
                if (field.Optional && blank) continue;
                issues.Add(ParseIssue("inputs." + field.Role, blank ? "SizingRequired"
                    : field.Kind == SampleSizeScalarKind.ExactInteger ? "SizingInteger" : "SizingFiniteNumber"));
            }
        if (alpha is { Value: null }) issues.Add(ParseIssue("alpha", "SizingProbabilityRange"));
        if (beta is { Value: null }) issues.Add(ParseIssue("beta", "SizingProbabilityRange"));
        if (issues.Count > 0) return (null, new SpreadsheetValidationReport(issues));
        var compiled = SampleSizeScalarRequest.Compile(Method, scalar.Values, effectiveAlpha, alpha?.Value as double?, beta?.Value as double?);
        if (compiled.Request is not { } request) return (null, compiled.Validation);
        var validation = SampleSizeWorkflow.ValidateCalculator(request);
        return (validation.HasErrors ? null : request, validation);
    }

    private static Entry ParseProbability(string? text, CultureInfo culture)
    {
        var entry = Parse(text, culture, false);
        return entry.Value is double number && number >= MinProbability && number <= MaxProbability ? entry : entry with { Value = null };
    }

    private static Entry Parse(string? text, CultureInfo culture, bool exactInteger)
    {
        text ??= "";
        object? value = null;
        if (exactInteger)
        {
            if (int.TryParse(text, NumberStyles.Integer, culture, out var integer)) value = integer;
        }
        else if (double.TryParse(text, NumberStyles.Float, culture, out var number) && double.IsFinite(number)) value = number;
        return new Entry(text, culture.Name, value);
    }

    private static SpreadsheetValidationIssue ParseIssue(string role, string resource)
        => new("planning.scalar-entry", SpreadsheetValidationSeverity.Error, resource, role);
}
