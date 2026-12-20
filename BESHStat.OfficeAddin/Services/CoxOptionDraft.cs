using System.Globalization;
using BESHStatNG.Core;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed class CoxOptionDraft : RegressionModelOptionDraft
{
    private readonly CoxAnalysisOptions defaults;
    private CoxOptions settings;
    private int status = -1, stratum = -1;
    private string iterations, epsilon, starts;
    private string predictionTimesText = "";
    private (long Draft, int Status, int Stratum) coefficientDesign;
    private IReadOnlyList<string> coefficients = [];

    public CoxOptionDraft(CoxAnalysisOptions options) : base(options.Options.Alpha)
    {
        defaults = options;
        settings = defaults.Options;
        (iterations, epsilon, starts) = FormatControls(options);
        Specification.IncludeIntercept = false;
        Specification.Missing = options.Model.Missing;
    }

    public int Status { get => status; set => SetChoice(ref status, value); }
    public int Stratum { get => stratum; set => SetChoice(ref stratum, value); }
    public IReadOnlyList<SpecificationColumn> PredictorColumns => Columns
        .Where(column => column.Index != Specification.Response && column.Index != Status && column.Index != Stratum ||
            Specification.Predictors.Contains(column.Index) || Specification.Factors.Contains(column.Index)).ToArray();
    public IReadOnlyList<string> Coefficients =>
        coefficientDesign == (Specification.Revision, Status, Stratum) ? coefficients : [];

    public TieMethod Ties
    {
        get => settings.Ties;
        set
        {
            if (settings.Ties == value) return;
            settings.Ties = value;
            if (value == TieMethod.Exact)
            {
                settings.RobustVariance = false;
                settings.AllResiduals = false;
                settings.PHScoreTest = false;
            }
            NotifyChanged();
        }
    }

    public bool RobustVariance
    {
        get => settings.RobustVariance;
        set
        {
            if (settings.RobustVariance == value || Ties == TieMethod.Exact && value) return;
            settings.RobustVariance = value;
            if (value) settings.PHScoreTest = false;
            NotifyChanged();
        }
    }

    public bool Residuals
    {
        get => settings.AllResiduals;
        set => Update(settings.AllResiduals, value && Ties != TieMethod.Exact, updated => settings.AllResiduals = updated);
    }

    public bool PHScoreTest
    {
        get => settings.PHScoreTest;
        set => Update(settings.PHScoreTest, value && Ties != TieMethod.Exact && !RobustVariance, updated => settings.PHScoreTest = updated);
    }

    public bool Covariance { get => settings.ReturnCovariance; set => Update(settings.ReturnCovariance, value, updated => settings.ReturnCovariance = updated); }
    public bool IterationDetails { get => settings.IterationDetails; set => Update(settings.IterationDetails, value, updated => settings.IterationDetails = updated); }
    public string Iterations { get => iterations; set => SetChoice(ref iterations, value); }
    public string Epsilon { get => epsilon; set => SetChoice(ref epsilon, value); }
    public string Starts { get => starts; set => SetChoice(ref starts, value); }
    public string PredictionTimesText { get => predictionTimesText; set => SetChoice(ref predictionTimesText, value); }
    internal double[]? PredictionTimes
    {
        get
        {
            if (predictionTimesText.Length > 8192) return null;
            var slots = predictionTimesText.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries);
            if (slots.Length is < 1 or > CoxPredictionRequest.MaximumTimeSlots) return null;
            var values = new double[slots.Length];
            for (var index = 0; index < slots.Length; index++)
                if (!TryNumber(slots[index], out values[index]) || values[index] < 0) return null;
            return values;
        }
    }
    public bool HasValidIterations => int.TryParse(iterations, NumberStyles.None, CultureInfo.InvariantCulture, out var value) &&
        value is >= 1 and <= 1_000_000;
    public bool HasValidEpsilon => TryNumber(epsilon, out var value) && value > 0;
    public bool HasValidStarts => starts.Length <= 2048 &&
        (string.IsNullOrWhiteSpace(starts) || StartTokens.All(token => TryNumber(token, out _)));
    public override bool IsValid => base.IsValid && Enum.IsDefined(Ties) && HasValidIterations && HasValidEpsilon && HasValidStarts;
    internal override bool UsePortableErrors => true;

    private string[] StartTokens => starts.Split(',', StringSplitOptions.TrimEntries);

    private void Update(bool current, bool value, Action<bool> assign)
    {
        if (current == value) return;
        assign(value);
        NotifyChanged();
    }

    internal void CaptureCoefficients(IReadOnlyList<string> values)
    {
        coefficientDesign = (Specification.Revision, Status, Stratum);
        coefficients = values;
    }

    protected override void ClearAdditionalRoles()
    {
        status = stratum = -1;
        coefficients = [];
    }

    internal CoxAnalysisOptions Capture(SpreadsheetModelParseOptions model)
    {
        model.IncludeIntercept = false;
        model.MinimumCompleteRows = 1;
        var options = settings.Copy();
        options.Alpha = ValidAlpha;
        options.MaximumIterations = int.Parse(iterations, CultureInfo.InvariantCulture);
        options.Epsilon = double.Parse(epsilon, CultureInfo.InvariantCulture);
        var initialValues = string.IsNullOrWhiteSpace(starts) ? null :
            StartTokens.Select(token => double.Parse(token, CultureInfo.InvariantCulture)).ToArray();
        return new(model, Status, Stratum, options, initialValues);
    }

    public override SpreadsheetAnalysisOptions Snapshot() => Capture(Specification.ModelOptions(Columns));

    public override void Reset()
    {
        ResetSpecification();
        Specification.IncludeIntercept = false;
        Specification.Missing = defaults.Model.Missing;
        settings = defaults.Options;
        predictionTimesText = "";
        (iterations, epsilon, starts) = FormatControls(defaults);
        RestoreInheritedAlpha();
        NotifyChanged();
    }

    private static (string Iterations, string Epsilon, string Starts) FormatControls(CoxAnalysisOptions options) =>
        (options.Options.MaximumIterations.ToString(CultureInfo.InvariantCulture),
            Number(options.Options.Epsilon), string.Join(", ", options.Starts?.Select(Number) ?? []));

    private static string Number(double value) => value.ToString("R", CultureInfo.InvariantCulture);

    private static bool TryNumber(string input, out double value) =>
        double.TryParse(input, NumberStyles.Float, CultureInfo.InvariantCulture, out value) && double.IsFinite(value);
}
