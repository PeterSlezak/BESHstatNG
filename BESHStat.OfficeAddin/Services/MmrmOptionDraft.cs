using System.Globalization;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed class MmrmOptionDraft : RegressionModelOptionDraft
{
    private readonly MmrmAnalysisOptions defaults;
    private MixedModelWorkflowOptions settings;
    private MixedModelReportOptions report;
    private string iterations, epsilon;

    public MmrmOptionDraft(MmrmAnalysisOptions options) : base(options.Report.Alpha)
    {
        defaults = options;
        settings = defaults.Options;
        report = defaults.Report;
        (iterations, epsilon) = FormatControls(settings);
        Specification.IncludeIntercept = options.Model.IncludeIntercept;
        Specification.Missing = options.Model.Missing;
    }

    public IReadOnlyList<SpecificationColumn> FixedColumns => Columns
        .Where(column => column.Index != Specification.Response && column.Index != Specification.Subject ||
            Specification.Predictors.Contains(column.Index) || Specification.Factors.Contains(column.Index)).ToArray();

    public string Covariance { get => settings.ResidualStructure; set => Update(settings.ResidualStructure, value, updated => settings.ResidualStructure = updated); }
    public string FitMethod { get => settings.FitMethod; set => Update(settings.FitMethod, value, updated => settings.FitMethod = updated); }
    public string Inference { get => settings.Inference; set => Update(settings.Inference, value, updated => settings.Inference = updated); }
    public string Optimizer { get => settings.Optimizer; set => Update(settings.Optimizer, value, updated => settings.Optimizer = updated); }
    public string Gradient { get => settings.Gradient; set => Update(settings.Gradient, value, updated => settings.Gradient = updated); }
    public string Iterations { get => iterations; set => SetChoice(ref iterations, value); }
    public string Epsilon { get => epsilon; set => SetChoice(ref epsilon, value); }
    public bool IterationDetails { get => settings.IterationDetails; set => Update(settings.IterationDetails, value, updated => settings.IterationDetails = updated); }
    public bool Diagnostics { get => report.Diagnostics; set => Update(report.Diagnostics, value, updated => report.Diagnostics = updated); }
    public bool Residuals { get => report.Residuals; set => Update(report.Residuals, value, updated => report.Residuals = updated); }
    public bool ResidualCovariance { get => report.ResidualCovariance; set => Update(report.ResidualCovariance, value, updated => report.ResidualCovariance = updated); }
    public bool ClassInformation { get => report.ClassInformation; set => Update(report.ClassInformation, value, updated => report.ClassInformation = updated); }
    public bool EstimatedMeans { get => report.EstimatedMeans; set => Update(report.EstimatedMeans, value, updated => report.EstimatedMeans = updated); }
    public MixedModelMeansMode MeansMode { get => report.MeansMode; set => Update(report.MeansMode, value, updated => report.MeansMode = updated); }

    public MixedModelFittingOptions Effective => new(MixedModelWorkflowKind.MMRM, settings);
    public bool HasValidIterations => int.TryParse(iterations, NumberStyles.None, CultureInfo.InvariantCulture, out var value) &&
        value > 0;
    public bool HasValidEpsilon => double.TryParse(epsilon, NumberStyles.Float, CultureInfo.InvariantCulture, out var value) &&
        double.IsFinite(value) && value > 0;
    public override bool IsValid => base.IsValid && HasValidIterations && HasValidEpsilon && Enum.IsDefined(MeansMode);
    internal override bool UsePortableErrors => true;

    private void Update<T>(T current, T value, Action<T> assign)
    {
        if (EqualityComparer<T>.Default.Equals(current, value)) return;
        assign(value);
        NotifyChanged();
    }

    internal MmrmAnalysisOptions Capture(SpreadsheetModelParseOptions model)
    {
        var options = settings.Copy();
        options.FixedIntercept = model.IncludeIntercept;
        options.MaximumIterations = int.Parse(iterations, CultureInfo.InvariantCulture);
        options.Epsilon = double.Parse(epsilon, CultureInfo.InvariantCulture);
        var output = report.Copy();
        output.Alpha = ValidAlpha;
        output.IterationDetails = options.IterationDetails;
        return new(model, Specification.Subject, Specification.Visit, options, output);
    }

    public override SpreadsheetAnalysisOptions Snapshot() => Capture(Specification.ModelOptions(Columns));

    public override void Reset()
    {
        ResetSpecification();
        Specification.IncludeIntercept = defaults.Model.IncludeIntercept;
        Specification.Missing = defaults.Model.Missing;
        settings = defaults.Options;
        report = defaults.Report;
        (iterations, epsilon) = FormatControls(settings);
        RestoreInheritedAlpha();
        NotifyChanged();
    }

    private static (string Iterations, string Epsilon) FormatControls(MixedModelWorkflowOptions options) =>
        (options.MaximumIterations.ToString(CultureInfo.InvariantCulture),
            options.Epsilon.ToString("R", CultureInfo.InvariantCulture));
}
