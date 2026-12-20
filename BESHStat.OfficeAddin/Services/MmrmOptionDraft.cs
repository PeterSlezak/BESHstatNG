using System.Globalization;
using BESHStatNG.Core.regression;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed class MmrmOptionDraft : RegressionModelOptionDraft
{
    private readonly MmrmAnalysisOptions defaults;
    private MixedModelWorkflowOptions settings;
    private MixedModelReportOptions report;
    private string iterations, epsilon;
    private bool advanced, overallMeans = true, groupedMeans = true, changes, groupDifferences, differencesInChange;
    private int groupColumn = -1;
    private double? baseline;
    private string? controlKey, comparisonKey;
    private MixedModelContrastSelection groupMode = MixedModelContrastSelection.Pairwise;
    private MixedModelContrastDirection direction = MixedModelContrastDirection.HigherMinusLower;
    private MixedModelReferenceGridWeighting weighting = MixedModelReferenceGridWeighting.EqualCells;
    private MixedModelCovariateReferenceMode covariates = MixedModelCovariateReferenceMode.ObservedMean;
    private MixedModelMultiplicityAdjustment multiplicity;
    private long axisRevision = -1;
    private IReadOnlyList<double> visits = [];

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
    public bool Advanced { get => advanced; set => SetFlag(ref advanced, value); }
    public bool OverallMeans { get => overallMeans; set => SetFlag(ref overallMeans, value); }
    public bool GroupedMeans { get => groupedMeans; set => SetFlag(ref groupedMeans, value); }
    public bool Changes { get => changes; set => SetFlag(ref changes, value); }
    public bool GroupDifferences { get => groupDifferences; set => SetFlag(ref groupDifferences, value); }
    public bool DifferencesInChange { get => differencesInChange; set => SetFlag(ref differencesInChange, value); }
    public int GroupColumn
    {
        get => groupColumn;
        set
        {
            if (groupColumn == value) return;
            groupColumn = value;
            controlKey = null;
            comparisonKey = null;
            NotifyChanged();
        }
    }
    public double? Baseline { get => baseline; set => SetChoice(ref baseline, value); }
    public string? ControlKey
    {
        get => controlKey;
        set
        {
            if (controlKey == value) return;
            controlKey = value;
            if (comparisonKey == EffectiveControlKey) comparisonKey = null;
            NotifyChanged();
        }
    }
    public string? ComparisonKey { get => comparisonKey; set => SetChoice(ref comparisonKey, value); }
    public MixedModelContrastSelection GroupMode { get => groupMode; set => SetChoice(ref groupMode, value); }
    public MixedModelContrastDirection Direction { get => direction; set => SetChoice(ref direction, value); }
    public MixedModelReferenceGridWeighting Weighting { get => weighting; set => SetChoice(ref weighting, value); }
    public MixedModelCovariateReferenceMode Covariates { get => covariates; set => SetChoice(ref covariates, value); }
    public MixedModelMultiplicityAdjustment Multiplicity { get => multiplicity; set => SetChoice(ref multiplicity, value); }

    public IReadOnlyList<SpecificationColumn> GroupColumns => FixedColumns.Where(column =>
        column.Index != Specification.Response && column.Index != Specification.Subject && column.Index != Specification.Visit &&
        (Specification.Factors.Contains(column.Index) || AxesCurrent &&
            Levels.Any(factor => factor.SelectedColumn == column.Index + 1))).ToArray();
    public bool AxesCurrent => axisRevision == Specification.Revision;
    public IReadOnlyList<double> Visits => AxesCurrent ? visits : [];
    public IReadOnlyList<SpreadsheetModelCategoryLevel> GroupLevels => AxesCurrent
        ? Levels.FirstOrDefault(column => column.SelectedColumn == GroupColumn + 1)?.Levels.OrderBy(level => level.Code).ToArray() ?? []
        : [];
    public string? EffectiveControlKey => ControlKey ?? GroupLevels.FirstOrDefault()?.Value.Key;
    public bool HasGroup => GroupColumn >= 0;
    public bool WantsGroupFamilies => HasGroup && (GroupDifferences || DifferencesInChange);
    public MixedModelContrastSelection EffectiveGroupMode => WantsGroupFamilies ? GroupMode : MixedModelContrastSelection.None;
    public bool HasComparisons => EffectiveGroupMode != MixedModelContrastSelection.None;
    public bool NeedsControl => EffectiveGroupMode is MixedModelContrastSelection.EachVsControl or MixedModelContrastSelection.SelectedComparison;
    public bool NeedsComparator => EffectiveGroupMode == MixedModelContrastSelection.SelectedComparison;
    public bool NeedsBaseline => Changes || HasComparisons && DifferencesInChange;
    public bool UsesGrid => OverallMeans || HasGroup && GroupedMeans || Changes || HasComparisons;
    public bool SupportsMultiplicity => (HasComparisons || Changes) && Inference != "Between-within DF";
    public MixedModelMultiplicityAdjustment EffectiveMultiplicity =>
        SupportsMultiplicity ? Multiplicity : MixedModelMultiplicityAdjustment.None;

    internal void CaptureAxes(PreparedMmrmInput? input)
    {
        if (input is null) return;
        CaptureLevels(input.Model.CategoricalColumns);
        visits = input.VisitLevels;
        axisRevision = Specification.Revision;
    }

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

    internal MmrmAnalysisOptions Capture(SpreadsheetModelParseOptions model, bool designOnly = false)
    {
        var options = settings.Copy();
        options.FixedIntercept = model.IncludeIntercept;
        options.MaximumIterations = int.Parse(iterations, CultureInfo.InvariantCulture);
        options.Epsilon = double.Parse(epsilon, CultureInfo.InvariantCulture);
        var output = report.Copy();
        output.Alpha = ValidAlpha;
        output.IterationDetails = options.IterationDetails;
        if (designOnly || !Advanced) return new(model, Specification.Subject, Specification.Visit, options, output);

        output.EstimatedMeans = OverallMeans || HasGroup && GroupedMeans;
        output.ChangeFromBaseline = Changes;
        output.DifferenceInChange = HasComparisons && DifferencesInChange;
        output.Contrast = EffectiveGroupMode;
        output.Direction = NeedsControl ? Direction : MixedModelContrastDirection.HigherMinusLower;
        output.Multiplicity = EffectiveMultiplicity;
        if (output.MeansMode == MixedModelMeansMode.ReferenceGrid)
        {
            output.Weighting = Weighting;
            output.CovariateMode = Covariates;
        }
        var postHoc = new MmrmPostHocOptions
        {
            GroupColumn = HasGroup ? GroupColumn : null,
            OverallMeans = OverallMeans,
            GroupedMeans = HasGroup && GroupedMeans,
            GroupDifferences = HasComparisons && GroupDifferences,
            BaselineVisit = NeedsBaseline ? Baseline : null,
            ControlLevel = NeedsControl && ControlKey is not null ? LevelCode(ControlKey) : null,
            ControlLevelKey = NeedsControl ? ControlKey : null,
            ComparisonLevel = NeedsComparator ? LevelCode(ComparisonKey) : null,
            ComparisonLevelKey = NeedsComparator ? ComparisonKey : null
        };
        return new(model, Specification.Subject, Specification.Visit, options, output, postHoc);
    }

    public override SpreadsheetAnalysisOptions Snapshot() => Capture(Specification.ModelOptions(Columns));

    public override void Reset()
    {
        ResetSpecification();
        Specification.IncludeIntercept = defaults.Model.IncludeIntercept;
        Specification.Missing = defaults.Model.Missing;
        settings = defaults.Options;
        report = defaults.Report;
        advanced = changes = groupDifferences = differencesInChange = false;
        overallMeans = groupedMeans = true;
        groupMode = MixedModelContrastSelection.Pairwise;
        direction = MixedModelContrastDirection.HigherMinusLower;
        weighting = MixedModelReferenceGridWeighting.EqualCells;
        covariates = MixedModelCovariateReferenceMode.ObservedMean;
        multiplicity = MixedModelMultiplicityAdjustment.None;
        (iterations, epsilon) = FormatControls(settings);
        RestoreInheritedAlpha();
        NotifyChanged();
    }

    protected override void ClearAdditionalRoles()
    {
        groupColumn = -1;
        baseline = null;
        controlKey = comparisonKey = null;
        visits = [];
        axisRevision = -1;
    }

    private double? LevelCode(string? key) =>
        GroupLevels.FirstOrDefault(level => level.Value.Key == key)?.Code;

    private static (string Iterations, string Epsilon) FormatControls(MixedModelWorkflowOptions options) =>
        (options.MaximumIterations.ToString(CultureInfo.InvariantCulture),
            options.Epsilon.ToString("R", CultureInfo.InvariantCulture));
}
