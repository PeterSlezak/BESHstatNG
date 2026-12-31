using System.Globalization;
using BESHStatNG.Core.StatisticalProcessControl;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed class SpcOptionDraft : AnalysisOptionDraft
{
    private static readonly SpcChartType[] UnivariateChoices =
    [
        SpcChartType.Individuals, SpcChartType.MovingRange, SpcChartType.IndividualsMovingRange,
        SpcChartType.XBar, SpcChartType.SubgroupRange, SpcChartType.SubgroupStandardDeviation,
        SpcChartType.XBarR, SpcChartType.XBarS, SpcChartType.PChart, SpcChartType.NpChart,
        SpcChartType.CChart, SpcChartType.UChart, SpcChartType.Cusum, SpcChartType.Ewma, SpcChartType.MovingAverage
    ];
    private static readonly SpcChartType[] MultivariateChoices =
    [
        SpcChartType.HotellingT2, SpcChartType.GeneralizedVariance, SpcChartType.PcaT2,
        SpcChartType.PcaQ, SpcChartType.Mewma, SpcChartType.Mcusum
    ];

    private readonly SpcWorksheetOptions defaults;
    private readonly Dictionary<string, string> invalid = new(StringComparer.Ordinal);

    public SpcOptionDraft(SpcWorksheetOptions options) : base(options.ControlAlpha)
    {
        defaults = options.Copy();
        Settings = defaults.Copy();
    }

    protected override bool AlphaRequired => false;
    internal override void FollowGlobalAlpha(double value) { }
    internal override bool UsePortableErrors => true;
    internal override SpreadsheetHeaderMode InitialInputHeader => defaults.Header;
    internal override SpreadsheetHeaderMode ResetInputHeader => defaults.Header;
    internal SpcWorksheetOptions Settings { get; private set; }

    internal SpcChartType Chart => Settings.Chart;
    internal bool Multivariate => SpcWorksheetApplicationService.IsMultivariate(Chart);
    internal bool GroupChart => SpcRequestPreparation.IsSubgroupChart(Chart);
    internal bool Attribute => SpcRequestPreparation.IsAttributeChart(Chart);
    internal bool UsesDenominator => Chart is SpcChartType.PChart or SpcChartType.NpChart or SpcChartType.UChart;
    internal bool TimeWeighted => SpcRequestPreparation.IsTimeWeightedChart(Chart);
    internal bool SequentialMulti => Chart is SpcChartType.Mewma or SpcChartType.Mcusum;
    internal bool UsesSubgroups => Multivariate ? Chart is SpcChartType.HotellingT2 or SpcChartType.GeneralizedVariance : GroupChart && Settings.Stacked;
    internal bool ManualStages => !Multivariate && Settings.ParameterSource == SpcParameterSource.DefinedByStage;
    internal bool CanAddHistoricalStage => !Multivariate && (ManualStages || UsesHistory && (PhaseColumnRoles || Settings.LastPhaseIPoint.HasValue));
    internal bool UsesHistory => Settings.ParameterSource == SpcParameterSource.UseHistoricalParameters;
    internal bool UsesSpecifications => !Attribute && !Multivariate &&
        (SpcRequestPreparation.ChartCanUseSpecificationLines(Chart) || Settings.IncludeCapability);
    internal bool Pca => Chart is SpcChartType.PcaT2 or SpcChartType.PcaQ;
    internal bool GroupRowsRequired => Chart == SpcChartType.GeneralizedVariance || GroupChart && Settings.Stacked;
    internal bool PhaseColumnRoles => Settings.StageColumn > 0 || Settings.PhaseColumn > 0;
    internal IReadOnlyList<SpcChartType> ChartChoices => Multivariate ? MultivariateChoices : UnivariateChoices;
    internal IReadOnlyList<SpcWorksheetRule> Rules => Settings.CustomRules ?? [];
    internal IReadOnlyList<SpcWorksheetStage> Stages => Settings.StageDefinitions ?? [];
    internal IReadOnlyList<SpcWorksheetHistory> HistoricalStages => Settings.HistoricalStages ?? [];
    internal SpcWorksheetHistory History => Settings.Historical ?? new();

    internal void Change(Action<SpcWorksheetOptions> apply)
    {
        if (!base.IsValid) return;
        apply(Settings);
        NotifyChanged();
    }

    internal void ChangeParameterSource(SpcParameterSource source) => Change(options =>
    {
        options.ParameterSource = source;
        foreach (var field in invalid.Keys.Where(key => key.StartsWith("history-", StringComparison.Ordinal) ||
            key.StartsWith("stage-", StringComparison.Ordinal)).ToArray()) invalid.Remove(field);
    });

    internal void AddStage() => Change(options =>
    {
        var first = Stages.Count == 0 ? 1 : Stages[^1].LastPoint + 1;
        var id = $"Stage{first}";
        options.StageDefinitions = Stages.Append(new SpcWorksheetStage { StageId = id, FirstPoint = first, LastPoint = first }).ToArray();
    });

    internal void RemoveStage(SpcWorksheetStage stage) => Change(options =>
    {
        options.StageDefinitions = Stages.Where(item => !ReferenceEquals(item, stage)).ToArray();
        ForgetInvalid("stage-row-");
    });

    internal void AddHistoricalStage() => Change(options =>
        options.HistoricalStages = HistoricalStages.Append(new SpcWorksheetHistory()).ToArray());

    internal void RemoveHistoricalStage(SpcWorksheetHistory stage) => Change(options =>
    {
        options.HistoricalStages = HistoricalStages.Where(item => !ReferenceEquals(item, stage)).ToArray();
        ForgetInvalid("history-row-");
    });

    private void ForgetInvalid(string prefix)
    {
        foreach (var field in invalid.Keys.Where(key => key.StartsWith(prefix, StringComparison.Ordinal)).ToArray())
            invalid.Remove(field);
    }

    internal void ChangeChart(SpcChartType chart)
    {
        if (!ChartChoices.Contains(chart) || Chart == chart) return;
        Change(options =>
        {
            options.Chart = chart;
            options.MeasurementColumns = null;
            options.SubgroupColumn = 0;
            options.DenominatorColumn = 0;
            options.Missing = SpcMissingValuePolicy.Reject;
            options.Estimator = SpcWithinSigmaEstimator.Automatic;
            options.LimitMethod = SpcControlLimitMethod.ShewhartSigma;
            options.Historical = null;
            options.IncludeCapability = false;
            invalid.Clear();
        });
    }

    internal string Measurements => invalid.TryGetValue("measurements", out var text) ? text : string.Join(", ", Settings.MeasurementColumns ?? []);
    internal void SetMeasurements(string text) => Change(options =>
    {
        if (!MultivariateInputColumnPositions.TryParseList(text, out var columns))
        {
            invalid["measurements"] = text;
            return;
        }
        invalid.Remove("measurements");
        options.MeasurementColumns = columns?.Select(index => index + 1).ToArray();
    });

    internal string NumberText(string field, double? value, CultureInfo culture) =>
        invalid.TryGetValue(field, out var text) ? text : value.HasValue ? MultivariateOptionNumber.Display(value.Value, culture) : "";

    internal void SetNumber(string field, string text, CultureInfo culture, Action<double?> apply, bool optional = false,
                            bool whole = false, double minimum = double.NegativeInfinity, double maximum = double.PositiveInfinity)
    {
        if (!base.IsValid) return;
        double? parsed = null;
        if (!(optional && string.IsNullOrWhiteSpace(text)))
        {
            if (!TryNumber(text, culture, out var value) || value < minimum || value > maximum || whole && Math.Truncate(value) != value)
            {
                invalid[field] = text;
                NotifyChanged();
                return;
            }
            parsed = value;
        }
        apply(parsed);
        invalid.Remove(field);
        NotifyChanged();
    }

    internal string VectorText(CultureInfo culture) => invalid.TryGetValue("history-mean", out var text)
        ? text : FormatVector(Settings.HistoricalMean, culture);
    internal string CovarianceText(CultureInfo culture) => invalid.TryGetValue("history-covariance", out var text)
        ? text : string.Join("\n", (Settings.HistoricalCovariance ?? []).Select(row => FormatVector(row, culture)));

    internal void SetVector(string text, CultureInfo culture) => Change(options =>
    {
        if (!TryVector(text, culture, out var values))
        {
            invalid["history-mean"] = text;
            return;
        }
        invalid.Remove("history-mean");
        options.HistoricalMean = values;
    });

    internal void SetCovariance(string text, CultureInfo culture) => Change(options =>
    {
        var rows = new List<double[]>();
        foreach (var row in text.Split('\n', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
        {
            if (!TryVector(row, culture, out var values))
            {
                invalid["history-covariance"] = text;
                return;
            }
            rows.Add(values);
        }
        invalid.Remove("history-covariance");
        options.HistoricalCovariance = rows.ToArray();
    });

    internal void EditHistory(Action<SpcWorksheetHistory> change) => Change(options =>
    {
        options.Historical ??= new();
        change(options.Historical);
    });

    internal void AddRule() => Change(options =>
    {
        var next = Rules.Count == 0 ? 1 : Rules.Max(rule => rule.Number) + 1;
        options.CustomRules = Rules.Append(new SpcWorksheetRule { Code = $"C{next}", Number = next }).ToArray();
    });

    internal void RemoveRule(int index, SpcWorksheetRule rule) => Change(options =>
    {
        options.CustomRules = Rules.Where(item => !ReferenceEquals(item, rule)).ToArray();
        foreach (var field in invalid.Keys.Where(key => key.StartsWith($"rule-{index}-", StringComparison.Ordinal)).ToArray())
            invalid.Remove(field);
    });

    internal string? Error
    {
        get
        {
            if (invalid.Count != 0) return "input";
            if (ManualStages && (Stages.Count == 0 || Stages.Any(stage => string.IsNullOrWhiteSpace(stage.StageId) ||
                stage.LastPoint < stage.FirstPoint || stage.LimitMode == SpcStageLimitMode.UseReferenceStage && string.IsNullOrWhiteSpace(stage.ReferenceStageId))))
                return "stages";
            if ((GroupRowsRequired && Settings.SubgroupColumn == 0) || (UsesDenominator && Settings.DenominatorColumn == 0)) return "roles";
            if (!Multivariate && !TimeWeighted && Settings.RulePreset == SpcRulePreset.Custom &&
                (Rules.Count == 0 || Rules.Any(rule => string.IsNullOrWhiteSpace(rule.Code)) ||
                 Rules.Select(rule => rule.Code).Distinct(StringComparer.OrdinalIgnoreCase).Count() != Rules.Count ||
                 Rules.Select(rule => rule.Number).Distinct().Count() != Rules.Count)) return "rules";
            return null;
        }
    }

    public override bool IsValid => base.IsValid && Error is null;

    internal SpcWorksheetOptions Capture(bool header, string culture) =>
        Capture(header ? SpreadsheetHeaderMode.Required : SpreadsheetHeaderMode.None, culture);

    private SpcWorksheetOptions Capture(SpreadsheetHeaderMode header, string culture)
    {
        if (!IsValid) throw new InvalidOperationException("The control chart options are incomplete or invalid.");
        var snapshot = Settings.Copy();
        snapshot.Header = header;
        snapshot.Culture = culture;
        if (!UsesSubgroups) snapshot.SubgroupColumn = 0;
        if (!UsesDenominator) snapshot.DenominatorColumn = 0;
        if (snapshot.ExclusionColumn == 0 && snapshot.ExclusionScopeColumn == 0) snapshot.ExclusionReasonColumn = 0;
        if (snapshot.SequenceColumn == 0) snapshot.UseSequenceAxis = false;
        if (ManualStages)
        {
            snapshot.StageColumn = 0;
            snapshot.PhaseColumn = 0;
            snapshot.LastPhaseIPoint = null;
        }
        else
        {
            snapshot.StageDefinitions = null;
            if (PhaseColumnRoles) snapshot.LastPhaseIPoint = null;
        }
        if (!CanAddHistoricalStage) snapshot.HistoricalStages = null;
        if (!UsesHistory && !ManualStages) snapshot.Historical = null;
        if (Chart == SpcChartType.GeneralizedVariance) snapshot.AllowPseudoInverse = false;
        if (!UsesSpecifications)
        {
            snapshot.LowerSpecification = null;
            snapshot.UpperSpecification = null;
            snapshot.Target = null;
        }
        snapshot.LowerHotellingLimit &= Chart == SpcChartType.HotellingT2 && snapshot.SubgroupColumn == 0;
        return snapshot;
    }

    internal override SpreadsheetAnalysisOptions SnapshotForInput(SpreadsheetGroupedOrientation orientation, SpreadsheetHeaderMode header) =>
        Capture(header, defaults.Culture);

    public override SpreadsheetAnalysisOptions Snapshot() => Capture(defaults.Header, defaults.Culture);

    public override void Reset()
    {
        Settings = defaults.Copy();
        invalid.Clear();
        NotifyChanged();
    }

    private static string FormatVector(double[]? values, CultureInfo culture) =>
        string.Join(" ", (values ?? []).Select(value => MultivariateOptionNumber.Display(value, culture)));

    private static bool TryVector(string text, CultureInfo culture, out double[] values)
    {
        var parts = text.Split([' ', '\t', ';'], StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
        values = new double[parts.Length];
        for (int i = 0; i < parts.Length; i++)
            if (!TryNumber(parts[i], culture, out values[i])) return false;
        return true;
    }

    private static bool TryNumber(string text, CultureInfo culture, out double value) =>
        double.TryParse(MultivariateOptionNumber.Invariant(text, culture), NumberStyles.Float, CultureInfo.InvariantCulture, out value)
        && double.IsFinite(value);
}
