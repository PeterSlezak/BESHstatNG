using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

/// <summary>Ordered selection snapshot for the registered descriptive editor.</summary>
public sealed class DescriptiveOptionDraft : AnalysisOptionDraft
{
    private DescriptiveStatistic[] statistics;
    private bool box;
    public static IReadOnlyList<DescriptiveStatistic> Choices { get; } = Array.AsReadOnly(Enum.GetValues<DescriptiveStatistic>());
    public DescriptiveOptionDraft(DescriptiveStatisticsAnalysisOptions options) : base(options.Alpha)
    {
        statistics = options.Summary.Statistics.ToArray(); box = options.IncludeBoxPlot;
    }
    public bool Selected(DescriptiveStatistic statistic) => statistics.Contains(statistic);
    public void SetStatistic(DescriptiveStatistic statistic, bool value)
    {
        if (!Choices.Contains(statistic)) throw new ArgumentOutOfRangeException(nameof(statistic));
        if (Selected(statistic) == value) return;
        SetChoice(ref statistics, Choices.Where(s => s == statistic ? value : Selected(s)).ToArray());
    }
    public bool IncludeShapiroWilk { get => Selected(DescriptiveStatistic.ShapiroWilk); set => SetStatistic(DescriptiveStatistic.ShapiroWilk, value); }
    public bool IncludeBoxPlot { get => box; set => SetFlag(ref box, value); }
    public bool HasOutput => statistics.Length > 0 || box;
    internal override GroupedInputConstraints InputConstraints => new(MinimumGroups: 1, MinimumObservations: 1);
    internal override bool PreviewValues => true;
    internal override bool UsePortableErrors => true;
    internal override string? ValidateInput() => HasOutput ? null : "options.descriptive-no-output";
    public override SpreadsheetAnalysisOptions Snapshot() => new DescriptiveStatisticsAnalysisOptions(statistics, box) { Alpha = ValidAlpha };
    internal override SpreadsheetAnalysisOptions SnapshotForInput(SpreadsheetGroupedOrientation orientation, SpreadsheetHeaderMode header) =>
        new DescriptiveStatisticsAnalysisOptions(statistics, box, header, orientation) { Alpha = ValidAlpha };
    public override void Reset()
    {
        var defaults = new DescriptiveStatisticsAnalysisOptions();
        RestoreInheritedAlpha();
        SetChoice(ref statistics, defaults.Summary.Statistics.ToArray());
        IncludeBoxPlot = defaults.IncludeBoxPlot;
    }
    public static string ControlId(DescriptiveStatistic statistic) => "descriptive-" + statistic.ToString().ToLowerInvariant();
    public static string LabelKey(DescriptiveStatistic statistic) => "DescriptiveStat" + statistic;
}
