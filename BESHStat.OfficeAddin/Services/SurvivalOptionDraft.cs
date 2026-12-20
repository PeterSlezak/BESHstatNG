using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed class SurvivalOptionDraft : AnalysisOptionDraft
{
    private readonly SurvivalOptions defaults;
    private readonly bool defaultSkipIncomplete;
    private SurvivalOptions settings;
    private bool skipIncomplete;

    public SurvivalOptionDraft(SurvivalAnalysisOptions options) : base(options.Options.Alpha)
    {
        Mode = options.Mode;
        defaults = options.Options;
        settings = defaults.Copy();
        defaultSkipIncomplete = options.Missing == SpreadsheetIncompleteObservationPolicy.Skip;
        skipIncomplete = defaultSkipIncomplete;
    }

    public SurvivalAnalysisMode Mode { get; }
    public bool RequiresGroup => Mode == SurvivalAnalysisMode.LogRank;
    public bool SkipIncomplete { get => skipIncomplete; set => SetFlag(ref skipIncomplete, value); }
    public SurvivalWeight Weight { get => settings.Weight; set => Update(settings.Weight, value, v => settings.Weight = v); }
    public bool DetailedTable { get => settings.DetailedTable; set => Update(settings.DetailedTable, value, v => settings.DetailedTable = v); }
    public bool MedianConfidenceInterval { get => settings.MedianConfidenceInterval; set => Update(settings.MedianConfidenceInterval, value, v => settings.MedianConfidenceInterval = v); }
    public bool EqualityOfMedians { get => settings.EqualityOfMedians; set => Update(settings.EqualityOfMedians, value, v => settings.EqualityOfMedians = v); }
    public bool FixedTimeComparison { get => settings.FixedTimeComparison; set => Update(settings.FixedTimeComparison, value, v => settings.FixedTimeComparison = v); }
    public bool PlotConfidenceIntervals { get => settings.PlotConfidenceIntervals; set => Update(settings.PlotConfidenceIntervals, value, v => settings.PlotConfidenceIntervals = v); }
    public bool ShowLegend { get => settings.ShowLegend; set => Update(settings.ShowLegend, value, v => settings.ShowLegend = v); }
    public bool DisplayTitle { get => settings.DisplayTitle; set => Update(settings.DisplayTitle, value, v => settings.DisplayTitle = v); }
    public string Title { get => settings.Title; set => Update(settings.Title, value, v => settings.Title = v); }
    public string XUnits { get => settings.XUnits; set => Update(settings.XUnits, value, v => settings.XUnits = v); }
    public static IReadOnlyList<string> TimeUnits { get; } = Array.AsReadOnly(new[] { "days", "weeks", "months", "years" });
    internal override bool PreviewValues => true;
    internal override bool UsePortableErrors => true;

    private void Update<T>(T current, T updated, Action<T> assign)
    {
        if (EqualityComparer<T>.Default.Equals(current, updated)) return;
        assign(updated);
        NotifyChanged();
    }

    public override SpreadsheetAnalysisOptions Snapshot() => Capture(RequiresGroup ? 3 : 2, InitialInputHeader);

    internal SurvivalAnalysisOptions Capture(int roleCount, SpreadsheetHeaderMode header)
    {
        var options = settings.Copy();
        options.Alpha = ValidAlpha;
        return new(Mode, new(0, 1, roleCount >= 3 ? 2 : -1, roleCount == 4 ? 3 : -1), header,
            SkipIncomplete ? SpreadsheetIncompleteObservationPolicy.Skip : SpreadsheetIncompleteObservationPolicy.Reject, options);
    }

    public override void Reset()
    {
        settings = defaults.Copy();
        SkipIncomplete = defaultSkipIncomplete;
        RestoreInheritedAlpha();
        NotifyChanged();
    }
}
