using System.Globalization;
using BESHStatNG.Core;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed class DistributionPlotDraft(SpreadsheetAnalysisKind kind) : AnalysisOptionDraft(.05)
{
    internal DistributionPlotOptions Options { get; private set; } = new(kind);
    public SpreadsheetAnalysisKind Kind => kind;
    public string BandwidthText { get; private set; } = "1";
    public string GridText { get; private set; } = "128";
    protected override bool AlphaRequired => false;
    internal override bool UsePortableErrors => true;
    internal override bool RequiresObservationBinding => true;
    internal override GroupedInputConstraints InputConstraints => new(MinimumGroups: 1, MinimumObservations: 1);
    public override bool IsValid => base.IsValid && (kind != SpreadsheetAnalysisKind.ViolinPlot ||
        double.TryParse(BandwidthText, NumberStyles.Float, CultureInfo.InvariantCulture, out var bandwidth) &&
        double.IsFinite(bandwidth) && bandwidth > 0 &&
        int.TryParse(GridText, NumberStyles.None, CultureInfo.InvariantCulture, out var grid) && grid is >= ViolinPlotCore.MinimumExtendedGridPoints and <= ViolinPlotCore.MaximumExtendedGridPoints);

    internal void Update(Action<DistributionPlotOptions> change)
    {
        change(Options);
        NotifyChanged();
    }

    internal void SetBandwidth(string text) { BandwidthText = text; NotifyChanged(); }
    internal void SetGrid(string text) { GridText = text; NotifyChanged(); }
    public override SpreadsheetAnalysisOptions Snapshot() => SnapshotForInput(SpreadsheetGroupedOrientation.GroupsInColumns, SpreadsheetHeaderMode.Required);
    internal override SpreadsheetAnalysisOptions SnapshotForInput(SpreadsheetGroupedOrientation orientation, SpreadsheetHeaderMode header) =>
        new DistributionPlotOptions(kind)
        {
            Rule = Options.Rule, PrettyBreaks = Options.PrettyBreaks, NormalOverlay = Options.NormalOverlay,
            HistogramBox = Options.HistogramBox, DescriptiveStatistics = Options.DescriptiveStatistics,
            GroupedMode = Options.GroupedMode, ComparativeOrientation = Options.ComparativeOrientation,
            DiscreteFrequencies = Options.DiscreteFrequencies, Header = header,
            Bandwidth = Options.Bandwidth, BandwidthValue = double.TryParse(BandwidthText, CultureInfo.InvariantCulture, out var bw) ? bw : double.NaN,
            GridPoints = int.TryParse(GridText, CultureInfo.InvariantCulture, out var grid) ? grid : 0,
            Scale = Options.Scale, Trim = Options.Trim, InnerBox = Options.InnerBox, Median = Options.Median,
            Mean = Options.Mean, BoxMean = Options.BoxMean, Observations = Options.Observations, ConnectMeans = Options.ConnectMeans,
            ConnectMinima = Options.ConnectMinima, ConnectMaxima = Options.ConnectMaxima
        };

    public override void Reset()
    {
        Options = new(kind);
        BandwidthText = "1";
        GridText = "128";
        NotifyChanged();
    }
}
