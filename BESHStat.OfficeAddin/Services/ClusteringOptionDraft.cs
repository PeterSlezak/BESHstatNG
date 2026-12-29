using System.Globalization;
using BESHStatNG.Core.Multivariate;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed class ClusteringOptionDraft(ClusteringAnalysisOptions defaults) : AnalysisOptionDraft(0.05)
{
    private bool labels = defaults.HasLabels, plot = defaults.Plot;
    private int clusters = defaults.Clusters, starts = defaults.Starts, iterations = defaults.MaximumIterations;
    private string columns = "", seed = "";
    private string tolerance = Invariant(defaults.Tolerance), power = Invariant(defaults.MinkowskiPower), height = Invariant(defaults.CutHeight);
    private ClusterStandardizationMode scaling = defaults.Standardization;
    private ClusterMissingValuePolicy missing = defaults.Missing;
    private KMeansInitializationMethod initialization = defaults.Initialization;
    private KMeansDistanceMetric reportedDistance = defaults.ReportedDistance;
    private EmptyClusterHandlingStrategy empty = defaults.EmptyCluster;
    private HierarchicalLinkageMethod linkage = defaults.Linkage;
    private HierarchicalDistanceMetric distance = defaults.Distance;
    private HierarchicalMembershipDisplayMode cut = defaults.Cut;
    private DendrogramHeightMode heightMode = defaults.HeightMode;
    private DendrogramOrientation orientation = defaults.Orientation;
    private DendrogramLabelMode labelMode = defaults.LabelMode;

    protected override bool AlphaRequired => false;
    internal override void FollowGlobalAlpha(double value) { }
    internal override bool UsePortableErrors => true;
    internal override bool PreviewValues => true;
    internal override SpreadsheetHeaderMode InitialInputHeader => defaults.Header;
    internal override SpreadsheetHeaderMode ResetInputHeader => defaults.Header;

    public bool Hierarchical => defaults.Hierarchical;
    public bool UsesCenters => !Hierarchical && Initialization == KMeansInitializationMethod.UserSpecifiedCenters;
    public bool CentroidFamily => ClusteringApplicationService.CentroidFamily(Linkage);
    public bool ByHeight => Cut == HierarchicalMembershipDisplayMode.ByHeight;
    public bool Labels { get => labels; set => SetFlag(ref labels, value); }
    public bool Plot { get => plot; set => SetFlag(ref plot, value); }
    public int Clusters { get => clusters; set => SetChoice(ref clusters, value); }
    public int Starts { get => starts; set => SetChoice(ref starts, value); }
    public int Iterations { get => iterations; set => SetChoice(ref iterations, value); }
    public string Columns { get => columns; set => SetChoice(ref columns, value); }
    public string Seed { get => seed; set => SetChoice(ref seed, value); }
    public ClusterStandardizationMode Scaling { get => scaling; set => SetChoice(ref scaling, value); }
    public ClusterMissingValuePolicy Missing { get => missing; set => SetChoice(ref missing, value); }
    public KMeansInitializationMethod Initialization { get => initialization; set => SetChoice(ref initialization, value); }
    public KMeansDistanceMetric ReportedDistance { get => reportedDistance; set => SetChoice(ref reportedDistance, value); }
    public EmptyClusterHandlingStrategy Empty { get => empty; set => SetChoice(ref empty, value); }
    public HierarchicalLinkageMethod Linkage { get => linkage; set => SetChoice(ref linkage, value); }
    public HierarchicalDistanceMetric Distance { get => distance; set => SetChoice(ref distance, value); }
    public HierarchicalMembershipDisplayMode Cut { get => cut; set => SetChoice(ref cut, value); }
    public DendrogramHeightMode HeightMode { get => heightMode; set => SetChoice(ref heightMode, value); }
    public DendrogramOrientation Orientation { get => orientation; set => SetChoice(ref orientation, value); }
    public DendrogramLabelMode LabelMode { get => labelMode; set => SetChoice(ref labelMode, value); }

    public string ToleranceText(CultureInfo culture) => Display(tolerance, culture);
    public string PowerText(CultureInfo culture) => Display(power, culture);
    public string HeightText(CultureInfo culture) => Display(height, culture);
    public void SetTolerance(string text, CultureInfo culture) => SetChoice(ref tolerance, MultivariateOptionNumber.Invariant(text, culture));
    public void SetPower(string text, CultureInfo culture) => SetChoice(ref power, MultivariateOptionNumber.Invariant(text, culture));
    public void SetHeight(string text, CultureInfo culture) => SetChoice(ref height, MultivariateOptionNumber.Invariant(text, culture));

    public bool ValidLinkageDistance => !CentroidFamily || Distance is HierarchicalDistanceMetric.Euclidean or HierarchicalDistanceMetric.SquaredEuclidean;
    public bool ValidSeed => TrySeed(out _);
    public override bool IsValid => TryColumns(out _) &&
        (Hierarchical && ByHeight || Clusters is >= 1 and <= 1000) && (Hierarchical
            ? ValidLinkageDistance && (!ByHeight || TryNumber(height, out var h) && h >= 0) &&
              (Distance != HierarchicalDistanceMetric.Minkowski || TryNumber(power, out var p) && p > 0)
            : (UsesCenters || Starts is >= 1 and <= 10000) && Iterations is >= 1 and <= 100000 &&
              TryNumber(tolerance, out var tol) && tol >= 0 && double.IsFinite(tol * tol) && ValidSeed);

    internal override SpreadsheetAnalysisOptions SnapshotForInput(SpreadsheetGroupedOrientation inputOrientation, SpreadsheetHeaderMode header)
    {
        if (!IsValid || !TryColumns(out var selectedColumns)) throw new InvalidOperationException("The clustering options are invalid.");
        TrySeed(out var parsedSeed);
        return new ClusteringAnalysisOptions
        {
            Hierarchical = Hierarchical, Header = header, HasLabels = Labels, Variables = selectedColumns,
            Clusters = Clusters, Starts = UsesCenters ? 1 : Starts, MaximumIterations = Iterations,
            Tolerance = TryNumber(tolerance, out var tol) ? tol : defaults.Tolerance,
            MinkowskiPower = TryNumber(power, out var p) ? p : defaults.MinkowskiPower,
            CutHeight = TryNumber(height, out var h) ? h : defaults.CutHeight,
            Standardization = Scaling, Missing = Missing, Seed = parsedSeed, Initialization = Initialization,
            ReportedDistance = ReportedDistance, EmptyCluster = Empty, Linkage = Linkage, Distance = Distance,
            Cut = Cut, Plot = Plot, HeightMode = HeightMode, Orientation = Orientation, LabelMode = LabelMode
        };
    }

    public override SpreadsheetAnalysisOptions Snapshot() => SnapshotForInput(SpreadsheetGroupedOrientation.GroupsInColumns, defaults.Header);

    public override void Reset()
    {
        labels = defaults.HasLabels;
        plot = defaults.Plot;
        clusters = defaults.Clusters;
        starts = defaults.Starts;
        iterations = defaults.MaximumIterations;
        columns = seed = "";
        tolerance = Invariant(defaults.Tolerance);
        power = Invariant(defaults.MinkowskiPower);
        height = Invariant(defaults.CutHeight);
        scaling = defaults.Standardization;
        missing = defaults.Missing;
        initialization = defaults.Initialization;
        reportedDistance = defaults.ReportedDistance;
        empty = defaults.EmptyCluster;
        linkage = defaults.Linkage;
        distance = defaults.Distance;
        cut = defaults.Cut;
        heightMode = defaults.HeightMode;
        orientation = defaults.Orientation;
        labelMode = defaults.LabelMode;
        NotifyChanged();
    }

    private bool TryColumns(out int[]? positions)
    {
        positions = null;
        if (string.IsNullOrWhiteSpace(columns)) return true;
        var order = new List<int>();
        var seen = new HashSet<int>();
        foreach (var text in columns.Split(','))
        {
            if (!int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out var position) ||
                position < 1 || position > SpreadsheetRangeAddress.ExcelMaxColumns || !seen.Add(position)) return false;
            order.Add(position - 1);
        }
        positions = order.ToArray();
        return true;
    }

    private bool TrySeed(out int value)
    {
        value = int.MinValue;
        return string.IsNullOrWhiteSpace(seed) ||
            int.TryParse(seed, NumberStyles.Integer, CultureInfo.InvariantCulture, out value) && value != int.MinValue;
    }

    private static bool TryNumber(string text, out double value) =>
        double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out value) && double.IsFinite(value);
    private static string Invariant(double value) => value.ToString("R", CultureInfo.InvariantCulture);
    private static string Display(string text, CultureInfo culture) =>
        TryNumber(text, out var value) ? MultivariateOptionNumber.Display(value, culture) : text;
}
