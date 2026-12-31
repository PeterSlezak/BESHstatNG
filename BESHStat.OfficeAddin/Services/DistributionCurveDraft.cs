using System.Globalization;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed record CdfWorksheetAppearance(int Width = CdfWorksheetAppearance.DefaultWidth, int Height = CdfWorksheetAppearance.DefaultHeight,
    bool HorizontalGridlines = true, bool VerticalGridlines = false)
{
    internal const int DefaultWidth = 720, DefaultHeight = 440;
    public const int MinimumDimension = 10;
    public const int MaximumDimension = 5000;
    public const int DimensionStep = 5;
}

public sealed class DistributionCurveDraft : AnalysisOptionDraft
{
    private sealed record RocChoice(RocInputClass Class, GroupedNumericData Input, int Index,
        SpreadsheetGroupedOrientation Orientation, SpreadsheetHeaderMode Header);

    private IReadOnlyList<RocChoice> rocChoices = [];
    private RocChoice? positiveChoice;
    private bool initialPositiveChoice = true;

    public DistributionCurveDraft(DistributionCurveOptions defaults) : base(defaults.Alpha)
    {
        Options = defaults;
        PercentilesText = defaults.PercentilesText;
    }

    public DistributionCurveOptions Options { get; private set; }
    public SpreadsheetAnalysisKind Kind => Options.Kind;
    public CdfWorksheetAppearance Appearance { get; private set; } = new();
    public event Action? AppearanceChanged;
    public string PercentilesText { get; private set; }
    public IReadOnlyList<string> Groups { get; private set; } = [];
    public int? SelectedPositiveIndex => rocChoices.Contains(positiveChoice!) ? positiveChoice!.Index : null;
    public bool NeedsPositiveReselection => rocChoices.Count == 2 && SelectedPositiveIndex is null;
    public IReadOnlyList<RocInputClass> RocClasses { get; private set; } = [];
    protected override bool AlphaRequired => Kind == SpreadsheetAnalysisKind.RocCurve;
    internal override bool UsePortableErrors => true;
    internal override bool RequiresObservationBinding => true;
    internal override bool PreviewValues => Kind == SpreadsheetAnalysisKind.RocCurve;
    internal override GroupedInputConstraints InputConstraints => Kind == SpreadsheetAnalysisKind.RocCurve
        ? new(MinimumGroups: 2, MaximumGroups: 2, MinimumObservations: 1)
        : new(MinimumGroups: 1, MinimumObservations: 1);

    internal override void CaptureInput(GroupedNumericData? data)
    {
        if (Kind == SpreadsheetAnalysisKind.RocCurve)
            CaptureRocInput(data, Options.Orientation, Options.Header);
        else
            Groups = data is null ? [] : Array.AsReadOnly(data.GroupNames);
    }

    internal override void InvalidateInput()
    {
        CaptureInput(null);
        positiveChoice = null;
        Options.PositiveGroupIndex = 0;
    }

    internal void CaptureRocInput(GroupedNumericData? data, SpreadsheetGroupedOrientation orientation, SpreadsheetHeaderMode header)
    {
        Groups = data is null ? [] : Array.AsReadOnly(data.GroupNames);
        if (data is null || Groups.Count != 2)
        {
            rocChoices = [];
            RocClasses = [];
            return;
        }

        RocClasses = RocInputClass.Capture(data, orientation);
        rocChoices = RocClasses.Select((group, index) => new RocChoice(group, data, index, orientation, header)).ToArray();
        positiveChoice = initialPositiveChoice && Options.PositiveGroupIndex is 0 or 1 ? rocChoices[Options.PositiveGroupIndex] :
            rocChoices.SingleOrDefault(choice => positiveChoice is not null && SameChoice(positiveChoice, choice));
        initialPositiveChoice = false;
        if (positiveChoice is not null) Options.PositiveGroupIndex = positiveChoice.Index;
    }

    private static bool SameChoice(RocChoice previous, RocChoice current)
    {
        if (previous.Orientation != current.Orientation || previous.Header != current.Header ||
            !string.Equals(previous.Class.Identity, current.Class.Identity, StringComparison.Ordinal))
            return false;
        if (current.Orientation == SpreadsheetGroupedOrientation.LongFormat)
            return (current.Input as SourcedGroupedNumericData)?.GroupKeys.Count == current.Input.GroupNames.Length;

        // A wide source, even with duplicate labels, must still contain the same admitted sample.
        // Compare both bits and positions so swapping identically named columns with different data
        // or shifting an admitted observation across a blank requires a deliberate reselection.
        static IEnumerable<long> Scores(RocChoice choice) =>
            choice.Input.Groups[choice.Index].Select(BitConverter.DoubleToInt64Bits);
        static IEnumerable<(int Row, int Column)> Positions(RocChoice choice) =>
            SourcedGroupedNumericData.SourcesOf(choice.Input).Where(source => source.GroupIndex == choice.Index)
                .Select(source => (source.SelectedRow, source.SelectedColumn));
        return Scores(previous).SequenceEqual(Scores(current)) && Positions(previous).SequenceEqual(Positions(current));
    }

    internal void SelectPositiveIndex(int index)
    {
        if (index < 0 || index >= rocChoices.Count || SelectedPositiveIndex == index) return;
        positiveChoice = rocChoices[index];
        Options.PositiveGroupIndex = index;
        NotifyChanged();
    }

    internal override string? ValidateInput() =>
        NeedsPositiveReselection ? "options.roc-positive-stale" : null;

    public override bool IsValid
    {
        get
        {
            if (!base.IsValid) return false;
            try { Options.Validate(); return true; }
            catch (ArgumentException) { return false; }
        }
    }

    internal void Update(Action<DistributionCurveOptions> change)
    {
        var priorIndex = Options.PositiveGroupIndex;
        change(Options);
        if (Options.PositiveGroupIndex != priorIndex && Options.PositiveGroupIndex >= 0 &&
            Options.PositiveGroupIndex < rocChoices.Count)
            positiveChoice = rocChoices[Options.PositiveGroupIndex];
        NotifyChanged();
    }

    internal bool SetDimension(bool width, string? value)
    {
        if (!int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var points) ||
            points is < CdfWorksheetAppearance.MinimumDimension or > CdfWorksheetAppearance.MaximumDimension)
            return false;
        ApplyAppearance(width ? Appearance with { Width = points } : Appearance with { Height = points });
        return true;
    }

    internal void ResetDimensions() =>
        ApplyAppearance(Appearance with { Width = CdfWorksheetAppearance.DefaultWidth, Height = CdfWorksheetAppearance.DefaultHeight });

    internal void SetGridlines(bool horizontal, bool enabled) =>
        ApplyAppearance(horizontal ? Appearance with { HorizontalGridlines = enabled } : Appearance with { VerticalGridlines = enabled });

    private void ApplyAppearance(CdfWorksheetAppearance appearance)
    {
        if (Kind != SpreadsheetAnalysisKind.CumulativeDistributionPlot || appearance == Appearance) return;
        Appearance = appearance;
        AppearanceChanged?.Invoke();
    }

    internal void SetPercentiles(string value, CultureInfo culture)
    {
        PercentilesText = value;
        Options.PercentilesText = culture.NumberFormat.NumberDecimalSeparator == "," ? value.Replace(',', '.') : value;
        NotifyChanged();
    }

    internal void SetLocalAlpha(string value, CultureInfo culture) =>
        SetAlpha(culture.NumberFormat.NumberDecimalSeparator == "," ? value.Replace(',', '.') : value);

    public override SpreadsheetAnalysisOptions Snapshot() => SnapshotForInput(Options.Orientation, Options.Header);

    internal override SpreadsheetAnalysisOptions SnapshotForInput(SpreadsheetGroupedOrientation orientation, SpreadsheetHeaderMode header)
    {
        var snapshot = new DistributionCurveOptions(Kind)
        {
            Header = header, Orientation = orientation,
            Mode = Options.Mode, Distribution = Options.Distribution, YScale = Options.YScale,
            EmpiricalMethod = Options.EmpiricalMethod, SeparateCharts = Options.SeparateCharts,
            ShowLegend = Options.ShowLegend, AllCurvesInLegend = Options.AllCurvesInLegend,
            ExtendEmpirical = Options.ExtendEmpirical, Palette = Options.Palette,
            PercentilesText = Options.PercentilesText, ShowPercentileLines = Options.ShowPercentileLines,
            ShowPercentileLabels = Options.ShowPercentileLabels,
            PositiveGroupIndex = Options.PositiveGroupIndex,
            LowerScoresPositive = Options.LowerScoresPositive,
            Alpha = AlphaRequired ? ValidAlpha : Options.Alpha, ScoreMethod = Options.ScoreMethod,
            ReferenceMethod = Options.ReferenceMethod, Ordinary = Options.Ordinary,
            Detrended = Options.Detrended, DescriptiveStatistics = Options.DescriptiveStatistics
        };
        if (SelectedPositiveIndex.HasValue) snapshot.BindPositiveGroup(positiveChoice!.Class.Identity);
        return snapshot;
    }

    public override void Reset()
    {
        Options = new(Kind);
        InvalidateInput();
        initialPositiveChoice = true;
        PercentilesText = Options.PercentilesText;
        RestoreInheritedAlpha();
        NotifyChanged();
    }
}
