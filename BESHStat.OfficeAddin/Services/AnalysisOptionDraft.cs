using System.Globalization;
using BESHStatNG.Excel.Common;
using BESHStatNG.Core.nonparametric;
using BESHStatNG.Core.parametric;

namespace BESHStat.OfficeAddin.Services;

/// <summary>Owns UI text separately from validated values; snapshots are independent copies.</summary>
public abstract class AnalysisOptionDraft : IDisposable
{
    private double alpha;
    private bool disposed;
    public string AlphaText { get; private set; } = "";
    public string? AlphaError { get; private set; }
    protected virtual bool AlphaRequired => true;
    public virtual bool IsValid => !disposed && (!AlphaRequired || AlphaError is null);
    public long Revision { get; private set; }
    public bool AlphaInherited { get; private set; } = true;
    private double defaultAlpha;
    public event Action? Changed;

    protected AnalysisOptionDraft(double initialAlpha) { defaultAlpha = initialAlpha; ApplyAlpha(initialAlpha.ToString("G", CultureInfo.InvariantCulture)); AlphaInherited = true; }

    internal virtual void FollowGlobalAlpha(double value)
    {
        defaultAlpha = value;
        if (AlphaInherited && AlphaText != value.ToString("G", CultureInfo.InvariantCulture)) RestoreInheritedAlpha();
    }
    protected void RestoreInheritedAlpha()
    {
        ApplyAlpha(defaultAlpha.ToString("G", CultureInfo.InvariantCulture));
        AlphaInherited = true;
    }

    public void SetAlpha(string? text)
    {
        if (AlphaRequired) ApplyAlpha(text);
    }

    private void ApplyAlpha(string? text)
    {
        if (disposed) return;
        var wasInherited = AlphaInherited;
        AlphaInherited = false;
        if (AlphaText == (text ?? "") && AlphaText.Length > 0) { if (wasInherited) { Revision++; Changed?.Invoke(); } return; }
        AlphaText = text ?? "";
        if (double.TryParse(AlphaText, NumberStyles.Float, CultureInfo.InvariantCulture, out var value)
            && double.IsFinite(value) && value > 0 && value < 1)
        {
            alpha = value;
            AlphaError = null;
        }
        else AlphaError = "Enter a finite number greater than 0 and less than 1, using a decimal point.";
        Revision++; Changed?.Invoke();
    }

    protected double ParsedAlpha => alpha;
    protected double ValidAlpha => IsValid ? alpha : throw new InvalidOperationException("Options draft is invalid or closed.");
    internal double ValidatedAlpha => ValidAlpha;
    protected void SetFlag(ref bool field, bool value) { if (!disposed && field != value) { field = value; NotifyChanged(); } }
    protected void SetChoice<T>(ref T field, T value) { if (!disposed && !EqualityComparer<T>.Default.Equals(field, value)) { field = value; NotifyChanged(); } }
    protected void NotifyChanged() { if (!disposed) { Revision++; Changed?.Invoke(); } }
    internal virtual void CaptureInput(GroupedNumericData? data) { }
    internal virtual GroupedInputConstraints InputConstraints => new();
    internal virtual bool RequiresObservationBinding => false;
    internal virtual SpreadsheetHeaderMode InitialInputHeader => SpreadsheetHeaderMode.Required;
    internal virtual SpreadsheetHeaderMode ResetInputHeader => SpreadsheetHeaderMode.Required;
    internal virtual bool PreviewValues => false;
    internal virtual bool UsePortableErrors => false;
    internal virtual void InvalidateInput() => CaptureInput(null);
    internal virtual string? ValidateInput() => null;
    internal virtual SpreadsheetAnalysisOptions SnapshotForInput(SpreadsheetGroupedOrientation orientation, SpreadsheetHeaderMode header) => Snapshot();
    public abstract SpreadsheetAnalysisOptions Snapshot();
    public abstract void Reset();
    public void Dispose() { disposed = true; Changed = null; }
}

/// <summary>Supplementary choices and captured group identities for grouped editors.</summary>
public abstract class GroupedSupplementaryDraft : AnalysisOptionDraft
{
    private bool descriptive, box;
    private HomogeneityMethods homogeneity;
    protected AssumptionReportInput? CapturedInput { get; private set; }
    public event Action? CapturedInputChanged;
    public IReadOnlyList<int> CapturedGroupCounts { get; private set; } = [];
    protected GroupedSupplementaryDraft(double alpha, HomogeneityMethods homogeneity, bool descriptive, bool box) : base(alpha)
    { this.homogeneity = homogeneity; this.descriptive = descriptive; this.box = box; }
    public bool IncludeDescriptive { get => descriptive; set => SetFlag(ref descriptive, value); }
    public bool IncludeBoxPlot { get => box; set => SetFlag(ref box, value); }
    public HomogeneityMethods Homogeneity { get => homogeneity; set => SetChoice(ref homogeneity, value); }
    public bool IncludeFlignerKilleen { get => Has(HomogeneityMethods.FlignerKilleen); set => Set(HomogeneityMethods.FlignerKilleen, value); }
    public bool IncludeLeveneMedian { get => Has(HomogeneityMethods.LeveneMedian); set => Set(HomogeneityMethods.LeveneMedian, value); }
    public bool IncludeSquaredRanks { get => Has(HomogeneityMethods.SquaredRanks); set => Set(HomogeneityMethods.SquaredRanks, value); }
    public bool IncludeBartlett { get => Has(HomogeneityMethods.Bartlett); set => Set(HomogeneityMethods.Bartlett, value); }
    private bool Has(HomogeneityMethods flag) => (homogeneity & flag) != 0;
    private void Set(HomogeneityMethods flag, bool enabled) => Homogeneity = enabled ? homogeneity | flag : homogeneity & ~flag;
    internal override void CaptureInput(GroupedNumericData? data)
    {
        CapturedInput = data is null ? null : new AssumptionReportInput(data.Groups, data.GroupNames, SourcedGroupedNumericData.SourcesOf(data));
        CapturedGroupCounts = data is null ? [] : Array.AsReadOnly(data.GroupCounts);
        ObserveInput();
        CapturedInputChanged?.Invoke();
    }
    protected virtual void ObserveInput() { }
    protected void ResetSupplementary(HomogeneityMethods methods, bool includeDescriptive, bool includeBoxPlot)
    { Homogeneity = methods; IncludeDescriptive = includeDescriptive; IncludeBoxPlot = includeBoxPlot; }
}

public sealed class AnovaOptionDraft : GroupedSupplementaryDraft
{
    internal static OneWayAnovaAnalysisOptions OfficeDefaults(double alpha) => new()
    {
        Alpha = alpha, IncludeWelch = true, IncludeFisherLsd = true, IncludeBonferroni = true,
        IncludeTukeyKramer = true, IncludeGamesHowell = true, Homogeneity = HomogeneityMethods.All,
        IncludeDescriptive = true, IncludeBoxPlot = true
    };

    private bool welch, fisherLsd, bonferroni, tukeyKramer, gamesHowell, dunnett, hsu, cochran;
    private bool dunnettPlot = true, hsuPlot = true, cochranPlot = true;
    private BestDirection direction = BestDirection.HighestMean;
    private DunnettControlSelection? control;
    public AnovaOptionDraft(OneWayAnovaAnalysisOptions options) : base(options.Alpha, options.Homogeneity, options.IncludeDescriptive, options.IncludeBoxPlot)
    {
        welch = options.IncludeWelch; fisherLsd = options.IncludeFisherLsd;
        bonferroni = options.IncludeBonferroni; tukeyKramer = options.IncludeTukeyKramer;
        gamesHowell = options.IncludeGamesHowell;
        dunnett = options.Dunnett is not null; control = options.Dunnett?.Control;
        hsu = options.HsuMcb is not null; direction = options.HsuMcb?.Direction ?? BestDirection.HighestMean;
        cochran = options.CochranC is not null;
        dunnettPlot = options.Dunnett?.SimultaneousCiPlot ?? true;
        hsuPlot = options.HsuMcb?.SimultaneousBoundPlot ?? true;
        cochranPlot = options.CochranC?.VariancePlot ?? true;
    }
    public bool IncludeWelch { get => welch; set => SetFlag(ref welch, value); }
    public bool IncludeFisherLsd { get => fisherLsd; set => SetFlag(ref fisherLsd, value); }
    public bool IncludeBonferroni { get => bonferroni; set => SetFlag(ref bonferroni, value); }
    public bool IncludeTukeyKramer { get => tukeyKramer; set => SetFlag(ref tukeyKramer, value); }
    public bool IncludeGamesHowell { get => gamesHowell; set => SetFlag(ref gamesHowell, value); }
    public bool IncludeDunnett { get => dunnett; set => SetFlag(ref dunnett, value); }
    public bool IncludeHsuMcb { get => hsu; set => SetFlag(ref hsu, value); }
    public bool IncludeCochranC { get => cochran; set => SetFlag(ref cochran, value); }
    public BestDirection HsuDirection { get => direction; set => SetChoice(ref direction, value); }
    public IReadOnlyList<DunnettControlSelection> ControlChoices { get; private set; } = [];
    public static string ControlIdentity(DunnettControlSelection choice) => choice.Snapshot + "/" + choice.GroupId;
    public string SelectedControlIdentity => control is null ? "" : ControlIdentity(control);
    public void SelectControl(string? identity) => SetChoice(ref control, ControlChoices.SingleOrDefault(c => ControlIdentity(c) == identity));
    public bool ControlSelectionCurrent
    {
        get { try { if (control is null || CapturedInput is null) return false; control.Validate(CapturedInput); return true; } catch (ArgumentException) { return false; } }
    }
    public bool CochranEqualReplication => CapturedGroupCounts.Count >= 2 && CapturedGroupCounts[0] >= 2 && CapturedGroupCounts.All(n => n == CapturedGroupCounts[0]);
    internal override void InvalidateInput() { control = null; base.InvalidateInput(); }
    protected override void ObserveInput() => ControlChoices = CapturedInput is null ? [] : DunnettControlSelection.Choices(CapturedInput);
    internal override string? ValidateInput()
    {
        if ((dunnett || hsu) && (ValidatedAlpha < 0.000001 || ValidatedAlpha > 0.5)) return "options.mcp-alpha-domain";
        if (dunnett && !ControlSelectionCurrent) return "options.dunnett-control-stale";
        if (hsu && direction is not (BestDirection.HighestMean or BestDirection.LowestMean)) return "options.hsu-direction-invalid";
        return null;
    }
    public override void Reset()
    {
        RestoreInheritedAlpha();
        var defaults = OfficeDefaults(ValidAlpha);
        ResetSupplementary(defaults.Homogeneity, defaults.IncludeDescriptive, defaults.IncludeBoxPlot);
        IncludeWelch = defaults.IncludeWelch; IncludeFisherLsd = defaults.IncludeFisherLsd;
        IncludeBonferroni = defaults.IncludeBonferroni; IncludeTukeyKramer = defaults.IncludeTukeyKramer;
        IncludeGamesHowell = defaults.IncludeGamesHowell;
        IncludeDunnett = defaults.Dunnett is not null;
        IncludeHsuMcb = defaults.HsuMcb is not null;
        IncludeCochranC = defaults.CochranC is not null;
        dunnettPlot = hsuPlot = cochranPlot = true;
        HsuDirection = BestDirection.HighestMean; SelectControl(null);
    }
    public override SpreadsheetAnalysisOptions Snapshot() => new OneWayAnovaAnalysisOptions
    {
        Alpha = ValidAlpha, IncludeWelch = welch, IncludeFisherLsd = fisherLsd,
        IncludeBonferroni = bonferroni, IncludeTukeyKramer = tukeyKramer, IncludeGamesHowell = gamesHowell,
        Homogeneity = Homogeneity, IncludeDescriptive = IncludeDescriptive, IncludeBoxPlot = IncludeBoxPlot,
        Dunnett = dunnett ? new DunnettOptions(control!, simultaneousCiPlot: dunnettPlot) : null,
        HsuMcb = hsu ? new HsuMcbOptions(direction, simultaneousBoundPlot: hsuPlot) : null,
        CochranC = cochran ? new CochranCOptions(variancePlot: cochranPlot) : null
    };
    internal override SpreadsheetAnalysisOptions SnapshotForInput(SpreadsheetGroupedOrientation orientation, SpreadsheetHeaderMode header)
    {
        var options = (OneWayAnovaAnalysisOptions)Snapshot();
        // The editor explains ineligibility; keep the primary and Welch report available.
        if (!CochranEqualReplication) options.CochranC = null;
        return options;
    }
}

public sealed class KruskalWallisOptionDraft : GroupedSupplementaryDraft
{
    internal static KruskalWallisAnalysisOptions OfficeDefaults(double alpha) => new()
    {
        Alpha = alpha, PostHoc = new(KruskalWallisPostHocMethod.Dunn), Homogeneity = HomogeneityMethods.All,
        IncludeDescriptive = true, IncludeBoxPlot = true
    };

    private (KruskalWallisPostHocMethod Method, bool ExplicitReport,
        KruskalWallisAdjustment Dunn, KruskalWallisAdjustment Conover) postHoc =
        (KruskalWallisPostHocMethod.Dunn, true, KruskalWallisAdjustment.Bonferroni, KruskalWallisAdjustment.Holm);

    public KruskalWallisOptionDraft(KruskalWallisAnalysisOptions options)
        : base(options.Alpha, options.Homogeneity, options.IncludeDescriptive, options.IncludeBoxPlot)
    {
        var choice = options.PostHoc;
        if (choice is null)
        {
            postHoc.Method = options.IncludeDunnComparisons ? KruskalWallisPostHocMethod.Dunn : KruskalWallisPostHocMethod.None;
            postHoc.ExplicitReport = false;
        }
        else
        {
            postHoc.Method = choice.Method;
            if (choice.Method == KruskalWallisPostHocMethod.Dunn) postHoc.Dunn = choice.Adjustment!.Value;
            if (choice.Method == KruskalWallisPostHocMethod.ConoverIman) postHoc.Conover = choice.Adjustment!.Value;
        }
    }

    public KruskalWallisPostHocMethod PostHocMethod
    {
        get => postHoc.Method;
        set
        {
            if (!Enum.IsDefined(value)) throw new ArgumentOutOfRangeException(nameof(value));
            var next = postHoc;
            next.Method = value;
            next.ExplicitReport = true;
            SetChoice(ref postHoc, next);
        }
    }

    public bool AdjustmentEnabled => PostHocMethod is KruskalWallisPostHocMethod.Dunn or KruskalWallisPostHocMethod.ConoverIman;
    internal override bool PreviewValues => postHoc.ExplicitReport;

    public KruskalWallisAdjustment? Adjustment
    {
        get => PostHocMethod switch
        {
            KruskalWallisPostHocMethod.Dunn => postHoc.Dunn,
            KruskalWallisPostHocMethod.ConoverIman => postHoc.Conover,
            _ => null
        };
        set
        {
            if (!AdjustmentEnabled) return;
            if (value is not (KruskalWallisAdjustment.Holm or KruskalWallisAdjustment.Bonferroni))
                throw new ArgumentOutOfRangeException(nameof(value));
            var next = postHoc;
            if (PostHocMethod == KruskalWallisPostHocMethod.Dunn) next.Dunn = value.Value;
            else next.Conover = value.Value;
            next.ExplicitReport = true;
            SetChoice(ref postHoc, next);
        }
    }

    public override void Reset()
    {
        RestoreInheritedAlpha();
        var defaults = OfficeDefaults(ValidAlpha);
        ResetSupplementary(defaults.Homogeneity, defaults.IncludeDescriptive, defaults.IncludeBoxPlot);
        SetChoice(ref postHoc, (KruskalWallisPostHocMethod.Dunn, true,
            KruskalWallisAdjustment.Bonferroni, KruskalWallisAdjustment.Holm));
    }

    public override SpreadsheetAnalysisOptions Snapshot()
    {
        var options = new KruskalWallisAnalysisOptions
        {
            Alpha = ValidAlpha, Homogeneity = Homogeneity, IncludeDescriptive = IncludeDescriptive, IncludeBoxPlot = IncludeBoxPlot
        };
        if (postHoc.ExplicitReport) options.PostHoc = new(PostHocMethod, Adjustment);
        else options.IncludeDunnComparisons = PostHocMethod == KruskalWallisPostHocMethod.Dunn;
        return options;
    }
}
