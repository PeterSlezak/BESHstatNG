using System.Globalization;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public abstract class BlockedSubjectOptionDraft : AnalysisOptionDraft
{
    protected BlockedSubjectOptionDraft(double alpha) : base(alpha) { }

    internal override bool RequiresObservationBinding => true;
    internal override bool PreviewValues => true;
    internal override bool UsePortableErrors => true;

    public string LocalAlpha(CultureInfo culture) =>
        double.TryParse(AlphaText, NumberStyles.Float, CultureInfo.InvariantCulture, out var alpha)
            ? alpha.ToString("R", culture)
            : AlphaText;

    public void SetLocalAlpha(string? text, CultureInfo culture) =>
        SetAlpha(double.TryParse(text, NumberStyles.Float, culture, out var alpha)
            ? alpha.ToString("R", CultureInfo.InvariantCulture)
            : "");
}

public sealed class RepeatedMeasuresAnovaOptionDraft(RepeatedMeasuresAnovaAnalysisOptions options)
    : BlockedSubjectOptionDraft(options.Alpha)
{
    private bool mauchly = options.Mauchly, greenhouseGeisser = options.GreenhouseGeisser;
    private bool huynhFeldt = options.HuynhFeldt, tukey = options.Tukey;
    private bool descriptive = options.IncludeDescriptive, boxPlot = options.IncludeBoxPlot;

    public bool Mauchly { get => mauchly; set => SetFlag(ref mauchly, value); }
    public bool GreenhouseGeisser { get => greenhouseGeisser; set => SetFlag(ref greenhouseGeisser, value); }
    public bool HuynhFeldt { get => huynhFeldt; set => SetFlag(ref huynhFeldt, value); }
    public bool Tukey { get => tukey; set => SetFlag(ref tukey, value); }
    public bool IncludeDescriptive { get => descriptive; set => SetFlag(ref descriptive, value); }
    public bool IncludeBoxPlot { get => boxPlot; set => SetFlag(ref boxPlot, value); }

    public override SpreadsheetAnalysisOptions Snapshot() =>
        new RepeatedMeasuresAnovaAnalysisOptions(ValidAlpha, Mauchly, GreenhouseGeisser, HuynhFeldt, Tukey,
            IncludeDescriptive, IncludeBoxPlot);

    public override void Reset()
    {
        RestoreInheritedAlpha();
        Mauchly = GreenhouseGeisser = HuynhFeldt = Tukey = IncludeDescriptive = IncludeBoxPlot = true;
    }
}

public sealed class FriedmanOptionDraft(FriedmanAnalysisOptions options) : BlockedSubjectOptionDraft(options.Alpha)
{
    private bool descriptive = options.IncludeDescriptive, boxPlot = options.IncludeBoxPlot;
    private bool nemenyi = options.IncludeNemenyi, criticalDifference = options.CriticalDifference, meanRank = options.MeanRank;

    public bool IncludeDescriptive { get => descriptive; set => SetFlag(ref descriptive, value); }
    public bool IncludeBoxPlot { get => boxPlot; set => SetFlag(ref boxPlot, value); }
    public bool IncludeNemenyi { get => nemenyi; set => SetFlag(ref nemenyi, value); }
    public bool CriticalDifference { get => criticalDifference; set => SetFlag(ref criticalDifference, value); }
    public bool MeanRank { get => meanRank; set => SetFlag(ref meanRank, value); }

    public override SpreadsheetAnalysisOptions Snapshot() =>
        new FriedmanAnalysisOptions(ValidAlpha, IncludeDescriptive, IncludeBoxPlot, CriticalDifference, MeanRank, IncludeNemenyi);

    public override void Reset()
    {
        RestoreInheritedAlpha();
        IncludeDescriptive = IncludeBoxPlot = true;
        IncludeNemenyi = CriticalDifference = MeanRank = false;
    }
}

public abstract class BlockedOmnibusDraft : BlockedSubjectOptionDraft
{
    protected BlockedOmnibusDraft() : base(.05) { }
    protected override bool AlphaRequired => false;
    internal override void FollowGlobalAlpha(double value) { }
    public override void Reset() => NotifyChanged();
}

public sealed class CochranQOptionDraft : BlockedOmnibusDraft
{
    public override SpreadsheetAnalysisOptions Snapshot() => new CochranQAnalysisOptions();
}

public sealed class SkillingsMackOptionDraft : BlockedOmnibusDraft
{
    public override SpreadsheetAnalysisOptions Snapshot() => new SkillingsMackAnalysisOptions();
}
