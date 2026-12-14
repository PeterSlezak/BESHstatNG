using System.Globalization;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed class HomogeneityOptionDraft(HomogeneityAnalysisOptions options)
    : GroupedSupplementaryDraft(options.Alpha, options.Methods, options.IncludeDescriptive, options.IncludeBoxPlot)
{
    private bool cochran = options.IncludeCochranC;

    public bool IncludeCochranC { get => cochran; set => SetFlag(ref cochran, value); }
    public bool HasOutput => Homogeneity != HomogeneityMethods.None || IncludeCochranC || IncludeDescriptive || IncludeBoxPlot;
    public bool CochranAlphaValid => AlphaError is null && ParsedAlpha is >= 0.000001 and <= 0.5;
    public bool CochranEqualReplication => CapturedGroupCounts.Count >= 2 && CapturedGroupCounts[0] >= 2
        && CapturedGroupCounts.All(n => n == CapturedGroupCounts[0]);
    public string LocalAlpha(CultureInfo culture) => AlphaError is null ? ParsedAlpha.ToString("G", culture) : AlphaText;

    // Cochran C uses the global preference. The editor has no local alpha input.
    protected override bool AlphaRequired => false;
    public override bool IsValid => base.IsValid && (Homogeneity & ~HomogeneityMethods.All) == 0
        && (!IncludeCochranC || CochranAlphaValid);
    internal override GroupedInputConstraints InputConstraints => new(MinimumGroups: 1, MinimumObservations: 1);
    internal override bool RequiresObservationBinding => true;
    internal override bool UsePortableErrors => true;
    internal override bool PreviewValues => true;
    internal override SpreadsheetHeaderMode InitialInputHeader => options.Header;
    internal override SpreadsheetHeaderMode ResetInputHeader => SpreadsheetHeaderMode.Auto;
    internal override string? ValidateInput() => HasOutput ? null : "options.homogeneity-no-output";

    public override SpreadsheetAnalysisOptions Snapshot() => SnapshotForInput(options.Orientation, options.Header);
    internal override SpreadsheetAnalysisOptions SnapshotForInput(SpreadsheetGroupedOrientation orientation, SpreadsheetHeaderMode header) =>
        new HomogeneityAnalysisOptions(Homogeneity, IncludeCochranC, IncludeCochranC ? ValidAlpha : 0.05, IncludeDescriptive,
            IncludeBoxPlot, header, orientation, options.CategoryColumnIndex, options.ValueColumnIndex);

    public override void Reset()
    {
        var defaults = new HomogeneityAnalysisOptions();
        IncludeCochranC = defaults.IncludeCochranC;
        RestoreInheritedAlpha();
        ResetSupplementary(defaults.Methods, defaults.IncludeDescriptive, defaults.IncludeBoxPlot);
    }
}
