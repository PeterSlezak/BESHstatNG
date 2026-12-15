using System.Globalization;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed class WilcoxonOptionDraft(WilcoxonSignedRankAnalysisOptions options) : AnalysisOptionDraft(options.Alpha), IPairedOptionDraft
{
    private bool signTest = options.IncludeSignTest;
    private bool descriptive = options.IncludeDescriptive;

    public bool IncludeSignTest { get => signTest; set => SetFlag(ref signTest, value); }
    public bool IncludeDescriptive { get => descriptive; set => SetFlag(ref descriptive, value); }
    public override bool IsValid => base.IsValid && ParsedAlpha is >= 0.001 and <= 0.999;

    internal override void FollowGlobalAlpha(double value) => base.FollowGlobalAlpha(Math.Clamp(value, 0.001, 0.999));
    internal override bool RequiresObservationBinding => true;
    internal override bool PreviewValues => true;
    internal override bool UsePortableErrors => true;
    internal override SpreadsheetHeaderMode InitialInputHeader => options.Header;
    internal override SpreadsheetHeaderMode ResetInputHeader => SpreadsheetHeaderMode.Auto;

    public string LocalAlpha(CultureInfo culture) =>
        double.TryParse(AlphaText, NumberStyles.Float, CultureInfo.InvariantCulture, out var value)
            ? value.ToString("R", culture)
            : AlphaText;

    public void SetLocalAlpha(string? text, CultureInfo culture)
    {
        SetAlpha(double.TryParse(text, NumberStyles.Float, culture, out var value)
            ? value.ToString("R", CultureInfo.InvariantCulture)
            : "");
    }

    SpreadsheetTypedParseResult<SpreadsheetPairedNumericInput> IPairedOptionDraft.Admit(
        SpreadsheetPairedRangeInput input, SpreadsheetHeaderMode header, UnexpectedNumericCellPolicy cells,
        ref IReadOnlyList<SpreadsheetValidationIssue> skipped, CancellationToken token) =>
        WilcoxonSignedRankApplicationService.AdmitWithDiagnostics(input, header, cells, ref skipped, token);

    SpreadsheetAnalysisOptions IPairedOptionDraft.SnapshotForPairedInput(SpreadsheetHeaderMode header, UnexpectedNumericCellPolicy cells) =>
        SnapshotForPairedInput(header, cells);

    private WilcoxonSignedRankAnalysisOptions SnapshotForPairedInput(SpreadsheetHeaderMode header, UnexpectedNumericCellPolicy cells) =>
        new(ValidAlpha, IncludeSignTest, IncludeDescriptive, header, cells);

    public override SpreadsheetAnalysisOptions Snapshot() => SnapshotForPairedInput(options.Header, options.UnexpectedCells);

    public override void Reset()
    {
        RestoreInheritedAlpha();
        IncludeSignTest = true;
        IncludeDescriptive = true;
    }
}
