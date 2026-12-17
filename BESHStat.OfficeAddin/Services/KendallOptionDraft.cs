using System.Globalization;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed class KendallOptionDraft(KendallCorrelationAnalysisOptions options) : AnalysisOptionDraft(options.Alpha), IPairedOptionDraft
{
    private bool descriptive = options.IncludeDescriptive;

    public bool IncludeDescriptive { get => descriptive; set => SetFlag(ref descriptive, value); }
    public override bool IsValid => base.IsValid && ParsedAlpha is >= 0.001 and <= 0.999;
    internal override void FollowGlobalAlpha(double value) => base.FollowGlobalAlpha(Math.Clamp(value, 0.001, 0.999));
    internal override bool RequiresObservationBinding => true;
    internal override bool PreviewValues => true;
    internal override bool UsePortableErrors => true;
    internal override SpreadsheetHeaderMode InitialInputHeader => options.Header;

    public string LocalAlpha(CultureInfo culture) =>
        double.TryParse(AlphaText, NumberStyles.Float, CultureInfo.InvariantCulture, out var value)
            ? value.ToString("R", culture)
            : AlphaText;

    public void SetLocalAlpha(string? text, CultureInfo culture) => SetAlpha(
        double.TryParse(text, NumberStyles.Float, culture, out var value)
            ? value.ToString("R", CultureInfo.InvariantCulture)
            : "");

    SpreadsheetTypedParseResult<SpreadsheetPairedNumericInput> IPairedOptionDraft.Admit(
        SpreadsheetPairedRangeInput input, SpreadsheetHeaderMode header, UnexpectedNumericCellPolicy cells,
        ref IReadOnlyList<SpreadsheetValidationIssue> skipped, CancellationToken token) =>
        KendallCorrelationApplicationService.AdmitWithDiagnostics(input, header, cells, ref skipped, token);

    SpreadsheetAnalysisOptions IPairedOptionDraft.SnapshotForPairedInput(SpreadsheetHeaderMode header, UnexpectedNumericCellPolicy cells) =>
        Snapshot(header, cells);

    public override SpreadsheetAnalysisOptions Snapshot() => Snapshot(options.Header, options.UnexpectedCells);

    private KendallCorrelationAnalysisOptions Snapshot(SpreadsheetHeaderMode header, UnexpectedNumericCellPolicy cells) =>
        new(ValidAlpha, IncludeDescriptive, header, cells);

    public override void Reset()
    {
        RestoreInheritedAlpha();
        IncludeDescriptive = true;
    }
}
