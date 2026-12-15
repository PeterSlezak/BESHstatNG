using System.Globalization;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed class SpearmanOptionDraft(SpearmanCorrelationAnalysisOptions options) : AnalysisOptionDraft(options.Alpha), IPairedOptionDraft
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

    public void SetLocalAlpha(string? text, CultureInfo culture)
    {
        if (double.TryParse(text, NumberStyles.Float, culture, out var value))
            SetAlpha(value.ToString("R", CultureInfo.InvariantCulture));
        else
            SetAlpha("");
    }

    internal SpearmanCorrelationAnalysisOptions SnapshotForPairedInput(SpreadsheetHeaderMode header, UnexpectedNumericCellPolicy unexpectedCells) =>
        new(ValidAlpha, IncludeDescriptive, header, unexpectedCells);

    SpreadsheetTypedParseResult<SpreadsheetPairedNumericInput> IPairedOptionDraft.Admit(
        SpreadsheetPairedRangeInput input, SpreadsheetHeaderMode header, UnexpectedNumericCellPolicy cells,
        ref IReadOnlyList<SpreadsheetValidationIssue> skipped, CancellationToken token) =>
        SpearmanCorrelationApplicationService.AdmitWithDiagnostics(input, header, cells, ref skipped, token);

    SpreadsheetAnalysisOptions IPairedOptionDraft.SnapshotForPairedInput(SpreadsheetHeaderMode header, UnexpectedNumericCellPolicy cells) =>
        SnapshotForPairedInput(header, cells);

    public override SpreadsheetAnalysisOptions Snapshot() => SnapshotForPairedInput(options.Header, options.UnexpectedCells);

    public override void Reset()
    {
        RestoreInheritedAlpha();
        IncludeDescriptive = true;
    }
}
