using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed class PairedTTestOptionDraft(PairedTTestAnalysisOptions options) : AnalysisOptionDraft(0.05), IPairedOptionDraft
{
    private bool descriptive = options.IncludeDescriptive, differenceBox = options.IncludeDifferenceBoxPlot;
    public bool IncludeDescriptive { get => descriptive; set => SetFlag(ref descriptive, value); }
    public bool IncludeDifferenceBoxPlot { get => differenceBox; set => SetFlag(ref differenceBox, value); }

    protected override bool AlphaRequired => false;
    internal override bool RequiresObservationBinding => true;
    internal override bool PreviewValues => true;
    internal override bool UsePortableErrors => true;
    internal override SpreadsheetHeaderMode InitialInputHeader => options.Header;

    public override SpreadsheetAnalysisOptions Snapshot() => SnapshotForPairedInput(options.Header, options.UnexpectedCells);
    internal PairedTTestAnalysisOptions SnapshotForPairedInput(SpreadsheetHeaderMode header, UnexpectedNumericCellPolicy unexpectedCells) =>
        new(IncludeDescriptive, IncludeDifferenceBoxPlot, header, unexpectedCells);

    SpreadsheetTypedParseResult<SpreadsheetPairedNumericInput> IPairedOptionDraft.Admit(
        SpreadsheetPairedRangeInput input, SpreadsheetHeaderMode header, UnexpectedNumericCellPolicy cells,
        ref IReadOnlyList<SpreadsheetValidationIssue> skipped, CancellationToken token) =>
        PairedTTestApplicationService.AdmitWithDiagnostics(input, header, cells, ref skipped, token);

    SpreadsheetAnalysisOptions IPairedOptionDraft.SnapshotForPairedInput(SpreadsheetHeaderMode header, UnexpectedNumericCellPolicy cells) =>
        SnapshotForPairedInput(header, cells);

    public override void Reset()
    {
        var defaults = new PairedTTestAnalysisOptions();
        IncludeDescriptive = defaults.IncludeDescriptive;
        IncludeDifferenceBoxPlot = defaults.IncludeDifferenceBoxPlot;
    }
}
