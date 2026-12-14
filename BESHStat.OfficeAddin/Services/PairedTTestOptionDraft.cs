using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed class PairedTTestOptionDraft(PairedTTestAnalysisOptions options) : AnalysisOptionDraft(0.05)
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

    public override void Reset()
    {
        var defaults = new PairedTTestAnalysisOptions();
        IncludeDescriptive = defaults.IncludeDescriptive;
        IncludeDifferenceBoxPlot = defaults.IncludeDifferenceBoxPlot;
    }
}
