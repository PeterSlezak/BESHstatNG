using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

internal interface IPairedOptionDraft
{
    SpreadsheetTypedParseResult<SpreadsheetPairedNumericInput> Admit(
        SpreadsheetPairedRangeInput input, SpreadsheetHeaderMode header, UnexpectedNumericCellPolicy cells,
        ref IReadOnlyList<SpreadsheetValidationIssue> skipped, CancellationToken token);

    SpreadsheetAnalysisOptions SnapshotForPairedInput(SpreadsheetHeaderMode header, UnexpectedNumericCellPolicy cells);
}
