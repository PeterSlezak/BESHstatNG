using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

/// <summary>Read-only engineering preparation over an actual captured production catalog.
/// The existing categorical builder supplies its first role; the caller explicitly supplies the second.
/// No control, analysis registration, output permission, inference or write plan is added.</summary>
public static class CategoricalCompilation
{
    public static SpreadsheetTypedParseResult<PreparedContingencyInput> CompilePairs(
        WorksheetColumnCatalog source, SpecificationDraft draft, int secondColumn,
        CancellationToken cancellation = default)
    {
        cancellation.ThrowIfCancellationRequested();
        if (draft.Family != SpecificationFamily.Categorical)
            throw new ArgumentException("Choose a categorical role preview.");
        var input = source.ParserCopy();
        input.Address = source.Address;
        var map = new CategoricalSourceMap(null, null, source.Columns.Select(c =>
            new SpreadsheetFrameColumn(c.Name, c.SelectedColumn, c.WorksheetColumn)));
        return CategoricalInputPreparation.PreparePairs(input,
            new SpreadsheetContingencyPairsParseOptions {
                FirstColumnIndex = draft.Category, SecondColumnIndex = secondColumn,
                Header = draft.Header, Missing = draft.Missing, IgnoreTextCase = draft.IgnoreCase
            }, map, cancellation);
    }
}
