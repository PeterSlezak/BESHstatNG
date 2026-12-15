using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

/// <summary>Read-only blocked preparation from the production subject/visit catalog and role draft.
/// This does not register a statistical method, create a write plan or acquire another range.</summary>
public static class BlockedSubjectCompilation
{
    public static SpreadsheetTypedParseResult<BlockedSubjectPreparation> CompileWide(
        SpreadsheetRangeData source, SpreadsheetHeaderMode header, BlockedSubjectOptions policy,
        UnexpectedNumericCellPolicy unexpectedCells, CancellationToken cancellation = default) =>
        BlockedSubjectInputAdapter.PrepareWide(source, new() { Header = header }, policy, unexpectedCells, cancellation);

    public static SpreadsheetTypedParseResult<BlockedSubjectPreparation> Compile(
        WorksheetColumnCatalog source, SpecificationDraft draft, BlockedSubjectOptions policy,
        IReadOnlyList<SpreadsheetCategoryValue>? subjectOrder = null,
        IReadOnlyList<SpreadsheetCategoryValue>? visitOrder = null,
        CancellationToken cancellation = default)
    {
        cancellation.ThrowIfCancellationRequested();
        if (draft.Family != SpecificationFamily.Repeated || draft.FixedEffects.Count != 0 || draft.RandomGroups.Count != 0)
            throw new ArgumentException("Choose subject/visit roles without mixed-model assignments.");
        var roles = draft.RepeatedOptions();
        var input = source.ParserCopy();
        input.Address = source.Address;
        // The production catalog omits wholly blank physical columns. Carry its exact map,
        // rather than requiring fictional headers for gaps or inventing contiguous coordinates.
        var columns = source.Columns.Select(c => new SpreadsheetFrameColumn(c.Name,
            c.SelectedColumn, c.WorksheetColumn)).ToArray();
        return BlockedSubjectInputAdapter.PrepareLong(input, roles, policy,
            subjectOrder, visitOrder, cancellation: cancellation, columnMap: columns);
    }
}
