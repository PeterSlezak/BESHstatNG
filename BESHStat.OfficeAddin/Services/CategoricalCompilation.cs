using System.Globalization;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

internal sealed record CategoricalAdmission(SpreadsheetAnalysisInput? Input, IReadOnlyList<SpreadsheetValidationIssue> Issues)
{
    public bool Valid => Input is not null && Issues.All(issue => issue.Severity != SpreadsheetValidationSeverity.Error);

    public static CategoricalAdmission From<T>(SpreadsheetTypedParseResult<T> result) where T : SpreadsheetAnalysisInput =>
        new(result.Data, result.Validation.Issues);

    public static CategoricalAdmission Fail(string code, string message, string field) =>
        new(null, [new SpreadsheetValidationIssue(code, SpreadsheetValidationSeverity.Error, message, field)]);
}

/// <summary>Categorical preparation from a physical worksheet capture or explicit counts.</summary>
public static class CategoricalCompilation
{
    internal static CategoricalAdmission CompileEnteredTable(double a, double b, double c, double d)
    {
        var parsed = ContingencyInputPolicy.FromDialog(a, b, c, d);
        return new(parsed.Success ? CategoricalInputPreparation.FromCountSelection(parsed.Data, parsed.Validation,
            CountOptions(SpreadsheetHeaderMode.None, false)) : null, parsed.Validation.Issues);
    }

    internal static CategoricalAdmission CompileCounts(SpreadsheetRangeData? source, SpreadsheetHeaderMode header,
        bool rowLabels, bool twoByTwo, CancellationToken cancellation)
    {
        cancellation.ThrowIfCancellationRequested();
        if (header is not (SpreadsheetHeaderMode.Required or SpreadsheetHeaderMode.None))
            return CategoricalAdmission.Fail("contingency.headers", "Explicitly choose whether a header row is included.", "source.headers");
        var parsed = CategoricalInputPreparation.PrepareCounts(source, CountOptions(header, rowLabels));
        if (twoByTwo && parsed.Data?.Table is { } table && (table.RowCount != 2 || table.ColumnCount != 2))
            return CategoricalAdmission.Fail("contingency.two-by-two", "Select exactly two count rows and two count columns.", "counts");
        return CategoricalAdmission.From(parsed);
    }

    internal static CategoricalAdmission CompilePairs(SpreadsheetRangeData? source, SpreadsheetHeaderMode header,
        string firstColumn, string secondColumn, bool skipIncomplete, bool ignoreTextCase, CancellationToken cancellation)
    {
        cancellation.ThrowIfCancellationRequested();
        if (source is null || !int.TryParse(firstColumn, NumberStyles.None, CultureInfo.InvariantCulture, out var first) ||
            !int.TryParse(secondColumn, NumberStyles.None, CultureInfo.InvariantCulture, out var second) ||
            first < 1 || second < 1 || first == second || first > source.ColumnCount || second > source.ColumnCount)
            return CategoricalAdmission.Fail("contingency.columns", "Choose two distinct column positions inside the selected range.", "source.columns");
        var parsed = CategoricalInputPreparation.PreparePairs(source, new SpreadsheetContingencyPairsParseOptions
        {
            Header = header,
            FirstColumnIndex = first - 1,
            SecondColumnIndex = second - 1,
            Missing = skipIncomplete ? SpreadsheetIncompleteObservationPolicy.Skip : SpreadsheetIncompleteObservationPolicy.Reject,
            IgnoreTextCase = ignoreTextCase
        }, cancellation: cancellation);
        return CategoricalAdmission.From(parsed);
    }

    private static SpreadsheetContingencyCountParseOptions CountOptions(SpreadsheetHeaderMode header, bool rowLabels) =>
        new() { HasColumnHeaders = header == SpreadsheetHeaderMode.Required, HasRowLabels = rowLabels };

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
