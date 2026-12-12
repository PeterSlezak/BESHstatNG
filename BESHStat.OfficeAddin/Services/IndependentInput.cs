using BESHStatNG.Excel.Common;
namespace BESHStat.OfficeAddin.Services;

internal static class IndependentInput
{
    public static GroupedInputResult Parse(IReadOnlyList<SpreadsheetRangeData> sources, SpreadsheetHeaderMode header,
        int minimumObservations, UnexpectedNumericCellPolicy unexpectedCells)
    {
        if (sources.Count != 2 || sources.Any(s => s.ColumnCount != 1)) throw new GroupedInputException("input.independent-shape");
        // Preview counts the actual selected cells in input order; it invents no paired worksheet rows.
        var preview = new SpreadsheetRangeData { RowCount = sources.Sum(s => s.RowCount), ColumnCount = 1,
            Rows = sources.SelectMany(s => s.Rows).ToList() };
        var view = new PhysicalInputView([preview]);
        IReadOnlyList<SpreadsheetValidationIssue> skipped = [];
        var parsed = IndependentSampleAdmission.ParseWithDiagnostics(sources[0], sources[1], header, minimumObservations, unexpectedCells, ref skipped);
        var issues = parsed.Validation.Issues.Select(Project).ToList();
        if (header == SpreadsheetHeaderMode.Required)
            for (var index = 0; index < sources.Count; index++)
            {
                var range = sources[index];
                if (range.Rows.FirstOrDefault() is { Count: 1 } row && GroupedInput.InvalidRequiredHeader(row[0]))
                    issues.Add(new("input.header-required", $"samples[{index}].header", 1, 1, range.StartRow, range.StartColumn));
            }
        var valid = parsed.Success && issues.All(issue => issue.Severity != SpreadsheetValidationSeverity.Error);
        return new(view, preview, valid ? parsed.Data : null, issues.AsReadOnly(), [], valid,
            Array.AsReadOnly(skipped.Select(Project).ToArray()));
    }

    private static InputIssue Project(SpreadsheetValidationIssue issue) => new(issue.Code, issue.FieldPath,
        issue.SelectedRow, issue.SelectedColumn, issue.WorksheetRow, issue.WorksheetColumn, issue.Severity);
}
