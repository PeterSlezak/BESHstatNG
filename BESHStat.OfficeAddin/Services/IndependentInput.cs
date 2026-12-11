using BESHStatNG.Excel.Common;
namespace BESHStat.OfficeAddin.Services;

internal static class IndependentInput
{
    public static GroupedInputResult Parse(IReadOnlyList<SpreadsheetRangeData> sources, SpreadsheetHeaderMode header, int minimumObservations = 2)
    {
        if (sources.Count != 2 || sources.Any(s => s.ColumnCount != 1)) throw new GroupedInputException("input.independent-shape");
        // Preview counts the actual selected cells in input order; it invents no paired worksheet rows.
        var preview = new SpreadsheetRangeData { RowCount = sources.Sum(s => s.RowCount), ColumnCount = 1,
            Rows = sources.SelectMany(s => s.Rows).ToList() };
        var view = new PhysicalInputView([preview]);
        try {
            var data = IndependentSampleAdmission.Parse(sources[0], sources[1], header, minimumObservations);
            return new(view, preview, data, [], [], true);
        } catch (SpreadsheetInputValidationException ex) {
            return new(view, preview, null, ex.Report.Issues.Select(i => new InputIssue(i.Code, i.FieldPath, i.SelectedRow, i.SelectedColumn, i.WorksheetRow, i.WorksheetColumn)).ToArray(), [], false);
        }
    }
}
