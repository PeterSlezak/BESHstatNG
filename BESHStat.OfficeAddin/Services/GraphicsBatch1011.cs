using System.Globalization;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

internal static partial class GraphicsBatch1011
{
    internal static GraphicsProfile Profile(string method) => method switch
    {
        AnalysisIds.ScatterPlotMatrix => new("scatter-plot-matrix", "Scatter Plot Matrix", "Matica bodových grafov",
            [new("Variables", "Variables (worksheet columns)", "Premenné (stĺpce hárka)")],
            [new("Correlations", "Show correlations and two-sided p-values", "Zobraziť korelácie a obojstranné p-hodnoty", "true", "check"),
             new("Fits", "Show linear fits", "Zobraziť regresné priamky", "true", "check")],
            "A worksheet picture preserves the matrix panels, captions, and fitted lines. The Office chart writer cannot link every panel and annotation as an editable matrix.",
            "Obrázok v hárku zachová panely, popisy a regresné priamky. Zapisovač Office nevie prepojiť všetky panely a popisy do upraviteľnej matice."),
        AnalysisIds.XYZ3DScatterplot => XyzProfile,
        _ => throw new ArgumentOutOfRangeException(nameof(method))
    };

    internal static GraphicsResult Run(string method, GraphicsInput input, GraphicsOptions options, CancellationToken token) =>
        method switch
        {
            AnalysisIds.ScatterPlotMatrix => RunMatrix(input, options, token),
            AnalysisIds.XYZ3DScatterplot => RunXyz(input, options, token),
            _ => throw new ArgumentOutOfRangeException(nameof(method))
        };

    private static CultureInfo DisplayCulture(GraphicsOptions options) =>
        CultureInfo.GetCultureInfo(options.Culture == "sk" ? "sk-SK" : "en-US");

    private static string CellName(SpreadsheetRangeData range, int column, int row) =>
        SpreadsheetRangeAddress.ColumnLetters(range.StartColumn + column) + row.ToString(CultureInfo.InvariantCulture);

    private static string Header(SpreadsheetRangeData range, int column, GraphicsOptions options, string fallback)
    {
        if (options.Headings && range.Rows.Count > 0)
        {
            var name = Convert.ToString(GraphicsData.Value(range.Rows[0][column]), DisplayCulture(options));
            if (!string.IsNullOrWhiteSpace(name)) return name;
        }

        return fallback;
    }

    private static GraphicsMark Line(double x1, double y1, double x2, double y2, string role, string stroke, double size = 1, int row = 0) =>
        new("line", [x1, y1, x2, y2], Stroke: stroke, Size: size, Row: row, Role: role);

    private static GraphicsMark Text(double x, double y, string value, string role, double font = 12, int row = 0) =>
        new("text", [x, y], Text: value, Stroke: "none", Fill: "#333333", Size: font, Row: row, Role: role);

    private static GraphicsMark Dot(double x, double y, double radius, string color, string role, int row = 0) =>
        new("circle", [x, y, radius], Stroke: "none", Fill: color, Row: row, Role: role);

    private static OutputDiagnosticArtifact Problem(string id, string code, string message) =>
        new(id, OutputDiagnosticSeverity.Fault, code, message);

    private static string CellReason(SpreadsheetRangeData range, int column, int offset, GraphicsOptions options, bool label = false)
    {
        var cell = range.Rows[offset][column];
        var address = CellName(range, column, range.StartRow + offset);
        return cell.Kind switch
        {
            SpreadsheetCellKind.CellError => $"{address}: {cell.TextValue} [{cell.NativeErrorCode}]",
            SpreadsheetCellKind.Blank => $"{address}: " + options.Local("blank", "prázdna bunka"),
            SpreadsheetCellKind.Text when string.IsNullOrWhiteSpace(cell.TextValue) =>
                $"{address}: " + options.Local("blank text", "prázdny text"),
            _ => $"{address}: " + (label
                ? options.Local("a finite number or nonblank text is required", "vyžaduje sa konečné číslo alebo neprázdny text")
                : options.Local("a finite number is required", "vyžaduje sa konečné číslo"))
        };
    }

    private static object? AuditedValue(SpreadsheetCellValue cell) =>
        cell.Kind == SpreadsheetCellKind.CellError ? $"{cell.TextValue} [{cell.NativeErrorCode}]"
        : cell.Kind == SpreadsheetCellKind.Number && !double.IsFinite(cell.NumberValue)
            ? cell.NumberValue.ToString(CultureInfo.InvariantCulture)
        : GraphicsData.Value(cell);
}
