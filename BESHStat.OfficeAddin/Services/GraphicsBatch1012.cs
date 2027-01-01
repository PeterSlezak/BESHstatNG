using System.Globalization;
using BESHStatNG.Core;
using BESHStatNG.Excel.Common;
using BESHStatNG.Excel.Common.ChartPreparation;

namespace BESHStat.OfficeAddin.Services;

internal static partial class GraphicsBatch1012
{
    private const string Ink = "#404040";
    private const string Grid = "#e6e6e6";
    private const int ChartWidth = 932;
    private const int MaxMarks = 4000;

    internal static GraphicsProfile Profile(string method) =>
        method == AnalysisIds.DumbbellPlot ? DumbbellProfile : LadderProfile;

    internal static GraphicsResult Run(string method, GraphicsInput input, GraphicsOptions options, CancellationToken token)
    {
        var previous = CultureInfo.CurrentCulture;
        try
        {
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(options.Culture == "sk" ? "sk-SK" : "en-US");
            return method == AnalysisIds.DumbbellPlot ? Dumbbell(input, options, token) : Ladder(input, options, token);
        }
        catch (PairedPlotInputException error)
        {
            return new([new OutputDiagnosticArtifact("paired-plot-input", OutputDiagnosticSeverity.Fault,
                error.Code, error.Message)], null);
        }
        finally
        {
            CultureInfo.CurrentCulture = previous;
        }
    }

    private static GraphicsSetting Check(string key, string en, string sk, bool value) =>
        new(key, en, sk, value ? "true" : "false", "check");

    private static GraphicsSetting Text(string key, string en, string sk) => new(key, en, sk, "", "text");

    private static IEnumerable<GraphicsSetting> AxisSettings(string en, string sk) =>
    [
        new("min", $"{en} minimum", $"{sk} – minimum", ""),
        new("max", $"{en} maximum", $"{sk} – maximum", ""),
        new("step", $"{en} major interval", $"{sk} – hlavný krok", ""),
        Text("format", $"{en} number format", $"{sk} – formát čísel")
    ];

    private static (double? Min, double? Max, double? Step) Bounds(GraphicsOptions options)
    {
        double? Value(string key)
        {
            if (string.IsNullOrWhiteSpace(options.Text(key))) return null;
            var value = options.Number(key, double.NaN);
            if (!double.IsFinite(value)) throw InputError("graphics.pair.axis", options,
                "Enter a finite axis limit or interval.", "Zadajte konečnú hranicu alebo krok osi.");
            return value;
        }

        var (min, max, step) = (Value("min"), Value("max"), Value("step"));
        if (min >= max || step <= 0) throw InputError("graphics.pair.axis", options,
            "The axis minimum must be below its maximum and the interval must be positive.",
            "Minimum osi musí byť menšie než maximum a krok musí byť kladný.");
        return (min, max, step);
    }

    private static double Jitter(GraphicsOptions options, string key, double maximum)
    {
        var value = options.Number(key, double.NaN);
        if (!double.IsFinite(value) || value < 0 || value > maximum)
            throw InputError("graphics.pair.jitter", options,
                $"Enter jitter from 0 to {maximum}.", $"Zadajte posun od 0 do {maximum}.");
        return value;
    }

    private static SpreadsheetRangeData Aligned(SpreadsheetRangeData?[] roles, int required, int headings, GraphicsOptions options)
    {
        if (roles.Length < required || roles.Take(required).Any(role => role is null))
            throw InputError("graphics.pair.roles", options, "Select all required ranges.", "Vyberte všetky povinné rozsahy.");
        var first = roles[0]!;
        if (roles.Any(role => role is not null && (role.ColumnCount != 1 || role.StartRow != first.StartRow ||
            role.RowCount != first.RowCount || role.Rows.Count != first.Rows.Count || role.WorksheetId != first.WorksheetId ||
            role.WorksheetName != first.WorksheetName || role.WorkbookId != first.WorkbookId)))
            throw InputError("graphics.pair.alignment", options,
                "The roles must be single columns with the same rows on one worksheet.",
                "Úlohy musia byť samostatné stĺpce s rovnakými riadkami v jednom hárku.");
        if (first.Rows.Count <= headings) throw InputError("graphics.pair.no-data", options,
            "Select at least one observation below the headings.", "Vyberte aspoň jedno pozorovanie pod hlavičkami.");
        return first;
    }

    private static object?[][] Read(SpreadsheetRangeData?[] roles, int skip, int count,
        IReadOnlySet<int> numericRoles, GraphicsOptions options, CancellationToken token)
    {
        var values = new object?[roles.Length][];
        for (var c = 0; c < roles.Length; c++)
        {
            var range = roles[c];
            if (range is null) continue;
            values[c] = new object?[count];
            for (var i = 0; i < count; i++)
            {
                token.ThrowIfCancellationRequested();
                var cell = range.Rows[i + skip][0];
                if (cell.Kind == SpreadsheetCellKind.CellError)
                    throw InputError("graphics.pair.cell-error", options,
                        $"Excel error at {Address(range, i + skip)} ({cell.TextValue}; {cell.NativeErrorCode}).",
                        $"Chyba Excelu v bunke {Address(range, i + skip)} ({cell.TextValue}; {cell.NativeErrorCode}).");
                var value = GraphicsData.Value(cell);
                if (value is string s && string.IsNullOrWhiteSpace(s)) value = null;
                if (cell.Kind == SpreadsheetCellKind.Number && !double.IsFinite(cell.NumberValue) ||
                    numericRoles.Contains(c) && value is not null && value is not double && value is not string)
                    throw InputError("graphics.pair.invalid", options,
                        $"A finite measurement is required at {Address(range, i + skip)}.",
                        $"V bunke {Address(range, i + skip)} musí byť konečná nameraná hodnota.");
                values[c][i] = value;
            }
        }
        return values;
    }

    private static string Address(SpreadsheetRangeData source, int index) =>
        $"{source.WorksheetName}!{SpreadsheetRangeAddress.ColumnLetters(source.StartColumn)}{source.StartRow + index}";

    private static string Heading(SpreadsheetRangeData source, bool headings, string fallback)
    {
        if (!headings) return fallback;
        var cell = source.Rows[0][0];
        return cell.Kind == SpreadsheetCellKind.Text && !string.IsNullOrWhiteSpace(cell.TextValue)
            ? cell.TextValue.Trim() : fallback;
    }

    private static void Budget(long cells, GraphicsOptions options)
    {
        if (cells > OfficeOutputPlanAdapter.MaximumPreparedCells)
            throw InputError("graphics.pair.report-limit", options,
                "Select fewer rows. The complete observation audit exceeds the report capacity.",
                "Vyberte menej riadkov. Úplná kontrola pozorovaní prekračuje kapacitu zostavy.");
    }

    private static string Capacity(GraphicsOptions options) => options.Local(
        "The complete chart does not fit at this density. The tables retain every source row.",
        "Pri tejto hustote sa celý graf nezmestí. Tabuľky zachovajú všetky zdrojové riadky.");

    private static double[]? TickValues(double min, double max, double step)
    {
        var count = Math.Floor((max - min) / step + 1e-10);
        if (!double.IsFinite(count) || count > 40 || step <= 0 || min >= max) return null;
        return Enumerable.Range(0, (int)count + 1).Select(i => min + i * step).ToArray();
    }

    private static double Position(double value, double min, double max, double lo, double hi) =>
        lo + ((value - min) / (max - min)) * (hi - lo);

    private static string AxisFormat(double value, string format) =>
        format == "General" ? value.ToString("G", CultureInfo.CurrentCulture) :
            value.ToString(format, CultureInfo.CurrentCulture);

    private static GraphicsMark Line(double x1, double y1, double x2, double y2,
        string color = Ink, double width = 1, int row = 0, string? role = null) =>
        new("line", [x1, y1, x2, y2], Stroke: color, Size: width, Row: row, Role: role);

    private static GraphicsMark Dot(double x, double y, double radius, string color, int row = 0, string? role = null) =>
        new("circle", [x, y, radius], Stroke: color, Fill: color, Row: row, Role: role);

    private static GraphicsMark Label(double x, double y, string text, string color = Ink, int size = 12,
        int row = 0, string? role = null) =>
        new("text", [x, y], text, Stroke: "none", Fill: color, Size: size, Row: row, Role: role);

    private static double TextWidth(string text, int font, CancellationToken token) =>
        PortableChartLabelText.Measure(text, font, font + 4, token, ChartWidth).Width;

    private static bool Legend(List<GraphicsMark> marks, IReadOnlyList<(string Name, string Color)> labels,
        double width, double baseline, CancellationToken token)
    {
        var sizes = labels.Select(item => TextWidth(item.Name, 12, token) + 32).ToArray();
        var total = sizes.Sum();
        if (total > width - 18) return false;
        var x = (width - total) / 2;
        for (var i = 0; i < labels.Count; i++)
        {
            marks.Add(Dot(x + 5, baseline - 4, 3, labels[i].Color, role: "legend-key"));
            marks.Add(Label(x + 14, baseline, labels[i].Name, role: "legend-label"));
            x += sizes[i];
        }
        return true;
    }

    private static PairedPlotInputException InputError(string code, GraphicsOptions options, string en, string sk) =>
        new(code, options.Local(en, sk));

    private sealed class PairedPlotInputException(string code, string message) : Exception(message)
    {
        internal string Code { get; } = code;
    }
}
