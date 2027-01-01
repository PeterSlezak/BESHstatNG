using System.Globalization;
using BESHStatNG.Core;
using BESHStatNG.Excel.Common;
using BESHStatNG.Excel.Common.ChartPreparation;

namespace BESHStat.OfficeAddin.Services;

internal sealed record JitterGraphicsStyle(bool Horizontal, int MarkerSize, bool Grid, bool Slovak);

internal static class JitterGraphics
{
    internal const string Key = "jitter-plot";
    internal const string Id = "plot-" + Key;
    internal static readonly GraphicsProfile Profile = new(Key, "Jitter Plot", "Bodový graf s posunom",
        [
            new("measurements", "Measurements", "Merania"),
            new("ids", "Group IDs", "ID skupín", Optional: true, SingleColumn: true)
        ],
        [
            new("grouping", "Grouping", "Zoskupenie", "columns", "select", ["columns", "id"],
                ["Group by Column", "Group by ID"], ["Zoskupiť podľa stĺpca", "Zoskupiť podľa ID"]),
            new("heading", "Headings", "Hlavičky", "Auto", "select", ["Auto", "Required", "None"],
                ["Automatic", "First row contains headings", "No headings"], ["Automaticky", "Prvý riadok obsahuje hlavičky", "Bez hlavičiek"]),
            new("layout", "Layout", "Rozloženie", "Jitter", "select", ["Jitter", "CenteredStacks"],
                ["Jitter", "Centered stacks"], ["Posun bodov", "Vycentrované stĺpce bodov"]),
            new("orientation", "Orientation", "Orientácia", "vertical", "select", ["vertical", "horizontal"],
                ["Vertical", "Horizontal"], ["Zvislá", "Vodorovná"]),
            new("spread", "Spread (0–0.45)", "Rozpätie posunu (0–0,45)", "0.25"),
            new("palette", "Group palette", "Paleta skupín", "0", "select", ["0", "1", "2", "3"],
                ["Tableau 10", "Okabe-Ito", "ColorBrewer Set1", "Grayscale"], ["Tableau 10", "Okabe-Ito", "ColorBrewer Set1", "Odtiene sivej"]),
            new("size", "Marker size (2–12 pt)", "Veľkosť značky (2–12 b)", "5"),
            new("title", "Chart title", "Názov grafu", "", "text"),
            new("grid", "Measurement gridlines", "Mriežka stupnice meraní", "true", "check"),
            new("counts", "Show sample sizes", "Zobraziť veľkosti vzoriek", "false", "check")
        ],
        "One marker per retained measurement. Spread only changes positions along the group axis.",
        "Každému zachovanému meraniu zodpovedá jeden bod. Posun mení iba polohu na osi skupín.");

    internal static bool UsesId(GraphicsOptions options) => options.Text("grouping") == "id";
    internal static bool IsInputSetting(GraphicsSetting setting) => setting.Key is "grouping" or "heading";
    internal static CultureInfo Culture(string language) => CultureInfo.GetCultureInfo(language == "sk" ? "sk-SK" : "en-US");

    internal static bool ValidSize(string text, out int size) =>
        int.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out size) && size is >= 2 and <= 12;

    internal static bool TrySpread(string text, string language, out double spread)
    {
        // Default values and saved option strings can be invariant. Neither parser accepts grouping separators.
        spread = 0;
        return JitterChartPreparation.TrySpread(text, Culture(language), ref spread) ||
            JitterChartPreparation.TrySpread(text, Culture(language == "sk" ? "en" : "sk"), ref spread);
    }

    internal static bool ValidTitle(string title) => title.Length <= 200 && !title.Any(char.IsControl) &&
        (title.TrimStart() is not { Length: > 0 } value || value[0] is not ('=' or '+' or '@' or '-'));

    internal static GraphicsResult Run(string method, GraphicsInput input, GraphicsOptions options, CancellationToken token)
    {
        if (!TrySpread(options.Text("spread"), options.Culture, out var spread))
            throw new GraphicsInputException("graphics.jitter-spread", "Enter a spread between 0 and 0.45.",
                "Zadajte rozpätie posunu od 0 do 0,45.");
        if (!ValidSize(options.Text("size"), out var size) || !ValidTitle(options.Text("title")))
            throw new GraphicsInputException("graphics.jitter-appearance", "Check the marker size and chart title.",
                "Skontrolujte veľkosť značky a názov grafu.");
        var useId = UsesId(options);
        if (input.Ranges is not [SpreadsheetRangeData measurements, var ids] || useId && ids is null)
            throw new GraphicsInputException("graphics.reference", "Select the measurements and, for Group by ID, the aligned IDs.",
                "Vyberte merania a pri zoskupení podľa ID vyberte zarovnané identifikátory.");
        if ((long)measurements.RowCount * measurements.ColumnCount > WorkbookAdapter.MaximumInteractiveSnapshotCells)
            throw new GraphicsInputException("graphics.report-limit", "The selection exceeds the preparation capacity.",
                "Výber prekračuje kapacitu prípravy výsledkov.");
        var culture = Culture(options.Culture);
        var horizontal = options.Text("orientation") == "horizontal";
        var report = JitterChartPreparation.Prepare(measurements, useId ? ids : null,
            Enum.Parse<SpreadsheetHeaderMode>(options.Text("heading")), Enum.Parse<JitterPlotLayout>(options.Text("layout")),
            spread, horizontal, options.Flag("counts"), culture, token);
        if (6L * (report.PointCount + 1) + 3L * (report.Groups.Count + 1) > OfficeOutputPlanAdapter.MaximumPreparedCells)
            throw new GraphicsInputException("graphics.report-limit", "The complete point audit exceeds the report capacity.",
                "Úplná kontrolná tabuľka bodov prekračuje kapacitu výsledkov.");

        OutputArtifact[] tables = [JitterChartPreparation.Summary(report), JitterChartPreparation.PointTable(report)];
        var notice = JitterChartPreparation.Notice(report);
        if (!report.FiniteAxis || report.Groups.Count > 120 || report.PointCount > ChartDocument.MaximumPoints)
            return new(tables, null, Notice: notice);

        var caption = options.Text("title").Trim();
        if (caption.Length == 0) caption = options.Local(Profile.English, Profile.Slovak);
        var palette = int.Parse(options.Text("palette"), CultureInfo.InvariantCulture);
        var groupAxis = new ChartAxis(ChartScale.Linear, options.Local("Group ID", "ID skupiny"),
            minimum: .5, maximum: report.Groups.Count + .5);
        var measurement = new ChartAxis(ChartScale.Linear, options.Local("Measurement", "Meranie"),
            minimum: report.Minimum, maximum: report.Maximum);
        var series = report.Groups.Select(group => new ChartSeries("group-" + group.Center, group.Caption,
            ChartSeriesRole.Observation, ChartConnection.Disconnected, ChartMarker.Point,
            group.Points.Select(point => new ChartPoint(point.X, point.Y, sourceRow: point.SourceRow,
                observationKey: point.Source)), color: JitterChartPreparation.Color(palette, group.Center), cancellation: token)).ToArray();
        var chart = new ChartDescription(Id, Id, Key, caption, caption, options.Local(Profile.English, Profile.Slovak),
            options.Local(Profile.StaticReason, Profile.SlovakStaticReason), ChartKind.XY, ChartAvailability.Available,
            horizontal ? measurement : groupAxis, horizontal ? groupAxis : measurement, series,
            showLegend: true, legend: series.Select((item, index) => new ChartLabel(item.Id, report.Groups[index].KeyedCaption)),
            dependencies: [new ChartTableDependency(JitterChartPreparation.PointsId, 2, JitterChartPreparation.XColumn + 1,
                report.PointCount + 1, JitterChartPreparation.YColumn + 1)]);
        var style = new JitterGraphicsStyle(horizontal, size, options.Flag("grid"), options.Culture == "sk");
        return new(tables, null, chart, notice, JitterStyle: style);
    }
}
