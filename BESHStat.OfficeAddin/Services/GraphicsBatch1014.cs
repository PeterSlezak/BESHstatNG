using System.Globalization;
using BESHStatNG.Core;
using BESHStatNG.Excel.Common;
using BESHStatNG.Excel.Common.ChartPreparation;

namespace BESHStat.OfficeAddin.Services;

internal static class GraphicsBatch1014
{
    private const int MaximumRows = 6000, MaximumPlotRows = 4000, MaximumGroups = 16;
    private const int MarkerShapeCount = 4;
    private static readonly string[] Colors =
        ["#1f77b4", "#bc5800", "#238235", "#b72828", "#7849a0", "#885343", "#bd477e", "#616161",
         "#757500", "#117e8a"];

    internal static GraphicsProfile Profile(string method) => new("convex-hull-plot", "Convex Hull Plot", "Graf konvexného obalu",
        [new("x", "X coordinates", "Súradnice X", SingleColumn: true), new("y", "Y coordinates", "Súradnice Y", SingleColumn: true),
         new("group", "Group ID (optional)", "ID skupiny (voliteľné)", Optional: true, SingleColumn: true)],
        [new("collinear", "Keep collinear boundary points", "Ponechať kolineárne body na hranici", "true", "check"),
         new("paddingX", "Horizontal padding (%)", "Vodorovné rozšírenie (%)", "0"),
         new("paddingY", "Vertical padding (%)", "Zvislé rozšírenie (%)", "0"),
         new("tolerance", "Collinearity tolerance", "Tolerancia kolinearity", "0"),
         new("legend", "Show legend", "Zobraziť legendu", "true", "check"),
         new("grid", "Show major gridlines", "Zobraziť hlavnú mriežku", "true", "check"),
         new("styles", "Group differentiation", "Rozlíšenie skupín", "color-marker", "select",
             ["color-marker", "color", "marker", "same"], ["Color and marker", "Color", "Marker", "Same style"],
             ["Farba a značka", "Farba", "Značka", "Rovnaký štýl"]),
         new("markerSize", "Marker size (px)", "Veľkosť značky (px)", "6"),
         new("lineWidth", "Boundary line width (px)", "Šírka čiary obalu (px)", "1.5")],
        "The picture preserves the observation markers, computed boundaries, and equal physical units. Linked XY series cannot update which observations belong to the hull or preserve the equal-unit layout after resizing.",
        "Obrázok zachová značky pozorovaní, vypočítané hranice a rovnakú fyzickú mierku. Prepojené série XY pri zmene údajov neurčia nové body obalu a pri zmene veľkosti nezachovajú rovnakú mierku.");

    internal static GraphicsResult Run(string method, GraphicsInput input, GraphicsOptions options, CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        var x = input.Ranges[0]!;
        var y = input.Ranges[1]!;
        var group = input.Ranges[2];
        var culture = CultureInfo.GetCultureInfo(options.Culture == "sk" ? "sk-SK" : "en-US");
        var skip = options.Headings ? 1 : 0;
        var count = x.Rows.Count - skip;
        var reports = new List<OutputArtifact>();
        if (count is <= 0 or > MaximumRows)
        {
            var limit = options.Local("Select between one and 6,000 aligned data rows.", "Vyberte jeden až 6 000 zarovnaných dátových riadkov.");
            return new([new OutputDiagnosticArtifact("hull-input-limit", OutputDiagnosticSeverity.Fault, "hull.input-limit", limit)],
                null, Notice: limit);
        }

        var markerSize = Nonnegative(options, "markerSize", 2, 20, 6);
        var lineWidth = Nonnegative(options, "lineWidth", .5, 8, 1.5);
        var settings = new ConvexHullPlotOptions {
            IncludeCollinearBoundaryPoints = options.Flag("collinear"),
            PaddingPercentX = Nonnegative(options, "paddingX", 0, 100, 0),
            PaddingPercentY = Nonnegative(options, "paddingY", 0, 100, 0),
            CollinearityTolerance = Nonnegative(options, "tolerance", 0, double.MaxValue, 0)
        };
        var firstRow = x.StartRow + skip;
        var valuesX = new double[count];
        var valuesY = new double[count];
        var groups = group is null ? null : new object?[count];
        var audit = new object?[count][];
        var admitted = 0;
        for (var i = 0; i < count; ++i)
        {
            token.ThrowIfCancellationRequested();
            var row = i + skip;
            var xCell = x.Rows[row][0];
            var yCell = y.Rows[row][0];
            var groupCell = group?.Rows[row][0];
            valuesX[i] = GraphicsData.Number(xCell);
            valuesY[i] = GraphicsData.Number(yCell);
            if (groups is not null)
                groups[i] = GroupValue(groupCell);

            var causes = new List<string>();
            if (!double.IsFinite(valuesX[i])) causes.Add(Reason(xCell, x, firstRow + i, false, options));
            if (!double.IsFinite(valuesY[i])) causes.Add(Reason(yCell, y, firstRow + i, false, options));
            if (groups is not null && groups[i] is null)
                causes.Add(Reason(groupCell!, group!, firstRow + i, true, options));
            var include = causes.Count == 0;
            if (include) admitted++;
            audit[i] = [firstRow + i, include, AuditValue(xCell), AuditValue(yCell), groupCell is null ? null : AuditValue(groupCell),
                null, string.Join(" / ", causes)];
        }

        var titleX = Header(x, options, culture, "X");
        var titleY = Header(y, options, culture, "Y");
        void AddAudit() => reports.Add(GraphicsData.Table("hull-rows", options.Local("Worksheet records", "Záznamy hárka"),
            [options.Local("Source row", "Zdrojový riadok"), options.Local("Admitted", "Zahrnutý"), titleX, titleY,
             options.Local("Typed group", "Skupina s typom"), options.Local("Display caption", "Zobrazený popis"),
             options.Local("Exclusion reason", "Dôvod vylúčenia")], audit));

        reports.Add(GraphicsData.Table("hull-source", options.Local("Worksheet sources and settings", "Zdroje hárka a nastavenia"),
            [options.Local("Setting", "Nastavenie"), options.Local("Value", "Hodnota")],
            new object?[][] {
                [options.Local("Workbook", "Zošit"), x.WorkbookName], [options.Local("Workbook ID", "ID zošita"), x.WorkbookId],
                [options.Local("Worksheet ID", "ID hárka"), x.WorksheetId], ["X", x.QualifiedAddress], ["Y", y.QualifiedAddress],
                [options.Local("Group", "Skupina"), group?.QualifiedAddress], [options.Local("Headings", "Hlavičky"), options.Headings],
                [options.Local("Admitted rows", "Zahrnuté riadky"), admitted], [options.Local("Excluded rows", "Vylúčené riadky"), count - admitted],
                [options.Local("Equal physical units", "Rovnaká fyzická mierka"), true]
            }.Concat(Profile(method).Settings.Select(setting =>
                new object?[] { options.Local(setting.English, setting.Slovak), options.Text(setting.Key) }))));
        if (admitted == 0)
        {
            AddAudit();
            var message = options.Local("No complete finite XY row has all selected role values.",
                "Žiadny úplný riadok s konečnými súradnicami XY nemá všetky vybrané hodnoty.");
            reports.Add(new OutputDiagnosticArtifact("hull-no-data", OutputDiagnosticSeverity.Fault, "hull.no-data", message));
            return new(reports.ToArray(), null, Notice: message);
        }

        ConvexHullPlotResult computation;
        var previousCulture = CultureInfo.CurrentCulture;
        try
        {
            CultureInfo.CurrentCulture = culture;
            computation = ConvexHullPlotCore.Compute(valuesX, valuesY, settings, groups);
        }
        catch (ArgumentOutOfRangeException)
        {
            AddAudit();
            var message = options.Local("These coordinates, tolerance, or padding exceed the supported numerical range.",
                "Súradnice, tolerancia alebo rozšírenie prekračujú podporovaný číselný rozsah.");
            reports.Add(new OutputDiagnosticArtifact("hull-scale-fault", OutputDiagnosticSeverity.Fault, "hull.numeric-range", message));
            return new(reports.ToArray(), null, Notice: message);
        }
        finally { CultureInfo.CurrentCulture = previousCulture; }
        token.ThrowIfCancellationRequested();

        var computedGroups = computation.Groups;
        var names = computedGroups.Select((item, index) => HullChartPreparation.ResolveSeriesName(item, index,
            group is not null, new HullChartSettings(options.Local("Data", "Údaje")))).ToArray();
        if (group is not null)
            names = TypedGroupCaptions.Resolve(names, computedGroups.Select(item => item.GroupValue).ToArray(), culture);

        var prepared = computedGroups.Select((item, index) => new PreparedGroup(item, names[index], item.Points, item.HullVertices,
            item.ClosedHullX, item.ClosedHullY)).ToArray();
        foreach (var item in prepared)
            foreach (var observation in item.Points)
                audit[observation.SourceIndex][5] = item.Caption;
        AddAudit();

        reports.Add(GraphicsData.Table("hull-summary", options.Local("Hull properties", "Vlastnosti konvexného obalu"),
            [options.Local("Group", "Skupina"), options.Local("Typed group", "Skupina s typom"),
             options.Local("Observations", "Pozorovania"), options.Local("Boundary vertices", "Vrcholy hranice"),
             options.Local("Signed orientation area (X×Y)", "Orientovaný obsah (X×Y)"),
             options.Local("Area (X×Y)", "Obsah (X×Y)"), options.Local("Perimeter", "Obvod"),
             options.Local("Boundary status", "Stav hranice")],
            prepared.Select(item => new object?[] { item.Caption, item.Group.GroupValue, item.Points.Length, item.Vertices.Length,
                item.Polygon ? item.Group.Area : null, item.Polygon ? item.Group.Area : null,
                item.Polygon && double.IsFinite(item.Group.Perimeter) ? item.Group.Perimeter : null,
                item.Polygon ? options.Local("Counterclockwise closed polygon", "Uzavretý mnohouholník proti smeru hodín")
                    : item.Vertices.Length < 2 ? options.Local("One unique point. Polygon unavailable.", "Jeden jedinečný bod. Mnohouholník nedostupný.")
                    : options.Local("Collinear or fewer than three unique points. Polygon unavailable.",
                        "Kolineárne alebo menej ako tri jedinečné body. Mnohouholník nedostupný.") })));
        var vertices = new List<object?[]>();
        for (var groupIndex = 0; groupIndex < prepared.Length; ++groupIndex)
        {
            var item = prepared[groupIndex];
            for (var i = 0; i < item.Vertices.Length; ++i)
            {
                token.ThrowIfCancellationRequested();
                var point = item.Vertices[i];
                vertices.Add([item.Caption, groupIndex + 1, i + 1, point.X, point.Y,
                    point.IsSynthetic ? null : firstRow + point.SourceIndex, point.IsSynthetic, false]);
            }
            if (item.Polygon)
            {
                var point = item.Vertices[0];
                vertices.Add([item.Caption, groupIndex + 1, item.ClosedX.Length, item.ClosedX[^1], item.ClosedY[^1],
                    point.IsSynthetic ? null : firstRow + point.SourceIndex, point.IsSynthetic, true]);
            }
        }

        reports.Add(GraphicsData.Table("hull-boundary", options.Local("Ordered boundary coordinates", "Zoradené súradnice hranice"),
            [options.Local("Group", "Skupina"), options.Local("Group order", "Poradie skupiny"), options.Local("Vertex", "Vrchol"),
             "X", "Y", options.Local("Source row", "Zdrojový riadok"), options.Local("Synthetic", "Umelý"),
             options.Local("Repeated closure", "Opakovaný uzáver")], vertices));

        var styles = options.Text("styles");
        if (styles == "marker" && prepared.Length > MarkerShapeCount || styles == "color" && prepared.Length > Colors.Length)
        {
            var message = styles == "marker"
                ? options.Local($"Marker distinguishes up to {MarkerShapeCount} groups. Choose Color and marker for up to {MaximumGroups} groups. The tables remain available.",
                    $"Značka rozlíši najviac {MarkerShapeCount} skupiny. Pre najviac {MaximumGroups} skupín vyberte Farba a značka. Tabuľky zostávajú dostupné.")
                : options.Local($"Color distinguishes up to {Colors.Length} groups. Choose Color and marker for up to {MaximumGroups} groups. The tables remain available.",
                    $"Farba rozlíši najviac {Colors.Length} skupín. Pre najviac {MaximumGroups} skupín vyberte Farba a značka. Tabuľky zostávajú dostupné.");
            reports.Add(new OutputDiagnosticArtifact("hull-style-capacity", OutputDiagnosticSeverity.Warning,
                "hull.style-capacity", message));
            return new(reports.ToArray(), null);
        }

        if (admitted > MaximumPlotRows || prepared.Length > MaximumGroups)
            return new(reports.ToArray(), null, Notice: options.Local(
                "The hull preview allows up to 4,000 plotted observations and 16 groups. The tables remain available.",
                "Náhľad obalu umožňuje najviac 4 000 pozorovaní a 16 skupín. Tabuľky zostávajú dostupné."));

        var scene = Draw(prepared, titleX, titleY, firstRow, markerSize, lineWidth, culture, options, token);
        return new(reports.ToArray(), scene, Notice: scene is null ? options.Local(
            "The hull scale or labels cannot fit the picture. The tables remain available.",
            "Mierka alebo popisy obalu sa nezmestia do obrázka. Tabuľky zostávajú dostupné.") : null);
    }

    private sealed record PreparedGroup(ConvexHullPlotGroup Group, string Caption, ConvexHullPoint2D[] Points,
        ConvexHullPoint2D[] Vertices, double[] ClosedX, double[] ClosedY)
    {
        internal bool Polygon => Vertices.Length >= 3 && Group.Area > 0 && double.IsFinite(Group.Area);
    }

    private static GraphicsScene? Draw(PreparedGroup[] groups, string titleX, string titleY, int firstRow, double markerSize,
        double lineWidth, CultureInfo culture, GraphicsOptions options, CancellationToken token)
    {
        var all = groups.SelectMany(group => group.Points.Concat(group.Vertices)).ToArray();
        var showLegend = options.Flag("legend");
        const int font = 12, lineHeight = 14;
        const double left = 92, top = 57, right = 509, bottom = 390;
        var width = showLegend ? 760 : 568;
        const int height = 472;
        var centerX = (right + left) / 2;
        var centerY = (top + bottom) / 2;
        var minimumX = all.Min(v => v.X);
        var maximumX = all.Max(v => v.X);
        var minimumY = all.Min(v => v.Y);
        var maximumY = all.Max(v => v.Y);
        var spanX = maximumX - minimumX;
        var spanY = maximumY - minimumY;
        var originX = minimumX + spanX / 2;
        var originY = minimumY + spanY / 2;
        var span = Math.Max(spanX, spanY);
        if (span == 0) span = Math.Max(1, Math.Max(Math.Abs(originX), Math.Abs(originY)) * 1e-12);
        // Share one physical scale. Ratios relative to the larger span avoid overflowing
        // the reciprocal for very small finite coordinate differences.
        var gainX = spanX == 0 ? double.PositiveInfinity : (right - left) * .9 / (spanX / span);
        var gainY = spanY == 0 ? double.PositiveInfinity : (bottom - top) * .9 / (spanY / span);
        var gain = Math.Min(gainX, gainY);
        if (double.IsPositiveInfinity(gain)) gain = Math.Min(right - left, bottom - top) * .9;
        if (!double.IsFinite(gain) || gain <= 0) return null;
        double X(double value) => centerX + ((value - originX) / span) * gain;
        double Y(double value) => centerY - ((value - originY) / span) * gain;
        var marks = new List<GraphicsMark>();
        var labelX = PortableChartLabelText.Measure(titleX, font, lineHeight, token, 390);
        var labelY = PortableChartLabelText.Measure(titleY, font, lineHeight, token, 390);
        if (labelX.Lines.Count > 2 || labelY.Lines.Count > 2 || labelX.Width > 390 || labelY.Width > 390)
            return null;

        marks.Add(new("rect", [left, top, right - left, bottom - top], Stroke: "#999999", Fill: "none", Role: "hull-axes"));
        var domainX = new[] { originX + (left - centerX) / gain * span, originX + (right - centerX) / gain * span };
        var domainY = new[] { originY + (centerY - bottom) / gain * span, originY + (centerY - top) / gain * span };
        if (domainX.Concat(domainY).Any(bound => !double.IsFinite(bound))) return null;

        // Five equal-interval ticks on each screen axis represent their respective raw
        // values using the same physical gain. Omit an insufficiently distinct tick.
        var usedX = new HashSet<string>(StringComparer.Ordinal);
        var usedY = new HashSet<string>(StringComparer.Ordinal);
        for (var i = 0; i < 5; ++i)
        {
            token.ThrowIfCancellationRequested();
            var px = left + (right - left) * i / 4;
            var py = bottom - (bottom - top) * i / 4;
            var xt = (domainX[0] + (domainX[1] - domainX[0]) * i / 4).ToString("G5", culture);
            var yt = (domainY[0] + (domainY[1] - domainY[0]) * i / 4).ToString("G5", culture);
            if (options.Flag("grid"))
            {
                marks.Add(Line(px, top, px, bottom, "#dddddd", 1, "hull-grid"));
                marks.Add(Line(left, py, right, py, "#dddddd", 1, "hull-grid"));
            }
            marks.Add(Line(px, bottom, px, bottom + 4, "#707070", 1, "hull-x-tick"));
            marks.Add(Line(left - 4, py, left, py, "#707070", 1, "hull-y-tick"));
            var xWidth = PortableChartLabelText.Measure(xt, 10, 12, token).Width;
            var yWidth = PortableChartLabelText.Measure(yt, 10, 12, token).Width;
            if (usedX.Add(xt) && xWidth < 84) marks.Add(Text(px - xWidth / 2, bottom + 18, xt, 10, "hull-x-value"));
            if (usedY.Add(yt) && yWidth < left - 12) marks.Add(Text(left - 8 - yWidth, py + 4, yt, 10, "hull-y-value"));
        }

        for (var i = 0; i < labelX.Lines.Count; ++i)
            marks.Add(Text(left, 432 + i * lineHeight, labelX.Lines[i], font, "hull-x-label"));
        for (var i = 0; i < labelY.Lines.Count; ++i)
            marks.Add(Text(left, 26 + i * lineHeight, labelY.Lines[i], font, "hull-y-label"));

        var styles = options.Text("styles");
        var legendY = 76d;
        var legend = showLegend ? groups.Select(group =>
            PortableChartLabelText.Measure(group.Caption, font, lineHeight, token, 194)).ToArray() : [];
        if (legend.Any(label => label.Lines.Count is 0 or > 3 || label.Width > 194)) return null;
        var availableLegendHeight = bottom + 9 - legendY;
        var labelHeight = legend.Sum(label => label.Height);
        var legendGap = legend.Length > 1 ? Math.Min(7, (availableLegendHeight - labelHeight) / (legend.Length - 1)) : 7;
        if (labelHeight > availableLegendHeight || legendGap < 4) return null;
        for (var groupIndex = 0; groupIndex < groups.Length; ++groupIndex)
        {
            token.ThrowIfCancellationRequested();
            var group = groups[groupIndex];
            var color = Colors[(styles is "color" or "color-marker" ? groupIndex : 0) % Colors.Length];
            var shape = (styles is "marker" or "color-marker" ? groupIndex : 0) % MarkerShapeCount;
            if (group.Vertices.Length >= 2)
            {
                var coordinates = group.Polygon
                    ? Enumerable.Range(0, group.ClosedX.Length).SelectMany(i => new[] { X(group.ClosedX[i]), Y(group.ClosedY[i]) }).ToArray()
                    : group.Vertices.SelectMany(point => new[] { X(point.X), Y(point.Y) }).ToArray();
                marks.Add(new("path", coordinates, Stroke: color, Size: lineWidth,
                    Role: (group.Polygon ? "hull-polygon-" : "hull-degenerate-") + (groupIndex + 1)));
            }

            foreach (var point in group.Points)
            {
                token.ThrowIfCancellationRequested();
                marks.Add(Marker(X(point.X), Y(point.Y), markerSize / 2, color, shape,
                    firstRow + point.SourceIndex, "hull-point-" + (groupIndex + 1)));
            }

            if (showLegend)
            {
                var label = legend[groupIndex];
                marks.Add(Marker(535, legendY - 5, markerSize / 2, color, shape, 0, "hull-legend-marker"));
                for (var i = 0; i < label.Lines.Count; ++i)
                    marks.Add(Text(548, legendY + i * lineHeight, label.Lines[i], font, "hull-legend"));
                legendY += label.Height + legendGap;
            }
        }

        return new(width, height, marks.ToArray());
    }

    private static GraphicsMark Marker(double x, double y, double radius, string color, int shape, int row, string role) =>
        shape switch
        {
            1 => new("rect", [x - radius, y - radius, 2 * radius, 2 * radius], Stroke: "none", Fill: color, Row: row, Role: role),
            2 => new("polygon", [x, y - radius, x + radius, y + radius, x - radius, y + radius], Stroke: "none", Fill: color, Row: row, Role: role),
            3 => new("polygon", [x, y - radius, x + radius, y, x, y + radius, x - radius, y], Stroke: "none", Fill: color, Row: row, Role: role),
            _ => new("circle", [x, y, radius], Stroke: "none", Fill: color, Row: row, Role: role)
        };

    private static GraphicsMark Line(double x1, double y1, double x2, double y2, string color, double weight, string role) =>
        new("line", [x1, y1, x2, y2], Stroke: color, Size: weight, Role: role);

    private static GraphicsMark Text(double x, double y, string value, double font, string role) =>
        new("text", [x, y], Text: value, Stroke: "none", Fill: "#333333", Size: font, Role: role);

    private static double Nonnegative(GraphicsOptions options, string key, double lower, double upper, double defaultValue)
    {
        var value = options.Number(key, defaultValue);
        if (!double.IsFinite(value) || value < lower || value > upper)
            throw new GraphicsInputException("hull.invalid-option",
                "Check the padding, collinearity tolerance, marker size, and boundary width.",
                "Skontrolujte rozšírenie, toleranciu kolinearity, veľkosť značky a šírku hranice.");
        return value;
    }

    private static object? GroupValue(SpreadsheetCellValue? value) => value switch
    {
        { Kind: SpreadsheetCellKind.Number } when double.IsFinite(value.NumberValue) => value.NumberValue,
        { Kind: SpreadsheetCellKind.Text } when !string.IsNullOrWhiteSpace(value.TextValue) => value.TextValue,
        _ => null
    };

    private static object? AuditValue(SpreadsheetCellValue cell) => cell.Kind == SpreadsheetCellKind.CellError
        ? $"{cell.TextValue} [{cell.NativeErrorCode}]"
        : cell.Kind == SpreadsheetCellKind.Number && !double.IsFinite(cell.NumberValue)
            ? cell.NumberValue.ToString(CultureInfo.InvariantCulture)
        : GraphicsData.Value(cell);

    private static string Header(SpreadsheetRangeData range, GraphicsOptions options, CultureInfo culture, string fallback)
    {
        var name = options.Headings ? Convert.ToString(GraphicsData.Value(range.Rows[0][0]), culture) : null;
        return string.IsNullOrWhiteSpace(name) ? fallback : name.Trim();
    }

    private static string Reason(SpreadsheetCellValue value, SpreadsheetRangeData range, int row, bool group, GraphicsOptions options)
    {
        var address = SpreadsheetRangeAddress.ColumnLetters(range.StartColumn) + row.ToString(CultureInfo.InvariantCulture);
        var reason = value.Kind switch
        {
            SpreadsheetCellKind.CellError => $"{value.TextValue} [{value.NativeErrorCode}]",
            SpreadsheetCellKind.Blank => options.Local("blank", "prázdna bunka"),
            _ => group ? options.Local("a finite number or nonblank text is required", "vyžaduje sa konečné číslo alebo neprázdny text")
                : options.Local("a finite number is required", "vyžaduje sa konečné číslo")
        };
        return $"{address}: {reason}";
    }
}
