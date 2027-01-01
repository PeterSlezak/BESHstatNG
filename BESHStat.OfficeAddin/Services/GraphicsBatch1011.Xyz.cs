using System.Globalization;
using System.Text.Json;
using System.Text.Json.Serialization;
using BESHStatNG.Core;
using BESHStatNG.Excel.Common;
using BESHStatNG.Excel.Common.ChartPreparation;

namespace BESHStat.OfficeAddin.Services;

internal sealed record GraphicsXyzObservation(int Row, double X, double Y, double Z, int Group, string? Label);
internal sealed record GraphicsXyzRetained(string[] AxisNames, double[] Minimum, double[] Maximum,
    string[] Captions, GraphicsXyzObservation[] Points, string Culture);

[JsonSerializable(typeof(GraphicsXyzRetained))]
internal sealed partial class GraphicsBatch1011Json : JsonSerializerContext;

internal static partial class GraphicsBatch1011
{
    internal const int XyzMaximumPlotRows = 1_000;
    private const int XyzMaximumRows = 6_000, XyzMaximumGroups = 16;
    private const double XyzFixedSize = 618, XyzPlotSize = 480, XyzTop = 76, XyzPlotLeft = 34, XyzLegend = 186;
    // Distances are reference-view pixels and scale with the retained drawing and its text.
    private const double XyzMinimumTickSeparation = 2, XyzTickLabelClearance = 3, XyzTickLabelGap = 4;
    private const int XyzTickFont = 10;
    private static readonly string[] XyzAxes = ["X", "Y", "Z"];
    private static readonly string[] Colors =
        ["#1f77b4", "#bc5800", "#238235", "#b72828", "#7849a0", "#885343", "#bd477e", "#616161",
         "#757500", "#117e8a"];

    private static readonly GraphicsProfile XyzProfile = new("xyz-3d-scatterplot", "XYZ 3D Scatterplot", "Bodový graf XYZ 3D",
        [new("X", "X values", "Hodnoty X", SingleColumn: true), new("Y", "Y values", "Hodnoty Y", SingleColumn: true),
         new("Z", "Z values", "Hodnoty Z", SingleColumn: true),
         new("Groups", "Group ID (optional)", "ID skupiny (voliteľné)", Optional: true, SingleColumn: true),
         new("Labels", "Point labels (optional)", "Popisy bodov (voliteľné)", Optional: true, SingleColumn: true)],
        [new("RotationX", "X rotation (degrees, 0–360)", "Otočenie okolo X (stupne, 0–360)", "120", "view-number"),
         new("RotationZ", "Z rotation (degrees, 0–360)", "Otočenie okolo Z (stupne, 0–360)", "60", "view-number"),
         new("Zoom", "Zoom (0–10)", "Priblíženie (0–10)", "0", "view-number"),
         new("ShiftX", "Horizontal shift (0–100)", "Vodorovný posun (0–100)", "50", "view-number"),
         new("ShiftY", "Vertical shift (0–100)", "Zvislý posun (0–100)", "50", "view-number"),
         new("XY", "Project onto the XY plane", "Premietnuť na rovinu XY", "true", "view-check"),
         new("XZ", "Project onto the XZ plane", "Premietnuť na rovinu XZ", "true", "view-check"),
         new("YZ", "Project onto the YZ plane", "Premietnuť na rovinu YZ", "true", "view-check"),
         new("Gridlines", "Show gridlines", "Zobraziť mriežku", "true", "view-check"),
         new("ZDrop", "Show drops to the XY plane", "Zobraziť kolmice na rovinu XY", "true", "view-check"),
         new("ShowLabels", "Show point labels", "Zobraziť popisy bodov", "false", "view-check"),
         new("Proportional", "Scale axes proportionally", "Zachovať pomer jednotiek osí", "false", "view-check"),
         new("ReverseX", "Reverse X axis", "Obrátiť os X", "false", "view-check"),
         new("ReverseY", "Reverse Y axis", "Obrátiť os Y", "false", "view-check"),
         new("ReverseZ", "Reverse Z axis", "Obrátiť os Z", "false", "view-check"),
         new("MinimumX", "X minimum (blank = automatic)", "Minimum X (prázdne = automaticky)", "", "view-number"),
         new("MaximumX", "X maximum (blank = automatic)", "Maximum X (prázdne = automaticky)", "", "view-number"),
         new("MinimumY", "Y minimum (blank = automatic)", "Minimum Y (prázdne = automaticky)", "", "view-number"),
         new("MaximumY", "Y maximum (blank = automatic)", "Maximum Y (prázdne = automaticky)", "", "view-number"),
         new("MinimumZ", "Z minimum (blank = automatic)", "Minimum Z (prázdne = automaticky)", "", "view-number"),
         new("MaximumZ", "Z maximum (blank = automatic)", "Maximum Z (prázdne = automaticky)", "", "view-number")],
        "The worksheet picture captures the selected projected 3D view. Worksheet edits cannot recalculate the projection and the picture loses rotation, zoom, and plane controls.",
        "Obrázok v hárku zachytí vybraný priemet 3D pohľadu. Úpravy v hárku ho neprepočítajú a obrázok stratí ovládanie otočenia, priblíženia a rovín.");

    private static GraphicsResult RunXyz(GraphicsInput input, GraphicsOptions options, CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        var x = input.Ranges[0]!;
        var y = input.Ranges[1]!;
        var z = input.Ranges[2]!;
        var groupRange = input.Ranges.ElementAtOrDefault(3);
        var labelRange = input.Ranges.ElementAtOrDefault(4);
        var ranges = new[] { x, y, z, groupRange, labelRange };
        var skip = options.Headings ? 1 : 0;
        var count = x.Rows.Count - skip;
        var culture = DisplayCulture(options);
        if (count > XyzMaximumRows)
        {
            var message = options.Local("Select up to 6,000 aligned data rows.", "Vyberte najviac 6 000 zarovnaných dátových riadkov.");
            return new([Problem("xyz-input-limit", "xyz.input-limit", message)], null, Notice: message);
        }

        string[] names = [Header(x, 0, options, "X"), Header(y, 0, options, "Y"), Header(z, 0, options, "Z")];
        var points = new List<GraphicsXyzObservation>(Math.Max(0, count));
        var groupIndexes = new Dictionary<object, int>();
        var groupValues = new List<object>();
        var audit = new List<(object?[] Cells, int Group)>(Math.Max(0, count));
        for (var i = skip; i < x.Rows.Count; ++i)
        {
            token.ThrowIfCancellationRequested();
            var row = x.StartRow + i;
            var (vx, vy, vz) = (GraphicsData.Number(x.Rows[i][0]), GraphicsData.Number(y.Rows[i][0]), GraphicsData.Number(z.Rows[i][0]));
            var groupCell = groupRange?.Rows[i][0];
            var labelCell = labelRange?.Rows[i][0];
            var group = TypedTextOrNumber(groupCell);
            var labelValue = TypedTextOrNumber(labelCell);
            var label = labelValue is null ? null : Convert.ToString(labelValue, culture);
            var reasons = new List<string>();
            if (!double.IsFinite(vx)) reasons.Add(CellReason(x, 0, i, options));
            if (!double.IsFinite(vy)) reasons.Add(CellReason(y, 0, i, options));
            if (!double.IsFinite(vz)) reasons.Add(CellReason(z, 0, i, options));
            if (groupRange is not null && group is null) reasons.Add(CellReason(groupRange, 0, i, options, label: true));
            if (labelRange is not null && label is null) reasons.Add(CellReason(labelRange, 0, i, options, label: true));

            var ordinal = -1;
            var include = reasons.Count == 0;
            if (include)
            {
                if (group is not null && !groupIndexes.TryGetValue(group, out ordinal))
                {
                    ordinal = groupValues.Count;
                    groupValues.Add(group);
                    groupIndexes.Add(group, ordinal);
                }

                points.Add(new(row, vx, vy, vz, ordinal, label));
            }

            audit.Add(([row, include, AuditedValue(x.Rows[i][0]), AuditedValue(y.Rows[i][0]), AuditedValue(z.Rows[i][0]),
                groupCell is null ? null : AuditedValue(groupCell),
                labelCell is null ? null : AuditedValue(labelCell), null, string.Join(" / ", reasons)], ordinal));
        }

        var captions = TypedGroupCaptions.Resolve(groupValues.Select(value =>
            Convert.ToString(value, culture) ?? "").ToArray(), groupValues.ToArray(), culture);
        foreach (var item in audit)
            if (item.Group >= 0) item.Cells[7] = captions[item.Group];

        var reports = new List<OutputArtifact> {
            GraphicsData.Table("xyz-rows", options.Local("Aligned worksheet records", "Zarovnané záznamy hárka"),
                [options.Local("Source row", "Zdrojový riadok"), options.Local("Admitted", "Zahrnutý"), .. names,
                 options.Local("Typed group", "Skupina s typom"), options.Local("Point label", "Popis bodu"),
                 options.Local("Group caption", "Popis skupiny"), options.Local("Exclusion reason", "Dôvod vylúčenia")],
                audit.Select(item => item.Cells)),
            GraphicsData.Table("xyz-source", options.Local("Worksheet source roles", "Zdrojové roly hárka"),
                [options.Local("Role", "Rola"), options.Local("Selection", "Výber"), options.Local("Workbook", "Zošit"),
                 options.Local("Workbook ID", "ID zošita"), options.Local("Worksheet ID", "ID hárka")],
                ranges.Select((range, i) => new object?[] { XyzProfile.Ranges[i].Key, range?.QualifiedAddress,
                    range?.WorkbookName, range?.WorkbookId, range?.WorksheetId })),
            GraphicsData.Table("xyz-settings", options.Local("Captured settings", "Zachytené nastavenia"),
                [options.Local("Setting", "Nastavenie"), options.Local("Value", "Hodnota")],
                new object?[][] {
                    [options.Local("Headings", "Hlavičky"), options.Headings], [options.Local("Admitted rows", "Zahrnuté riadky"), points.Count],
                    [options.Local("Excluded rows", "Vylúčené riadky"), count - points.Count], [options.Local("Groups", "Skupiny"), captions.Length]
                }.Concat(XyzProfile.Settings.Select(setting => new object?[] {
                    options.Local(setting.English, setting.Slovak), options.Text(setting.Key)
                })))
        };
        if (points.Count == 0)
        {
            var message = options.Local("No row contains all selected XYZ values, groups, and labels.",
                "Žiadny riadok neobsahuje všetky vybrané hodnoty XYZ, skupiny a popisy.");
            reports.Add(Problem("xyz-no-data", "xyz.no-data", message));
            return new(reports.ToArray(), null, Notice: message);
        }

        var minima = new[] { points.Min(v => v.X), points.Min(v => v.Y), points.Min(v => v.Z) };
        var maxima = new[] { points.Max(v => v.X), points.Max(v => v.Y), points.Max(v => v.Z) };
        reports.Add(GraphicsData.Table("xyz-axis-bounds", options.Local("Admitted axis bounds", "Hranice zahrnutých hodnôt"),
            [options.Local("Axis", "Os"), options.Local("Variable", "Premenná"),
             options.Local("Minimum", "Minimum"), options.Local("Maximum", "Maximum")],
            XyzAxes.Select((axis, i) => new object?[] { axis, names[i], minima[i], maxima[i] })));
        if (points.Count > XyzMaximumPlotRows || captions.Length > XyzMaximumGroups)
        {
            var message = options.Local("The XYZ view allows up to 1,000 plotted rows and 16 groups. The tables remain available.",
                "Pohľad XYZ umožňuje najviac 1 000 vykreslených riadkov a 16 skupín. Tabuľky zostávajú dostupné.");
            return new(reports.ToArray(), null, Notice: message);
        }

        var data = new GraphicsXyzRetained(names, minima, maxima, captions, points.ToArray(), options.Culture);
        try
        {
            return new(reports.ToArray(), DrawXyz(data, options,
                JsonSerializer.Serialize(data, GraphicsBatch1011Json.Default.GraphicsXyzRetained), token));
        }
        catch (ArgumentException error)
        {
            return new(reports.ToArray(), null, Notice: error.Message);
        }
    }

    private static object? TypedTextOrNumber(SpreadsheetCellValue? value) => value switch
    {
        { Kind: SpreadsheetCellKind.Number } when double.IsFinite(value.NumberValue) => value.NumberValue,
        { Kind: SpreadsheetCellKind.Text } when !string.IsNullOrWhiteSpace(value.TextValue) => value.TextValue,
        _ => null
    };

    internal static GraphicsScene ReviewXyz(GraphicsScene scene, GraphicsOptions options, CancellationToken token)
    {
        if (scene.ViewData is null) return scene;
        var data = JsonSerializer.Deserialize(scene.ViewData, GraphicsBatch1011Json.Default.GraphicsXyzRetained)
            ?? throw new ArgumentException(options.Local("The retained XYZ data are unavailable.", "Zachytené údaje XYZ nie sú dostupné."));
        return DrawXyz(data, options, scene.ViewData, token);
    }

    private static GraphicsScene DrawXyz(GraphicsXyzRetained data, GraphicsOptions options, string viewData, CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        if (data.Points.Length is < 1 or > XyzMaximumPlotRows || data.Captions.Length > XyzMaximumGroups ||
            data.Minimum.Length != 3 || data.Maximum.Length != 3 || data.AxisNames.Length != 3 ||
            data.Points.Any(point => point.Group < -1 || point.Group >= data.Captions.Length))
            throw new ArgumentException(options.Local("The retained XYZ data have an unsupported shape.", "Zachytené údaje XYZ majú nepodporovaný tvar."));

        var minimum = (double[])data.Minimum.Clone();
        var maximum = (double[])data.Maximum.Clone();
        var spans = new double[3];
        var directions = new double[3];
        for (var i = 0; i < 3; ++i)
        {
            var axis = XyzAxes[i];
            var hasMin = !string.IsNullOrWhiteSpace(options.Text("Minimum" + axis));
            var hasMax = !string.IsNullOrWhiteSpace(options.Text("Maximum" + axis));
            if (hasMin || hasMax)
            {
                if (!hasMin || !hasMax)
                    throw BoundsError(axis, options);
                minimum[i] = options.Number("Minimum" + axis, double.NaN);
                maximum[i] = options.Number("Maximum" + axis, double.NaN);
                if (minimum[i] >= maximum[i])
                    throw BoundsError(axis, options);
            }
            else if (maximum[i] - minimum[i] <= 1e-12)
            {
                // Match the Windows unit-span fallback where it is representable.
                maximum[i] = minimum[i] + 1;
                if (maximum[i] == minimum[i]) maximum[i] = Math.BitIncrement(minimum[i]);
                if (!double.IsFinite(maximum[i]))
                {
                    maximum[i] = minimum[i];
                    minimum[i] = Math.BitDecrement(minimum[i]);
                }
            }

            spans[i] = maximum[i] - minimum[i];
            if (!double.IsFinite(spans[i]) || spans[i] <= 0)
                throw BoundsError(axis, options);
            directions[i] = options.Flag("Reverse" + axis) ? -1 : 1;
        }

        var ax = ViewNumber(options, "RotationX", 120, 360);
        var az = ViewNumber(options, "RotationZ", 60, 360);
        var zoom = ViewNumber(options, "Zoom", 0, 10);
        var shiftX = ViewNumber(options, "ShiftX", 50, 100);
        var shiftY = ViewNumber(options, "ShiftY", 50, 100);
        var scale = options.Flag("Proportional") ? spans.Max() : 1;
        var relative = options.Flag("Proportional") ? spans.Select(span => span / scale).ToArray() : [1d, 1d, 1d];
        var rotation = XyzProjectionContext.RotationRows(ax, 0, az, relative[0], relative[1], relative[2]);
        var context = new XyzProjectionContext(minimum, spans, directions, rotation[0], rotation[1],
            XyzProjectionContext.ShiftX(shiftX), XyzProjectionContext.ShiftY(shiftY), XyzProjectionContext.ZoomFactor(zoom));

        // Derive depth from the two unscaled orthographic basis rows. The normal gives a
        // deterministic far-to-near draw order without changing projected coordinates.
        var basis = XyzProjectionContext.RotationRows(ax, 0, az, 1, 1, 1);
        var depthAxis = new[] { basis[0][1] * basis[1][2] - basis[0][2] * basis[1][1],
            basis[0][2] * basis[1][0] - basis[0][0] * basis[1][2],
            basis[0][0] * basis[1][1] - basis[0][1] * basis[1][0] };
        var safeRows = data.Points.Where(v => v.X >= minimum[0] && v.X <= maximum[0] &&
            v.Y >= minimum[1] && v.Y <= maximum[1] && v.Z >= minimum[2] && v.Z <= maximum[2]).ToArray();
        var n = safeRows.Length;
        var nx = XyzDataCore.NormalizeAxis(safeRows.Select(p => p.X).ToArray(), minimum[0], spans[0], directions[0], n);
        var ny = XyzDataCore.NormalizeAxis(safeRows.Select(p => p.Y).ToArray(), minimum[1], spans[1], directions[1], n);
        var nz = XyzDataCore.NormalizeAxis(safeRows.Select(p => p.Z).ToArray(), minimum[2], spans[2], directions[2], n);
        var xyz = XyzGeometryCore.ProjectNormalized(context, nx, ny, nz, n);
        var xs = xyz.Vector("xs_norm_data");
        var ys = xyz.Vector("ys_norm_data");

        var grouped = data.Captions.Length > 0;
        var width = XyzFixedSize + (grouped ? XyzLegend : 0);
        var plotRight = XyzPlotLeft + XyzPlotSize;
        var plotBottom = XyzTop + XyzPlotSize;
        var marks = new List<GraphicsMark>(n + 140);
        var occupied = new List<(double Left, double Top, double Right, double Bottom)>();
        var culture = CultureInfo.GetCultureInfo(data.Culture == "sk" ? "sk-SK" : "en-US");
        var ticks = XyzAxes.Select((_, i) => XyzGeometryCore.TickAxis(minimum[i], spans[i], directions[i])).ToArray();
        var tickStarts = ticks.Select(tick => tick[3]).ToArray();
        var tickSteps = ticks.Select(tick => tick[4]).ToArray();
        var tickCounts = ticks.Select(tick => tick[2]).ToArray();
        var shownPlanes = new[] { options.Flag("YZ"), options.Flag("XZ"), options.Flag("XY") };
        var planePosition = directions.Select(direction => -.5 * direction).ToArray();

        (double X, double Y) Screen(double x, double y) =>
            (XyzPlotLeft + XyzPlotSize * (x + 1) / 2, XyzTop + XyzPlotSize * (2 - y) / 2);
        bool Visible((double X, double Y) p, double padding = 0) =>
            p.X >= XyzPlotLeft + padding && p.X <= plotRight - padding &&
            p.Y >= XyzTop + padding && p.Y <= plotBottom - padding;

        void DrawLine(double x1, double y1, double x2, double y2, string role, string stroke, int row = 0)
        {
            var a = Screen(x1, y1);
            var b = Screen(x2, y2);
            if (ClipLine(ref a, ref b, XyzPlotLeft, XyzTop, plotRight, plotBottom))
                marks.Add(Line(a.X, a.Y, b.X, b.Y, role, stroke, row: row));
        }

        void DrawRuns(XyzGeometryData geometry, string name, string role, string color)
        {
            var x = geometry.Vector("xs_" + name);
            var y = geometry.Vector("ys_" + name);
            for (var i = 0; i < x.Length; i += 3)
                DrawLine(x[i], y[i], x[i + 1], y[i + 1], role, color);
        }

        bool EmitLabel(double left, double top, PortableChartLabelText.Block block, string role, int font, int row = 0)
        {
            var (right, bottom) = (left + block.Width + 2, top + block.Height + 2);
            if (left < 3 || right > plotRight + 36 || top < 28 || bottom > plotBottom + 24 ||
                occupied.Any(b => left < b.Right && right > b.Left && top < b.Bottom && bottom > b.Top))
                return false;

            occupied.Add((left, top, right, bottom));
            for (var i = 0; i < block.Lines.Count; ++i)
                marks.Add(Text(left + 1, top + font + i * block.LineSize, block.Lines[i], role, font, row));
            return true;
        }

        bool PlaceLabel((double X, double Y) p, string text, string role, int font, int row = 0)
        {
            if (text.Length == 0 || !Visible(p))
                return false;
            var block = PortableChartLabelText.Measure(text, font, font + 1, token, 140);
            if (block.Width > 140 || block.Lines.Count is 0 or > 3)
                return false;

            var w = block.Width + 2;
            var h = block.Height + 2;
            (double X, double Y)[] trials = [(p.X + 4, p.Y - h / 2), (p.X - w - 4, p.Y - h / 2),
                (p.X - w / 2, p.Y - h - 4), (p.X - w / 2, p.Y + 4)];
            return trials.Any(trial => EmitLabel(trial.X, trial.Y, block, role, font, row));
        }

        if (options.Flag("Gridlines"))
        {
            var grid = XyzGeometryCore.GridLines(context, tickStarts, tickSteps, tickCounts);
            foreach (var name in new[] { "xy_x", "xy_y", "xz_x", "xz_z", "yz_y", "yz_z" })
                DrawRuns(grid, name + "_gridline", "xyz-grid", "#d9d9d9");
        }

        var cage = XyzGeometryCore.Cage(context);
        var cageX = cage.Vector("xs_cage");
        var cageY = cage.Vector("ys_cage");
        for (var i = 1; i < cageX.Length; ++i)
            DrawLine(cageX[i - 1], cageY[i - 1], cageX[i], cageY[i], "xyz-cage", "#656565");
        var axisIndices = new[] { 0, 6, 8 };
        for (var i = 0; i < 3; ++i)
        {
            var vertex = axisIndices[i];
            var label = data.AxisNames[i] == XyzAxes[i] ? XyzAxes[i] : XyzAxes[i] + " · " + data.AxisNames[i];
            // List all axis captions as static keys; locate them on the cage where space permits.
            marks.Add(Text(XyzPlotLeft + 164 * i, 20, XyzAxes[i], "xyz-axis-key", 13));
            var sample = PortableChartLabelText.Measure(label, 12, 14, token, 154);
            if (sample.Height > 3 * sample.LineSize || sample.Width > 154)
                throw new ArgumentException(options.Local("An XYZ axis caption cannot fit.", "Popis osi XYZ sa nezmestí."));
            for (var j = 0; j < sample.Lines.Count; ++j)
                marks.Add(Text(XyzPlotLeft + 164 * i, 35 + j * 14, sample.Lines[j], "xyz-axis-title", 12));
            PlaceLabel(Screen(cageX[vertex], cageY[vertex]), XyzAxes[i], "xyz-axis", 13);
        }

        var tickGeometry = XyzGeometryCore.Ticks(context, tickStarts, tickSteps, tickCounts);
        var labeledAnchors = new List<(double X, double Y)>();
        for (var i = 0; i < 3; ++i)
        {
            var dx = rotation[0][i] * directions[i];
            var dy = -rotation[1][i] * directions[i];
            var length = Math.Sqrt(dx * dx + dy * dy);
            if (XyzPlotSize / 2 * context.Zoom * length < XyzMinimumTickSeparation)
                continue; // An end-on dimension has no useful numeric positions.

            var (tangentX, tangentY) = (dx / length, dy / length);
            var (normalX, normalY) = (-tangentY, tangentX);
            var axis = XyzAxes[i].ToLowerInvariant();
            var tx = tickGeometry.Vector("xs_" + axis + "_axisticks");
            var ty = tickGeometry.Vector("ys_" + axis + "_axisticks");
            var lastTick = double.NegativeInfinity;
            var lastLabelEdge = double.NegativeInfinity;
            for (var j = 0; j <= (int)tickCounts[i]; ++j)
            {
                var index = 3 * j;
                var origin = Screen(tx[index], ty[index]);
                var tip = Screen(tx[index + 1], ty[index + 1]);
                var along = tip.X * tangentX + tip.Y * tangentY;
                if (along - lastTick < XyzMinimumTickSeparation)
                    continue;
                var clippedOrigin = origin;
                var clippedTip = tip;
                if (!ClipLine(ref clippedOrigin, ref clippedTip, XyzPlotLeft, XyzTop, plotRight, plotBottom))
                    continue;

                marks.Add(Line(clippedOrigin.X, clippedOrigin.Y, clippedTip.X, clippedTip.Y, "xyz-tick-" + axis, "#656565"));
                lastTick = along;
                if (!Visible(tip) || labeledAnchors.Any(anchor => SquaredDistance(anchor, tip) <
                        XyzMinimumTickSeparation * XyzMinimumTickSeparation))
                    continue;

                var raw = ticks[i][1] + j * ticks[i][0];
                var text = raw.ToString("G5", culture);
                var block = PortableChartLabelText.Measure(text, XyzTickFont, XyzTickFont + 1, token, 140);
                if (block.Width > 140 || block.Lines.Count != 1)
                    continue;
                var (halfWidth, halfHeight) = ((block.Width + 2) / 2, (block.Height + 2) / 2d);
                var margin = Math.Abs(tangentX) * halfWidth + Math.Abs(tangentY) * halfHeight;
                if (along - margin < lastLabelEdge + XyzTickLabelClearance)
                    continue;

                // Place each label perpendicular to its own tick so its centre stays aligned
                // with its numeric position, even when the projected tick stroke itself is short.
                var offset = Math.Abs(normalX) * halfWidth + Math.Abs(normalY) * halfHeight + XyzTickLabelGap;
                var side = (tip.X - origin.X) * normalX + (tip.Y - origin.Y) * normalY;
                if (Math.Abs(side) < XyzMinimumTickSeparation)
                    side = (tip.X - (XyzPlotLeft + plotRight) / 2) * normalX +
                        (tip.Y - (XyzTop + plotBottom) / 2) * normalY;
                if (side < 0) offset = -offset;
                var role = "xyz-tick-label-" + axis;
                if (!EmitLabel(tip.X + normalX * offset - halfWidth, tip.Y + normalY * offset - halfHeight, block, role, XyzTickFont) &&
                    !EmitLabel(tip.X - normalX * offset - halfWidth, tip.Y - normalY * offset - halfHeight, block, role, XyzTickFont))
                    continue;

                labeledAnchors.Add(tip);
                lastLabelEdge = along + margin;
            }
        }

        if (shownPlanes.Any(on => on) || options.Flag("ZDrop"))
        {
            var cut = XyzGeometryCore.CutPlanes(context, nx, ny, nz, n, planePosition);
            for (var axis = 0; axis < 3; ++axis)
            {
                token.ThrowIfCancellationRequested();
                if (!shownPlanes[axis] && (axis != 2 || !options.Flag("ZDrop")))
                    continue;
                var kind = "xyz"[axis];
                var px = cut.Vector("xs_cutplane_" + kind);
                var py = cut.Vector("ys_cutplane_" + kind);
                for (var i = 0; i < n; ++i)
                {
                    token.ThrowIfCancellationRequested();
                    var row = safeRows[i].Row;
                    var point = Screen(px[i], py[i]);
                    if (axis == 2 && options.Flag("ZDrop"))
                        DrawLine(xs[i], ys[i], px[i], py[i], "xyz-z-drop", "#c5c5c5", row);
                    if (shownPlanes[axis] && Visible(point, 1))
                        marks.Add(Dot(point.X, point.Y, 1, "#777777", "xyz-plane-" + kind, row));
                }
            }
        }

        var depth = Enumerable.Range(0, n).Select(i => (Index: i, Depth:
            nx[i] * relative[0] * depthAxis[0] + ny[i] * relative[1] * depthAxis[1] + nz[i] * relative[2] * depthAxis[2]))
            .OrderBy(item => item.Depth).ThenBy(item => safeRows[item.Index].Row).ToArray();
        foreach (var item in depth)
        {
            token.ThrowIfCancellationRequested();
            var i = item.Index;
            var p = Screen(xs[i], ys[i]);
            if (Visible(p, 3))
                marks.Add(XyzMarker(p, safeRows[i].Group, "xyz-point", safeRows[i].Row));
        }

        if (options.Flag("ShowLabels"))
            foreach (var item in depth.Reverse())
            {
                token.ThrowIfCancellationRequested();
                var i = item.Index;
                if (safeRows[i].Label is { } label)
                    PlaceLabel(Screen(xs[i], ys[i]), label, "xyz-point-label", 11, safeRows[i].Row);
            }

        var legendY = 88d;
        for (var i = 0; i < data.Captions.Length; ++i)
        {
            var block = PortableChartLabelText.Measure(data.Captions[i], 11, 13, token, 132);
            if (block.Height > 39 || block.Width > 132 || legendY + block.Height > plotBottom + 10)
                throw new ArgumentException(options.Local("The XYZ group captions cannot fit the legend.", "Popisy skupín XYZ sa nezmestia do legendy."));
            marks.Add(XyzMarker((width - XyzLegend + 10, legendY - 5), i, "xyz-legend-marker", 0));
            for (var j = 0; j < block.Lines.Count; ++j)
                marks.Add(Text(width - XyzLegend + 22, legendY + block.LineSize * j, block.Lines[j], "xyz-legend", 11));
            legendY += block.Height + 7;
        }

        var summary = options.Local("View", "Pohľad") + $" X {ax.ToString("G", culture)}° · Z {az.ToString("G", culture)}° · " +
            $"{options.Local("zoom", "priblíženie")} {zoom.ToString("G", culture)}";
        marks.Add(Text(XyzPlotLeft, XyzFixedSize - 14, summary, "xyz-view-state", 12));
        return new(width, XyzFixedSize, marks.ToArray(), viewData);
    }

    private static double SquaredDistance((double X, double Y) a, (double X, double Y) b)
    {
        var dx = a.X - b.X;
        var dy = a.Y - b.Y;
        return dx * dx + dy * dy;
    }

    private static GraphicsMark XyzMarker((double X, double Y) p, int group, string role, int row)
    {
        var index = Math.Max(0, group);
        var color = Colors[index % Colors.Length];
        var (x, y) = p;
        return (index % 4) switch
        {
            0 => Dot(x, y, 3, color, role, row),
            1 => new("rect", [x - 3, y - 3, 6, 6], Stroke: "none", Fill: color, Row: row, Role: role),
            2 => new("polygon", [x, y - 3, x + 3, y, x, y + 3, x - 3, y], Stroke: "none", Fill: color, Row: row, Role: role),
            _ => new("polygon", [x, y - 3, x + 3, y + 3, x - 3, y + 3], Stroke: "none", Fill: color, Row: row, Role: role)
        };
    }

    private static ArgumentException BoundsError(string axis, GraphicsOptions options) =>
        new(options.Local($"Enter a finite increasing pair of {axis} bounds.",
            $"Zadajte konečné rastúce hranice osi {axis}."));

    private static double ViewNumber(GraphicsOptions options, string name, double fallback, double maximum)
    {
        var value = string.IsNullOrWhiteSpace(options.Text(name)) ? fallback : options.Number(name, double.NaN);
        if (!double.IsFinite(value) || value < 0 || value > maximum)
            throw new ArgumentException(options.Local("A camera value is outside its supported interval.",
                "Hodnota pohľadu je mimo podporovaného intervalu."));
        return value;
    }
}
