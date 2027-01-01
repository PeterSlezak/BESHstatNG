using System.Globalization;
using BESHStatNG.Core;
using BESHStatNG.Excel.Common;
using BESHStatNG.Excel.Common.ChartPreparation;
using BESHStatNG.Excel.Common.ChartPreparation.LadderSeries;

namespace BESHStat.OfficeAddin.Services;

internal static partial class GraphicsBatch1012
{
    private static readonly string[] LadderColors =
    [
        "#1f77b4", "#ff7f0e", "#2ca02c", "#d62728", "#9467bd",
        "#8c564b", "#e377c2", "#7f7f7f", "#bcbd22", "#17becf"
    ];

    private static readonly GraphicsProfile LadderProfile = new(
        "ladder-plot", "Ladder Plot", "Rebríkový graf",
        [
            new("first", "First values", "Prvé hodnoty", SingleColumn: true),
            new("second", "Second values", "Druhé hodnoty", SingleColumn: true),
            new("labels", "Record labels", "Názvy záznamov", true, true),
            new("groups", "Grouping", "Zoskupenie", true, true)
        ],
        [
            Check("omit", "Omit incomplete pairs", "Vynechať neúplné páry", false),
            new("colors", "Color mode", "Režim farieb", "SingleColor", "select", Enum.GetNames<LadderColorMode>(),
                ["Single color", "By observation", "By group"], ["Jedna farba", "Podľa pozorovania", "Podľa skupiny"]),
            new("jitter", "Horizontal jitter (0–0.25)", "Vodorovný posun (0–0,25)", "0.08"),
            Check("connect", "Connect endpoints", "Spojiť koncové body", true),
            Check("markers", "Show markers", "Zobraziť značky", true),
            Check("leftLabels", "Show First labels", "Zobraziť prvé popisy", true),
            Check("rightLabels", "Show Second labels", "Zobraziť druhé popisy", true),
            new("labelContent", "Endpoint label content", "Obsah koncového popisu", "RecordLabelAndValue", "select",
                Enum.GetNames<LadderEndpointLabelContent>(), ["Value", "Record label", "Record label and value"],
                ["Hodnota", "Názov záznamu", "Názov záznamu a hodnota"]),
            Text("endpointFormat", "Endpoint value format", "Formát koncovej hodnoty"),
            Check("spread", "Reduce label overlap", "Obmedziť prekrývanie popisov", true),
            Check("sides", "Show First and Second headings", "Zobraziť hlavičky prvej a druhej hodnoty", true),
            Check("grid", "Show horizontal gridlines", "Zobraziť vodorovnú mriežku", true),
            Check("legend", "Show legend", "Zobraziť legendu", true),
            Check("zero", "Include zero on automatic Y axis", "Zahrnúť nulu na automatickej osi Y", true),
            .. AxisSettings("Y-axis", "Os Y"),
            Text("axisTitle", "Y-axis title", "Názov osi Y")
        ],
        "Editable Office XY charts cannot preserve the ladder's two named sides and independently placed endpoint labels.",
        "Upraviteľný bodový graf Office nedokáže zachovať dve pomenované strany rebríka a samostatne umiestnené koncové popisy.");

    private static GraphicsResult Ladder(GraphicsInput input, GraphicsOptions options, CancellationToken token)
    {
        if (input.Ranges.Length != 4)
            throw InputError("graphics.pair.roles", options, "Select the Ladder ranges.", "Vyberte rozsahy pre rebríkový graf.");
        var skip = options.Headings ? 1 : 0;
        var source = Aligned(input.Ranges, 2, skip, options);
        var count = source.Rows.Count - skip;
        var labels = input.Ranges[2];
        var groups = input.Ranges[3];
        Budget(240L + 16L * count, options);
        var values = Read(input.Ranges, skip, count, new HashSet<int> { 0, 1 }, options, token);
        var mode = Enum.TryParse<LadderColorMode>(options.Text("colors"), out var colorMode) && Enum.IsDefined(colorMode)
            ? colorMode : LadderColorMode.SingleColor;
        if (mode == LadderColorMode.ByGroup && groups is null)
            throw InputError("graphics.ladder.group", options, "Select a grouping column for group colors.",
                "Pre farby podľa skupín vyberte stĺpec zoskupenia.");
        if (!options.Flag("connect") && !options.Flag("markers"))
            throw InputError("graphics.ladder.appearance", options, "Show lines, markers or both.",
                "Zobrazte spojnice, značky alebo oboje.");

        var omit = options.Flag("omit");
        for (var i = 0; i < count; i++)
            if (!omit && (values[0][i] is null || values[1][i] is null || groups is not null && values[3][i] is null))
                throw InputError("graphics.pair.incomplete", options,
                    $"The pair or group value on worksheet row {source.StartRow + skip + i} is incomplete.",
                    $"Pár alebo hodnota skupiny v riadku hárka {source.StartRow + skip + i} je neúplná.");
        var jitter = Jitter(options, "jitter", .25);
        var coreOptions = new LadderPlotOptions
        {
            OmitIncompleteRows = omit, HorizontalJitterFraction = jitter, PreserveTextIdentifiers = true
        };
        LadderPlotResult result;
        try
        {
            result = LadderPlotCore.Compute(values[0], values[1], values[2], values[3], coreOptions);
        }
        catch (ArgumentException error)
        {
            throw InputError("graphics.ladder.invalid-data", options, error.Message,
                "Skontrolujte, či údaje obsahujú aspoň jeden úplný pár konečných čísel a či majú zahrnuté riadky priradenú skupinu.");
        }
        token.ThrowIfCancellationRequested();

        var data = result.Observations;
        var levels = result.GroupLevels;
        var groupCaptions = TypedGroupCaptions.Resolve(levels.Select(group => group.GroupLabel).ToArray(),
            levels.Select(group => group.GroupValue).ToArray(), CultureInfo.CurrentCulture);
        var content = Enum.TryParse<LadderEndpointLabelContent>(options.Text("labelContent"), out var labelContent) && Enum.IsDefined(labelContent)
            ? labelContent : LadderEndpointLabelContent.RecordLabelAndValue;
        var (min, max, step) = Bounds(options);
        var appearance = new LadderChartSettings(inputYAxisMajorUnit: step, inputYAxisMinimum: min,
            inputYAxisIncludeZero: options.Flag("zero"), inputYAxisMaximum: max, inputYAxisNumberFormat: options.Text("format"),
            inputEndpointValueDisplayFormat: options.Text("endpointFormat"), inputEndpointLabelContent: content,
            inputColorMode: mode, inputSeriesName: options.Local("Data", "Údaje"),
            inputShowFirstEndpointLabels: options.Flag("leftLabels"), inputShowSecondEndpointLabels: options.Flag("rightLabels"));
        LadderChartPreparation.AxisContext axis;
        try
        {
            axis = LadderChartPreparation.ResolveAxisContext(result, appearance);
        }
        catch (ArgumentException)
        {
            throw InputError("graphics.pair.axis", options, "These values and limits do not form a usable scale.",
                "Tieto hodnoty a hranice nevytvárajú použiteľnú stupnicu.");
        }

        var caption = options.Local(LadderProfile.English, LadderProfile.Slovak);
        var firstLabel = Heading(input.Ranges[0]!, options.Headings, options.Local("Before", "Pred"));
        var secondLabel = Heading(input.Ranges[1]!, options.Headings, options.Local("After", "Po"));
        var firstRow = source.StartRow + skip;
        var firstText = new string[data.Length];
        var secondText = new string[data.Length];
        var colors = new string[data.Length];
        var names = new string[data.Length];
        for (var i = 0; i < data.Length; i++)
        {
            token.ThrowIfCancellationRequested();
            var observation = data[i];
            firstText[i] = LadderChartPreparation.BuildEndpointLabel(observation, true, appearance);
            secondText[i] = LadderChartPreparation.BuildEndpointLabel(observation, false, appearance);
            names[i] = mode == LadderColorMode.ByGroup ? groupCaptions[observation.GroupLevelIndex]
                : LadderChartPreparation.ResolveObservationSeriesName(observation, appearance);
            var ordinal = mode switch
            {
                LadderColorMode.ByGroup => observation.GroupLevelIndex,
                LadderColorMode.ByObservation => observation.DisplayIndex,
                _ => 0
            };
            colors[i] = LadderColors[ordinal % LadderColors.Length];
        }

        var bySource = data.ToDictionary(item => item.SourceIndex);
        bool Outside(double value) => value < axis.YMinimum || value > axis.YMaximum;
        var outside = data.Count(item => Outside(item.FirstValue) || Outside(item.SecondValue));
        var tables = new List<OutputArtifact>();
        tables.Add(GraphicsData.Table("ladder-options", caption, [options.Local("Setting", "Nastavenie"), options.Local("Value", "Hodnota")],
        [
            [options.Local("Admitted pairs", "Zahrnuté páry"), data.Length],
            [options.Local("Excluded pairs", "Vylúčené páry"), result.OmittedObservationCount],
            [options.Local("Groups", "Skupiny"), levels.Length],
            [options.Local("Y minimum", "Minimum Y"), Finite(axis.YMinimum)],
            [options.Local("Y maximum", "Maximum Y"), Finite(axis.YMaximum)],
            [options.Local("Y step", "Krok osi Y"), Finite(axis.YMajorUnit)],
            [options.Local("Y number format", "Formát čísel osi Y"), axis.YNumberFormat],
            [options.Local("Color mode", "Režim farieb"), mode.ToString()],
            [options.Local("Horizontal jitter limit", "Hranica vodorovného posunu"), jitter],
            [options.Local("First points displaced", "Posunuté prvé body"), result.FirstJitteredPointCount],
            [options.Local("Second points displaced", "Posunuté druhé body"), result.SecondJitteredPointCount],
            [options.Local("Pairs with endpoints outside scale", "Páry s koncami mimo stupnice"), outside]
        ]));
        tables.Add(GraphicsData.Table("ladder-pairs", options.Local("Paired row audit", "Kontrola párových riadkov"),
            [options.Local("Row", "Riadok"), options.Local("First cell", "Prvá bunka"), firstLabel,
             options.Local("Second cell", "Druhá bunka"), secondLabel, options.Local("Second minus First", "Druhá mínus prvá"),
             options.Local("Record label", "Názov záznamu"), options.Local("Raw group", "Zdrojová skupina"),
             options.Local("Group key", "Kľúč skupiny"), options.Local("Group caption", "Popis skupiny"),
             options.Local("First display X", "Prvé zobrazené X"), options.Local("Second display X", "Druhé zobrazené X"),
             options.Local("First text", "Prvý popis"), options.Local("Second text", "Druhý popis"),
             options.Local("Color", "Farba"), options.Local("Status", "Stav")],
            Enumerable.Range(0, count).Select(i =>
            {
                var item = bySource.GetValueOrDefault(i);
                return new object?[] { firstRow + i, Address(input.Ranges[0]!, i + skip), item?.FirstValue ?? values[0][i],
                    Address(input.Ranges[1]!, i + skip), item?.SecondValue ?? values[1][i], Finite(item?.Difference),
                    item?.RecordLabel ?? (labels is null ? null : values[2][i]), groups is null ? null : values[3][i],
                    item?.GroupKey, item is { GroupLevelIndex: >= 0 } ? groupCaptions[item.GroupLevelIndex] : null,
                    item?.FirstXPosition, item?.SecondXPosition, item is null ? null : firstText[item.DisplayIndex],
                    item is null ? null : secondText[item.DisplayIndex], item is null ? null : colors[item.DisplayIndex],
                    item is null ? options.Local("Incomplete pair or group", "Neúplný pár alebo skupina")
                    : Outside(item.FirstValue) || Outside(item.SecondValue) ? options.Local("Clipped to scale", "Orezané podľa stupnice")
                    : options.Local("Admitted", "Zahrnuté") };
            })));

        var scene = DrawLadder(data, axis, caption, firstRow, firstLabel, secondLabel, firstText, secondText, names, colors, options, token);
        return new(tables.ToArray(), scene, Notice: scene is null ? Capacity(options) : null);
    }

    private static GraphicsScene? DrawLadder(LadderPlotObservation[] data, LadderChartPreparation.AxisContext axis,
        string title, int firstRow, string firstLabel, string secondLabel, string[] firstText, string[] secondText,
        string[] names, string[] colors, GraphicsOptions options, CancellationToken token)
    {
        var ticks = TickValues(axis.YMinimum, axis.YMaximum, axis.YMajorUnit);
        if (ticks is null || (long)data.Length * 7 > MaxMarks) return null;
        var showFirst = options.Flag("leftLabels");
        var showSecond = options.Flag("rightLabels");
        var sideLabels = options.Flag("sides");
        var showLegend = options.Flag("legend");
        var height = showFirst || showSecond ? Math.Max(437, 120 + 16 * data.Length) : 437;
        if (height > 1450) return null;
        const double top = 60;
        var bottom = height - (showLegend ? 64 : 34);
        var tickText = ticks.Select(tick => AxisFormat(tick, axis.YNumberFormat)).ToArray();
        var axisTitle = options.Text("axisTitle");
        var left = Math.Max(55, tickText.Max(text => TextWidth(text, 12, token)) + 15);
        var right = ChartWidth - 16d;
        var leftTextWidth = showFirst ? firstText.Max(text => TextWidth(text, 12, token)) + 9 : 0;
        var rightTextWidth = showSecond ? secondText.Max(text => TextWidth(text, 12, token)) + 9 : 0;
        if (leftTextWidth > 200 || rightTextWidth > 200) return null;
        left += leftTextWidth;
        right -= rightTextWidth;
        if (right - left < 160) return null;
        if (sideLabels && TextWidth(firstLabel, 12, token) + TextWidth(secondLabel, 12, token) > right - left) return null;
        var marks = new List<GraphicsMark>();
        var titleWidth = TextWidth(title, 17, token);
        var axisTitleWidth = TextWidth(axisTitle, 12, token);
        if (axisTitleWidth > ChartWidth - 16) return null;
        marks.Add(Label((ChartWidth - titleWidth) / 2, 24, title, size: 17, role: "plot-title"));
        if (axisTitle.Length > 0) marks.Add(Label(10, 47, axisTitle, role: "y-title"));

        double X(double value) => Position(value, axis.XMinimum, axis.XMaximum, left, right);
        double Y(double value) => Position(value, axis.YMinimum, axis.YMaximum, bottom, top);
        bool Visible(double value) => value >= axis.YMinimum && value <= axis.YMaximum;
        var tickAxisX = left - leftTextWidth;
        var lastY = double.PositiveInfinity;
        for (var i = 0; i < ticks.Length; i++)
        {
            var y = Y(ticks[i]);
            if (lastY - y < 15) return null;
            if (options.Flag("grid")) marks.Add(Line(left, y, right, y, Grid, role: "horizontal-grid"));
            marks.Add(Label(tickAxisX - TextWidth(tickText[i], 12, token) - 7, y + 4, tickText[i], role: "y-tick"));
            lastY = y;
        }
        marks.Add(Line(tickAxisX, top, tickAxisX, bottom, role: "y-axis"));
        if (sideLabels)
        {
            var locations = LadderSeriesPreparation.SideLabels(axis.YMinimum, firstLabel, secondLabel).XValues;
            marks.Add(Label(X(locations[0]) - TextWidth(firstLabel, 12, token) / 2, bottom + 20, firstLabel, role: "first-side"));
            marks.Add(Label(X(locations[1]) - TextWidth(secondLabel, 12, token) / 2, bottom + 20, secondLabel, role: "second-side"));
        }

        if (options.Flag("connect"))
        {
            for (var i = 0; i < data.Length; i++)
            {
                token.ThrowIfCancellationRequested();
                var item = data[i];
                if (Math.Max(item.FirstValue, item.SecondValue) < axis.YMinimum ||
                    Math.Min(item.FirstValue, item.SecondValue) > axis.YMaximum)
                    continue;
                var (x1, x2) = (item.FirstXPosition, item.SecondXPosition);
                var (y1, y2) = (item.FirstValue, item.SecondValue);
                if (y1 != y2)
                {
                    var c1 = Math.Clamp(y1, axis.YMinimum, axis.YMaximum);
                    var c2 = Math.Clamp(y2, axis.YMinimum, axis.YMaximum);
                    x1 = Position(c1, y1, y2, x1, x2);
                    x2 = Position(c2, y1, y2, item.FirstXPosition, item.SecondXPosition);
                    (y1, y2) = (c1, c2);
                }
                marks.Add(Line(X(x1), Y(y1), X(x2), Y(y2), colors[i], 1.5, firstRow + item.SourceIndex, "connector"));
            }
        }
        if (options.Flag("markers"))
        {
            for (var i = 0; i < data.Length; i++)
            {
                token.ThrowIfCancellationRequested();
                var item = data[i];
                var row = firstRow + item.SourceIndex;
                if (Visible(item.FirstValue)) marks.Add(Dot(X(item.FirstXPosition), Y(item.FirstValue), 3.2, colors[i], row, "first"));
                if (Visible(item.SecondValue)) marks.Add(Dot(X(item.SecondXPosition), Y(item.SecondValue), 3.2, colors[i], row, "second"));
            }
        }

        bool AddLabels(bool firstSide)
        {
            var values = LadderSeriesPreparation.EndpointValues(data, firstSide).YValues;
            var anchors = LadderSeriesPreparation.EndpointAnchors(data, firstSide, axis.XMinimum, axis.XMaximum, .035).XValues;
            var eligible = Enumerable.Range(0, data.Length).Where(i => Visible(values[i])).ToArray();
            var positions = eligible.Select(i => values[i]).ToArray();
            if (options.Flag("spread"))
            {
                if (eligible.Length * 15 > bottom - top) return false;
                var separation = LadderSeriesPreparation.MinimumSeparation(bottom - top, height,
                    axis.YMinimum, axis.YMaximum, 15, 12);
                positions = LadderLabelGeometryCore.SpreadLabelPositions(positions, axis.YMinimum, axis.YMaximum, separation);
            }
            var ordered = positions.Order().ToArray();
            if (options.Flag("spread") && ordered.Zip(ordered.Skip(1), (a, b) => Y(a) - Y(b)).Any(gap => gap < 12)) return false;
            for (var j = 0; j < eligible.Length; j++)
            {
                token.ThrowIfCancellationRequested();
                var i = eligible[j];
                var item = data[i];
                var text = firstSide ? firstText[i] : secondText[i];
                var x = X(anchors[i]);
                var width = TextWidth(text, 12, token);
                var row = firstRow + item.SourceIndex;
                var labelY = Y(positions[j]);
                var markX = X(firstSide ? item.FirstXPosition : item.SecondXPosition);
                var markY = Y(values[i]);
                if (positions[j] != values[i])
                    marks.Add(Line(markX, markY, x, labelY, colors[i], .6, row, firstSide ? "first-leader" : "second-leader"));
                var start = firstSide ? x - width - 3 : x + 3;
                if (start < 0 || start + width > ChartWidth) return false;
                marks.Add(Label(start, labelY + 4, text, colors[i], row: row,
                    role: firstSide ? "first-label" : "second-label"));
            }
            return true;
        }

        if (showFirst && !AddLabels(true) || showSecond && !AddLabels(false)) return null;
        if (showLegend)
        {
            var matched = names.Zip(colors, (name, color) => (name, color)).Distinct().ToArray();
            if (!Legend(marks, matched, ChartWidth, height - 12, token)) return null;
        }
        return new(ChartWidth, height, marks.ToArray());
    }
}
