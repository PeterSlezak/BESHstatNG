using System.Globalization;
using BESHStatNG.Core;
using BESHStatNG.Excel.Common;
using BESHStatNG.Excel.Common.ChartPreparation;
using BESHStatNG.Excel.Common.ChartPreparation.DumbbellSeries;

namespace BESHStat.OfficeAddin.Services;

internal static partial class GraphicsBatch1012
{
    private const int DumbbellObservationGroup = 1;
    private const string DumbbellFirst = "#ed8b32";
    private const string DumbbellSecond = "#5b52c9";
    private const string DumbbellEvent = "#df6962";
    private const string DumbbellConnector = "#a8a8a8";

    private static readonly GraphicsProfile DumbbellProfile = new(
        "dumbbell-plot", "Dumbbell Plot", "Činkový graf",
        [
            new("categories", "Category labels", "Názvy kategórií", SingleColumn: true),
            new("first", "First values", "Prvé hodnoty", SingleColumn: true),
            new("second", "Second values", "Druhé hodnoty", SingleColumn: true),
            new("eventCategories", "Observation categories", "Kategórie pozorovaní", true, true, DumbbellObservationGroup),
            new("eventValues", "Observation values", "Hodnoty pozorovaní", true, true, DumbbellObservationGroup)
        ],
        [
            Check("omit", "Omit incomplete pairs", "Vynechať neúplné páry", false),
            new("sort", "Category order", "Poradie kategórií", "InputOrder", "select",
                Enum.GetNames<DumbbellPlotSortMode>(),
                ["Input order", "First ascending", "First descending", "Second ascending", "Second descending",
                 "Difference ascending", "Difference descending", "Absolute difference ascending",
                 "Absolute difference descending", "Category ascending", "Category descending"],
                ["Poradie vstupu", "Prvá hodnota vzostupne", "Prvá hodnota zostupne", "Druhá hodnota vzostupne",
                 "Druhá hodnota zostupne", "Rozdiel vzostupne", "Rozdiel zostupne",
                 "Absolútny rozdiel vzostupne", "Absolútny rozdiel zostupne",
                 "Kategória vzostupne", "Kategória zostupne"]),
            Check("reverse", "Reverse category order", "Obrátiť poradie kategórií", false),
            Check("eventHeadings", "Observation ranges include headings", "Rozsahy pozorovaní obsahujú hlavičky", true),
            new("eventJitter", "Observation jitter (0–0.45)", "Posun pozorovaní (0–0,45)", "0"),
            new("basis", "X-axis interpretation", "Interpretácia osi X", "auto", "select",
                ["auto", "numeric", "1900", "1904"],
                ["Automatic", "Numeric", "Excel 1900 date serial", "Excel 1904 date serial"],
                ["Automatická", "Číselná", "Dátum v systéme Excel 1900", "Dátum v systéme Excel 1904"]),
            new("dateLabel", "Date/time labels", "Popisy dátumu a času", "day", "select",
                ["day", "iso", "time"], ["Day and month", "Date and time", "Time"],
                ["Deň a mesiac", "Dátum a čas", "Čas"]),
            .. AxisSettings("X-axis", "Os X"),
            Check("connect", "Connect endpoints", "Spojiť koncové body", true),
            Check("events", "Show observations", "Zobraziť pozorovania", true),
            Check("categoryLabels", "Show category labels", "Zobraziť názvy kategórií", true),
            Check("endpointLabels", "Show endpoint values", "Zobraziť koncové hodnoty", false),
            Check("verticalGrid", "Show vertical gridlines", "Zobraziť zvislú mriežku", true),
            Check("horizontalGrid", "Show horizontal gridlines", "Zobraziť vodorovnú mriežku", true),
            Check("legend", "Show legend", "Zobraziť legendu", true),
            Text("axisTitle", "X-axis title", "Názov osi X")
        ],
        "This view uses category or endpoint labels, a custom scale format, horizontal category guides, or more series than editable Office XY output can preserve.",
        "Toto zobrazenie používa názvy kategórií, koncové popisy, vlastný formát stupnice, vodorovné čiary kategórií alebo priveľa radov pre upraviteľný bodový graf Office.");

    internal static int DumbbellHeadingRows(GraphicsOptions options, int alignmentGroup) =>
        (alignmentGroup == DumbbellObservationGroup ? options.Flag("eventHeadings") : options.Headings) ? 1 : 0;

    private static GraphicsResult Dumbbell(GraphicsInput input, GraphicsOptions options, CancellationToken token)
    {
        if (input.Ranges.Length != 5)
            throw InputError("graphics.pair.roles", options, "Select the Dumbbell ranges.", "Vyberte rozsahy pre činkový graf.");
        var main = input.Ranges[..3];
        var events = input.Ranges[3..];
        var skip = DumbbellHeadingRows(options, 0);
        var eventSkip = DumbbellHeadingRows(options, DumbbellObservationGroup);
        var source = Aligned(main, 3, skip, options);
        var eventSource = events.Any(range => range is not null) ? Aligned(events, 2, eventSkip, options) : null;
        var count = source.Rows.Count - skip;
        var eventCount = eventSource is null ? 0 : eventSource.Rows.Count - eventSkip;
        Budget(240L + 12L * count + 10L * eventCount, options);

        var mainValues = Read(main, skip, count, new HashSet<int> { 1, 2 }, options, token);
        var eventValues = Read(events, eventSkip, eventCount, new HashSet<int> { 1 }, options, token);
        var basis = DateBasis(options, main, events, skip, eventSkip);
        var sort = Enum.TryParse<DumbbellPlotSortMode>(options.Text("sort"), out var sortMode) && Enum.IsDefined(sortMode)
            ? sortMode : DumbbellPlotSortMode.InputOrder;
        var omit = options.Flag("omit");
        for (var i = 0; i < count; i++)
            if (!omit && mainValues.Any(role => role[i] is null))
                throw InputError("graphics.pair.incomplete", options,
                    $"The primary pair on worksheet row {source.StartRow + skip + i} is incomplete.",
                    $"Primárny pár v riadku hárka {source.StartRow + skip + i} je neúplný.");
        var coreOptions = new DumbbellPlotOptions
        {
            SortMode = sort, ReverseCategoryOrder = options.Flag("reverse"), OmitIncompleteRows = omit,
            AuxiliaryJitterFraction = Jitter(options, "eventJitter", .45)
        };

        DumbbellPlotResult result;
        try
        {
            result = DumbbellPlotCore.Compute(mainValues[0], mainValues[1], mainValues[2], coreOptions,
                eventValues[0], eventValues[1]);
        }
        catch (ArgumentException error)
        {
            throw InputError("graphics.dumbbell.invalid-data", options, error.Message,
                "Skontrolujte číselné hodnoty, jedinečnosť primárnych kategórií a priradenie pozorovaní k zachovaným kategóriám.");
        }
        token.ThrowIfCancellationRequested();

        var categories = result.Categories;
        var auxiliary = result.AuxiliaryObservations;
        bool IsDate(double value)
        {
            DateTime date = default;
            return ExcelDateSerialConverter.TryToDateTime(value, basis, ref date);
        }
        if (basis != SpreadsheetDateSystem.Unknown && categories.SelectMany(item => new[] { item.FirstValue, item.SecondValue })
            .Concat(auxiliary.Select(item => item.Value)).Any(value => !IsDate(value)))
            throw InputError("graphics.dumbbell.date", options,
                "The selected date system cannot represent one or more endpoints or observations.",
                "Vybraný dátumový systém nedokáže vyjadriť niektoré koncové hodnoty alebo pozorovania.");
        var (min, max, step) = Bounds(options);
        var format = options.Text("format");
        var axisTitle = options.Text("axisTitle");
        var dateLabel = options.Text("dateLabel");
        var headingFirst = Heading(main[1]!, skip > 0, options.Local("First", "Prvá hodnota"));
        var headingSecond = Heading(main[2]!, skip > 0, options.Local("Second", "Druhá hodnota"));
        var headingEvent = eventSource is null ? options.Local("Observations", "Pozorovania")
            : Heading(events[1]!, eventSkip > 0, options.Local("Observations", "Pozorovania"));
        var (primaryFirstRow, eventFirstRow) = (source.StartRow + skip, eventSource?.StartRow + eventSkip ?? 0);
        DumbbellChartPreparation.AxisContext axis;
        try
        {
            axis = DumbbellChartPreparation.ResolveAxisContext(result, new DumbbellChartSettings(
                inputXAxisMajorUnit: step, inputXAxisMinimum: min, inputXAxisMaximum: max, inputXAxisNumberFormat: format),
                basis == SpreadsheetDateSystem.Unknown ? DumbbellAxisValueKind.Numeric : DumbbellAxisValueKind.DateValue);
        }
        catch (ArgumentException)
        {
            throw InputError("graphics.pair.axis", options, "These values and limits do not form a usable scale.",
                "Tieto hodnoty a hranice nevytvárajú použiteľnú stupnicu.");
        }

        var captions = TypedGroupCaptions.Resolve(categories.Select(c => c.CategoryLabel).ToArray(),
            categories.Select(c => c.CategoryValue).ToArray(), CultureInfo.CurrentCulture);
        var caption = options.Local(DumbbellProfile.English, DumbbellProfile.Slovak);
        var tables = new List<OutputArtifact>();
        var bySource = categories.ToDictionary(item => item.SourceIndex);
        var auxiliaryBySource = auxiliary.ToDictionary(item => item.SourceIndex);
        var categoryByOrder = categories.ToDictionary(item => item.DisplayIndex);
        var scaleVisible = double.IsFinite(axis.XMaximum - axis.XMinimum);
        bool Outside(double value) => value < axis.XMinimum || value > axis.XMaximum;
        var hidden = categories.Count(item => Outside(item.FirstValue) || Outside(item.SecondValue));
        var hiddenEvents = auxiliary.Count(item => Outside(item.Value));
        tables.Add(GraphicsData.Table("dumbbell-options", caption, [options.Local("Setting", "Nastavenie"), options.Local("Value", "Hodnota")],
        [
            [options.Local("Admitted pairs", "Zahrnuté páry"), categories.Length],
            [options.Local("Excluded pairs", "Vylúčené páry"), result.OmittedCategoryCount],
            [options.Local("Admitted observations", "Zahrnuté pozorovania"), auxiliary.Length],
            [options.Local("Excluded observations", "Vylúčené pozorovania"), result.OmittedAuxiliaryObservationCount],
            [options.Local("X minimum", "Minimum X"), Finite(axis.XMinimum)],
            [options.Local("X maximum", "Maximum X"), Finite(axis.XMaximum)],
            [options.Local("X step", "Krok osi X"), Finite(axis.XMajorUnit)],
            [options.Local("Units", "Jednotky"), basis == SpreadsheetDateSystem.Unknown ? options.Local("Numeric", "Číselné") : options.Local("Serial days", "Poradové dni")],
            [options.Local("Date system", "Dátumový systém"), basis == SpreadsheetDateSystem.Unknown ? null : basis.ToString()],
            [options.Local("Effective label format", "Použitý formát popisov"), basis == SpreadsheetDateSystem.Unknown ? axis.XNumberFormat : DateFormat(dateLabel)],
            [options.Local("Pair order", "Poradie párov"), sort.ToString()],
            [options.Local("Reversed", "Obrátené"), coreOptions.ReverseCategoryOrder],
            [options.Local("Observation jitter fraction", "Podiel posunu pozorovaní"), coreOptions.AuxiliaryJitterFraction],
            [options.Local("Pairs with endpoints outside scale", "Páry s koncami mimo stupnice"), hidden],
            [options.Local("Observations outside scale", "Pozorovania mimo stupnice"), hiddenEvents]
        ]));
        tables.Add(GraphicsData.Table("dumbbell-pairs", options.Local("Endpoint audit", "Kontrola koncových bodov"),
            [options.Local("Row", "Riadok"), options.Local("Category cell", "Bunka kategórie"), options.Local("Category", "Kategória"),
            options.Local("Category caption", "Popis kategórie"), options.Local("First cell", "Prvá bunka"), headingFirst,
            options.Local("Second cell", "Druhá bunka"), headingSecond, options.Local("Second minus First", "Druhá mínus prvá"),
            options.Local("Plot order", "Poradie v grafe"), options.Local("Y", "Y"), options.Local("Status", "Stav")],
            Enumerable.Range(0, count).Select(i =>
            {
                var item = bySource.GetValueOrDefault(i);
                return new object?[] { primaryFirstRow + i, Address(main[0]!, i + skip), mainValues[0][i],
                    item is null ? null : captions[item.DisplayIndex], Address(main[1]!, i + skip), item?.FirstValue ?? mainValues[1][i],
                    Address(main[2]!, i + skip), item?.SecondValue ?? mainValues[2][i], Finite(item?.Difference), item?.DisplayIndex + 1,
                    item?.YPosition, item is null ? options.Local("Incomplete pair", "Neúplný pár")
                    : Outside(item.FirstValue) || Outside(item.SecondValue) ? options.Local("Clipped to scale", "Orezané podľa stupnice")
                    : options.Local("Admitted", "Zahrnuté") };
            })));
        if (eventSource is not null)
        {
            tables.Add(GraphicsData.Table("dumbbell-events", options.Local("Observation audit", "Kontrola pozorovaní"),
                [options.Local("Row", "Riadok"), options.Local("Category cell", "Bunka kategórie"), options.Local("Category", "Kategória"),
                options.Local("Value cell", "Bunka hodnoty"), headingEvent, options.Local("Primary row", "Primárny riadok"),
                options.Local("Plot order", "Poradie v grafe"), "Y", options.Local("Jitter", "Posun"), options.Local("Status", "Stav")],
                Enumerable.Range(0, eventCount).Select(i =>
                {
                    var item = auxiliaryBySource.GetValueOrDefault(i);
                    return new object?[] { eventFirstRow + i, Address(events[0]!, i + eventSkip), eventValues[0][i],
                        Address(events[1]!, i + eventSkip), item?.Value ?? eventValues[1][i],
                        item is null ? null : primaryFirstRow + categoryByOrder[item.CategoryDisplayIndex].SourceIndex,
                        item?.CategoryDisplayIndex + 1, item?.YPosition, item?.JitterOffset,
                        item is null ? options.Local("Incomplete observation", "Neúplné pozorovanie")
                        : Outside(item.Value) ? options.Local("Outside scale", "Mimo stupnice")
                        : options.Local("Admitted", "Zahrnuté") };
                })));
        }
        if (!scaleVisible)
            return new(tables.ToArray(), null, Notice: Capacity(options));

        string LabelValue(double value)
        {
            if (basis == SpreadsheetDateSystem.Unknown) return AxisFormat(value, axis.XNumberFormat);
            DateTime date = default;
            return ExcelDateSerialConverter.TryToDateTime(value, basis, ref date)
                ? date.ToString(DateFormat(dateLabel), CultureInfo.CurrentCulture)
                : value.ToString("G", CultureInfo.CurrentCulture);
        }

        var scene = DrawDumbbell(categories, auxiliary, captions, axis, caption, axisTitle, headingFirst, headingSecond, headingEvent,
            primaryFirstRow, eventFirstRow, LabelValue, options, token);
        var eligible = scene is not null && basis == SpreadsheetDateSystem.Unknown && string.IsNullOrWhiteSpace(format) &&
            !options.Flag("categoryLabels") && !options.Flag("endpointLabels") && !options.Flag("horizontalGrid") &&
            options.Flag("verticalGrid") && hidden == 0 && hiddenEvents == 0;
        var native = eligible ? NativeDumbbell(categories, auxiliary, axis, caption, axisTitle, headingFirst, headingSecond,
            headingEvent, primaryFirstRow, eventFirstRow, options) : null;
        return new(tables.ToArray(), scene, native, scene is null ? Capacity(options) : null);
    }

    private static SpreadsheetDateSystem DateBasis(GraphicsOptions options, SpreadsheetRangeData?[] main,
        SpreadsheetRangeData?[] events, int skip, int eventSkip)
    {
        var mode = options.Text("basis");
        if (mode == "numeric") return SpreadsheetDateSystem.Unknown;
        var explicitBasis = mode switch
        {
            "1900" => SpreadsheetDateSystem.Excel1900,
            "1904" => SpreadsheetDateSystem.Excel1904,
            _ => SpreadsheetDateSystem.Unknown
        };
        var dated = main.Skip(1).SelectMany(range => range!.Rows.Skip(skip))
            .Concat(events[1]?.Rows.Skip(eventSkip) ?? []).Where(row => row[0].Kind == SpreadsheetCellKind.Number)
            .Select(row => row[0].NumberFormat).ToArray();
        if (explicitBasis == SpreadsheetDateSystem.Unknown && (dated.Length == 0 || !dated.All(LooksLikeDateFormat)))
            return SpreadsheetDateSystem.Unknown;
        var known = main.Concat(events).Where(range => range is not null && range.DateSystem != SpreadsheetDateSystem.Unknown)
            .Select(range => range!.DateSystem).Distinct().ToArray();
        if (known.Length > 1 || known.Length == 1 && explicitBasis != SpreadsheetDateSystem.Unknown && explicitBasis != known[0])
            throw InputError("graphics.dumbbell.date-system", options, "The selected date system disagrees with the source workbook.",
                "Vybraný dátumový systém sa nezhoduje so zdrojovým zošitom.");
        if (known.Length == 1) return known[0];
        if (explicitBasis != SpreadsheetDateSystem.Unknown) return explicitBasis;
        throw InputError("graphics.dumbbell.date-system", options,
            "Select Excel 1900 or Excel 1904 to match the workbook's date system.",
            "Vyberte dátumový systém Excel 1900 alebo Excel 1904 podľa zdrojového zošita.");
    }

    private static bool LooksLikeDateFormat(string format)
    {
        // Treat an unambiguous date/time token as a hint only. Escape sequences,
        // quoted literals and bracketed Excel modifiers do not indicate a date.
        var quoted = false;
        var bracketed = false;
        for (var i = 0; i < format.Length; i++)
        {
            switch (format[i])
            {
                case '\\': case '_': case '*': i++; break;
                case '"': quoted = !quoted; break;
                case '[' when !quoted: bracketed = true; break;
                case ']' when !quoted: bracketed = false; break;
                case 'd' or 'D' or 'y' or 'Y' or 'h' or 'H' or 's' or 'S' when !quoted && !bracketed: return true;
            }
        }
        return false;
    }

    private static string DateFormat(string label) => label switch { "iso" => "yyyy-MM-dd HH:mm", "time" => "HH:mm", _ => "dd-MMM" };

    private static object? Finite(double? value) => value.HasValue && double.IsFinite(value.Value) ? value.Value : null;

    private static GraphicsScene? DrawDumbbell(DumbbellPlotCategory[] categories, DumbbellAuxiliaryObservation[] events,
        string[] captions, DumbbellChartPreparation.AxisContext axis, string title, string axisTitle, string firstLabel,
        string secondLabel, string eventLabel, int firstRow, int eventFirstRow, Func<double, string> format,
        GraphicsOptions options, CancellationToken token)
    {
        var shownEvents = options.Flag("events") ? events : [];
        var showCategories = options.Flag("categoryLabels");
        var showValues = options.Flag("endpointLabels");
        var connect = options.Flag("connect");
        if ((long)categories.Length * 7 + shownEvents.Length > MaxMarks) return null;
        var ticks = TickValues(axis.XMinimum, axis.XMaximum, axis.XMajorUnit);
        if (ticks is null) return null;
        var tickLabels = ticks.Select(format).ToArray();
        var tickWidths = tickLabels.Select(text => TextWidth(text, 12, token)).ToArray();
        var marks = new List<GraphicsMark>();
        var height = Math.Max(437, 100 + 22 * categories.Length);
        if (height > 1450) return null;
        const double top = 43;
        var bottom = height - (axisTitle.Length > 0 ? 77 : 61);
        var rowHeight = (bottom - top) / (categories.Length + 1);
        var left = showCategories ? Math.Max(58, captions.Max(name => TextWidth(name, 12, token)) + 18) : 58;
        var right = ChartWidth - 48d;
        bool InRange(double value) => value >= axis.XMinimum && value <= axis.XMaximum;
        left = Math.Max(left, 6 + tickWidths[0] / 2);
        right = Math.Min(right, ChartWidth - 6 - tickWidths[^1] / 2);
        if (showValues)
        {
            var labelMargin = categories.SelectMany(item => new[] { item.FirstValue, item.SecondValue })
                .Where(InRange).Select(value => TextWidth(format(value), 12, token) + 10).DefaultIfEmpty().Max();
            left = Math.Max(left, labelMargin);
            right = Math.Min(right, ChartWidth - labelMargin);
        }
        if (left > ChartWidth * .42 || right - left < 150 || rowHeight < 16) return null;

        double X(double value) => Position(value, axis.XMinimum, axis.XMaximum, left, right);
        double Y(double value) => Position(value, axis.YMinimum, axis.YMaximum, bottom, top);
        var titleWidth = TextWidth(title, 17, token);
        marks.Add(Label((ChartWidth - titleWidth) / 2, 26, title, size: 17, role: "plot-title"));

        double lastRight = -1;
        for (var i = 0; i < ticks.Length; i++)
        {
            var x = X(ticks[i]);
            var text = tickLabels[i];
            var width = tickWidths[i];
            if (x - width / 2 < lastRight + 3 || x + width / 2 > ChartWidth) return null;
            if (options.Flag("verticalGrid")) marks.Add(Line(x, top, x, bottom, Grid, role: "vertical-grid"));
            marks.Add(Label(x - width / 2, bottom + 19, text, role: "x-tick"));
            lastRight = x + width / 2;
        }
        marks.Add(Line(left, bottom, right, bottom, role: "x-axis"));
        if (axisTitle.Length > 0)
        {
            var axisTitleWidth = TextWidth(axisTitle, 12, token);
            if (axisTitleWidth > right - left) return null;
            marks.Add(Label((left + right - axisTitleWidth) / 2, bottom + 37, axisTitle, role: "x-title"));
        }

        // Reuse the host-neutral series builder for endpoint source ordinals and event topology.
        var first = DumbbellSeriesPreparation.Endpoints(categories, true);
        var second = DumbbellSeriesPreparation.Endpoints(categories, false);
        var (firstX, secondX, rowsY, physical) = (first.XValues, second.XValues, first.YValues, first.SourceOrdinals);
        for (var i = 0; i < categories.Length; i++)
        {
            token.ThrowIfCancellationRequested();
            var row = firstRow + physical[i];
            var y = Y(rowsY[i]);
            var a = firstX[i];
            var b = secondX[i];
            if (options.Flag("horizontalGrid")) marks.Add(Line(left, y, right, y, Grid, row: row, role: "category-guide"));
            if (showCategories)
                marks.Add(Label(left - 8 - TextWidth(captions[i], 12, token), y + 4, captions[i], row: row, role: "category"));
            if (connect && Math.Max(a, b) >= axis.XMinimum && Math.Min(a, b) <= axis.XMaximum)
                marks.Add(Line(X(Math.Clamp(a, axis.XMinimum, axis.XMaximum)), y,
                    X(Math.Clamp(b, axis.XMinimum, axis.XMaximum)), y, DumbbellConnector, 1.5, row, "connector"));
        }
        if (shownEvents.Length > 0)
        {
            var payload = DumbbellSeriesPreparation.Auxiliary(shownEvents);
            var (xs, ys, ordinals) = (payload.XValues, payload.YValues, payload.SourceOrdinals);
            for (var i = 0; i < xs.Length; i++)
            {
                token.ThrowIfCancellationRequested();
                if (InRange(xs[i])) marks.Add(Dot(X(xs[i]), Y(ys[i]), 2.5, DumbbellEvent, eventFirstRow + ordinals[i], "observation"));
            }
        }

        for (var i = 0; i < categories.Length; i++)
        {
            token.ThrowIfCancellationRequested();
            var row = firstRow + physical[i];
            var y = Y(rowsY[i]);
            var (a, b) = (firstX[i], secondX[i]);
            // A ring around a coincident Second marker keeps both roles visible at a true zero interval.
            if (InRange(a)) marks.Add(Dot(X(a), y, a == b ? 4.8 : 3.8, DumbbellFirst, row, "first"));
            if (InRange(b)) marks.Add(Dot(X(b), y, a == b ? 2.6 : 3.8, DumbbellSecond, row, "second"));
            if (!showValues) continue;
            var ta = InRange(a) ? format(a) : null;
            var tb = InRange(b) ? format(b) : null;
            if (ta is not null && tb is not null)
            {
                var lower = Math.Min(X(a), X(b));
                var higher = Math.Max(X(a), X(b));
                var leftText = a <= b ? ta : tb;
                var rightText = a <= b ? tb : ta;
                var leftWidth = TextWidth(leftText, 12, token);
                var rightWidth = TextWidth(rightText, 12, token);
                if (lower - leftWidth - 7 < 0 || higher + 7 + rightWidth > ChartWidth) return null;
                marks.Add(Label(lower - leftWidth - 7, y - 9, leftText, a <= b ? DumbbellFirst : DumbbellSecond, row: row,
                    role: a <= b ? "first-label" : "second-label"));
                marks.Add(Label(higher + 7, y - 9, rightText, a <= b ? DumbbellSecond : DumbbellFirst, row: row,
                    role: a <= b ? "second-label" : "first-label"));
            }
            else if (ta is not null || tb is not null)
            {
                var text = ta ?? tb!;
                var x = X(ta is not null ? a : b) + 7;
                if (x + TextWidth(text, 12, token) > ChartWidth) return null;
                marks.Add(Label(x, y - 9, text, ta is not null ? DumbbellFirst : DumbbellSecond, row: row,
                    role: ta is not null ? "first-label" : "second-label"));
            }
        }

        var legend = new List<(string, string)> { (firstLabel, DumbbellFirst), (secondLabel, DumbbellSecond) };
        if (shownEvents.Length > 0) legend.Add((eventLabel, DumbbellEvent));
        if (options.Flag("legend") && !Legend(marks, legend, ChartWidth, height - 12, token)) return null;
        return new(ChartWidth, height, marks.ToArray());
    }

    private static ChartDescription? NativeDumbbell(DumbbellPlotCategory[] categories, DumbbellAuxiliaryObservation[] events,
        DumbbellChartPreparation.AxisContext axes, string title, string axisTitle, string firstLabel, string secondLabel,
        string eventLabel, int firstRow, int eventFirstRow, GraphicsOptions options)
    {
        var series = new List<ChartSeries>();
        var legend = new List<ChartLabel>();
        var connect = options.Flag("connect");
        var showEvents = options.Flag("events") && events.Length > 0;
        if (categories.Any(item => item.FirstValue == item.SecondValue) ||
            categories.Length > 2000 || 2 + (showEvents ? 1 : 0) + (connect ? categories.Length : 0) > 24)
            return null;

        if (connect)
        {
            foreach (var item in categories)
            {
                var row = firstRow + item.SourceIndex;
                series.Add(new($"connector-{row}", options.Local("Connector", "Spojnica"), ChartSeriesRole.Reference,
                    ChartConnection.Straight, ChartMarker.NoMarker,
                    [new ChartPoint(item.FirstValue, item.YPosition, sourceRow: row),
                     new ChartPoint(item.SecondValue, item.YPosition, sourceRow: row)], color: ColorValue(DumbbellConnector)));
            }
        }

        void MarkerSeries(string id, string name, string color, IEnumerable<ChartPoint> points)
        {
            series.Add(new(id, name, ChartSeriesRole.Observation, ChartConnection.Disconnected, ChartMarker.Point, points,
                color: ColorValue(color)));
            if (options.Flag("legend")) legend.Add(new ChartLabel(id, name));
        }

        if (showEvents) MarkerSeries("observations", eventLabel, DumbbellEvent,
            events.Select(item => new ChartPoint(item.Value, item.YPosition, sourceRow: eventFirstRow + item.SourceIndex)));
        MarkerSeries("first", firstLabel, DumbbellFirst, categories.Select(item =>
            new ChartPoint(item.FirstValue, item.YPosition, sourceRow: firstRow + item.SourceIndex)));
        MarkerSeries("second", secondLabel, DumbbellSecond, categories.Select(item =>
            new ChartPoint(item.SecondValue, item.YPosition, sourceRow: firstRow + item.SourceIndex)));
        const string key = "dumbbell-plot";
        return new("plot-" + key, "plot-" + key, key, title, title, title, options.Local(
                "First and Second endpoints on each aligned category row, with optional independent observations.",
                "Prvá a druhá hodnota v každom zarovnanom riadku kategórie s voliteľnými nezávislými pozorovaniami."),
            ChartKind.XY, ChartAvailability.Available,
            new(ChartScale.Linear, axisTitle, minimum: axes.XMinimum, maximum: axes.XMaximum, majorUnit: axes.XMajorUnit),
            new(ChartScale.Linear, minimum: axes.YMinimum, maximum: axes.YMaximum, majorUnit: 1),
            series, showLegend: options.Flag("legend"), legend: legend);
    }

    private static int ColorValue(string rgb) => int.Parse(rgb.AsSpan(1), NumberStyles.HexNumber, CultureInfo.InvariantCulture);
}
