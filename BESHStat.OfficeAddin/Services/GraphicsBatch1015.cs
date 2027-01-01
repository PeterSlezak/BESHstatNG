using System.Globalization;
using BESHStatNG.Core;
using BESHStatNG.Excel.Common;
using BESHStatNG.Excel.Common.ChartPreparation;

namespace BESHStat.OfficeAddin.Services;

internal static class GraphicsBatch1015
{
    internal const int MaximumObservations = 6000, MaximumDrawingSeries = 10;
    private static readonly string[] Colors =
        ["#1f77b4", "#ff7f0e", "#2ca02c", "#d62728", "#9467bd", "#8c564b", "#e377c2", "#7f7f7f", "#bcbd22", "#17becf"];
    private const string Ink = "#333333";
    private const int Width = 720, Height = 440;

    internal static GraphicsProfile Profile(string method) => new(
        "kite-chart", "Kite Chart", "Graf typu kite",
        [new("data", "Ordered data rectangle", "Usporiadaná obdĺžniková oblasť údajov")],
        [
            new("position-column", "First column contains position labels", "Prvý stĺpec obsahuje označenia polôh",
                "headings", "select", ["headings", "yes", "no"], ["Use with headings", "Yes", "No"], ["Spolu s hlavičkou", "Áno", "Nie"]),
            new("series-labels", "Show direct series labels", "Zobraziť priame popisy radov", "true", "check"),
            new("position-labels", "Show position labels", "Zobraziť popisy polôh", "true", "check"),
            new("center-lines", "Show lane centerlines", "Zobraziť stredové čiary radov", "true", "check"),
            new("outline", "Outline profiles", "Orámovať profily", "true", "check"),
            new("gridlines", "Show vertical gridlines", "Zobraziť zvislú mriežku", "false", "check"),
            new("title", "Chart title", "Názov grafu", "", "text")
        ],
        "This worksheet adapter needs a static picture to preserve the filled symmetric regions, gaps, centerlines and direct series labels.",
        "Tento adaptér hárka používa statický obrázok na zachovanie súmerných vyplnených plôch, medzier, stredových čiar a popisov radov.");

    private sealed record Source(SpreadsheetRangeData Range, int RowOffset, int ColumnOffset, int Rows, int Columns,
        object?[] RawPositions, object[] Positions, object?[] RawNames, string[] Names, string Axis, double[,] Values, string? FirstInvalid);
    private sealed record Lane(KiteChartSeries Series, double[] Widths, double[] Upper, double[] Lower, string Caption, string Color);

    internal static GraphicsResult Run(string method, GraphicsInput input, GraphicsOptions options, CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        var columnLabels = options.Text("position-column") is "yes" ||
            (options.Text("position-column") != "no" && options.Headings);
        var rowOffset = options.Headings ? 1 : 0;
        var columnOffset = columnLabels ? 1 : 0;
        if (input.Ranges is not [SpreadsheetRangeData range] || range.StartRow < 1 || range.StartColumn < 1 ||
            range.RowCount - rowOffset < 2 || range.ColumnCount - columnOffset < 1 || range.Rows.Count != range.RowCount)
            return Fault("kite.shape", options.Local("Select one rectangle with at least two positions and one data series.",
                "Vyberte jednu obdĺžnikovú oblasť s aspoň dvoma polohami a jedným radom údajov."));
        var rows = range.RowCount - rowOffset;
        var columns = range.ColumnCount - columnOffset;
        if ((long)rows * columns > MaximumObservations)
            return Fault("kite.report-limit", options.Local($"Select at most {MaximumObservations} data cells for the retained audit.",
                $"Pre kontrolnú tabuľku vyberte najviac {MaximumObservations} údajových buniek."));
        if (range.Rows.Any(row => row.Count != range.ColumnCount))
            return Fault("kite.shape", options.Local("Every selected row must have the same number of columns.",
                "Každý vybraný riadok musí mať rovnaký počet stĺpcov."));

        var culture = CultureInfo.GetCultureInfo(options.Culture == "sk" ? "sk-SK" : "en-US");
        var source = Read(range, rowOffset, columnOffset, rows, columns, culture, options, token);
        if (source.FirstInvalid is { } invalid)
            return Fault("kite.invalid-value", options.Local("Use finite nonnegative numbers for kite widths.",
                "Pre šírky profilov použite konečné nezáporné čísla.") + " " + invalid, Audit(source, null, options, token));

        KiteChartResult result;
        try
        {
            result = KiteChartCore.Compute(source.Values, source.Names, source.Positions, new KiteChartOptions
            {
                ScaleMode = KiteScaleMode.CommonMaximum, ValueTransform = KiteValueTransform.Linear,
                MissingValueMode = KiteMissingValueMode.Gap, AddZeroEndpoints = true
            });
        }
        catch (ArgumentException)
        {
            return Fault("kite.no-positive-values", options.Local("A kite chart requires at least one finite positive observation.",
                "Graf typu kite vyžaduje aspoň jednu konečnú kladnú hodnotu."), Audit(source, null, options, token));
        }

        var positionCaptions = DisplayLabels(source.Positions, culture);
        var seriesCaptions = TypedGroupCaptions.Resolve(source.Names, source.RawNames.Zip(source.Names,
            (raw, name) => raw is double ? raw : name).ToArray(), culture);
        var lanes = result.Series.Select((series, index) => new Lane(series, series.HalfWidths, series.UpperBoundary,
            series.LowerBoundary, seriesCaptions[index], Colors[index % Colors.Length])).ToArray();
        var artifacts = new OutputArtifact[]
        {
            Summary(source, result, options), Positions(source, positionCaptions, options),
            SeriesTable(source, lanes, options), Audit(source, lanes, options, token), Endpoints(lanes, result.PlottedCategoryCount, options)
        };

        if (lanes.Length > MaximumDrawingSeries)
            return new(artifacts, null, Notice: options.Local($"The table retains every series. Select at most {MaximumDrawingSeries} series for one drawing.",
                $"Tabuľka uchováva všetky rady. Pre jeden graf vyberte najviac {MaximumDrawingSeries} radov."));
        var scene = Draw(source, result, lanes, positionCaptions, Profile(method), options, token);
        return new(artifacts, scene, Notice: scene is null ? options.Local(
            "The category or series labels do not fit. Select fewer positions or hide crowded labels; the audit keeps all positions.",
            "Popisy polôh alebo radov sa nezmestia. Vyberte menej polôh alebo skryte preplnené popisy. Kontrola zachová všetky polohy.") : null);
    }

    private static Source Read(SpreadsheetRangeData range, int rowOffset, int columnOffset, int rows, int columns,
        CultureInfo culture, GraphicsOptions options, CancellationToken token)
    {
        var policy = new SpreadsheetCellPolicyOptions
        {
            NumericText = SpreadsheetNumericTextPolicy.ExplicitCulture, NumericCultureName = culture.Name,
            MissingText = SpreadsheetMissingTextPolicy.BlankOrWhitespaceText, Errors = SpreadsheetErrorPolicy.TreatAsMissing
        };
        var rawPositions = new object?[rows];
        var positions = new object[rows];
        var rawNames = new object?[columns];
        var names = new string[columns];
        for (var column = 0; column < columns; column++)
        {
            rawNames[column] = rowOffset == 0 ? null : GraphicsData.Value(range.Rows[0][column + columnOffset]);
            var caption = Caption(rawNames[column], culture);
            names[column] = caption.Length == 0 ? options.Local($"Series {column + 1}", $"Rad {column + 1}") : caption.Trim();
        }

        var axis = rowOffset > 0 && columnOffset > 0 ? Caption(GraphicsData.Value(range.Rows[0][0]), culture).Trim() : "";
        if (axis.Length == 0) axis = options.Local("Position", "Poloha");
        var values = new double[rows, columns];
        string? invalid = null;
        for (var row = 0; row < rows; row++)
        {
            token.ThrowIfCancellationRequested();
            var sourceRow = range.Rows[row + rowOffset];
            if (columnOffset > 0) rawPositions[row] = GraphicsData.Value(sourceRow[0]);
            positions[row] = rawPositions[row] switch
            {
                null => columnOffset == 0 ? row + 1d : options.Local($"Position {row + 1}", $"Poloha {row + 1}"),
                string text when string.IsNullOrWhiteSpace(text) => options.Local($"Position {row + 1}", $"Poloha {row + 1}"),
                { } value => value
            };
            for (var column = 0; column < columns; column++)
            {
                var cell = sourceRow[column + columnOffset];
                var value = cell.Kind == SpreadsheetCellKind.Number ? cell.NumberValue : ReadNumeric(cell, policy);
                if (double.IsInfinity(value) || value < 0 || (double.IsNaN(value) && cell.Kind == SpreadsheetCellKind.Number))
                    invalid ??= CellAddress(range, row + rowOffset, column + columnOffset);
                values[row, column] = value;
            }
        }

        return new(range, rowOffset, columnOffset, rows, columns, rawPositions, positions, rawNames, names, axis, values, invalid);
    }

    private static double ReadNumeric(SpreadsheetCellValue cell, SpreadsheetCellPolicyOptions policy)
    {
        var evaluated = SpreadsheetCellValuePolicy.Evaluate(cell, policy);
        return evaluated.HasNumericValue && !evaluated.IsMissing ? evaluated.NumericValue : double.NaN;
    }

    private static string[] DisplayLabels(object[] positions, CultureInfo culture)
    {
        // Repeated positions keep their text. Distinct typed values that share a visible label are disambiguated.
        var identities = positions.Distinct().ToArray();
        var captions = TypedGroupCaptions.Resolve(identities.Select(value => Caption(value, culture)).ToArray(),
            identities.Select(value => value is double ? value : Caption(value, culture)).ToArray(), culture);
        var mapping = identities.Select((value, index) => (value, label: captions[index]))
            .ToDictionary(item => item.value, item => item.label);
        return positions.Select(position => mapping[position]).ToArray();
    }

    private static string Caption(object? value, CultureInfo culture) => Convert.ToString(value, culture) ?? "";

    private static string CellAddress(SpreadsheetRangeData range, int row, int column) =>
        $"{range.WorksheetName}!{SpreadsheetRangeAddress.ColumnLetters(range.StartColumn + column)}{range.StartRow + row}";

    private static GraphicsResult Fault(string code, string message, params OutputArtifact[] artifacts) =>
        new([new OutputDiagnosticArtifact("kite-fault", OutputDiagnosticSeverity.Fault, code, message), .. artifacts], null);

    private static OutputTableArtifact Summary(Source source, KiteChartResult result, GraphicsOptions options)
    {
        string L(string english, string slovak) => options.Local(english, slovak);
        object?[][] rows =
        [
            [L("Workbook", "Zošit"), source.Range.WorkbookName], [L("Workbook ID", "ID zošita"), source.Range.WorkbookId],
            [L("Worksheet", "Hárok"), source.Range.WorksheetName], [L("Worksheet ID", "ID hárka"), source.Range.WorksheetId],
            [L("Selected range", "Vybraná oblasť"), source.Range.Address], [L("Category axis title", "Názov osi polôh"), source.Axis],
            [L("First row has headings", "Prvý riadok obsahuje názvy"), source.RowOffset == 1],
            [L("First column has positions", "Prvý stĺpec obsahuje polohy"), source.ColumnOffset == 1],
            [L("Source positions", "Zdrojové polohy"), result.SourceCategoryCount],
            [L("Source observations", "Zdrojové pozorovania"), result.SourceObservationCount],
            [L("Admitted observations", "Zahrnuté pozorovania"), result.ValidObservationCount],
            [L("Missing observations", "Chýbajúce pozorovania"), result.MissingObservationCount],
            [L("Drawn positions including endpoints", "Vykreslené polohy s koncami"), result.PlottedCategoryCount],
            [L("Common maximum", "Spoločné maximum"), result.GlobalSourceMaximum],
            [L("Maximum half-width", "Maximálna polovica šírky"), result.MaximumHalfWidth],
            [L("Lane spacing", "Rozstup radov"), result.Options.LaneSpacing],
            [L("Drawing axis minimum", "Dolná hranica osi grafu"), result.AxisMinimum],
            [L("Drawing axis maximum", "Horná hranica osi grafu"), result.AxisMaximum],
            [L("Value transformation", "Transformácia hodnôt"), L("Linear", "Lineárna")],
            [L("Missing value treatment", "Spracovanie chýbajúcich hodnôt"), L("Gap", "Medzera")]
        ];
        return GraphicsData.Table("kite-summary", L("Kite summary", "Súhrn diagramu"),
            [L("Property", "Vlastnosť"), L("Value", "Hodnota")], rows.Concat(Profile(AnalysisIds.KiteChart).Settings
                .Select(setting => new object?[] { L(setting.English, setting.Slovak), options.Text(setting.Key) })));
    }

    private static OutputTableArtifact Positions(Source source, string[] captions, GraphicsOptions options) =>
        GraphicsData.Table("kite-positions", options.Local("Ordered positions", "Usporiadané polohy"),
            [options.Local("Worksheet row", "Riadok hárka"), options.Local("Selected label", "Vybrané označenie"),
             options.Local("Effective label", "Použité označenie"), options.Local("Display caption", "Zobrazený popis")],
            Enumerable.Range(0, source.Rows).Select(row => new object?[] { source.Range.StartRow + source.RowOffset + row,
                source.RawPositions[row], source.Positions[row], captions[row] }));

    private static OutputTableArtifact SeriesTable(Source source, Lane[] lanes, GraphicsOptions options) =>
        GraphicsData.Table("kite-series", options.Local("Series and scale", "Rady a stupnica"),
            [options.Local("Worksheet column", "Stĺpec hárka"), options.Local("Selected heading", "Vybraný názov"),
             options.Local("Display caption", "Zobrazený popis"), options.Local("Centerline", "Stredová čiara"),
             options.Local("Series maximum", "Maximum radu"), options.Local("Admitted", "Zahrnuté"),
             options.Local("Missing", "Chýbajúce"), options.Local("Color", "Farba")],
            lanes.Select((lane, column) => new object?[] { SpreadsheetRangeAddress.ColumnLetters(source.Range.StartColumn +
                source.ColumnOffset + column), source.RawNames[column], lane.Caption, lane.Series.CenterLine, lane.Series.SourceMaximum,
                lane.Series.ValidObservationCount, lane.Series.MissingObservationCount, lane.Color }));

    private static OutputTableArtifact Audit(Source source, Lane[]? lanes, GraphicsOptions options, CancellationToken token)
    {
        string L(string english, string slovak) => options.Local(english, slovak);
        IEnumerable<object?[]> Rows()
        {
            for (var row = 0; row < source.Rows; row++)
            {
                token.ThrowIfCancellationRequested();
                for (var column = 0; column < source.Columns; column++)
                {
                    var value = source.Values[row, column];
                    var cell = source.Range.Rows[row + source.RowOffset][column + source.ColumnOffset];
                    var slot = row + 1;
                    var lane = lanes?[column];
                    var status = cell.Kind switch
                    {
                        SpreadsheetCellKind.CellError => L("Gap: worksheet error", "Medzera: chyba hárka"),
                        SpreadsheetCellKind.Blank => L("Gap: blank", "Medzera: prázdna bunka"),
                        SpreadsheetCellKind.Number when !double.IsFinite(value) => L("Invalid: nonfinite", "Neplatné: nekonečné alebo NaN"),
                        _ when value < 0 => L("Invalid: negative", "Neplatné: záporné"),
                        _ when !double.IsFinite(value) => L("Gap: nonnumeric", "Medzera: nečíselná hodnota"),
                        _ when lanes is null => L("Not calculated", "Nevypočítané"),
                        _ => L("Admitted", "Zahrnuté")
                    };
                    yield return [source.Range.StartRow + source.RowOffset + row,
                        SpreadsheetRangeAddress.ColumnLetters(source.Range.StartColumn + source.ColumnOffset + column),
                        source.Positions[row], GraphicsData.Value(cell), Finite(value), status,
                        lane is null ? null : Finite(lane.Widths[slot]), lane is null ? null : Finite(lane.Upper[slot]),
                        lane is null ? null : Finite(lane.Lower[slot])];
                }
            }
        }

        return GraphicsData.Table("kite-audit", L("Observation audit", "Kontrola pozorovaní"),
            [L("Worksheet row", "Riadok hárka"), L("Worksheet column", "Stĺpec hárka"), L("Position", "Poloha"),
             L("Original value", "Pôvodná hodnota"), L("Numeric value", "Číselná hodnota"), L("Status", "Stav"),
             L("Half-width", "Polovica šírky"), L("Upper boundary", "Horná hranica"), L("Lower boundary", "Dolná hranica")], Rows());
    }

    private static OutputTableArtifact Endpoints(Lane[] lanes, int plottedCount, GraphicsOptions options) =>
        GraphicsData.Table("kite-endpoints", options.Local("Synthetic closing positions", "Umelé koncové polohy"),
            [options.Local("Series", "Rad"), options.Local("Plot position", "Poloha grafu"),
             options.Local("Upper boundary", "Horná hranica"), options.Local("Lower boundary", "Dolná hranica"),
             options.Local("Half-width", "Polovica šírky")],
            lanes.SelectMany(lane => new[] { 0, plottedCount - 1 }.Select(index => new object?[]
                { lane.Caption, index + 1, lane.Upper[index], lane.Lower[index], lane.Widths[index] })));

    private static double? Finite(double value) => double.IsFinite(value) ? value : null;

    private static GraphicsScene? Draw(Source source, KiteChartResult result, Lane[] lanes, string[] positions,
        GraphicsProfile profile, GraphicsOptions options, CancellationToken token)
    {
        const int font = 11, lineHeight = 14, maxLaneLabel = 178;
        const double right = Width - 18, top = 40, bottom = 376;
        var title = options.Text("title").Trim();
        if (title.Length == 0) title = options.Local(profile.English, profile.Slovak);
        var titleBlock = PortableChartLabelText.Measure(title, 16, 20, token, Width - 24);
        var axisBlock = PortableChartLabelText.Measure(source.Axis, 12, 16, token, Width - 24);
        if (titleBlock.Lines.Count != 1 || titleBlock.Width > Width - 24 ||
            axisBlock.Lines.Count != 1 || axisBlock.Width > Width - 24) return null;

        var showLanes = options.Flag("series-labels");
        var showPositions = options.Flag("position-labels");
        var labels = showLanes ? lanes.Select(lane => PortableChartLabelText.Measure(lane.Caption, font, lineHeight, token,
            maxLaneLabel)).ToArray() : [];
        var left = showLanes ? Math.Max(58, labels.Max(block => block.Width) + 22) : 26;
        if (labels.Any(block => block.Width > maxLaneLabel || block.Height > (bottom - top) / (lanes.Length + 1) - 4))
            return null;

        var step = (right - left) / (result.PlottedCategoryCount - 1);
        var positionWidth = Math.Max(4, (int)Math.Floor(step - 5));
        var categories = showPositions ? positions.Select(label => PortableChartLabelText.Measure(label, font, lineHeight, token,
            positionWidth)).ToArray() : [];
        if (categories.Any(block => block.Width > positionWidth || block.Lines.Count > 2)) return null;

        double X(int slot) => left + slot * step;
        double Y(double value) => bottom - (bottom - top) * ((value - result.AxisMinimum) / (result.AxisMaximum - result.AxisMinimum));
        List<GraphicsMark> marks = [Text((Width - titleBlock.Width) / 2, 26, title, 16, 0, "kite-title")];
        if (options.Flag("gridlines"))
            for (var i = 1; i < result.PlottedCategoryCount - 1; i++)
                marks.Add(new("line", [X(i), top, X(i), bottom], Stroke: "#e6e6e6", Size: .65, Role: "kite-gridline"));
        marks.Add(new("path", [left, top, left, bottom, right, bottom], Stroke: Ink, Size: .85, Role: "kite-axes"));

        for (var i = 0; i < categories.Length; i++)
        {
            token.ThrowIfCancellationRequested();
            var row = source.Range.StartRow + source.RowOffset + i;
            var position = categories[i];
            for (var line = 0; line < position.Lines.Count; line++)
                marks.Add(Text(X(i + 1) - position.Width / 2, bottom + 17 + line * lineHeight,
                    position.Lines[line], font, row, "kite-position"));
        }
        var axisLeft = Math.Clamp((left + right - axisBlock.Width) / 2, 12, Width - 12 - axisBlock.Width);
        marks.Add(Text(axisLeft, Height - 13, source.Axis, 12, 0, "kite-axis-title"));

        foreach (var lane in lanes)
        {
            token.ThrowIfCancellationRequested();
            var index = lane.Series.SourceIndex;
            var role = $"kite-band-{index + 1}";
            var outline = options.Flag("outline") ? Ink : "none";
            for (var first = 0; first < lane.Upper.Length;)
            {
                if (!double.IsFinite(lane.Upper[first])) { first++; continue; }
                var end = first + 1;
                while (end < lane.Upper.Length && double.IsFinite(lane.Upper[end])) end++;
                var row = first == 0 || first > source.Rows ? 0 : source.Range.StartRow + source.RowOffset + first - 1;
                if (end == first + 1)
                    marks.Add(new("line", [X(first), Y(lane.Upper[first]), X(first), Y(lane.Lower[first])],
                        Stroke: lane.Color, Row: row, Role: role));
                else
                {
                    var coordinates = new double[(end - first) * 4];
                    var next = 0;
                    for (var i = first; i < end; i++) { coordinates[next++] = X(i); coordinates[next++] = Y(lane.Upper[i]); }
                    for (var i = end - 1; i >= first; i--) { coordinates[next++] = X(i); coordinates[next++] = Y(lane.Lower[i]); }
                    marks.Add(new("polygon", coordinates, Stroke: outline, Fill: lane.Color, Size: .9, Row: row, Role: role));
                }
                first = end;
            }

            var center = Y(lane.Series.CenterLine);
            if (options.Flag("center-lines"))
                marks.Add(new("line", [left, center, right, center], Stroke: "#777777", Size: .7, Role: $"kite-center-{index + 1}"));
            if (showLanes)
            {
                var label = labels[index];
                var labelTop = center - label.Height / 2d;
                for (var line = 0; line < label.Lines.Count; line++)
                    marks.Add(Text(left - label.Width - 9, labelTop + font + line * lineHeight, label.Lines[line],
                        font, 0, $"kite-series-{index + 1}"));
            }
        }

        return new(Width, Height, marks.ToArray());
    }

    private static GraphicsMark Text(double x, double y, string value, int font, int row, string role) =>
        new("text", [x, y], value, Stroke: "none", Fill: Ink, Size: font, Row: row, Role: role);
}
