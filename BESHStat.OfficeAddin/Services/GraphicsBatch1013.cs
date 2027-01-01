using System.Globalization;
using BESHStatNG.Core;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

internal static partial class GraphicsBatch1013
{
    internal const int MaximumRows = 256;
    internal const int MaximumSceneRows = 8;
    private const int Measure = 0, Actual = 1, Target = 2, Boundaries = 3, Subtitle = 4,
        Direction = 5, Maximum = 6, Interval = 7;

    internal static GraphicsProfile Profile(string method) => new(
        "bullet-chart", "Bullet Chart", "Odrážkový graf",
        [
            new("measure", "Measure labels", "Názvy ukazovateľov", SingleColumn: true),
            new("actual", "Actual values", "Skutočné hodnoty", SingleColumn: true),
            new("target", "Target values", "Cieľové hodnoty", SingleColumn: true),
            new("bands", "Qualitative ranges (2–5 columns)", "Kvalitatívne pásma (2–5 stĺpcov)"),
            new("subtitle", "Subtitle or unit", "Podnadpis alebo jednotka", Optional: true, SingleColumn: true),
            new("direction", "Direction by measure", "Smer hodnotenia podľa ukazovateľa", Optional: true, SingleColumn: true),
            new("maximum", "Scale maximum by measure", "Maximum stupnice podľa ukazovateľa", Optional: true, SingleColumn: true),
            new("interval", "Major interval by measure", "Hlavný krok podľa ukazovateľa", Optional: true, SingleColumn: true)
        ],
        [
            new("direction", "Default direction", "Predvolený smer hodnotenia", "higher", "select",
                ["higher", "lower"], ["Higher is better", "Lower is better"], ["Vyššia hodnota je lepšia", "Nižšia hodnota je lepšia"]),
            new("omit", "Omit incomplete rows", "Vynechať neúplné riadky", "false", "check"),
            new("ticks", "Automatic tick intervals (3–20)", "Automatické intervaly stupnice (3–20)", "6"),
            new("measure-labels", "Show measure labels", "Zobraziť názvy ukazovateľov", "true", "check"),
            new("subtitles", "Show subtitles and units", "Zobraziť podnadpisy a jednotky", "true", "check"),
            new("scale-labels", "Show scale labels", "Zobraziť hodnoty stupnice", "true", "check"),
            new("tick-marks", "Show scale tick marks", "Zobraziť značky stupnice", "false", "check"),
            new("actual-labels", "Show actual values", "Zobraziť skutočné hodnoty", "false", "check"),
            new("target-labels", "Show target values", "Zobraziť cieľové hodnoty", "false", "check"),
            new("scale-format", "Scale number format", "Formát čísel stupnice", "", "text"),
            new("value-format", "Actual and target number format", "Formát skutočných a cieľových hodnôt", "", "text"),
            new("title", "Chart title", "Názov grafu", "", "text"),
            new("palette", "Band palette", "Paleta pásiem", "gray", "select",
                ["gray", "blue", "green", "warm"], ["Grayscale", "Blue", "Green", "Warm"], ["Sivá", "Modrá", "Zelená", "Teplá"]),
            new("band-outlines", "Outline qualitative bands", "Orámovať kvalitatívne pásma", "false", "check"),
            new("actual-outline", "Outline actual bars", "Orámovať pruhy skutočných hodnôt", "false", "check"),
            new("actual-height", "Actual bar height (%)", "Výška pruhu skutočnej hodnoty (%)", "36"),
            new("target-height", "Target marker height (%)", "Výška cieľovej značky (%)", "78"),
            new("target-width", "Target marker width", "Šírka cieľovej značky", "2.25")
        ],
        "This worksheet adapter needs a static picture to preserve the independent horizontal scales, qualitative bands, actual bars and target markers.",
        "Tento adaptér hárka používa statický obrázok na zachovanie samostatných vodorovných stupníc, kvalitatívnych pásiem, pruhov a cieľových značiek.");

    internal static GraphicsResult Run(string method, GraphicsInput input, GraphicsOptions options, CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        var profile = Profile(method);
        var ranges = input.Ranges;
        if (ranges.Length != profile.Ranges.Length || ranges[Measure] is not { } labels ||
            ranges[Actual] is null || ranges[Target] is null || ranges[Boundaries] is not { } boundaries ||
            boundaries.ColumnCount is < BulletChartCore.MinimumQualitativeRanges or > BulletChartCore.MaximumQualitativeRanges)
            return Fault("bullet.shape", options.Local("Select measure labels, actual values, targets, and 2–5 adjacent upper-boundary columns.",
                "Vyberte názvy ukazovateľov, skutočné a cieľové hodnoty a 2–5 susedných stĺpcov horných hraníc."));

        var skip = options.Headings ? 1 : 0;
        var count = labels.Rows.Count - skip;
        var firstRow = labels.StartRow + skip;
        if (count < 1)
            return Fault("bullet.no-data", options.Local("Select at least one measure row.", "Vyberte aspoň jeden riadok ukazovateľa."));
        if (count > MaximumRows)
            return Fault("bullet.report-limit", options.Local($"Select at most {MaximumRows} measure rows for the retained audit.",
                $"Pre kontrolnú tabuľku vyberte najviac {MaximumRows} riadkov ukazovateľov."));

        for (var role = 0; role < ranges.Length; role++)
        {
            if (ranges[role] is not { } range) continue;
            if (range.WorksheetId != labels.WorksheetId || range.WorksheetName != labels.WorksheetName ||
                range.WorkbookId != labels.WorkbookId || range.WorkbookName != labels.WorkbookName ||
                range.StartRow < 1 || range.StartColumn < 1 || range.StartRow != labels.StartRow || range.RowCount != labels.RowCount ||
                range.Rows.Count != labels.Rows.Count || (role != Boundaries && range.ColumnCount != 1) ||
                range.Rows.Any(row => row.Count != range.ColumnCount))
                return Fault("bullet.alignment", options.Local("All roles must cover the same physical rows on one worksheet.",
                    "Všetky rozsahy musia pokrývať rovnaké fyzické riadky na jednom hárku."));
        }

        var tickCount = options.Number("ticks", 6);
        if (!double.IsFinite(tickCount) || tickCount is < 3 or > 20 || tickCount != Math.Truncate(tickCount))
            return Fault("bullet.options", options.Local("Enter a whole number from 3 to 20 for automatic tick intervals.",
                "Pre automatické intervaly stupnice zadajte celé číslo od 3 do 20."));

        if (options.Number("actual-height", 36) is < 1 or > 100 || options.Number("target-height", 78) is < 1 or > 100 ||
            options.Number("target-width", 2.25) is < .5 or > 12)
            return Fault("bullet.appearance", options.Local("Enter bar and target heights from 1 to 100%, and a target width from 0.5 to 12.",
                "Zadajte výšku pruhu a značky od 1 do 100 % a šírku značky od 0,5 do 12."));
        var data = ReadInput(ranges, skip, count, boundaries.ColumnCount, token);
        var source = SourceTable(ranges, profile, options);
        var previousCulture = CultureInfo.CurrentCulture;
        CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(options.Culture == "sk" ? "sk-SK" : "en-US");
        try
        {
            if (data.Error is { } error)
            {
                return Fault("bullet.cell-error", options.Local("The input contains a worksheet error: ", "Vstup obsahuje chybu hárka: ") +
                    $"{error.Address} {error.Display}",
                    source, Audit(data, firstRow, profile, options, null, error.Index));
            }
            var coreOptions = new BulletChartOptions
            {
                DefaultDirection = options.Text("direction") == "lower" ? BulletChartDirection.LowerIsBetter : BulletChartDirection.HigherIsBetter,
                OmitIncompleteRows = options.Flag("omit"),
                TargetMajorTickCount = (int)tickCount
            };
            BulletChartResult prepared;
            try
            {
                prepared = Compute(data.Values, data.Bands, coreOptions);
            }
            catch (ArgumentException failure)
            {
                var invalid = FindInvalidRow(data, coreOptions, token);
                var failingRange = invalid.Error?.ParamName switch
                {
                    "actualValues" => Actual, "targetValues" => Target, "qualitativeRanges" => Boundaries,
                    "subtitles" => Subtitle, "directions" => Direction, "scaleMaximums" => Maximum,
                    "majorIntervals" => Interval, _ => Measure
                };
                var message = invalid.Error is null
                    ? options.Local("No complete measure remains after omitting incomplete rows.",
                        "Po vynechaní neúplných riadkov nezostal žiadny úplný ukazovateľ.")
                    : RowFault(invalid.Error, CellAddress(ranges[failingRange] ?? labels, firstRow + invalid.Index),
                        options);
                if (failure.ParamName == "requiredMaximum")
                    message = options.Local("The selected values cannot form a finite scale.", "Vybrané hodnoty nevytvoria konečnú stupnicu.");
                return Fault("bullet.invalid-row", message, source, Audit(data, firstRow, profile, options, null, invalid.Index));
            }

            var items = prepared.Items;
            var artifacts = new List<OutputArtifact> { source, Audit(data, firstRow, profile, options, items) };
            artifacts.AddRange(PreparedTables(items, firstRow, profile, options));
            if (prepared.OmittedItemCount > 0)
                artifacts.Add(new OutputDiagnosticArtifact("bullet-omitted", OutputDiagnosticSeverity.Warning, "bullet.omitted",
                    options.Local($"Omitted {prepared.OmittedItemCount} incomplete measure rows.",
                        $"Vynechané neúplné riadky ukazovateľov: {prepared.OmittedItemCount}.")));
            if (items.Length > MaximumSceneRows)
                return new(artifacts.ToArray(), null, Notice: options.Local(
                    $"The report retains every measure. Select at most {MaximumSceneRows} measures for one drawing.",
                    $"Výsledok uchováva všetky ukazovatele. Pre jeden graf vyberte najviac {MaximumSceneRows} ukazovateľov."));

            try
            {
                var scene = Draw(items, firstRow, profile, options, token);
                return new(artifacts.ToArray(), scene, Notice: scene is null ? options.Local(
                    "The selected captions, tick labels or spacing exceed the drawing area. Shorten labels or choose fewer visible scale labels.",
                    "Vybrané popisy, hodnoty stupnice alebo rozostupy presahujú plochu grafu. Skráťte popisy alebo zobrazte menej hodnôt stupnice.") : null);
            }
            catch (FormatException)
            {
                return Fault("bullet.number-format", options.Local("Enter a valid .NET number format, such as 0.##.",
                    "Zadajte platný formát čísla .NET, napríklad 0.##."), artifacts.ToArray());
            }
        }
        finally
        {
            CultureInfo.CurrentCulture = previousCulture;
        }
    }

    private static BulletChartResult Compute(object?[][] values, object?[,] bands, BulletChartOptions options) =>
        BulletChartCore.Compute(values[Measure], values[Actual], values[Target], bands,
            values[Subtitle], values[Maximum], values[Interval], values[Direction], options);

    private sealed record CellError(int Index, string Address, string Display);
    private sealed record BulletInput(object?[][] Values, object?[,] Bands, object?[][] Audit, CellError? Error);

    private static BulletInput ReadInput(SpreadsheetRangeData?[] ranges, int skip, int count,
        int boundaryCount, CancellationToken token)
    {
        var values = Enumerable.Range(0, ranges.Length).Select(_ => new object?[count]).ToArray();
        var bands = new object?[count, boundaryCount];
        var audit = new object?[count][];
        CellError? error = null;
        for (var i = 0; i < count; i++)
        {
            token.ThrowIfCancellationRequested();
            var sourceIndex = i + skip;
            var raw = new List<object?>(ranges.Length - 1 + boundaryCount);
            for (var role = 0; role < ranges.Length; role++)
            {
                var range = ranges[role];
                var width = role == Boundaries ? boundaryCount : 1;
                for (var column = 0; column < width; column++)
                {
                    var cell = range?.Rows[sourceIndex][column];
                    var value = CellValue(cell);
                    if (cell?.Kind == SpreadsheetCellKind.CellError && error is null)
                        error = new(i, CellAddress(range!, range!.StartRow + sourceIndex, column), (string)value!);
                    raw.Add(value);
                    if (role == Boundaries) bands[i, column] = value;
                    else values[role][i] = value;
                }
            }
            audit[i] = raw.ToArray();
        }
        return new(values, bands, audit, error);
    }

    private static object? CellValue(SpreadsheetCellValue? cell) => cell?.Kind switch
    {
        SpreadsheetCellKind.Number when double.IsFinite(cell.NumberValue) => cell.NumberValue,
        SpreadsheetCellKind.Number => cell.NumberValue.ToString("R", CultureInfo.InvariantCulture),
        SpreadsheetCellKind.Text => cell.TextValue,
        SpreadsheetCellKind.Bool => cell.BooleanValue,
        SpreadsheetCellKind.CellError => string.IsNullOrEmpty(cell.NativeErrorCode) ? cell.TextValue : $"{cell.TextValue} [{cell.NativeErrorCode}]",
        _ => null
    };

    private static string CellAddress(SpreadsheetRangeData range, int row, int columnOffset = 0) =>
        $"{range.WorksheetName}!{SpreadsheetRangeAddress.ColumnLetters(range.StartColumn + columnOffset)}{row}";

    // Locate the physical failing row with the same Core validator. This runs only after a failure.
    private static (int Index, ArgumentException? Error) FindInvalidRow(BulletInput data,
        BulletChartOptions options, CancellationToken token)
    {
        var width = data.Bands.GetLength(1);
        for (var i = 0; i < data.Audit.Length; i++)
        {
            token.ThrowIfCancellationRequested();
            var rowBands = new object?[1, width];
            for (var column = 0; column < width; column++) rowBands[0, column] = data.Bands[i, column];
            try
            {
                Compute(data.Values.Select(values => new[] { values[i] }).ToArray(), rowBands, options);
            }
            catch (ArgumentException ex) when (options.OmitIncompleteRows && ex.ParamName == "measureLabels")
            {
                // In a one-row calculation, this is Core's no-usable-rows outcome.
            }
            catch (ArgumentException ex) { return (i, ex); }
        }
        return (-1, null);
    }

    private static string RowFault(ArgumentException error, string address, GraphicsOptions options)
    {
        var message = error.ParamName switch
        {
            "actualValues" or "targetValues" => options.Local("Use a finite nonnegative actual or target value.",
                "Použite konečnú nezápornú skutočnú alebo cieľovú hodnotu."),
            "qualitativeRanges" => options.Local("Enter strictly increasing positive upper boundaries. Blank cells may only trail the sequence.",
                "Zadajte prísne rastúce kladné horné hranice. Prázdne bunky môžu byť len na konci postupnosti."),
            "directions" => options.Local("Use Higher is better, Lower is better, a Boolean, or 0/1 for direction.",
                "Pre smer zadajte Higher is better, Lower is better, logickú hodnotu alebo 0/1."),
            "scaleMaximums" => options.Local("Enter a positive maximum at least as large as the actual value, target, and final boundary.",
                "Zadajte kladné maximum, ktoré dosahuje aspoň skutočnú hodnotu, cieľ aj poslednú hranicu."),
            "majorIntervals" => options.Local("Enter a positive major interval that yields at most 50 scale ticks.",
                "Zadajte kladný hlavný krok, ktorý vytvorí najviac 50 značiek stupnice."),
            "requiredMaximum" or "interval" => options.Local("The selected values cannot form a finite scale.",
                "Vybrané hodnoty nevytvoria konečnú stupnicu."),
            _ => options.Local("Complete the measure label, actual value, target, and at least two boundaries.",
                "Doplňte názov ukazovateľa, skutočnú hodnotu, cieľ a aspoň dve hranice.")
        };
        return $"{address}. {message}";
    }

    private static GraphicsResult Fault(string code, string message, params OutputArtifact[] artifacts) =>
        new([new OutputDiagnosticArtifact("bullet-fault", OutputDiagnosticSeverity.Fault, code, message), .. artifacts], null);

    private static OutputTableArtifact SourceTable(SpreadsheetRangeData?[] ranges, GraphicsProfile profile, GraphicsOptions options) =>
        GraphicsData.Table("bullet-source", options.Local("Source ranges", "Zdrojové rozsahy"),
            [options.Local("Role", "Úloha"), options.Local("Workbook", "Zošit"), options.Local("Worksheet", "Hárok"),
             options.Local("Address", "Adresa"), options.Local("Column", "Stĺpec"), options.Local("Heading", "Názov stĺpca"),
             options.Local("Workbook ID", "ID zošita"), options.Local("Worksheet ID", "ID hárka")],
            ranges.SelectMany((range, role) =>
            {
                if (range is null) return Enumerable.Empty<object?[]>();
                var label = options.Local(profile.Ranges[role].English, profile.Ranges[role].Slovak);
                return Enumerable.Range(0, range.ColumnCount).Select(column => new object?[]
                {
                    label, range.WorkbookName, range.WorksheetName, range.Address,
                    SpreadsheetRangeAddress.ColumnLetters(range.StartColumn + column),
                    options.Headings ? CellValue(range.Rows[0][column]) : null, range.WorkbookId, range.WorksheetId
                });
            }));
    private static OutputTableArtifact Audit(BulletInput data, int firstRow, GraphicsProfile profile,
        GraphicsOptions options, BulletChartItem[]? retained, int invalid = -1)
    {
        var admitted = retained?.Select(item => item.SourceIndex).ToHashSet();
        var headers = new List<string> { options.Local("Worksheet row", "Riadok hárka"), options.Local("Status", "Stav") };
        for (var role = 0; role < profile.Ranges.Length; role++)
        {
            if (role == Boundaries)
            {
                for (var column = 1; column <= data.Bands.GetLength(1); column++)
                    headers.Add(options.Local($"Upper boundary {column}", $"Horná hranica {column}"));
            }
            else headers.Add(options.Local(profile.Ranges[role].English, profile.Ranges[role].Slovak));
        }

        return GraphicsData.Table("bullet-audit", options.Local("Measure row audit", "Kontrola riadkov ukazovateľov"),
            headers.ToArray(), data.Audit.Select((input, i) =>
            {
                var status = i == invalid ? options.Local("Invalid", "Neplatný") : admitted is null
                    ? options.Local("Not calculated", "Nevypočítaný") : admitted.Contains(i)
                    ? options.Local("Admitted", "Zahrnutý") : options.Local("Omitted: incomplete", "Vynechaný: neúplný");
                return (object?[])[firstRow + i, status, .. input];
            }));
    }

    private static IEnumerable<OutputArtifact> PreparedTables(BulletChartItem[] items, int firstRow,
        GraphicsProfile profile, GraphicsOptions options)
    {
        string L(string english, string slovak) => options.Local(english, slovak);
        yield return GraphicsData.Table("bullet-measures", L("Prepared measures", "Pripravené ukazovatele"),
            [L("Worksheet row", "Riadok hárka"), L("Measure", "Ukazovateľ"), L("Subtitle or unit", "Podnadpis alebo jednotka"),
             L("Actual", "Skutočnosť"), L("Target", "Cieľ"), L("Direction", "Smer"), L("Scale minimum", "Minimum stupnice"),
             L("Scale maximum", "Maximum stupnice"), L("Major interval", "Hlavný krok"), L("Last boundary", "Posledná hranica"),
             L("Automatic maximum", "Automatické maximum"), L("Automatic interval", "Automatický krok"),
             L("Actual fraction", "Podiel skutočnej hodnoty"), L("Target fraction", "Podiel cieľa")],
            items.Select(item => new object?[] { firstRow + item.SourceIndex, item.MeasureLabel, item.Subtitle, item.ActualValue,
                item.TargetValue, item.HigherIsBetter ? L("Higher is better", "Vyššia hodnota je lepšia") : L("Lower is better", "Nižšia hodnota je lepšia"),
                item.ScaleMinimum, item.ScaleMaximum, item.MajorInterval, item.QualitativeMaximum,
                item.ScaleMaximumWasAutomatic, item.MajorIntervalWasAutomatic, item.ActualNormalized, item.TargetNormalized }));
        yield return GraphicsData.Table("bullet-bands", L("Qualitative bands", "Kvalitatívne pásma"),
            [L("Worksheet row", "Riadok hárka"), L("Band", "Pásmo"), L("Lower bound", "Dolná hranica"),
             L("Plotted upper bound", "Vykreslená horná hranica"), L("Start fraction", "Podiel začiatku"),
             L("End fraction", "Podiel konca"), L("Desirability rank", "Poradie výhodnosti"), L("Extended", "Rozšírené")],
            items.SelectMany(item => item.Bands.Select(band => new object?[] { firstRow + item.SourceIndex, band.BandIndex + 1,
                band.LowerBound, band.UpperBound, band.NormalizedStart, band.NormalizedEnd, band.DesirabilityRank + 1, band.IsExtendedFinalBand })));
        yield return GraphicsData.Table("bullet-ticks", L("Scale ticks", "Značky stupnice"),
            [L("Worksheet row", "Riadok hárka"), L("Scale tick", "Značka stupnice")],
            items.SelectMany(item => item.ScaleTicks.Select(tick => new object?[] { firstRow + item.SourceIndex, tick })));
        yield return GraphicsData.Table("bullet-options", L("Effective options", "Použité nastavenia"),
            [L("Option", "Nastavenie"), L("Value", "Hodnota")],
            new[] { new object?[] { L("First row has headings", "Prvý riadok obsahuje názvy"), options.Headings } }.Concat(
                profile.Settings.Select(setting => new object?[] { L(setting.English, setting.Slovak),
                    string.IsNullOrEmpty(options.Text(setting.Key)) ? setting.Default : options.Text(setting.Key) })));
    }
}
