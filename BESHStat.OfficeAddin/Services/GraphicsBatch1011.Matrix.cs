using BESHStatNG.Core;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

internal static partial class GraphicsBatch1011
{
    internal const int MatrixMaximumVariables = 9;
    internal const int MatrixMaximumMarks = 10_000;
    private const int MatrixMaximumRows = 6_000;
    private const double MatrixMargin = .1;
    private const int MatrixPanelSize = 128, MatrixPadding = 12;

    private static GraphicsResult RunMatrix(GraphicsInput input, GraphicsOptions options, CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        var range = input.Ranges[0]!;
        var variableCount = range.ColumnCount;
        var skip = options.Headings ? 1 : 0;
        var candidates = range.Rows.Count - skip;
        var reports = new List<OutputArtifact>();
        if (variableCount is < 1 or > MatrixMaximumVariables || candidates > MatrixMaximumRows)
        {
            var message = options.Local("Select one to nine variable columns and up to 6,000 data rows.",
                "Vyberte jeden až deväť stĺpcov premenných a najviac 6 000 dátových riadkov.");
            return new([Problem("matrix-input-limit", "scatter-matrix.input-limit", message)], null, Notice: message);
        }

        var columns = Enumerable.Range(0, variableCount).Select(j =>
            SpreadsheetRangeAddress.ColumnLetters(range.StartColumn + j)).ToArray();
        var names = columns.Select((column, j) => Header(range, j, options, column)).ToArray();
        var duplicateNames = names.GroupBy(name => name, StringComparer.Ordinal).Where(group => group.Count() > 1)
            .Select(group => group.Key).ToHashSet(StringComparer.Ordinal);
        var displayNames = names.Select((name, j) => duplicateNames.Contains(name) ? $"{name} [{columns[j]}]" : name).ToArray();

        // Admission happens once across the selected rectangle. The worksheet audit includes the
        // physical row and all cells, even when one cell excludes all panels for that record.
        var admitted = new List<int>(Math.Max(0, candidates));
        var minima = Enumerable.Repeat(double.PositiveInfinity, variableCount).ToArray();
        var maxima = Enumerable.Repeat(double.NegativeInfinity, variableCount).ToArray();
        var audit = new List<object?[]>(Math.Max(0, candidates));
        for (var i = skip; i < range.Rows.Count; ++i)
        {
            token.ThrowIfCancellationRequested();
            var cells = range.Rows[i];
            var reasons = new List<string>();
            var row = range.StartRow + i;
            for (var j = 0; j < variableCount; ++j)
                if (!double.IsFinite(GraphicsData.Number(cells[j])))
                    reasons.Add(CellReason(range, j, i, options));
            var complete = reasons.Count == 0;
            if (complete)
            {
                admitted.Add(i);
                for (var j = 0; j < variableCount; ++j)
                {
                    var value = GraphicsData.Number(cells[j]);
                    minima[j] = Math.Min(minima[j], value);
                    maxima[j] = Math.Max(maxima[j], value);
                }
            }

            audit.Add([row, complete, .. cells.Select(AuditedValue), string.Join(" / ", reasons)]);
        }

        reports.Add(GraphicsData.Table("matrix-rows", options.Local("Worksheet records", "Záznamy hárka"),
            [options.Local("Source row", "Zdrojový riadok"), options.Local("Admitted", "Zahrnutý"), .. displayNames,
             options.Local("Exclusion reason", "Dôvod vylúčenia")], audit));
        reports.Add(GraphicsData.Table("matrix-scales", options.Local("Variable scales and source", "Mierky premenných a zdroj"),
            [options.Local("Variable", "Premenná"), options.Local("Worksheet column", "Stĺpec hárka"),
             options.Local("Minimum", "Minimum"), options.Local("Maximum", "Maximum")],
            names.Select((name, j) => new object?[] { name, columns[j],
                FiniteValue(minima[j]), FiniteValue(maxima[j]) })));
        var correlationLabels = options.Flag("Correlations");
        var fittedLines = options.Flag("Fits");
        var pairCount = variableCount * (variableCount - 1);
        var pointCount = (long)pairCount * admitted.Count;
        reports.Add(GraphicsData.Table("matrix-settings", options.Local("Effective settings", "Použité nastavenia"),
            [options.Local("Setting", "Nastavenie"), options.Local("Value", "Hodnota")],
            new object?[][] {
                [options.Local("Workbook", "Zošit"), range.WorkbookName], [options.Local("Workbook ID", "ID zošita"), range.WorkbookId],
                [options.Local("Worksheet selection", "Výber v hárku"), range.QualifiedAddress], [options.Local("Worksheet ID", "ID hárka"), range.WorksheetId],
                [options.Local("Headings", "Hlavičky"), options.Headings], [options.Local("Complete rows", "Úplné riadky"), admitted.Count],
                [options.Local("Excluded rows", "Vylúčené riadky"), candidates - admitted.Count],
                [options.Local("Panels", "Panely"), variableCount * variableCount], [options.Local("Oriented pairs", "Orientované páry"), pairCount],
                [options.Local("Scatter points if rendered", "Bodov pri vykreslení"), pointCount],
                [options.Local("Panel margin", "Okraj panela"), MatrixMargin],
                [options.Local("Correlation labels", "Popisy korelácií"), correlationLabels],
                [options.Local("Linear fits", "Regresné priamky"), fittedLines]
            }));
        if (admitted.Count == 0)
        {
            var message = options.Local("No row contains a finite value for every selected variable.",
                "Žiadny riadok nemá konečnú hodnotu pre všetky vybrané premenné.");
            reports.Add(Problem("matrix-no-data", "scatter-matrix.no-data", message));
            return new(reports.ToArray(), null, Notice: message);
        }

        // Fit using rescaled values only when the raw range is too large or small for
        // the squared terms in Core's regression and correlation helpers.
        var factors = minima.Zip(maxima, MatrixNumericFactor).ToArray();
        var valuesByVariable = new double[variableCount][];
        var matrix = new double[admitted.Count, variableCount];
        for (var j = 0; j < variableCount; ++j)
        {
            var variable = valuesByVariable[j] = new double[admitted.Count];
            for (var i = 0; i < admitted.Count; ++i)
            {
                var value = GraphicsData.Number(range.Rows[admitted[i]][j]) / factors[j];
                variable[i] = value;
                matrix[i, j] = value;
            }
        }

        var correlations = admitted.Count >= 2 && variableCount >= 2
            ? ScatterMatrixSeriesCore.Correlations(matrix) : null;
        var span = variableCount * MatrixPanelSize;
        var size = span + 2 * MatrixPadding;
        var marks = pointCount <= MatrixMaximumMarks ? new List<GraphicsMark>((int)pointCount + 3 * pairCount) : null;
        var normalized = marks is null ? null : ScatterMatrixDataCore.Normalize(matrix, MatrixMargin);
        var coordinates = normalized?.Values;
        for (var i = 0; marks is not null && i <= variableCount; ++i)
        {
            var edge = MatrixPadding + span * ScatterMatrixSeriesCore.GridPosition(i, variableCount);
            marks.Add(Line(edge, MatrixPadding, edge, MatrixPadding + span, "matrix-grid", "#bcbcbc"));
            marks.Add(Line(MatrixPadding, edge, MatrixPadding + span, edge, "matrix-grid", "#bcbcbc"));
        }

        var pairAudit = new List<object?[]>(pairCount);
        for (var x = 0; x < variableCount; ++x)
        {
            for (var y = 0; y < variableCount; ++y)
            {
                token.ThrowIfCancellationRequested();
                var cellLeft = MatrixPadding + x * MatrixPanelSize;
                var cellTop = MatrixPadding + (variableCount - 1 - y) * MatrixPanelSize;
                if (x == y)
                {
                    if (marks is not null && !MatrixHeader(marks, displayNames[x], cellLeft, cellTop, token))
                        marks = null;
                    continue;
                }

                var independent = valuesByVariable[x];
                var dependent = valuesByVariable[y];
                var minX = minima[x] / factors[x];
                var maxX = maxima[x] / factors[x];
                var minY = minima[y] / factors[y];
                var maxY = maxima[y] / factors[y];
                var r = correlations?[Math.Min(x, y), Math.Max(x, y)] ?? double.NaN;
                var p = correlations?[Math.Max(x, y), Math.Min(x, y)] ?? double.NaN;
                var a = double.NaN;
                var b = double.NaN;
                var yAtMin = double.NaN;
                var yAtMax = double.NaN;
                var reason = "";
                if (admitted.Count < 2)
                    reason = options.Local("Fewer than two complete rows", "Menej ako dva úplné riadky");
                else if (minX == maxX)
                    reason = options.Local("Constant horizontal variable", "Konštantná vodorovná premenná");
                else if (!fittedLines)
                    reason = options.Local("Fit disabled", "Regresia je vypnutá");
                else
                {
                    var slope = StatFunc.Slope(dependent, independent);
                    var intercept = dependent.Average() - slope * independent.Average();
                    a = intercept * factors[y];
                    b = slope * factors[y] / factors[x];
                    yAtMin = Math.FusedMultiplyAdd(slope, minX, intercept);
                    yAtMax = Math.FusedMultiplyAdd(slope, maxX, intercept);
                    if (!double.IsFinite(a) || !double.IsFinite(b))
                        reason = options.Local("Raw coefficients exceed the numeric range", "Pôvodné koeficienty prekračujú číselný rozsah");
                }

                var correlationReason = double.IsFinite(r) ? "" :
                    admitted.Count < 2
                        ? options.Local("Fewer than two complete rows", "Menej ako dva úplné riadky")
                        : options.Local("No finite paired correlation", "Párová korelácia nie je konečná");
                var pReason = double.IsFinite(p) ? "" :
                    admitted.Count < 3
                        ? options.Local("Fewer than three complete rows", "Menej ako tri úplné riadky")
                        : correlationReason.Length != 0 ? correlationReason
                        : options.Local("Two-sided probability could not be represented", "Obojstrannú pravdepodobnosť nemožno vyjadriť");
                pairAudit.Add([displayNames[x], displayNames[y], admitted.Count, FiniteValue(r), FiniteValue(p),
                    FiniteValue(a), FiniteValue(b), minima[x], maxima[x],
                    FiniteValue(yAtMin * factors[y]), FiniteValue(yAtMax * factors[y]), correlationReason, pReason, reason]);
                if (marks is null)
                    continue;

                var role = $"matrix-{x + 1}-{y + 1}";
                for (var i = 0; i < admitted.Count; ++i)
                {
                    token.ThrowIfCancellationRequested();
                    var px = minX == maxX ? cellLeft + MatrixPanelSize / 2d : MatrixPadding + span * coordinates![i, x];
                    var py = minY == maxY ? cellTop + MatrixPanelSize / 2d : MatrixPadding + span * (1 - coordinates![i, y]);
                    marks.Add(Dot(px, py, 1.65, "#b33131", role + "-point", range.StartRow + admitted[i]));
                }

                if (double.IsFinite(yAtMin) && double.IsFinite(yAtMax))
                {
                    double Position(double value) => maxY == minY ? cellTop + MatrixPanelSize / 2d
                        : cellTop + MatrixPanelSize * (1 - MatrixMargin - (1 - 2 * MatrixMargin) * (value - minY) / (maxY - minY));
                    var start = (X: cellLeft + MatrixPanelSize * MatrixMargin, Y: Position(yAtMin));
                    var end = (X: cellLeft + MatrixPanelSize * (1 - MatrixMargin), Y: Position(yAtMax));
                    // A least-squares line can leave its panel. Keep its original endpoints in the
                    // audit but clip the visible segment so it cannot appear in a different panel.
                    if (ClipLine(ref start, ref end, cellLeft, cellTop, cellLeft + MatrixPanelSize, cellTop + MatrixPanelSize))
                        marks.Add(Line(start.X, start.Y, end.X, end.Y, role + "-fit", "#27598f", 1.3));
                }

                if (correlationLabels)
                {
                    var cultured = DisplayCulture(options);
                    var label = x < y ? "r = " + (double.IsFinite(r) ? r.ToString("0.00", cultured) : "—")
                        : "p = " + (double.IsFinite(p) ? p.ToString(p is > 0 and <= .00005 ? "0.###E+0" : "0.0000", cultured) : "—");
                    marks.Add(Text(cellLeft + 5, cellTop + MatrixPanelSize - 3, label, role + "-stat"));
                }
            }
        }

        reports.Add(GraphicsData.Table("matrix-pairs", options.Local("Oriented pair results", "Výsledky orientovaných párov"),
            [options.Local("X variable", "Premenná X"), options.Local("Y variable", "Premenná Y"), "N", "r",
             options.Local("Two-sided p", "Obojstranné p"), options.Local("Intercept", "Absolútny člen"),
             options.Local("Slope", "Smernica"), "X min", "X max", "Y(X min)", "Y(X max)",
             options.Local("r unavailable", "r nedostupné"), options.Local("p unavailable", "p nedostupné"),
             options.Local("Fit unavailable", "Regresia nedostupná")], pairAudit));

        var notice = marks is not null ? null : pointCount > MatrixMaximumMarks
            ? options.Local("The matrix exceeds 10,000 plotted points. Reduce the selected rows or variables. Tables remain available.",
                "Matica prekračuje 10 000 vykreslených bodov. Vyberte menej riadkov alebo premenných. Tabuľky zostávajú dostupné.")
            : options.Local("A variable caption cannot fit a diagonal panel. The full caption remains in the tables.",
                "Popis premennej sa nezmestí do panela na diagonále. Úplný popis zostáva v tabuľkách.");
        return new(reports.ToArray(), marks is null ? null : new(size, size, marks.ToArray()), Notice: notice);
    }

    private static double MatrixNumericFactor(double min, double max)
    {
        var magnitude = Math.Max(Math.Abs(min), Math.Abs(max));
        return magnitude is > 1e70 or (> 0 and < 1e-70) ? magnitude : 1;
    }

    private static object? FiniteValue(double value) => double.IsFinite(value) ? value : null;

    private static bool MatrixHeader(List<GraphicsMark> marks, string caption, double left, double top, CancellationToken token)
    {
        const int font = 14, lineHeight = 17;
        var block = PortableChartLabelText.Measure(caption, font, lineHeight, token, MatrixPanelSize - 16);
        if (block.Height > 3 * lineHeight || block.Width > MatrixPanelSize - 16)
            return false;

        for (var i = 0; i < block.Lines.Count; ++i)
        {
            var line = PortableChartLabelText.Measure(block.Lines[i], font, lineHeight, token);
            marks.Add(Text(left + (MatrixPanelSize - line.Width) / 2, top + (MatrixPanelSize - block.Height) / 2 + font + i * lineHeight,
                block.Lines[i], "matrix-variable", font));
        }

        return true;
    }

    private static bool ClipLine(ref (double X, double Y) a, ref (double X, double Y) b,
        double left, double top, double right, double bottom)
    {
        var dx = b.X - a.X;
        var dy = b.Y - a.Y;
        var t0 = 0d;
        var t1 = 1d;
        if (!Constrain(-dx, a.X - left) || !Constrain(dx, right - a.X) ||
            !Constrain(-dy, a.Y - top) || !Constrain(dy, bottom - a.Y))
            return false;

        b = (a.X + dx * t1, a.Y + dy * t1);
        a = (a.X + dx * t0, a.Y + dy * t0);
        return true;

        bool Constrain(double slope, double offset)
        {
            if (slope == 0) return offset >= 0;
            var t = offset / slope;
            if (slope < 0) t0 = Math.Max(t0, t);
            else t1 = Math.Min(t1, t);
            return t0 <= t1;
        }
    }
}
