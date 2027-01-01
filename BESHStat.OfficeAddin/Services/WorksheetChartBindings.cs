using BESHStatNG.Excel.Common;
using BESHStatNG.Excel.Common.ChartPreparation;

namespace BESHStat.OfficeAddin.Services;

/// <summary>Checks Office's measured placement against the retained plot and table plan.</summary>
internal static class WorksheetChartBindings
{
    private const int MaximumRow = 1048576, MaximumColumn = 16384, MaximumHelperPositions = 10000;
    private const string RegressionTable = "table-regression-diagnostic-rows";

    internal static bool Matches(IReadOnlyList<WorksheetPlot> plots, OfficeOutputPlan plan, WriteIntent intent,
        PilotReply reply, bool allowImage)
    {
        if (plots.Count == 0)
            return (reply.ChartRoutes?.Count ?? 0) == 0 && (reply.ChartSeriesSources?.Count ?? 0) == 0 &&
                (reply.ChartDataBounds?.Count ?? 0) == 0 && (reply.PlotBounds?.Count ?? 0) == 0 &&
                reply.ChartInspection is null && (reply.PlotDimensions?.Count ?? 0) == 0;

        var inspection = reply.ChartInspection;
        if (inspection is null || string.IsNullOrWhiteSpace(reply.ObservationIdentity) ||
            reply.ObservationIdentity.Length > 256 || reply.ObservationIdentity.Any(char.IsControl) ||
            inspection.ObservationIdentity != reply.ObservationIdentity || inspection.PlanIdentity != intent.PlanIdentity ||
            inspection.TargetIdentity != intent.TargetIdentity || inspection.WorkbookIdentity != intent.WorkbookIdentity ||
            inspection.WorksheetName != intent.WorksheetName || inspection.WorksheetIdentity != intent.WorksheetIdentity ||
            inspection.PlotIds is null || !inspection.PlotIds.SequenceEqual(plots.Select(plot => plot.ArtifactId)) ||
            reply.ChartRoutes is not { } routes || routes.Count != plots.Count ||
            reply.ChartSeriesSources is not { } sources || reply.ChartDataBounds is not { } helperBounds ||
            reply.PlotBounds is not { } drawings || !ValidDrawingLane(plan, plots, drawings) ||
            !ValidDimensions(plan, plots, reply.PlotDimensions))
            return false;

        var row = Math.Max(plan.Tables.Max(table => table.Bounds.EndRow), drawings[^1].EndRow) + 2;
        var remaining = plots[0].HelperAllowance ?? long.MaxValue;
        var nativeCount = 0;
        var helperIndex = 0;
        foreach (var plot in plots)
        {
            var renderer = plot.Renderer ?? (plot.LegacyImageOnly ? PortableWorksheetCharts.ImageId : PortableWorksheetCharts.NativeId);
            if (!routes.TryGetValue(plot.ArtifactId, out var actual) || actual != renderer)
                return false;
            if (renderer == PortableWorksheetCharts.ImageId)
            {
                if (!allowImage || !plot.AllowStaticImage || plot.Svg.Length == 0 || sources.ContainsKey(plot.ArtifactId))
                    return false;
                continue;
            }

            if (!PortableWorksheetCharts.IsNative(renderer) || plot.LegacyImageOnly || plot.Scatter is not { } scatter ||
                (renderer == PortableWorksheetCharts.ColumnsId) != (scatter.Columns is not null) ||
                !sources.TryGetValue(plot.ArtifactId, out var source) || source?.Series is not { } series)
                return false;
            nativeCount++;

            var expected = PlanSource(plot, plan, row);
            if (expected is null || expected.Kind != source.Kind || expected.TableArtifactId != source.TableArtifactId ||
                !Same(expected.HelperBounds, source.HelperBounds) || series.Count != expected.Series!.Count)
                return false;
            for (var index = 0; index < series.Count; index++)
            {
                var wanted = expected.Series[index];
                var reported = series[index];
                if (reported is null || wanted.TableArtifactId != reported.TableArtifactId ||
                    !Same(wanted.X, reported.X) || !Same(wanted.Y, reported.Y) || !Same(wanted.Label, reported.Label))
                    return false;
            }
            if (expected.HelperBounds is not { } helper) continue;
            var count = (long)(helper.EndRow - helper.StartRow + 1) * (helper.EndColumn - helper.StartColumn + 1);
            if (count > remaining || helperIndex == helperBounds.Count || !Same(helper, helperBounds[helperIndex++]))
                return false;
            remaining -= count;
            row = helper.EndRow + 2;
        }
        return nativeCount == sources.Count && helperIndex == helperBounds.Count;
    }

    private static bool ValidDimensions(OfficeOutputPlan plan, IReadOnlyList<WorksheetPlot> plots, IReadOnlyList<PilotPlotDimensions>? dimensions)
    {
        if (dimensions is null || dimensions.Count != plots.Count) return false;
        const double tolerance = .1; // Office drawing geometry is verified to the same precision.
        var newSheet = plan.Target.Destination == (int)SpreadsheetOutputDestination.NewWorksheet;
        for (var index = 0; index < plots.Count; index++)
        {
            var plot = plots[index];
            var (width, height) = ChartViewport.WorksheetPoints(plot);
            var exact = newSheet || plot.ExactSize || plot.SizeInPoints;
            var minimumWidth = exact ? width : ChartViewport.MinimumAutomaticWidth(plot, width);
            var observed = dimensions[index];
            if (observed is null || !double.IsFinite(observed.Width) || !double.IsFinite(observed.Height) ||
                observed.Width <= 0 || observed.Height <= 0 ||
                observed.Width < minimumWidth - tolerance || observed.Width > width + tolerance ||
                observed.Height > height + tolerance ||
                !WithinTolerance(observed.Height, observed.Width * plot.Height / plot.Width) ||
                (exact && !WithinTolerance(observed.Height, height)))
                return false;
        }
        return true;

        static bool WithinTolerance(double actual, double expected) =>
            actual >= expected - tolerance && actual <= expected + tolerance;
    }

    private static bool ValidDrawingLane(OfficeOutputPlan plan, IReadOnlyList<WorksheetPlot> plots,
        IReadOnlyList<OutputRectangle> drawings)
    {
        if (drawings.Count != plots.Count || plan.Tables.Count == 0 || plots[0].Placement is not { } placement ||
            drawings.Any(bounds => !InWorksheet(bounds)))
            return false;
        var newSheet = plan.Target.Destination == (int)SpreadsheetOutputDestination.NewWorksheet;
        return placement switch
        {
            ChartPlacement.Right => FitsLane(true),
            ChartPlacement.Below => FitsLane(false),
            ChartPlacement.Auto => !newSheet && FitsLane(true) || FitsLane(false),
            _ => false
        };

        bool FitsLane(bool right)
        {
            var originRow = right ? plan.Target.StartRow : plan.Tables.Max(table => table.Bounds.EndRow) + 1;
            var originColumn = right ? plan.Tables.Max(table => table.Bounds.EndColumn) + 1 : plan.Target.StartColumn;
            var nextRow = originRow;
            for (var index = 0; index < plots.Count; index++)
            {
                var plot = plots[index];
                var bounds = drawings[index];
                if (bounds.StartRow < nextRow || bounds.StartColumn != drawings[0].StartColumn ||
                    bounds.StartColumn < originColumn)
                    return false;
                if (newSheet)
                {
                    // New sheets use the writer's fixed default-cell proposal. Existing sheets use measured rows and columns.
                    var (width, height) = ChartViewport.WorksheetPoints(plot);
                    var columns = (int)Math.Ceiling((width + (right ? 12 : 0)) / 42);
                    var rows = (int)Math.Ceiling((height + 12) / 14);
                    if (bounds.StartRow != nextRow || bounds.StartColumn != originColumn ||
                        bounds.EndRow != nextRow + rows - 1 || bounds.EndColumn != originColumn + columns - 1)
                        return false;
                }
                else if (bounds.EndRow >= originRow + 84 * plots.Count || bounds.EndColumn >= originColumn + 64)
                    return false;
                nextRow = bounds.EndRow + 1;
            }
            return true;
        }
    }

    // Independently check the writer's binding metadata using the same layout rules as nativeBacking.
    // Worksheet dimensions are anchored to the inspected drawings, and report links to the retained cell values.
    private static PilotChartSeriesSource? PlanSource(WorksheetPlot plot, OfficeOutputPlan plan, int row)
    {
        var scatter = plot.Scatter!;
        var column = plan.Target.StartColumn;
        var series = scatter.Series;
        if (plot.ArtifactId == JitterGraphics.Id) return JitterReportSource(scatter, plan);
        if (scatter.Columns is { } columns)
        {
            var rows = columns.Labels.Length + 2;
            var width = 1 + series.Count + (columns.PointKeys is null ? 0 : 1);
            var bounds = Block(rows, width);
            if (bounds is null) return null;
            var category = Range(row + 1, column, columns.Labels.Length);
            return new("helpers", bounds, null, series.Select((_, index) =>
                new PilotSeriesBinding(category, Range(row + 1, column + index + 1, columns.Labels.Length))).ToArray());
        }

        var sources = series.Select(item => ReportLink(plan, plot.ArtifactId, item)).ToArray();
        var unlinked = series.Where((_, index) => sources[index] is null).ToArray();
        if (unlinked.Length == 0) return new("report", null, RegressionTable, sources.Select(item => item!).ToArray());
        var portable = plot.Renderer == PortableWorksheetCharts.NativeId;
        var height = (portable ? 2 : 1) + unlinked.Max(item => item.X.Length);
        var widthTotal = unlinked.Sum(HelperWidth);
        var compact = portable && (plot.ArtifactId is "ca-map" or "mca-map") && height * widthTotal > MaximumHelperPositions;
        if (compact)
        {
            height = 1 + unlinked.Sum(item => 1 + item.X.Length);
            widthTotal = unlinked.Max(HelperWidth);
        }
        var helper = Block(height, widthTotal);
        if (helper is null) return null;

        var nextColumn = column;
        var pointRow = row + 1;
        for (var index = 0; index < sources.Length; index++)
        {
            if (sources[index] is not null) continue;
            var item = series[index];
            sources[index] = new(Range(pointRow, nextColumn, item.X.Length),
                Range(pointRow, nextColumn + 1, item.Y.Length),
                item.PointKeys is null ? null : Range(pointRow, nextColumn + 2, item.X.Length));
            if (compact) pointRow += 1 + item.X.Length;
            else nextColumn += HelperWidth(item);
        }
        var table = sources.Any(item => item!.TableArtifactId is not null) ? RegressionTable : null;
        return new(table is null ? "helpers" : "report-and-helpers", helper, table,
            sources.Select(item => item!).ToArray());

        OutputRectangle? Block(int rows, int width)
        {
            var count = rows * width;
            if (count > MaximumHelperPositions || plot.Renderer is not null && count != scatter.HelperPositions ||
                row + rows - 1 > MaximumRow || column + width - 1 > MaximumColumn)
                return null;
            return new(row, column, row + rows - 1, column + width - 1);
        }
    }

    internal static PilotChartSeriesSource? JitterReportSource(NativeWorksheetScatter scatter, OfficeOutputPlan plan)
    {
        if (scatter.HelperPositions != 0 ||
            plan.Tables.SingleOrDefault(item => item.ArtifactId == JitterChartPreparation.PointsId) is not { ColumnCount: 6 } points ||
            plan.Tables.SingleOrDefault(item => item.ArtifactId == JitterChartPreparation.GroupsId) is not { ColumnCount: 3 } groups ||
            groups.RowCount != scatter.Series.Count + 1 ||
            points.RowCount != 1 + scatter.Series.Sum(series => series.X.Length))
            return null;

        var bindings = new List<PilotSeriesBinding>(scatter.Series.Count);
        var first = 1;
        foreach (var (series, index) in scatter.Series.Select((series, index) => (series, index)))
        {
            var group = (index + 1) * groups.ColumnCount;
            var id = groups.Cells[group].Value;
            var name = groups.Cells[group + 1].Value;
            var count = groups.Cells[group + 2].Value;
            if (id.Kind != "number" || id.NumberValue != index + 1 || name.Kind != "text" ||
                series.Name != FormattableString.Invariant($"{index + 1} | {name.TextValue}") ||
                count.Kind != "number" || count.NumberValue != series.X.Length ||
                series.X.Length == 0 || series.X.Length != series.Y.Length || !series.Markers || series.Connect)
                return null;

            for (var point = 0; point < series.X.Length; point++)
            {
                var cell = (first + point) * points.ColumnCount;
                var pointGroup = points.Cells[cell].Value;
                var x = points.Cells[cell + JitterChartPreparation.XColumn].Value;
                var y = points.Cells[cell + JitterChartPreparation.YColumn].Value;
                if (pointGroup.Kind != "text" || pointGroup.TextValue != name.TextValue ||
                    x.Kind != "number" || x.NumberValue != series.X[point] ||
                    y.Kind != "number" || y.NumberValue != series.Y[point])
                    return null;
            }
            var row = points.Bounds.StartRow + first;
            bindings.Add(new(Range(row, points.Bounds.StartColumn + JitterChartPreparation.XColumn, series.X.Length),
                Range(row, points.Bounds.StartColumn + JitterChartPreparation.YColumn, series.Y.Length),
                TableArtifactId: points.ArtifactId));
            first += series.X.Length;
        }
        return new("report", null, points.ArtifactId, bindings);
    }

    private static PilotSeriesBinding? ReportLink(OfficeOutputPlan plan, string plotId, NativeWorksheetSeries series)
    {
        var headers = plotId switch
        {
            "plot-regression-observed-fitted" => ("Fitted response", "Observed response"),
            "plot-regression-residual-fitted" => ("Fitted response", "Response residual"),
            "plot-regression-weighted-residual-fitted" => ("Fitted response", "Weighted residual (√weight × response residual)"),
            "plot-regression-influence" => ("Leverage", "Cook distance"),
            "plot-regression-probability" => ("Source row", "Class probability | " + series.Name),
            _ => (null, null)
        };
        if (headers.Item1 is null || !series.Markers || series.Connect ||
            plan.Tables.FirstOrDefault(table => table.ArtifactId == RegressionTable) is not { } table ||
            table.RowCount != series.X.Length + 1)
            return null;
        var x = Link(headers.Item1, series.X);
        var y = Link(headers.Item2!, series.Y);
        return x is null || y is null ? null : new(x, y, TableArtifactId: table.ArtifactId);

        OutputRectangle? Link(string header, double[] points)
        {
            for (var column = 0; column < table.ColumnCount; column++)
            {
                var cell = table.Cells[column];
                if (cell.Role != "TopColumnHeader" || cell.Value.Kind != "text" || cell.Value.TextValue != header)
                    continue;
                for (var row = 0; row < points.Length; row++)
                {
                    var value = table.Cells[(row + 1) * table.ColumnCount + column].Value;
                    if (value.Kind != "number" || value.NumberValue != points[row]) return null;
                }
                return Range(table.Bounds.StartRow + 1, table.Bounds.StartColumn + column, points.Length);
            }
            return null;
        }
    }

    private static int HelperWidth(NativeWorksheetSeries series) =>
        2 + (series.Provenance is null ? 0 : 1) + (series.PointKeys is null ? 0 : 1);

    private static OutputRectangle Range(int row, int column, int length) => new(row, column, row + length - 1, column);

    private static bool InWorksheet(OutputRectangle? bounds) =>
        bounds is { EndRow: <= MaximumRow, EndColumn: <= MaximumColumn };

    private static bool Same(OutputRectangle? expected, OutputRectangle? actual) =>
        expected is null ? actual is null : actual is not null && expected.Contains(actual) && actual.Contains(expected);
}
