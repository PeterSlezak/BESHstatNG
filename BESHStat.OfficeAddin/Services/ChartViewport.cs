namespace BESHStat.OfficeAddin.Services;

/// <summary>Scene dimensions are CSS pixels unless an existing point-sized appearance supplies the scene.</summary>
internal readonly record struct ChartViewport(int Width, int Height)
{
    internal const int MinimumWidth = 420, MinimumHeight = 224;
    internal const int MaximumDimension = BlockedWorksheetPlots.MaximumDimension;
    internal const double PointsPerPixel = 72d / 96d;

    internal static bool TryCreate(int width, int height, out ChartViewport viewport)
    {
        viewport = new(width, height);
        return width is >= MinimumWidth and <= MaximumDimension &&
            height is >= MinimumHeight and <= MaximumDimension;
    }

    // Mirrors the available-width threshold in worksheetPlotLayout.mjs. A wide, shallow
    // scene can need more space than its desired width and still fit at the desired width.
    internal static double MinimumAutomaticWidth(WorksheetPlot plot, double desiredWidth) =>
        Math.Min(desiredWidth, Math.Max(300, 120 * plot.Width / plot.Height));

    internal static (double Width, double Height) WorksheetPoints(WorksheetPlot plot)
    {
        if (plot.SizeInPoints) return (plot.Width, plot.Height);
        var width = plot.Width * PointsPerPixel;
        if (plot.ExactSize) return (width, plot.Height * PointsPerPixel);
        width = Math.Clamp(width, 384, 540);
        return (width, width * plot.Height / plot.Width);
    }
}
