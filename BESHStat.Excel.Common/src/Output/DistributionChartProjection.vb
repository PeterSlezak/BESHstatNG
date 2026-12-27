Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core

Friend NotInheritable Class DistributionChartProjection
    Private Sub New()
    End Sub

    Friend Const PlotKind As String = "prepared-distribution"

    Friend Shared Function GroupKey(ordinal As Integer) As String
        Return "group-" & ordinal.ToString(CultureInfo.InvariantCulture)
    End Function

    Friend Shared Function IsDistribution(reference As String) As Boolean
        Return reference = "mann-whitney-comparative-histogram" OrElse reference = "histogram" OrElse
            reference = "categorical-histogram" OrElse reference = "category-frequencies" OrElse
            reference = "violin-plot" OrElse reference = "grouped-box"
    End Function

    Friend Shared Function Histogram(id As String, label As String, data As HistogramPlotSeriesData,
                                     cancellation As CancellationToken) As ChartDescription
        Dim edges = data.ClassificationEdges
        Dim frequency = data.Frequencies.Select(Function(n) CDbl(n)).ToArray()
        Dim scale = data.Axis
        Dim series As New List(Of ChartSeries) From {Bins("frequency", label, edges, frequency)}
        Dim xMin = Math.Min(scale.XMinimum, edges(0)), xMax = Math.Max(scale.XMaximum, edges.Last())
        Dim yMax = Math.Max(scale.YMaximum, frequency.Max())
        If data.HasOverlay Then
            Dim xs = data.NormalX, ys = data.NormalY
            Dim points = Enumerable.Range(0, xs.Length).Where(Function(i) Finite(xs(i)) AndAlso Finite(ys(i))).
                Select(Function(i) New ChartPoint(xs(i), ys(i))).ToArray()
            If points.Length > 1 Then
                xMin = Math.Min(xMin, points.Min(Function(p) p.X.Value))
                xMax = Math.Max(xMax, points.Max(Function(p) p.X.Value))
                yMax = Math.Max(yMax, points.Max(Function(p) p.Y.Value))
                series.Add(New ChartSeries("normal", "Normal overlay", ChartSeriesRole.Reference, ChartConnection.Straight,
                    ChartMarker.NoMarker, points, color:=&H963B40))
            End If
        End If
        If data.DrawBoxSummary Then
            Dim cy = scale.BoxCentreY, hh = scale.BoxHalfHeight
            Dim lo = cy - hh, hi = cy + hh
            series.Add(Polygon("box", "Tukey box", {data.Q1, data.Q3, data.Q3, data.Q1, data.Q1}, {lo, lo, hi, hi, lo}, color:=&H92BBDD))
            series.Add(Line("median", "Median", {data.Median, data.Median}, {lo, hi}))
            series.Add(Line("whiskers", "Whiskers", {data.WhiskerLow, data.Q1, data.Q3, data.WhiskerHigh}, {cy, cy, cy, cy}, breakBefore:=2))
            Dim outliers = data.Outliers
            If outliers.Length > 0 Then
                series.Add(New ChartSeries("outliers", "Outliers", ChartSeriesRole.Observation, ChartConnection.Disconnected,
                    ChartMarker.Point, outliers.Select(Function(value) New ChartPoint(value, cy))))
            End If
            xMin = Math.Min(xMin, Math.Min(data.WhiskerLow, outliers.DefaultIfEmpty(data.WhiskerLow).Min()))
            xMax = Math.Max(xMax, Math.Max(data.WhiskerHigh, outliers.DefaultIfEmpty(data.WhiskerHigh).Max()))
        End If
        cancellation.ThrowIfCancellationRequested()
        Dim title = "Histogram – " & label
        Return New ChartDescription(id, id, "histogram", title, title, "Frequency distribution",
            "Counts in prepared measurement intervals. Optional normal and Tukey overlays use the original observations.",
            ChartKind.XY, ChartAvailability.Available, New ChartAxis(ChartScale.Linear, label, minimum:=xMin, maximum:=xMax),
            New ChartAxis(ChartScale.Linear, "Frequency", minimum:=scale.YMinimum, maximum:=yMax), series)
    End Function

    Friend Shared Function GroupedHistogram(id As String, reference As String, data As CategoricalHistogramResult,
                                            labels As String(), measurement As String) As ChartDescription
        Dim options = data.Options
        Dim mirrored = options.PlotType = CategoricalHistogramPlotType.Comparative
        Dim horizontal = mirrored AndAlso options.ComparativeOrientation = CategoricalHistogramComparativeOrientation.Horizontal
        Dim stacked = options.PlotType = CategoricalHistogramPlotType.StackedBar
        Dim edges = If(data.Edges, Enumerable.Range(0, data.BinCount + 1).
            Select(Function(i) If(i = data.BinCount, data.BinMaximum, data.BinMinimum + i * data.BinWidth)).ToArray())
        Dim src = data.Series
        Dim series As New List(Of ChartSeries)
        Dim legend As New List(Of ChartLabel)
        Dim cumulative(data.BinCount - 1) As Double
        Dim peak As Double = 0
        For g = 0 To src.Length - 1
            Dim values = src(g).PlotValues
            Dim name = If(labels Is Nothing, src(g).Name, labels(g)), key = GroupKey(g)
            If mirrored AndAlso g = If(horizontal, 0, 1) Then values = values.Select(Function(v) -v).ToArray()
            Dim role = If(horizontal, ChartSeriesRole.HorizontalHistogram,
                If(stacked, ChartSeriesRole.StackedHistogram, If(mirrored, ChartSeriesRole.MirroredHistogram, ChartSeriesRole.ClusteredHistogram)))
            Dim baseline = If(stacked, DirectCast(cumulative.Clone(), Double()), Nothing)
            For i = 0 To values.Length - 1
                cumulative(i) += values(i)
                peak = Math.Max(peak, Math.Abs(If(stacked, cumulative(i), values(i))))
            Next
            series.Add(Bins(key, name, edges, values, role, baseline))
            legend.Add(New ChartLabel(key, name))
        Next
        Dim quantity = If(mirrored, "Percent", If(options.PlotType = CategoricalHistogramPlotType.DifferentSampleSizes, "Frequency", "Density"))
        Dim major As Double? = Nothing
        If mirrored Then
            Dim stepSize = NiceCeiling(peak / 5.0R)
            peak = stepSize * Math.Ceiling(peak / stepSize)
            major = NiceCeiling(peak / 5.0R)
        End If
        Dim title = If(mirrored, "Comparative histogram", "Categorical histogram")
        Dim explanation = If(mirrored, "Within-group percentages over common bins. Opposite signs place groups on either side of zero.",
            If(stacked, "Pooled density contributions in common bins.", "Group distributions in common bins."))
        Return New ChartDescription(id, id, reference, title, title, title, explanation, ChartKind.XY,
            ChartAvailability.Available, New ChartAxis(ChartScale.Linear, measurement, minimum:=edges(0), maximum:=edges.Last()),
            New ChartAxis(ChartScale.Linear, quantity, minimum:=If(mirrored, -peak, 0), maximum:=peak, majorUnit:=major),
            series, showLegend:=True, legend:=legend, diagnostic:=data.Diagnostic)
    End Function

    Private Shared Function Bins(key As String, name As String, edges As Double(), values As Double(),
                                 Optional role As ChartSeriesRole = ChartSeriesRole.Unspecified,
                                 Optional baseline As Double() = Nothing) As ChartSeries
        ChartSnapshot.Require(edges.Length = values.Length + 1, "chart.invalid-bins", key)
        Dim points As New List(Of ChartPoint)
        For i = 0 To values.Length - 1
            Dim lower As Double? = Nothing
            If baseline IsNot Nothing Then lower = baseline(i)
            Dim value = If(lower.HasValue, lower.GetValueOrDefault() + values(i), values(i))
            points.Add(New ChartPoint(edges(i), value, lower:=lower))
            points.Add(New ChartPoint(edges(i + 1), value, lower:=lower))
        Next
        Return New ChartSeries(key, name, role, ChartConnection.HistogramBins, ChartMarker.NoMarker, points,
            groupKey:=key, groupLabel:=name, colorKey:=key)
    End Function

    Friend Shared Function Frequencies(id As String, title As String, labels As String(), counts As Integer()) As ChartDescription
        Dim categories = labels.Select(Function(label, i) New ChartLabel("category-" & GroupKey(i), label)).ToArray()
        Dim series As New ChartSeries("frequency", "Frequency", ChartSeriesRole.Unspecified, ChartConnection.CategoryColumns,
            ChartMarker.NoMarker, counts.Select(Function(n, i) New ChartPoint(Nothing, n, categoryKey:=categories(i).Key)))
        Return New ChartDescription(id, id, "category-frequencies", title, title, "Frequency distribution",
            "Counts of admitted discrete labels in source order.", ChartKind.Categorical, ChartAvailability.Available,
            New ChartAxis(ChartScale.Categories, "Category", categories:=categories),
            New ChartAxis(ChartScale.Linear, "Frequency", minimum:=0, maximum:=counts.Max()), {series})
    End Function

    Friend Shared Function Box(artifact As OutputPlotArtifact, data As BoxPlotSeriesData,
                               sources As IReadOnlyList(Of UnivariateObservationSource), cancellation As CancellationToken,
                               Optional differences As PairedDifferencePlotData = Nothing, Optional showMean As Boolean = True,
                               Optional linkMeans As Boolean = False, Optional showObservations As Boolean = False) As ChartDescription
        Dim groups = data.Groups, labels = data.Labels
        Dim series As New List(Of ChartSeries)
        Dim sourceIndex = sources.ToLookup(Function(s) s.GroupIndex)
        Dim pairedRows = differences?.SourceRows
        Dim means As New List(Of ChartPoint)
        If differences IsNot Nothing Then
            series.Add(New ChartSeries("zero", "Zero difference", ChartSeriesRole.Reference, ChartConnection.Straight,
                ChartMarker.NoMarker, {New ChartPoint(0.55R, 0), New ChartPoint(labels.Length + 0.45R, 0)},
                color:=&H6A7280, dashed:=True))
        End If
        For i = 0 To groups.Length - 1
            cancellation.ThrowIfCancellationRequested()
            Dim group = groups(i), summary = group.Aggregate, x = i + 1.0R, key = GroupKey(i), label = labels(i)
            If summary.N = 0 Then
                means.Add(New ChartPoint(x, Nothing))
                Continue For
            End If
            Dim low = summary.LQuartile - group.LowerWhiskerLength
            Dim high = summary.UQuartile + group.UpperWhiskerLength
            AddBox(series, key, label, x, x - 0.3R, x + 0.3R, x - 0.12R, x + 0.12R,
                low, summary.LQuartile, summary.Median, summary.UQuartile, high, True, True, Nothing)
            If showMean Then
                If linkMeans Then
                    means.Add(New ChartPoint(x, summary.Mean))
                Else
                    series.Add(New ChartSeries(key & "-mean", "Mean", ChartSeriesRole.Centre, ChartConnection.Disconnected,
                        ChartMarker.Diamond, {New ChartPoint(x, summary.Mean)}, groupKey:=key, groupLabel:=label, color:=&H233346))
                End If
            End If
            Dim sourceRows = sourceIndex(i).ToDictionary(Function(s) s.ObservationIndex)
            Dim markers As New List(Of ChartPoint)
            If showObservations Then
                Dim raw = summary.RawValues, xs = group.ObservationX
                For j = 0 To raw.Length - 1
                    cancellation.ThrowIfCancellationRequested()
                    markers.Add(Observation(xs(j), raw(j), key, j, sourceRows, pairedRows))
                Next
            Else
                Dim values = summary.SortedValues, ordinals = summary.SortedToInput
                Dim small = summary.SmallOutlierFlags, large = summary.LargeOutlierFlags
                For j = 0 To values.Length - 1
                    cancellation.ThrowIfCancellationRequested()
                    If small(j) OrElse large(j) Then markers.Add(Observation(x, values(j), key, ordinals(j), sourceRows, pairedRows))
                Next
            End If
            If markers.Count > 0 Then
                series.Add(New ChartSeries(key & If(showObservations, "-observations", "-outliers"),
                    If(showObservations, "Observations", "Outliers"), ChartSeriesRole.Observation, ChartConnection.Disconnected,
                    ChartMarker.Point, markers, groupKey:=key, groupLabel:=label, color:=&H963B40))
            End If
        Next
        If showMean AndAlso linkMeans AndAlso means.Any(Function(point) point.Y.HasValue) Then
            series.Add(New ChartSeries("means", "Group means", ChartSeriesRole.Centre, ChartConnection.Straight,
                ChartMarker.Diamond, means, color:=&H233346))
        End If
        Dim axis = If(differences Is Nothing, data.Axis, differences.Axis)
        Dim min = Math.Min(axis.Min, series.SelectMany(Function(s) s.Points).Where(Function(p) p.Y.HasValue).Min(Function(p) p.Y.Value))
        Dim max = Math.Max(axis.Max, series.SelectMany(Function(s) s.Points).Where(Function(p) p.Y.HasValue).Max(Function(p) p.Y.Value))
        Return New ChartDescription(artifact.Id, artifact.Id, artifact.ReferenceKey, artifact.Caption, artifact.Caption, artifact.Purpose,
            "Group quartiles, median, observed Tukey whisker ends, means and outliers.", ChartKind.XY, ChartAvailability.Available,
            GroupAxis(labels), New ChartAxis(ChartScale.Linear, "Measurement", minimum:=min, maximum:=max), series)
    End Function

    Friend Shared Function Violin(id As String, result As ViolinPlotResult, connections As ViolinConnectionOptions,
                                  inner As Boolean, median As Boolean, mean As Boolean, observations As Boolean,
                                  cancellation As CancellationToken, Optional labels As String() = Nothing) As ChartDescription
        Dim source = result.Series
        ChartSnapshot.Require(source.Length <= ChartDocument.MaximumPreparedViolinGroups,
                              DistributionPlotApplication.ViolinCapacityCode, id)
        Dim domain As New ViolinPlotDomainData(result)
        Dim names = If(labels, domain.Labels)
        Dim series As New List(Of ChartSeries), summaries As New List(Of ChartSeries)
        Dim geometry = domain.Series
        For i = 0 To source.Length - 1
            cancellation.ThrowIfCancellationRequested()
            Dim item = source(i), shape = geometry(i), outline = shape.Outline, key = GroupKey(i), name = names(i), x = i + 1.0R
            If outline.X.Length >= 4 Then
                series.Add(Polygon(key & "-density", name, outline.X.Concat({outline.X(0)}).ToArray(),
                    outline.Y.Concat({outline.Y(0)}).ToArray(), key, name))
            End If
            Dim innerX = DistributionPlotGeometryCore.ViolinInnerX(x, item.ScaledHalfWidths, 0.055R, 0.035R)
            If Finite(item.Q1) AndAlso Finite(item.Q3) AndAlso Finite(item.Median) AndAlso Finite(item.WhiskerLow) AndAlso Finite(item.WhiskerHigh) Then
                AddBox(summaries, key, name, x, innerX(0), innerX(1), innerX(2), innerX(3), item.WhiskerLow,
                    item.Q1, item.Median, item.Q3, item.WhiskerHigh, inner, median, &HFFFFFF)
            End If
            If mean AndAlso Finite(item.Mean) Then
                summaries.Add(New ChartSeries(key & "-mean", "Mean", ChartSeriesRole.Centre, ChartConnection.Disconnected,
                    ChartMarker.Plus, {New ChartPoint(x, item.Mean)}, groupKey:=key, groupLabel:=name, color:=&H233346))
            End If
            If observations AndAlso item.SampleSize > 0 Then
                Dim xs = shape.ObservationX, ys = shape.Observations, rows = shape.SourceObservationOrdinals
                summaries.Add(New ChartSeries(key & "-observations", "Observations", ChartSeriesRole.Observation,
                    ChartConnection.Disconnected, ChartMarker.Point, xs.Select(Function(px, j) New ChartPoint(px, ys(j),
                        observationKey:=key & "-observation-" & rows(j).ToString(CultureInfo.InvariantCulture))),
                    groupKey:=key, groupLabel:=name, color:=&H233346))
            End If
            CheckViolinCapacity(id, series.Concat(summaries))
        Next
        For Each connection In New ViolinConnectionSpec(result, domain, connections).Series
            Dim points As New List(Of ChartPoint)
            For Each anchor In connection.Points
                If anchor.StartsSegment AndAlso points.Count > 0 AndAlso points.Last().Y.HasValue Then
                    points.Add(New ChartPoint(anchor.X, Nothing))
                End If
                points.Add(New ChartPoint(anchor.X, anchor.Y))
            Next
            If points.Any(Function(p) p.Y.HasValue) Then
                series.Add(New ChartSeries("connect-" & connection.Role, connection.Name, ChartSeriesRole.Reference,
                    ChartConnection.Straight, ChartMarker.NoMarker, points, dashed:=connection.Role <> "mean", color:=&H233346))
            End If
        Next
        series.AddRange(summaries)
        CheckViolinCapacity(id, series)
        Return New ChartDescription(id, id, "violin-plot", "Violin plot", "Violin plot", "Group density",
            "Filled prepared Gaussian density profiles with descriptive summaries.", ChartKind.XY, ChartAvailability.Available,
            GroupAxis(names), New ChartAxis(ChartScale.Linear, "Measurement", minimum:=domain.YMinimum, maximum:=domain.YMaximum), series)
    End Function

    Private Shared Sub CheckViolinCapacity(id As String, series As IEnumerable(Of ChartSeries))
        ChartSnapshot.Require(series.Count() <= ChartDocument.MaximumPreparedViolinSeries AndAlso
                              series.Sum(Function(item) CLng(item.Points.Count)) <= ChartDocument.MaximumPreparedViolinPoints,
                              DistributionPlotApplication.ViolinCapacityCode, id)
    End Sub

    Private Shared Function Observation(x As Double, y As Double, key As String, ordinal As Integer,
                                        sourceRows As Dictionary(Of Integer, UnivariateObservationSource),
                                        pairedRows As Integer()) As ChartPoint
        Dim source As UnivariateObservationSource = Nothing
        sourceRows.TryGetValue(ordinal, source)
        Dim row As Integer? = If(source Is Nothing OrElse source.WorksheetRow <= 0, CType(Nothing, Integer?), source.WorksheetRow)
        If pairedRows IsNot Nothing Then row = pairedRows(ordinal)
        Dim observationKey = key & "-observation-" & ordinal.ToString(CultureInfo.InvariantCulture)
        Return New ChartPoint(x, y, label:=source?.Address, sourceRow:=row, observationKey:=observationKey)
    End Function

    Private Shared Function GroupAxis(labels As String()) As ChartAxis
        Return New ChartAxis(ChartScale.GroupPositions, "Group", minimum:=0.5R, maximum:=labels.Length + 0.5R,
            categories:=labels.Select(Function(label, i) New ChartLabel(GroupKey(i), label)))
    End Function

    Private Shared Sub AddBox(series As List(Of ChartSeries), key As String, label As String, x As Double,
                              left As Double, right As Double, capLeft As Double, capRight As Double, low As Double,
                              q1 As Double, median As Double, q3 As Double, high As Double, body As Boolean,
                              showMedian As Boolean, fill As Integer?)
        ChartSnapshot.Require(low <= q1 AndAlso q1 <= median AndAlso median <= q3 AndAlso q3 <= high,
            "chart.invalid-box", key)
        If body Then
            series.Add(Polygon(key & "-body", "Quartile box", {left, right, right, left, left}, {q1, q1, q3, q3, q1}, key, label, fill))
            series.Add(Line(key & "-stems", "Whiskers", {x, x, x, x}, {low, q1, q3, high}, key, label, 2))
            series.Add(Line(key & "-caps", "Whisker ends", {capLeft, capRight, capLeft, capRight}, {low, low, high, high}, key, label, 2))
        End If
        If showMedian Then series.Add(Line(key & "-median", "Median", {left, right}, {median, median}, key, label))
    End Sub

    Private Shared Function Polygon(id As String, name As String, xs As Double(), ys As Double(),
                                    Optional key As String = Nothing, Optional label As String = Nothing,
                                    Optional color As Integer? = Nothing) As ChartSeries
        Return New ChartSeries(id, name, ChartSeriesRole.Unspecified, ChartConnection.FilledPolygon, ChartMarker.NoMarker,
            xs.Select(Function(x, i) New ChartPoint(x, ys(i))), groupKey:=key, groupLabel:=label, colorKey:=key, color:=color)
    End Function

    Private Shared Function Line(id As String, name As String, xs As Double(), ys As Double(),
                                 Optional key As String = Nothing, Optional label As String = Nothing,
                                 Optional breakBefore As Integer = -1) As ChartSeries
        Dim points As New List(Of ChartPoint)
        For i = 0 To xs.Length - 1
            If i = breakBefore Then points.Add(New ChartPoint(xs(i), Nothing))
            points.Add(New ChartPoint(xs(i), ys(i)))
        Next
        Return New ChartSeries(id, name, ChartSeriesRole.Unspecified, ChartConnection.Straight, ChartMarker.NoMarker,
            points, groupKey:=key, groupLabel:=label, color:=&H233346)
    End Function

    Private Shared Function NiceCeiling(value As Double) As Double
        If value <= 0.0R Then Return 1.0R
        Dim scale = Math.Pow(10.0R, Math.Floor(Math.Log10(value)))
        Dim normalized = value / scale
        Return {1.0R, 2.0R, 2.5R, 5.0R, 10.0R}.First(Function(m) m >= normalized) * scale
    End Function

    Private Shared Function Finite(value As Double) As Boolean
        Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
    End Function
End Class
