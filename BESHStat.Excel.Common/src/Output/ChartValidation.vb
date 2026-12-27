Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading

Friend NotInheritable Class ChartValidation
    Private Sub New()
    End Sub

    Friend Shared Sub Validate(chart As ChartDescription, cancellation As CancellationToken)
        cancellation.ThrowIfCancellationRequested()
        ChartSnapshot.Id(chart.Id, "chart.id")
        ChartSnapshot.Id(chart.ArtifactId, "chart.artifactId")
        ChartSnapshot.Id(chart.ReferenceKey, "chart.referenceKey")
        ChartSnapshot.Known(chart.Kind, "chart.kind")
        ChartSnapshot.Known(chart.Availability, "chart.availability")
        CheckLabels(chart.Annotations, "chart.annotations")
        For Each warning In chart.Warnings
            ChartSnapshot.Require(warning IsNot Nothing, "chart.invalid-label", "chart.warnings")
            ChartSnapshot.Id(warning.Key, "chart.warnings.key")
        Next
        For Each dependency In chart.Dependencies
            ChartSnapshot.Require(dependency IsNot Nothing, "chart.invalid-binding", "chart.dependencies")
            ChartSnapshot.Id(dependency.TableId, "dependency.tableId")
            ChartSnapshot.Require(dependency.FirstRow > 0 AndAlso dependency.FirstColumn > 0 AndAlso
                dependency.LastRow >= dependency.FirstRow AndAlso dependency.LastColumn >= dependency.FirstColumn,
                "chart.invalid-binding", dependency.TableId)
        Next
        Dim legend = CheckLabels(chart.Legend, "chart.legend")

        If chart.Availability <> ChartAvailability.Available Then
            ChartSnapshot.Require(chart.Series.Count = 0 AndAlso chart.XAxis Is Nothing AndAlso chart.YAxis Is Nothing AndAlso
                legend.Count = 0 AndAlso Not chart.ShowLegend, "chart.partial-geometry", chart.Id)
            ChartSnapshot.Require(Not String.IsNullOrWhiteSpace(chart.Diagnostic), "chart.missing-diagnostic", chart.Id)
            Return
        End If
        ChartSnapshot.Require(chart.Kind <> ChartKind.Unspecified, "chart.unsupported-semantics", "chart.kind")

        Dim categories = ValidateAxis(chart.XAxis, chart.Kind = ChartKind.Categorical, "chart.xAxis", cancellation)
        ValidateAxis(chart.YAxis, False, "chart.yAxis", cancellation)
        ChartSnapshot.Require(chart.YAxis.Scale <> ChartScale.GroupPositions, "chart.invalid-axis", "chart.yAxis")
        Dim ids As New HashSet(Of String)(StringComparer.Ordinal)
        Dim lower As New Dictionary(Of String, ChartSeries)(StringComparer.Ordinal)
        Dim upper As New Dictionary(Of String, ChartSeries)(StringComparer.Ordinal)
        Dim groups As New Dictionary(Of String, String)(StringComparer.Ordinal)
        Dim points As Long
        Dim drawable As Boolean
        For Each series In chart.Series
            cancellation.ThrowIfCancellationRequested()
            ChartSnapshot.Require(series IsNot Nothing, "chart.invalid-series", chart.Id)
            ChartSnapshot.Id(series.Id, "series.id")
            ChartSnapshot.Require(ids.Add(series.Id), "chart.duplicate-id", series.Id)
            points += series.Points.Count
            ChartSnapshot.Require(points <= ChartDocument.MaximumPoints, "chart.resource-limit", chart.Id)
            ValidateSeries(series, chart, categories, cancellation, drawable)
            If series.GroupKey IsNot Nothing Then
                Dim label As String = Nothing
                If groups.TryGetValue(series.GroupKey, label) Then
                    ChartSnapshot.Require(String.Equals(label, series.GroupLabel, StringComparison.Ordinal),
                        "chart.invalid-binding", series.GroupKey)
                Else
                    groups.Add(series.GroupKey, series.GroupLabel)
                End If
            End If
            Select Case series.Role
                Case ChartSeriesRole.LowerConfidence
                    AddBound(lower, series)
                Case ChartSeriesRole.UpperConfidence
                    AddBound(upper, series)
            End Select
        Next
        ChartSnapshot.Require(drawable, "chart.empty-geometry", chart.Id)
        ChartSnapshot.Require(legend.IsSubsetOf(ids), "chart.invalid-binding", "chart.legend")
        CheckBounds(lower, upper, cancellation)
        CheckControlBounds(chart.Series, cancellation)
        CheckHistogramGrid(chart.Series, cancellation)
    End Sub

    Private Shared Function CheckLabels(labels As IEnumerable(Of ChartLabel), location As String,
                                        Optional cancellation As CancellationToken = Nothing) As HashSet(Of String)
        Dim ids As New HashSet(Of String)(StringComparer.Ordinal)
        For Each label In labels
            cancellation.ThrowIfCancellationRequested()
            ChartSnapshot.Require(label IsNot Nothing, "chart.invalid-label", location)
            ChartSnapshot.Id(label.Key, location)
            ChartSnapshot.Require(ids.Add(label.Key), "chart.duplicate-id", location & "." & label.Key)
        Next
        Return ids
    End Function

    Private Shared Function ValidateAxis(axis As ChartAxis, categorical As Boolean, location As String,
                                         cancellation As CancellationToken) As HashSet(Of String)
        ChartSnapshot.Require(axis IsNot Nothing, "chart.invalid-axis", location)
        ChartSnapshot.Known(axis.Scale, location)
        ChartSnapshot.Known(axis.Order, location)
        ChartSnapshot.Require((axis.Scale = ChartScale.Categories) = categorical, "chart.invalid-axis", location)
        If categorical Then
            ChartSnapshot.Require(axis.Categories.Count > 0 AndAlso Not axis.Minimum.HasValue AndAlso
                Not axis.Maximum.HasValue AndAlso Not axis.MajorUnit.HasValue, "chart.invalid-axis", location)
            Return CheckLabels(axis.Categories, location, cancellation)
        End If
        If axis.Scale = ChartScale.GroupPositions Then
            ChartSnapshot.Require(axis.Categories.Count > 0 AndAlso axis.Minimum.GetValueOrDefault() = 0.5 AndAlso
                axis.Maximum.GetValueOrDefault() = axis.Categories.Count + 0.5 AndAlso Not axis.MajorUnit.HasValue,
                "chart.invalid-axis", location)
            CheckLabels(axis.Categories, location, cancellation)
        End If
        ChartSnapshot.Require((axis.Scale = ChartScale.GroupPositions OrElse axis.Categories.Count = 0) AndAlso
            (Not axis.Minimum.HasValue OrElse Not axis.Maximum.HasValue OrElse axis.Minimum.Value < axis.Maximum.Value) AndAlso
            (Not axis.MajorUnit.HasValue OrElse (Finite(axis.MajorUnit.Value) AndAlso axis.MajorUnit.Value > 0)),
            "chart.invalid-axis", location)
        CheckNumber(axis.Minimum, axis, location)
        CheckNumber(axis.Maximum, axis, location)
        Return Nothing
    End Function

    Private Shared Sub ValidateSeries(series As ChartSeries, chart As ChartDescription, categories As HashSet(Of String),
                                      cancellation As CancellationToken, ByRef drawable As Boolean)
        ChartSnapshot.Known(series.Role, series.Id)
        ChartSnapshot.Known(series.Connection, series.Id)
        ChartSnapshot.Known(series.Marker, series.Id)
        Dim connected = series.Connection <> ChartConnection.Disconnected
        Dim stepSeries = series.Connection = ChartConnection.RightContinuousStep
        ChartSnapshot.Require((connected OrElse series.Marker <> ChartMarker.NoMarker) AndAlso
            (connected OrElse Not series.Dashed) AndAlso
            (Not series.Color.HasValue OrElse (series.Color.Value >= 0 AndAlso series.Color.Value <= &HFFFFFF)) AndAlso
            (Not stepSeries OrElse categories Is Nothing) AndAlso series.Points.Count > 0,
            "chart.invalid-series", series.Id)
        ChartSnapshot.Require(series.GroupLabel Is Nothing OrElse series.GroupKey IsNot Nothing, "chart.invalid-binding", series.Id)
        If series.GroupKey IsNot Nothing Then ChartSnapshot.Id(series.GroupKey, series.Id)
        If series.ColorKey IsNot Nothing Then ChartSnapshot.Id(series.ColorKey, series.Id)
        If series.Role = ChartSeriesRole.Survival Then
            ChartSnapshot.Require(stepSeries, "chart.invalid-series", series.Id)
        ElseIf series.Role = ChartSeriesRole.Censor Then
            ChartSnapshot.Require(Not connected AndAlso series.Marker <> ChartMarker.NoMarker, "chart.invalid-series", series.Id)
        End If

        Dim previousX As Double?
        Dim previousPoint As ChartPoint = Nothing
        For Each point In series.Points
            cancellation.ThrowIfCancellationRequested()
            If categories Is Nothing Then
                ChartSnapshot.Require(point.X.HasValue AndAlso point.CategoryKey Is Nothing, "chart.invalid-coordinate", series.Id)
                CheckNumber(point.X, chart.XAxis, series.Id & ".x")
                If stepSeries Then
                    ChartSnapshot.Require(Not previousX.HasValue OrElse previousX.Value <= point.X.Value,
                        "chart.invalid-step-order", series.Id)
                    previousX = point.X
                End If
            Else
                ChartSnapshot.Require(Not point.X.HasValue AndAlso point.CategoryKey IsNot Nothing AndAlso
                    categories.Contains(point.CategoryKey), "chart.invalid-category", series.Id)
            End If
            CheckNumber(point.Y, chart.YAxis, series.Id & ".y")
            CheckNumber(point.Lower, chart.YAxis, series.Id & ".lower")
            CheckNumber(point.Upper, chart.YAxis, series.Id & ".upper")
            ChartSnapshot.Require((Not point.SourceRow.HasValue OrElse point.SourceRow.Value > 0) AndAlso
                (point.Y.HasValue OrElse point.Label Is Nothing), "chart.invalid-coordinate", series.Id)
            If point.ObservationKey IsNot Nothing Then ChartSnapshot.Id(point.ObservationKey, series.Id)
            If point.Lower.HasValue OrElse point.Upper.HasValue Then
                ChartSnapshot.Require(point.Y.HasValue AndAlso
                    (Not point.Lower.HasValue OrElse Not point.Upper.HasValue OrElse point.Lower.Value <= point.Upper.Value),
                    "chart.invalid-interval", series.Id)
            End If
            If Not drawable AndAlso point.Y.HasValue Then
                drawable = series.Marker <> ChartMarker.NoMarker OrElse Not String.IsNullOrWhiteSpace(point.Label) OrElse
                    point.Lower.GetValueOrDefault(point.Y.Value) <> point.Upper.GetValueOrDefault(point.Y.Value) OrElse
                    (connected AndAlso previousPoint.Y.HasValue AndAlso
                     (Not SamePosition(previousPoint, point) OrElse previousPoint.Y.Value <> point.Y.Value))
            End If
            previousPoint = point
        Next
        Select Case series.Connection
            Case ChartConnection.FilledPolygon
                ChartSnapshot.Require(categories Is Nothing AndAlso series.Marker = ChartMarker.NoMarker AndAlso
                    series.Points.Count >= 4 AndAlso series.Points.All(Function(p) p.Y.HasValue AndAlso Not p.Lower.HasValue AndAlso Not p.Upper.HasValue) AndAlso
                    SamePosition(series.Points(0), previousPoint) AndAlso series.Points(0).Y.Value = previousPoint.Y.Value,
                    "chart.invalid-polygon", series.Id)
            Case ChartConnection.HistogramBins
                ChartSnapshot.Require(chart.XAxis.Scale = ChartScale.Linear AndAlso chart.YAxis.Scale = ChartScale.Linear AndAlso
                    series.Marker = ChartMarker.NoMarker AndAlso series.Points.Count Mod 2 = 0 AndAlso
                    chart.YAxis.Minimum.GetValueOrDefault() <= 0 AndAlso chart.YAxis.Maximum.GetValueOrDefault() >= 0,
                    "chart.invalid-bins", series.Id)
                For i = 0 To series.Points.Count - 1 Step 2
                    Dim a = series.Points(i), b = series.Points(i + 1)
                    ChartSnapshot.Require(a.X.Value < b.X.Value AndAlso a.Y.HasValue AndAlso b.Y.HasValue AndAlso a.Y.Value = b.Y.Value AndAlso
                        Not a.Upper.HasValue AndAlso Not b.Upper.HasValue AndAlso
                        (If(series.Role = ChartSeriesRole.StackedHistogram,
                            a.Lower.HasValue AndAlso b.Lower.HasValue AndAlso a.Lower.Value = b.Lower.Value AndAlso a.Lower.Value <= a.Y.Value,
                            Not a.Lower.HasValue AndAlso Not b.Lower.HasValue)) AndAlso
                        (i = 0 OrElse series.Points(i - 1).X.Value = a.X.Value), "chart.invalid-bins", series.Id)
                Next
            Case ChartConnection.CategoryColumns
                ChartSnapshot.Require(categories IsNot Nothing AndAlso chart.YAxis.Scale = ChartScale.Linear AndAlso
                    series.Marker = ChartMarker.NoMarker AndAlso series.Points.Count = chart.XAxis.Categories.Count AndAlso
                    series.Points.Select(Function(p) p.CategoryKey).SequenceEqual(chart.XAxis.Categories.Select(Function(c) c.Key)) AndAlso
                    series.Points.All(Function(p) p.Y.HasValue AndAlso p.Y.Value >= 0 AndAlso Not p.Lower.HasValue AndAlso Not p.Upper.HasValue) AndAlso
                    chart.YAxis.Minimum.GetValueOrDefault() = 0, "chart.invalid-bins", series.Id)
                drawable = True
        End Select
    End Sub

    Private Shared Sub CheckHistogramGrid(series As IReadOnlyList(Of ChartSeries), cancellation As CancellationToken)
        Dim bins = series.Where(Function(item) item.Connection = ChartConnection.HistogramBins).ToArray()
        If bins.Length = 0 Then Return
        Dim first = bins(0)
        Dim mirrored = first.Role = ChartSeriesRole.MirroredHistogram OrElse first.Role = ChartSeriesRole.HorizontalHistogram
        ChartSnapshot.Require(Not mirrored OrElse bins.Length = 2, "chart.invalid-bins", first.Id)
        For i = 0 To bins.Length - 1
            Dim item = bins(i)
            ChartSnapshot.Require(item.Role = first.Role AndAlso item.Points.Count = first.Points.Count,
                "chart.invalid-bins", item.Id)
            For j = 0 To item.Points.Count - 1
                cancellation.ThrowIfCancellationRequested()
                Dim point = item.Points(j)
                ChartSnapshot.Require(point.X.Value = first.Points(j).X.Value, "chart.invalid-bins", item.Id)
                If first.Role = ChartSeriesRole.StackedHistogram Then
                    Dim baseline = If(i = 0, 0.0R, bins(i - 1).Points(j).Y.Value)
                    ChartSnapshot.Require(point.Lower.Value = baseline, "chart.invalid-bins", item.Id)
                ElseIf mirrored Then
                    Dim negative = If(first.Role = ChartSeriesRole.HorizontalHistogram, i = 0, i = 1)
                    ChartSnapshot.Require(If(negative, point.Y.Value <= 0, point.Y.Value >= 0),
                        "chart.invalid-bins", item.Id)
                Else
                    ChartSnapshot.Require(point.Y.Value >= 0, "chart.invalid-bins", item.Id)
                End If
            Next
        Next
    End Sub

    Private Shared Sub AddBound(bounds As Dictionary(Of String, ChartSeries), series As ChartSeries)
        Dim key = If(series.GroupKey, "")
        ChartSnapshot.Require(Not bounds.ContainsKey(key), "chart.invalid-interval", series.Id)
        bounds.Add(key, series)
    End Sub

    Private Shared Sub CheckBounds(lower As Dictionary(Of String, ChartSeries), upper As Dictionary(Of String, ChartSeries),
                                   cancellation As CancellationToken)
        ChartSnapshot.Require(lower.Count = upper.Count, "chart.invalid-interval", "chart.series")
        For Each entry In lower
            Dim high As ChartSeries = Nothing
            ChartSnapshot.Require(upper.TryGetValue(entry.Key, high), "chart.invalid-interval", entry.Value.Id)
            CheckBoundPair(entry.Value, high, cancellation)
        Next
    End Sub

    Private Shared Sub CheckControlBounds(series As IReadOnlyList(Of ChartSeries), cancellation As CancellationToken)
        Dim limits = series.Where(Function(item) item.Role = ChartSeriesRole.LowerControl OrElse item.Role = ChartSeriesRole.UpperControl)
        For Each group In limits.GroupBy(Function(item) item.GroupKey, StringComparer.Ordinal)
            cancellation.ThrowIfCancellationRequested()
            Dim lower = group.Where(Function(item) item.Role = ChartSeriesRole.LowerControl).Take(2).ToArray()
            Dim upper = group.Where(Function(item) item.Role = ChartSeriesRole.UpperControl).Take(2).ToArray()
            If lower.Length = 0 OrElse upper.Length = 0 Then Continue For
            ChartSnapshot.Require(lower.Length = 1 AndAlso upper.Length = 1, "chart.invalid-interval", If(group.Key, "chart.series"))
            CheckBoundPair(lower(0), upper(0), cancellation)
        Next
    End Sub

    Private Shared Sub CheckBoundPair(low As ChartSeries, high As ChartSeries, cancellation As CancellationToken)
        ChartSnapshot.Require(low.Points.Count = high.Points.Count AndAlso low.Connection = high.Connection,
                              "chart.invalid-interval", low.Id)
        For i = 0 To low.Points.Count - 1
            cancellation.ThrowIfCancellationRequested()
            Dim a = low.Points(i), b = high.Points(i)
            ChartSnapshot.Require(SamePosition(a, b) AndAlso
                (Not a.Y.HasValue OrElse Not b.Y.HasValue OrElse a.Y.Value <= b.Y.Value), "chart.invalid-interval", low.Id)
        Next
    End Sub

    Private Shared Function SamePosition(a As ChartPoint, b As ChartPoint) As Boolean
        Return Nullable.Equals(a.X, b.X) AndAlso String.Equals(a.CategoryKey, b.CategoryKey, StringComparison.Ordinal)
    End Function

    Private Shared Sub CheckNumber(value As Double?, axis As ChartAxis, location As String)
        If Not value.HasValue Then Return
        Dim number = value.Value
        ChartSnapshot.Require(Finite(number), "chart.invalid-coordinate", location)
        ChartSnapshot.Require(axis.Scale <> ChartScale.Logarithmic OrElse number > 0, "chart.log-domain", location)
        ChartSnapshot.Require((Not axis.Minimum.HasValue OrElse number >= axis.Minimum.Value) AndAlso
            (Not axis.Maximum.HasValue OrElse number <= axis.Maximum.Value), "chart.axis-clipping", location)
    End Sub

    Private Shared Function Finite(value As Double) As Boolean
        Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
    End Function
End Class
