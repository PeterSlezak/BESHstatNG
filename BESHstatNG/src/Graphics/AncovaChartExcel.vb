Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Drawing
Imports System.Linq
Imports BESHStatNG.Excel.Common
Imports InteropExcel = Microsoft.Office.Interop.Excel

''' <summary>Links Excel series to the complete, preflighted coordinate tables for their charts.</summary>
Friend NotInheritable Class AncovaChartExcel
    Private Sub New()
    End Sub

    Private Structure Segment
        Friend Series As ChartSeries
        Friend Vertices As ChartVectorPoint()
        Friend Legend As Boolean
        Friend Labels As String()
    End Structure

    Friend Shared Function Prepare(output As OutputDocument, ByRef drawings As IReadOnlyList(Of NativeWorksheetDrawing),
                                   Optional registerDrawing As Action(Of Action) = Nothing,
                                   Optional drawingFailed As Action = Nothing) As OutputDocument
        Dim artifacts = output.Artifacts.ToList()
        Dim requests As New List(Of NativeWorksheetDrawing)
        For Each plot In output.Artifacts.OfType(Of OutputPlotArtifact)()
            Dim chart = plot.Data?.PreparedXY
            If chart Is Nothing OrElse chart.Availability <> ChartAvailability.Available Then
                requests.Add(New NativeWorksheetDrawing(plot.Caption, Nothing,
                    unavailableReason:="The complete chart geometry is unavailable."))
                Continue For
            End If
            Dim segments = Split(chart)
            If segments.Length = 0 OrElse segments.Length > 255 OrElse segments.Any(Function(s) s.Series.Name.Length > 255) Then
                requests.Add(New NativeWorksheetDrawing(plot.Caption, Nothing,
                    unavailableReason:="The complete chart exceeds Excel series or label capacity."))
                Continue For
            End If
            Dim helper = Coordinates(chart, segments)
            artifacts.Add(helper)
            requests.Add(New NativeWorksheetDrawing(plot.Caption, Nothing, rows:=28, columns:=14,
                pointSize:=New SizeF(560, 310),
                resolveDependencies:=Function(layout) Bind(chart, segments, helper, layout, registerDrawing, drawingFailed), measureAnchoredFootprint:=True))
        Next
        drawings = requests.AsReadOnly()
        Return New OutputDocument(artifacts)
    End Function

    Private Shared Function Split(chart As ChartDescription) As Segment()
        Dim segments As New List(Of Segment)
        Dim visible = New HashSet(Of String)(chart.Legend.Select(Function(l) l.Key), StringComparer.Ordinal)
        For Each series In chart.Series
            Dim legend = chart.ShowLegend AndAlso visible.Contains(series.Id)
            If series.Connection = ChartConnection.Disconnected Then
                Dim labels As String() = Nothing
                If chart.Id = PcoaReport.MapId AndAlso series.Points.Any(Function(p) p.Label IsNot Nothing) Then
                    labels = series.Points.Where(Function(p) p.Y.HasValue).Select(Function(p) p.Label).ToArray()
                End If
                segments.Add(New Segment With {.Series = series, .Legend = legend,
                    .Labels = labels,
                    .Vertices = series.Points.Where(Function(p) p.Y.HasValue).
                    Select(Function(p) New ChartVectorPoint(p.X.Value, p.Y.Value)).ToArray()})
            Else
                For Each run In ChartVectorGeometry.Runs(series, Function(p) p.X.Value)
                    segments.Add(New Segment With {.Series = series, .Legend = legend,
                        .Vertices = run.Vertices.Select(Function(v) v.Position).ToArray()})
                    legend = False
                Next
            End If
        Next
        Return segments.Where(Function(segment) segment.Vertices.Length > 0).ToArray()
    End Function

    Private Shared Function Coordinates(chart As ChartDescription, segments As Segment()) As OutputTableArtifact
        Dim columns = If(segments.Any(Function(segment) segment.Labels IsNot Nothing), 3, 2)
        Dim cells(segments.Max(Function(s) s.Vertices.Length), columns * segments.Length - 1) As Object
        For j = 0 To segments.Length - 1
            Dim column = columns * j
            cells(0, column) = segments(j).Series.Name & " · X"
            cells(0, column + 1) = segments(j).Series.Name & " · Y"
            If segments(j).Labels IsNot Nothing Then cells(0, column + 2) = "Object label"
            For i = 0 To segments(j).Vertices.Length - 1
                cells(i + 1, column) = segments(j).Vertices(i).X
                cells(i + 1, column + 1) = segments(j).Vertices(i).Y
                If segments(j).Labels IsNot Nothing Then cells(i + 1, column + 2) = segments(j).Labels(i)
            Next
        Next
        Return New OutputTableArtifact(chart.Id & "-coordinates",
            New Global.BESHStatNG.Core.ResultTableOutputModel(cells, 1, 0, 0, Nothing, 0, True),
            chart.Title & " — chart data")
    End Function

    Private Shared Function Bind(chart As ChartDescription, segments As Segment(), helper As OutputTableArtifact,
                                 layout As OutputLayoutPlan, registerDrawing As Action(Of Action),
                                 drawingFailed As Action) As RenderWorksheetDrawing
        Dim placement = layout.Placements.FirstOrDefault(Function(block) block.ArtifactId = helper.Id)
        If placement Is Nothing OrElse Not placement.IsPlaced OrElse placement.RowCount <> helper.RowCount OrElse
            placement.ColumnCount <> helper.ColumnCount OrElse chart.Dependencies.Any(
                Function(required) Not layout.Placements.Any(Function(block) block.IsPlaced AndAlso block.ArtifactId = required.TableId AndAlso
                    block.RowCount >= required.LastRow AndAlso block.ColumnCount >= required.LastColumn)) Then
            Throw New ArgumentException("The retained report does not include all linked chart cells.")
        End If
        Return Sub(sheet, drawing, notice) Render(sheet, drawing, placement.Bounds, chart, segments, registerDrawing, drawingFailed)
    End Function

    Private Shared Sub Render(sheet As InteropExcel.Worksheet, drawing As OutputRectangle, data As OutputRectangle,
                              description As ChartDescription, segments As Segment(),
                              registerDrawing As Action(Of Action), drawingFailed As Action)
        Dim anchor = DirectCast(sheet.Cells(drawing.StartRow, drawing.StartColumn), InteropExcel.Range)
        Dim owned As OwnedStatisticalChart = Nothing
        Dim shape As InteropExcel.Shape = Nothing
        Try
            shape = sheet.Shapes.AddChart(InteropExcel.XlChartType.xlXYScatter, CDbl(anchor.Left), CDbl(anchor.Top), 560, 310)
            owned = New OwnedStatisticalChart(shape)
            Dim chart = owned.Chart
            chart.DisplayBlanksAs = InteropExcel.XlDisplayBlanksAs.xlNotPlotted
            chart.PlotVisibleOnly = False
            Dim collection = DirectCast(chart.SeriesCollection(), InteropExcel.SeriesCollection)
            While collection.Count > 0
                DirectCast(collection.Item(1), InteropExcel.Series).Delete()
            End While
            Dim colors = segments.Select(Function(s) s.Series.ColorKey).Distinct().ToArray()
            Dim palette = {Color.SteelBlue, Color.IndianRed, Color.SeaGreen, Color.MediumPurple, Color.Sienna, Color.Teal}
            Dim stride = If(segments.Any(Function(segment) segment.Labels IsNot Nothing), 3, 2)
            For i = 0 To segments.Length - 1
                Dim part = segments(i), series = collection.NewSeries()
                Dim col = data.StartColumn + stride * i
                Dim first = data.StartRow + 1, last = first + part.Vertices.Length - 1
                series.Name = "=""" & part.Series.Name.Replace("""", """""") & """"
                series.XValues = sheet.Range(sheet.Cells(first, col), sheet.Cells(last, col))
                series.Values = sheet.Range(sheet.Cells(first, col + 1), sheet.Cells(last, col + 1))
                series.ChartType = If(part.Series.Connection = ChartConnection.Disconnected,
                    InteropExcel.XlChartType.xlXYScatter, InteropExcel.XlChartType.xlXYScatterLinesNoMarkers)
                series.Smooth = False
                If part.Labels IsNot Nothing Then
                    Dim sheetName = sheet.Name.Replace("'", "''")
                    Dim labelColumn = SpreadsheetRangeAddress.ColumnLetters(col + 2)
                    For labelIndex = 0 To part.Labels.Length - 1
                        If String.IsNullOrEmpty(part.Labels(labelIndex)) Then Continue For
                        Dim point = DirectCast(series.Points(labelIndex + 1), InteropExcel.Point)
                        point.HasDataLabel = True
                        point.DataLabel.Formula = "='" & sheetName & "'!$" & labelColumn & "$" &
                            (first + labelIndex).ToString(Globalization.CultureInfo.InvariantCulture)
                    Next
                End If
                Dim colorValue = If(part.Series.Color, ColorTranslator.ToOle(palette(Array.IndexOf(colors, part.Series.ColorKey) Mod palette.Length)))
                series.MarkerStyle = If(part.Series.Marker = ChartMarker.NoMarker, InteropExcel.XlMarkerStyle.xlMarkerStyleNone,
                    If(part.Series.Marker = ChartMarker.Plus, InteropExcel.XlMarkerStyle.xlMarkerStylePlus, InteropExcel.XlMarkerStyle.xlMarkerStyleCircle))
                If part.Series.Marker <> ChartMarker.NoMarker Then
                    series.MarkerForegroundColor = colorValue
                    series.MarkerBackgroundColor = colorValue
                Else
                    series.Border.Color = colorValue
                    If part.Series.Dashed Then series.Border.LineStyle = InteropExcel.XlLineStyle.xlDash
                End If
            Next
            chart.HasTitle = True
            chart.ChartTitle.Text = description.Title
            Dim horizontal = DirectCast(chart.Axes(InteropExcel.XlAxisType.xlCategory), InteropExcel.Axis)
            Dim vertical = DirectCast(chart.Axes(InteropExcel.XlAxisType.xlValue), InteropExcel.Axis)
            SetAxis(horizontal, description.XAxis)
            SetAxis(vertical, description.YAxis)
            ExcelChartAxes.PlaceBottom(horizontal, vertical, leftLabels:=description.Id = "manova-hypothesis-error")
            chart.HasLegend = description.ShowLegend
            If chart.HasLegend Then
                For i = segments.Length - 1 To 0 Step -1
                    If Not segments(i).Legend Then
                        Dim entries = DirectCast(chart.Legend.LegendEntries(), InteropExcel.LegendEntries)
                        DirectCast(entries.Item(i + 1), InteropExcel.LegendEntry).Delete()
                    End If
                Next
            End If
            If description.Id = PcoaReport.MapId OrElse description.Id = PcoaReport.ShepardId Then
                graphics.CorrespondenceAnalysisPlotExcel.FitEqualPlotUnits(chart, horizontal.MaximumScale - horizontal.MinimumScale,
                                                                vertical.MaximumScale - vertical.MinimumScale)
            End If
            owned.ApplyDescription(description.Description)
            chart.Refresh()
            registerDrawing?.Invoke(AddressOf owned.Delete)
        Catch ex As Exception
            drawingFailed?.Invoke()
            If shape IsNot Nothing Then
                Try
                    If owned IsNot Nothing Then
                        owned.Delete()
                    Else
                        shape.Delete()
                    End If
                Catch cleanup As Exception
                    ex.Data("OwnedChartCleanupFailure") = cleanup
                    StatisticalPlotExcel.ReportCleanupFailure(cleanup, Nothing)
                End Try
            End If
            Throw
        End Try
    End Sub

    Private Shared Sub SetAxis(axis As InteropExcel.Axis, spec As ChartAxis)
        axis.HasTitle = True
        axis.AxisTitle.Text = spec.Title
        If spec.Minimum.HasValue Then axis.MinimumScale = spec.Minimum.Value
        If spec.Maximum.HasValue Then axis.MaximumScale = spec.Maximum.Value
        If spec.MajorUnit.HasValue Then axis.MajorUnit = spec.MajorUnit.Value
    End Sub
End Class
