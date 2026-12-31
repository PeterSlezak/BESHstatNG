Option Explicit On
Option Strict Off

Imports System.Linq
Imports System.Globalization
Imports BESHStatNG.Excel.Common
Imports Microsoft.Office.Interop.Excel

Namespace graphics
    Friend Interface ICumulativeIncidenceChart
        Sub SetType(chartType As XlChartType)
        Sub AddSeries(name As String, x As Double(), y As Double(), marker As XlMarkerStyle, smooth As Boolean,
                      color As Integer, weight As Single, dash As Integer)
        Sub SetTitles(title As String, legend As Boolean, timeTitle As String, probabilityTitle As String)
        Sub SetAxes(timeMinimum As Double, probabilityMinimum As Double, probabilityMaximum As Double, probabilityTick As Double)
        Sub SetDescription(description As String)
        Sub Delete()
    End Interface

    Friend NotInheritable Class CumulativeIncidencePlotExcel
        Private Sub New()
        End Sub

        Friend Shared Function Placement(tables As OutputRectangle, count As Integer, facts As OutputTargetFacts) As OutputRectangle()
            Const RowsPerChart As Integer = 21
            Const ColumnsPerChart As Integer = 11
            Dim firstColumn = tables.EndColumn + 2
            Dim lastColumn = firstColumn + ColumnsPerChart - 1
            Dim lastRow = tables.StartRow + count * (RowsPerChart + 1) - 2
            If lastColumn > facts.MaxColumns OrElse lastRow > facts.MaxRows Then
                Throw New ArgumentException("The selected destination leaves insufficient space to the right of the tables for CIF charts.")
            End If
            Return Enumerable.Range(0, count).Select(Function(i)
                Dim startRow = tables.StartRow + i * (RowsPerChart + 1)
                Return New OutputRectangle(startRow, firstColumn, startRow + RowsPerChart - 1, lastColumn)
            End Function).ToArray()
        End Function

        Private Shared Function SheetRange(sheet As Worksheet, bounds As OutputRectangle) As Range
            Return sheet.Range(sheet.Cells(bounds.StartRow, bounds.StartColumn), sheet.Cells(bounds.EndRow, bounds.EndColumn))
        End Function

        Friend Shared Sub Inspect(sheet As Worksheet, areas As IReadOnlyList(Of OutputRectangle), Optional owned As Shape = Nothing)
            If sheet Is Nothing Then Throw New InvalidOperationException("The chart worksheet is unavailable.")
            If DirectCast(sheet.Parent, Workbook).ReadOnly OrElse sheet.ProtectContents OrElse sheet.ProtectDrawingObjects Then
                Throw New InvalidOperationException("The CIF chart destination is protected or read-only.")
            End If
            Dim ownedIdentity = If(owned Is Nothing, Nothing, ExcelDnaOutputTargetAdapter.TargetIdentity(owned))
            Dim shapeCount = sheet.Shapes.Count
            If shapeCount > 1000 Then Throw New InvalidOperationException("The CIF chart destination exceeds the shape inspection quota.")
            For Each bounds In areas
                Dim area = SheetRange(sheet, bounds)
                If Not Object.Equals(area.MergeCells, False) OrElse sheet.Application.WorksheetFunction.CountA(area) > 0 Then
                    Throw New InvalidOperationException("The CIF chart placement overlaps merged or occupied cells. Choose a different output location.")
                End If
                Dim left = CDbl(area.Left), top = CDbl(area.Top), width = CDbl(area.Width), height = CDbl(area.Height)
                If width < 200 OrElse height < 150 Then Throw New InvalidOperationException("The CIF chart placement is too small. Unhide output columns or rows.")
                For i = 1 To shapeCount
                    Dim shape = sheet.Shapes.Item(i)
                    If ownedIdentity IsNot Nothing AndAlso ExcelDnaOutputTargetAdapter.TargetIdentity(shape) = ownedIdentity Then Continue For
                    If shape.Left < left + width AndAlso left < shape.Left + shape.Width AndAlso
                       shape.Top < top + height AndAlso top < shape.Top + shape.Height Then
                        Throw New InvalidOperationException("The CIF chart placement overlaps an existing chart or shape. Choose a different output location.")
                    End If
                Next
            Next
            If sheet.Shapes.Count <> shapeCount Then Throw New InvalidOperationException("The chart placement changed during inspection.")
        End Sub

        Friend Shared Sub Render(sheet As Worksheet, areas As IReadOnlyList(Of OutputRectangle), plots As IReadOnlyList(Of CumulativeIncidencePlot),
                                 checkpoint As System.Action)
            Render(areas, plots, checkpoint, Function(bounds)
                Dim area = SheetRange(sheet, bounds)
                Dim objects = DirectCast(sheet.ChartObjects(), ChartObjects)
                Return New ExcelChart(sheet, objects.Add(CDbl(area.Left), CDbl(area.Top), CDbl(area.Width), CDbl(area.Height)))
            End Function)
        End Sub

        Friend Shared Sub Render(areas As IReadOnlyList(Of OutputRectangle), plots As IReadOnlyList(Of CumulativeIncidencePlot),
                                 checkpoint As System.Action, create As Func(Of OutputRectangle, ICumulativeIncidenceChart))
            If areas.Count <> plots.Count Then Throw New ArgumentException("Each CIF chart must have one preflighted destination.")
            Dim owned As New List(Of ICumulativeIncidenceChart)
            Try
                For i = 0 To plots.Count - 1
                    checkpoint()
                    Dim chart = create(areas(i))
                    owned.Add(chart)
                    chart.SetType(XlChartType.xlXYScatterLinesNoMarkers)
                    Dim styles As Integer() = {1, 4, 5, 3, 7, 6}
                    Dim plot = plots(i)
                    For j = 0 To plot.Series.Count - 1
                        checkpoint()
                        Dim data = plot.Series(j)
                        chart.AddSeries(data.Label, data.Times.ToArray(), data.Probabilities.ToArray(),
                                        XlMarkerStyle.xlMarkerStyleNone, False, GetColor(j + 1), 2.25F, styles(j Mod styles.Length))
                    Next
                    chart.SetTitles(plot.Title, True, "Time (" & plot.TimeUnit & ")", "Cumulative incidence probability")
                    chart.SetAxes(0, 0, 1, 0.2)
                    ChartAccessibility.Apply(Description(plot), AddressOf chart.SetDescription)
                Next
                checkpoint()
            Catch failure As Exception
                For i = owned.Count - 1 To 0 Step -1
                    Try
                        owned(i).Delete()
                    Catch cleanup As Exception
                        failure.Data("OwnedChartCleanupFailure") = cleanup
                    End Try
                Next
                Throw
            End Try
        End Sub

        Friend Shared Function Description(plot As CumulativeIncidencePlot) As String
            Dim series = plot.Series.Select(Function(curve) curve.Label & " through " &
                curve.Times.Last().ToString("G", CultureInfo.InvariantCulture) & " " & plot.TimeUnit)
            Dim overview = plot.Title & ". Right-continuous cumulative incidence probabilities from 0 to 1. " &
                "Each group or profile and cause is labeled. The curves end at observed follow-up and are shown without confidence bands. "
            Dim details = String.Join("; ", series)
            If overview.Length + details.Length > 30000 Then
                details = String.Join("; ", series.Take(20)) & $"; and {plot.Series.Count - 20} more series identified in the legend."
            End If
            Return overview & details
        End Function

        Private NotInheritable Class ExcelChart
            Implements ICumulativeIncidenceChart

            Private ReadOnly sheet As Worksheet
            Private ReadOnly owned As ChartObject
            Private series As SeriesCollection

            Friend Sub New(sheet As Worksheet, owned As ChartObject)
                Me.sheet = sheet
                Me.owned = owned
            End Sub

            Public Sub SetType(chartType As XlChartType) Implements ICumulativeIncidenceChart.SetType
                owned.Chart.ChartType = chartType
                series = DirectCast(owned.Chart.SeriesCollection(), SeriesCollection)
                While series.Count > 0
                    series.Item(1).Delete()
                End While
            End Sub

            Public Sub AddSeries(name As String, x As Double(), y As Double(), marker As XlMarkerStyle, smooth As Boolean,
                                 color As Integer, weight As Single, dash As Integer) Implements ICumulativeIncidenceChart.AddSeries
                Dim item = series.NewSeries()
                item.Name = "=""" & name.Replace("""", """""") & """"
                item.XValues = x
                item.Values = y
                item.MarkerStyle = marker
                item.Smooth = smooth
                Dim formatted As Object = item
                formatted.Format.Line.ForeColor.RGB = color
                formatted.Format.Line.Weight = weight
                formatted.Format.Line.DashStyle = dash
            End Sub

            Public Sub SetTitles(title As String, legend As Boolean, timeTitle As String, probabilityTitle As String) Implements ICumulativeIncidenceChart.SetTitles
                Dim chart = owned.Chart
                chart.HasLegend = legend
                chart.HasTitle = True
                chart.ChartTitle.Text = title
                Dim horizontal = DirectCast(chart.Axes(XlAxisType.xlCategory), Axis)
                horizontal.HasTitle = True
                horizontal.AxisTitle.Text = timeTitle
                Dim vertical = DirectCast(chart.Axes(XlAxisType.xlValue), Axis)
                vertical.HasTitle = True
                vertical.AxisTitle.Text = probabilityTitle
            End Sub

            Public Sub SetAxes(timeMinimum As Double, probabilityMinimum As Double, probabilityMaximum As Double,
                               probabilityTick As Double) Implements ICumulativeIncidenceChart.SetAxes
                Dim chart = owned.Chart
                DirectCast(chart.Axes(XlAxisType.xlCategory), Axis).MinimumScale = timeMinimum
                Dim vertical = DirectCast(chart.Axes(XlAxisType.xlValue), Axis)
                vertical.MinimumScale = probabilityMinimum
                vertical.MaximumScale = probabilityMaximum
                vertical.MajorUnit = probabilityTick
                ExcelChartAxes.PlaceBottom(chart)
            End Sub

            Public Sub SetDescription(description As String) Implements ICumulativeIncidenceChart.SetDescription
                sheet.Shapes.Item(owned.Name).AlternativeText = description
            End Sub

            Public Sub Delete() Implements ICumulativeIncidenceChart.Delete
                owned.Delete()
            End Sub
        End Class
    End Class
End Namespace
