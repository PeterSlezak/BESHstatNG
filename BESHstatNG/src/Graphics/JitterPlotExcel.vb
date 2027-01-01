Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Drawing
Imports System.Globalization
Imports System.Linq
Imports System.Runtime.InteropServices
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Excel.Common.ChartPreparation
Imports Microsoft.Office.Interop.Excel

Friend NotInheritable Class JitterPlotExcel
    Private Const LabelsId As String = "jitter-plot-label-anchors"

    Private Sub New()
    End Sub

    Friend Shared Function Prepare(report As JitterWorksheetReport, title As String, palette As Integer, markerSize As Integer,
                                   grid As Boolean, width As Integer, height As Integer, tablesOnly As Boolean, culture As CultureInfo,
                                   fallbackNotice As System.Action, ByRef drawings As IReadOnlyList(Of NativeWorksheetDrawing)) As OutputDocument
        Dim groups = JitterChartPreparation.Summary(report)
        Dim points = JitterChartPreparation.PointTable(report)
        Dim tables As New List(Of OutputArtifact) From {groups, points}
        drawings = Array.Empty(Of NativeWorksheetDrawing)()
        If tablesOnly Then Return New OutputDocument(tables)

        If Not report.FiniteAxis OrElse report.Groups.Count > 255 OrElse report.PointCount > 32000 OrElse
            report.Groups.Any(Function(group) group.KeyedCaption.Length > 250 OrElse group.Caption.Any(AddressOf Char.IsControl)) Then
            drawings = {New NativeWorksheetDrawing(title, Nothing, unavailableReason:=
                Local(culture, "The complete sample exceeds native XY chart or label capacity. The tables are available.",
                      "Úplná vzorka prekračuje kapacitu bodového grafu alebo popisov. Tabuľky sú k dispozícii."))}
            Return New OutputDocument(tables)
        End If

        Dim canFitLabels = report.Groups.Count < 255 AndAlso
            If(report.Horizontal, height - 90 >= 15 * report.Groups.Count AndAlso
                width * 0.4 >= report.Groups.Max(Function(g) g.Caption.Length) * 6 + 20,
                (width - 100) / report.Groups.Count >= report.Groups.Max(Function(g) g.Caption.Length) * 6 + 9)
        If canFitLabels Then
            Dim cells(report.Groups.Count, 0) As Object
            cells(0, 0) = Local(culture, "Group label anchors", "Kotvy názvov skupín")
            For Each group In report.Groups
                cells(group.Center, 0) = report.Minimum
            Next
            tables.Add(New OutputTableArtifact(LabelsId, New ResultTableOutputModel(cells, 1, 0, 0, isResultTable:=True),
                                               CStr(cells(0, 0))))
        End If

        drawings = {New NativeWorksheetDrawing(title, Nothing, rows:=CInt(Math.Ceiling(height / 12.0R)),
            columns:=CInt(Math.Ceiling(width / 42.0R)), pointSize:=New SizeF(width, height),
            resolveDependencies:=
                Function(layout)
                    Dim data = RequiredBlock(layout, points.Id, points.RowCount, points.ColumnCount)
                    Dim groupTable = RequiredBlock(layout, groups.Id, groups.RowCount, groups.ColumnCount)
                    Dim labels As OutputRectangle = Nothing
                    If canFitLabels Then labels = FindBlock(layout, LabelsId, report.Groups.Count + 1, 1)
                    Return Sub(sheet, drawing, notice) Render(sheet, drawing, data, groupTable, labels, report, title,
                        palette, markerSize, grid, width, height, culture, fallbackNotice)
                End Function, measureAnchoredFootprint:=True)}
        Return New OutputDocument(tables)
    End Function

    Private Shared Function RequiredBlock(layout As OutputLayoutPlan, id As String, rows As Integer, columns As Integer) As OutputRectangle
        Dim bounds = FindBlock(layout, id, rows, columns)
        If bounds Is Nothing Then Throw New ArgumentException("All linked Jitter Plot cells must be included in the output.")
        Return bounds
    End Function

    Private Shared Function FindBlock(layout As OutputLayoutPlan, id As String, rows As Integer, columns As Integer) As OutputRectangle
        Dim block = layout.Placements.SingleOrDefault(Function(candidate) candidate.ArtifactId = id)
        Return If(block IsNot Nothing AndAlso block.IsPlaced AndAlso block.RowCount = rows AndAlso block.ColumnCount = columns,
                  block.Bounds, Nothing)
    End Function

    Friend Shared Sub Render(sheet As Worksheet, drawing As OutputRectangle, data As OutputRectangle, groupTable As OutputRectangle,
                              labels As OutputRectangle, report As JitterWorksheetReport, title As String, palette As Integer,
                              markerSize As Integer, grid As Boolean, width As Integer, height As Integer, culture As CultureInfo,
                              fallbackNotice As System.Action)
        Dim anchor = DirectCast(sheet.Cells(drawing.StartRow, drawing.StartColumn), Range)
        Dim shape As Shape = Nothing
        Try
            shape = sheet.Shapes.AddChart(XlChartType.xlXYScatter, CDbl(anchor.Left), CDbl(anchor.Top), width, height)
            Dim chart = shape.Chart
            chart.ChartType = XlChartType.xlXYScatter
            chart.DisplayBlanksAs = XlDisplayBlanksAs.xlNotPlotted
            chart.PlotVisibleOnly = False
            chart.HasTitle = True
            chart.ChartTitle.Text = title
            chart.HasLegend = False
            Dim collection = DirectCast(chart.SeriesCollection(), SeriesCollection)
            While collection.Count > 0
                DirectCast(collection.Item(1), Series).Delete()
            End While
            BindObservations(report, data, AddressOf collection.NewSeries,
                Function(first, last, column) ColumnRange(sheet, first, last, column), palette, markerSize)

            Dim x = DirectCast(chart.Axes(XlAxisType.xlCategory), Axis)
            Dim y = DirectCast(chart.Axes(XlAxisType.xlValue), Axis)
            Dim groupAxis = If(report.Horizontal, y, x)
            Dim measureAxis = If(report.Horizontal, x, y)
            ExcelChartAxes.PlaceBottom(x, y, leftLabels:=True)
            SetBounds(measureAxis, report.Minimum, report.Maximum)
            measureAxis.HasTitle = True
            measureAxis.AxisTitle.Text = Local(culture, "Measurement", "Meranie")
            measureAxis.HasMajorGridlines = grid
            groupAxis.HasMajorGridlines = False
            groupAxis.MajorTickMark = XlTickMark.xlTickMarkNone
            groupAxis.MinorTickMark = XlTickMark.xlTickMarkNone
            groupAxis.HasTitle = False

            Dim linked = False
            If labels IsNot Nothing Then
                SetBounds(groupAxis, 0.5R, report.Groups.Count + 0.5R)
                groupAxis.TickLabelPosition = XlTickLabelPosition.xlTickLabelPositionNone
                linked = TryLinkLabels(chart, collection, sheet, report, groupTable, labels, width, height)
            End If
            If Not linked Then
                SetBounds(groupAxis, 0, report.Groups.Count + 1)
                groupAxis.MajorUnit = 1
                groupAxis.TickLabels.NumberFormat = "[<1]"""";[>" & report.Groups.Count.ToString(CultureInfo.InvariantCulture) & "]"""";0"
                groupAxis.TickLabelPosition = XlTickLabelPosition.xlTickLabelPositionLow
                groupAxis.HasTitle = True
                groupAxis.AxisTitle.Text = Local(culture, "Group ID", "ID skupiny")
                chart.HasLegend = True
                fallbackNotice?.Invoke()
            End If
            Dim owned As New OwnedStatisticalChart(shape)
            owned.ApplyDescription(Local(culture, "One marker per observation. Edit Chart X and Chart Y in the point table.",
                "Jedna značka na pozorovanie. Súradnice zmeníte v stĺpcoch X a Y grafu."))
            chart.Refresh()
        Catch
            shape?.Delete()
            Throw
        End Try
    End Sub

    Friend Shared Sub BindObservations(report As JitterWorksheetReport, data As OutputRectangle, add As Func(Of Series),
                                       columnRange As Func(Of Integer, Integer, Integer, Range), palette As Integer, markerSize As Integer)
        For Each group In report.Groups
            Dim s = add()
            s.Name = "=""" & group.KeyedCaption.Replace("""", """""") & """"
            Dim first = data.StartRow + group.FirstPointRow
            Dim last = first + group.Points.Count - 1
            s.XValues = columnRange(first, last, data.StartColumn + JitterChartPreparation.XColumn)
            s.Values = columnRange(first, last, data.StartColumn + JitterChartPreparation.YColumn)
            s.ChartType = XlChartType.xlXYScatter
            s.Smooth = False
            s.Border.LineStyle = XlLineStyle.xlLineStyleNone
            s.MarkerStyle = XlMarkerStyle.xlMarkerStyleCircle
            s.MarkerSize = markerSize
            s.MarkerForegroundColor = JitterChartPreparation.MarkerEdge
            Dim rgb = JitterChartPreparation.Color(palette, group.Center)
            s.MarkerBackgroundColor = ColorTranslator.ToOle(Color.FromArgb((rgb >> 16) And 255, (rgb >> 8) And 255, rgb And 255))
        Next
    End Sub

    Private Shared Function TryLinkLabels(chart As Chart, collection As SeriesCollection, sheet As Worksheet,
                                          report As JitterWorksheetReport, groups As OutputRectangle, anchors As OutputRectangle,
                                          width As Integer, height As Integer) As Boolean
        Dim annotation As Series = Nothing
        Try
            Dim centers = ColumnRange(sheet, groups.StartRow + 1, groups.EndRow, groups.StartColumn)
            Dim edge = ColumnRange(sheet, anchors.StartRow + 1, anchors.EndRow, anchors.StartColumn)
            annotation = collection.NewSeries()
            annotation.ChartType = XlChartType.xlXYScatter
            annotation.XValues = If(report.Horizontal, edge, centers)
            annotation.Values = If(report.Horizontal, centers, edge)
            annotation.Border.LineStyle = XlLineStyle.xlLineStyleNone
            annotation.MarkerStyle = XlMarkerStyle.xlMarkerStyleNone
            annotation.ApplyDataLabels(XlDataLabelsType.xlDataLabelsShowValue)
            Dim labelColumn = SpreadsheetRangeAddress.ColumnLetters(groups.StartColumn + 1)
            Dim escapedSheet = sheet.Name.Replace("'", "''")
            For Each group In report.Groups
                Dim point = DirectCast(annotation.Points(group.Center), Microsoft.Office.Interop.Excel.Point)
                Dim label = DirectCast(point.DataLabel, DataLabel)
                label.Position = If(report.Horizontal, XlDataLabelPosition.xlLabelPositionLeft, XlDataLabelPosition.xlLabelPositionBelow)
                label.Font.Size = 9
                label.Formula = "='" & escapedSheet & "'!$" & labelColumn & "$" &
                    (groups.StartRow + group.Center).ToString(CultureInfo.InvariantCulture)
                If Not String.Equals(label.Text, group.Caption, StringComparison.Ordinal) Then
                    annotation.Delete()
                    Return False
                End If
            Next
            Dim area = chart.PlotArea
            area.InsideLeft = If(report.Horizontal, Math.Max(78, report.Groups.Max(Function(g) g.Caption.Length) * 6 + 18), 80)
            area.InsideWidth = width - area.InsideLeft - 28
            area.InsideTop = 42
            area.InsideHeight = height - If(report.Horizontal, 105, 94)
            Return True
        Catch ex As COMException
            annotation?.Delete()
            Return False
        End Try
    End Function

    Private Shared Sub SetBounds(axis As Axis, low As Double, high As Double)
        axis.MinimumScaleIsAuto = True
        axis.MaximumScaleIsAuto = True
        If high <= axis.MinimumScale Then
            axis.MinimumScale = low
            axis.MaximumScale = high
        Else
            axis.MaximumScale = high
            axis.MinimumScale = low
        End If
    End Sub

    Private Shared Function ColumnRange(sheet As Worksheet, first As Integer, last As Integer, column As Integer) As Range
        Return sheet.Range(ExcelDnaSharedApplicationAdapter.BoundedCoordinateAddress(first, column, last - first + 1, 1))
    End Function

    Private Shared Function Local(culture As CultureInfo, en As String, sk As String) As String
        Return JitterChartPreparation.Local(culture, en, sk)
    End Function
End Class
