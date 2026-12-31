Option Explicit On
Imports BESHStatNG.Core

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports Microsoft.Office.Interop.Excel
Imports BESHStatNG.Core.CausalInference
Imports BESHStatNG.Excel.Common

Namespace graphics

    ''' <summary>
    ''' Excel chart helper for propensity-score-matching Love plots.
    ''' </summary>
    ''' <remarks>
    ''' The GUI writes the source table using the standard ResultTable / ExcelDnaResultWriter
    ''' pipeline, then calls this helper to add an embedded Excel scatter chart on the
    ''' same worksheet.  Keeping the chart helper separate from the PSM backend avoids
    ''' adding Excel COM dependencies to backend classes.
    ''' </remarks>
    Public NotInheritable Class PsmLovePlotExcel
        Private Sub New()
        End Sub

        ''' <summary>
        ''' Builds a compact chart-source table with absolute standardized mean
        ''' differences.  The first row is the header row expected by ResultTable.
        ''' </summary>
        Public Shared Function BuildPlotDataTable(rows As IList(Of PsmLovePlotRow)) As Object(,)
            Return BuildProjectedDataTable(New PsmLovePlotProjection(rows))
        End Function

        Public Shared Function BuildProjectedDataTable(projection As PsmLovePlotProjection) As Object(,)
            Return projection.BuildDataTable()
        End Function

        ''' <summary>
        ''' Adds a Love plot chart to an existing worksheet.  The chart is built from
        ''' the supplied rows, so it does not depend on exact cell locations produced
        ''' by ExcelDnaResultWriter formatting.
        ''' </summary>
        Public Shared Sub AddChart(ws As Worksheet,
                                   rows As IList(Of PsmLovePlotRow),
                                   Optional left As Double = 420,
                                   Optional top As Double = 20,
                                   Optional width As Double = 720,
                                   Optional height As Double = 420)
            If ws Is Nothing OrElse rows Is Nothing OrElse rows.Count = 0 Then Return

            AddProjectedChart(ws, New PsmLovePlotProjection(rows), left, top, width, height)
        End Sub

        Public Shared Sub AddProjectedChart(ws As Worksheet, projection As PsmLovePlotProjection,
                                            Optional left As Double = 420, Optional top As Double = 20,
                                            Optional width As Double = 720, Optional height As Double = 420)
            If ws Is Nothing OrElse projection Is Nothing OrElse projection.Count = 0 Then Return
            Dim spec As New PsmLoveChartSpec(projection)
            RenderPreparedChart(spec,height,Function(actualHeight) DirectCast(ws.Shapes.AddChart(Left:=left,Top:=top,Width:=width,Height:=actualHeight),Object))
        End Sub

        Friend Shared Sub RenderPreparedChart(spec As PsmLoveChartSpec,requestedHeight As Double,create As Func(Of Double,Object))
            If spec Is Nothing OrElse create Is Nothing Then Throw New ArgumentNullException(NameOf(spec))
            Dim height=EnclosingHeight(spec.Labels,requestedHeight)
            AgreementPlotExcelCompatibility.RenderOwnedReferences(Function() create(height),Sub(owned) RenderProjectedChart(owned,spec),Sub(owned) owned.Delete())
        End Sub

        Friend Shared Function EnclosingHeight(labels As String(),requested As Double) As Double
            If Double.IsNaN(requested) OrElse Double.IsInfinity(requested) OrElse requested<=0 Then Throw New ArgumentException("Love plot height must be finite and positive.")
            Dim displayed=DisplayLabels(labels)
            Dim lines=displayed.Max(Function(label) label.Split(ChrW(10)).Length)
            Dim height=Math.Max(requested,140.0+displayed.Length*Math.Max(24.0,lines*11.0+12.0))
            If Double.IsInfinity(height) OrElse height>6000 Then Throw New InvalidOperationException("The Love plot needs more than the supported 6000-point chart height; the full source table is retained.")
            Return height
        End Function

        Friend Shared Function DisplayLabels(labels As String()) As String()
            If labels Is Nothing OrElse labels.Length=0 Then Throw New ArgumentException("Love plot labels are unavailable; the source table is retained.")
            Return labels.Select(Function(label)
                If label Is Nothing OrElse label.Length>240 Then Throw New InvalidOperationException("Love plot labels are limited to 240 UTF-16 units; the full source table is retained.")
                Dim index=0
                While index<label.Length
                    Dim ch=label(index)
                    If Char.IsHighSurrogate(ch) Then
                        If index+1>=label.Length OrElse Not Char.IsLowSurrogate(label(index+1)) Then Throw New InvalidOperationException("Love plot label contains invalid Unicode; the source table is retained.")
                        index+=2
                    Else
                        If Char.IsLowSurrogate(ch) OrElse (Char.IsControl(ch) AndAlso ch<>ChrW(10) AndAlso ch<>ChrW(13)) Then Throw New InvalidOperationException("Love plot label contains unsupported display characters; the source table is retained.")
                        index+=1
                    End If
                End While
                Dim parts As New List(Of String)
                For Each original In label.Replace(vbCrLf,vbLf).Replace(vbCr,vbLf).Split(ChrW(10))
                    Dim remaining=original
                    While remaining.Length>40
                        Dim cut=remaining.LastIndexOf(" "c,40,40)
                        If cut<16 Then cut=40
                        If Char.IsHighSurrogate(remaining(cut-1)) Then cut-=1
                        parts.Add(remaining.Substring(0,cut)) : remaining=remaining.Substring(cut)
                        If remaining.StartsWith(" ",StringComparison.Ordinal) Then remaining=remaining.Substring(1)
                    End While
                    parts.Add(remaining)
                Next
                Return String.Join(vbLf,parts)
            End Function).ToArray()
        End Function

        Friend Shared Sub RenderProjectedChart(shp As Object,spec As PsmLoveChartSpec)
            Dim yValues = spec.YValues
            Dim xBefore = spec.Before
            Dim xAfterMatching = spec.AfterMatching
            Dim xAfterWeighting = spec.AfterWeighting
            Dim labels = DisplayLabels(spec.Labels)
            Dim threshold = spec.Threshold
            Dim maxX = spec.MaximumX

            Dim ch As Object = shp.Chart
            With ch
                .ChartType = XlChartType.xlXYScatter

                Do Until .SeriesCollection.Count = 0
                    .SeriesCollection(1).Delete()
                Loop

                Dim plottedSeries As New List(Of Integer)()
                If spec.IncludesChannel(0) Then plottedSeries.Add(AddScatterSeries(ch, spec.NameForChannel(0), xBefore, yValues, RGB(120, 120, 120), XlMarkerStyle.xlMarkerStyleCircle))
                If spec.IncludesChannel(1) Then plottedSeries.Add(AddScatterSeries(ch, spec.NameForChannel(1), xAfterMatching, yValues, RGB(31, 119, 180), XlMarkerStyle.xlMarkerStyleDiamond))
                If spec.IncludesChannel(2) Then plottedSeries.Add(AddScatterSeries(ch, spec.NameForChannel(2), xAfterWeighting, yValues, RGB(44, 160, 44), XlMarkerStyle.xlMarkerStyleSquare))

                AddThresholdSeries(ch, threshold, yValues.Length, spec.ThresholdLabel)

                Dim labelCarrier As Integer = 0
                Dim channels = {xBefore, xAfterMatching, xAfterWeighting}
                Dim labelValues = If(plottedSeries.Count = 0, Nothing, channels(spec.Channels(spec.LabelSeriesOrdinal)))
                If labelValues Is Nothing OrElse labelValues.Any(Function(value) Double.IsNaN(value) OrElse Double.IsInfinity(value)) Then
                    Dim anchors = If(labelValues, New Double(yValues.Length - 1) {}).
                        Select(Function(value) If(Double.IsNaN(value) OrElse Double.IsInfinity(value), 0.0R, value)).ToArray()
                    labelCarrier = AddScatterSeries(ch, "Covariates", anchors, yValues, RGB(120, 120, 120), XlMarkerStyle.xlMarkerStyleNone)
                    AddVariableLabels(.SeriesCollection(labelCarrier), labels)
                Else
                    AddVariableLabels(.SeriesCollection(plottedSeries(spec.LabelSeriesOrdinal)), labels)
                End If

                .HasTitle = True
                .ChartTitle.Text = spec.Title
                .HasLegend = True
                .Legend.Position = XlLegendPosition.xlLegendPositionBottom
                If labelCarrier > 0 Then .Legend.LegendEntries(labelCarrier).Delete()

                With .Axes(XlAxisType.xlCategory)
                    .MinimumScale = spec.MinimumX
                    .MaximumScale = maxX
                    .MajorUnitIsAuto = True
                    .HasTitle = True
                    .AxisTitle.Text = spec.XAxisTitle
                    .TickLabelPosition = XlTickLabelPosition.xlTickLabelPositionLow
                    .MajorTickMark = XlTickMark.xlTickMarkOutside
                    Try
                        .MajorGridlines.Border.Color = RGB(230, 230, 230)
                    Catch
                    End Try
                End With

                With .Axes(XlAxisType.xlValue)
                    .MinimumScale = spec.MinimumY
                    .MaximumScale = spec.MaximumY
                    .MajorUnit = 1
                    .ReversePlotOrder = spec.ReverseY
                    ' On a reversed scale, the largest Y value is at the bottom.
                    .CrossesAt = If(spec.ReverseY, spec.MaximumY, spec.MinimumY)
                    .HasTitle = False
                    Try
                        .TickLabelPosition = XlTickLabelPosition.xlTickLabelPositionNone
                    Catch
                    End Try
                    Try
                        .MajorGridlines.Delete()
                    Catch
                    End Try
                End With
            End With
            ChartAccessibility.Apply(spec.Description,Sub(value) shp.AlternativeText=value)
        End Sub

        Private Shared Function AddScatterSeries(ch As Object,
                                                 name As String,
                                                 xValues As Double(),
                                                 yValues As Double(),
                                                 color As Integer,
                                                 markerStyle As XlMarkerStyle) As Integer
            ch.SeriesCollection.NewSeries()
            Dim index As Integer = ch.SeriesCollection.Count
            Dim included = Enumerable.Range(0, xValues.Length).
                Where(Function(i) Not Double.IsNaN(xValues(i)) AndAlso Not Double.IsInfinity(xValues(i))).ToArray()
            With ch.SeriesCollection(index)
                .Name = name
                .XValues = included.Select(Function(i) xValues(i)).ToArray()
                .Values = included.Select(Function(i) yValues(i)).ToArray()
                .ChartType = XlChartType.xlXYScatter
                .MarkerStyle = markerStyle
                .MarkerSize = 6
                .MarkerForegroundColor = color
                .MarkerBackgroundColor = color
                .Format.Line.Visible = False
            End With
            Return index
        End Function

        Private Shared Sub AddThresholdSeries(ch As Object, threshold As Double, n As Integer, label As String)
            ch.SeriesCollection.NewSeries()
            Dim s As Object = ch.SeriesCollection(ch.SeriesCollection.Count)
            With s
                .Name = label
                .XValues = PsmLoveSeriesPolicy.ThresholdReference(threshold, n).XValues
                .Values = PsmLoveSeriesPolicy.ThresholdReference(threshold, n).YValues
                .ChartType = XlChartType.xlXYScatterLinesNoMarkers
                Try
                    .Border.Color = RGB(180, 0, 0)
                    .Border.Weight = XlBorderWeight.xlMedium
                    .Format.Line.DashStyle = 4 ' msoLineDash
                Catch
                End Try
            End With
        End Sub

        Private Shared Sub AddVariableLabels(series As Object, labels As String())
            If series Is Nothing OrElse labels Is Nothing OrElse labels.Length = 0 Then Return
            Try
                series.ApplyDataLabels()
                For Each ordinal As Integer In ComparisonChartPolicy.LabelOrdinals(labels.Length, series.Points.Count)
                    Dim i As Integer = ComparisonChartPolicy.PointIndex(ordinal)
                    Dim pt As Object = series.Points(i)
                    pt.DataLabel.Text = ComparisonChartPolicy.LabelAt(labels, ordinal).Text
                    pt.DataLabel.Position = XlDataLabelPosition.xlLabelPositionRight
                    pt.DataLabel.Font.Size = 8
                Next
            Catch
                Throw
            End Try
        End Sub

    End Class

End Namespace
