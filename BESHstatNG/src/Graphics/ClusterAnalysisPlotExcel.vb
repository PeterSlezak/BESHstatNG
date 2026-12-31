Option Explicit On
Imports BESHStatNG.Core

Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Core.AppInfrastructure, BESHStatNG.AppInfrastructure
Imports BESHStatNG.Core.Multivariate
Imports Microsoft.Office.Interop.Excel

Namespace graphics

    ''' <summary>
    ''' Creates Excel dendrogram charts from a precomputed <see cref="DendrogramLayout"/>.
    ''' </summary>
    ''' <remarks>
    ''' <para>
    ''' The chart writer uses the Chapter-8 approach of drawing a dendrogram as an X/Y scatter chart with straight
    ''' lines and, optionally, a separate label series or x-axis title text for leaf labels.
    ''' </para>
    ''' <para>
    ''' All plotted series are supplied directly as in-memory VB.NET arrays. No worksheet helper ranges are needed
    ''' unless a caller deliberately exports the coordinates separately for debugging.
    ''' </para>
    ''' </remarks>
    Public NotInheritable Class ClusterAnalysisPlotExcel

        Private Sub New()
        End Sub

        ''' <summary>
        ''' Creates an Excel dendrogram chart from a fitted hierarchical clustering result.
        ''' </summary>
        Public Shared Function CreateDendrogramChart(result As Global.BESHStatNG.Core.Multivariate.HierarchicalClusterResult,
                                                     Optional figure As Chart = Nothing,
                                                     Optional ws As Worksheet = Nothing,
                                                     Optional topLeftCellAddress As String = "A1",
                                                     Optional chartWidth As Double = 480.0,
                                                     Optional chartHeight As Double = 320.0,
                                                     Optional heightMode As Global.BESHStatNG.Core.Multivariate.DendrogramHeightMode = Global.BESHStatNG.Core.Multivariate.DendrogramHeightMode.MergeDistance,
                                                     Optional orientation As Global.BESHStatNG.Core.Multivariate.DendrogramOrientation = Global.BESHStatNG.Core.Multivariate.DendrogramOrientation.Top,
                                                     Optional labelMode As Global.BESHStatNG.Core.Multivariate.DendrogramLabelMode = Global.BESHStatNG.Core.Multivariate.DendrogramLabelMode.DataLabels,
                                                     Optional chartTitle As String = "Dendrogram",
                                                     Optional distanceAxisTitle As String = Nothing,
                                                     Optional cutMode As Global.BESHStatNG.Core.Multivariate.HierarchicalMembershipDisplayMode = Global.BESHStatNG.Core.Multivariate.HierarchicalMembershipDisplayMode.ByClusterCount,
                                                     Optional membershipClusterCount As Integer = 3,
                                                     Optional membershipCutHeight As Double = 0.0) As Chart
            If result Is Nothing Then Throw New ArgumentNullException(NameOf(result))
            Dim layout As DendrogramLayout = result.CreateDendrogramLayout(heightMode, orientation, cutMode,
                membershipClusterCount, membershipCutHeight, Threading.CancellationToken.None, True)
            Dim title = If(String.IsNullOrWhiteSpace(distanceAxisTitle),
                           DendrogramChartPresentation.HeightTitle(heightMode, result.LinkageMethod, result.DistanceMetric), distanceAxisTitle)
            Return CreateExcelChart(layout, figure, ws, topLeftCellAddress, chartWidth, chartHeight, labelMode, chartTitle, title)
        End Function

        ''' <summary>
        ''' Draws a prepared dendrogram layout into an Excel chart.
        ''' </summary>
        Public Shared Function Draw(layout As Global.BESHStatNG.Core.Multivariate.DendrogramLayout,
                                    Optional figure As Chart = Nothing,
                                    Optional ws As Worksheet = Nothing,
                                    Optional topLeftCellAddress As String = "A1",
                                    Optional chartWidth As Double = 480.0,
                                    Optional chartHeight As Double = 320.0,
                                    Optional labelMode As Global.BESHStatNG.Core.Multivariate.DendrogramLabelMode = Global.BESHStatNG.Core.Multivariate.DendrogramLabelMode.DataLabels,
                                    Optional chartTitle As String = "Dendrogram",
                                    Optional distanceAxisTitle As String = Nothing) As Chart
            Return CreateExcelChart(layout, figure, ws, topLeftCellAddress, chartWidth, chartHeight, labelMode, chartTitle, distanceAxisTitle)
        End Function


        ''' <summary>
        ''' Creates or redraws an Excel dendrogram chart from a prepared layout object.
        ''' </summary>
        ''' <param name="layout">Prepared dendrogram layout returned by HierarchicalClusterResult.CreateDendrogramLayout(DendrogramHeightMode, DendrogramOrientation).</param>
        ''' <param name="figure">
        ''' Optional existing chart object to reuse. When supplied, the dendrogram is rendered directly into this chart.
        ''' </param>
        ''' <param name="ws">
        ''' Optional worksheet used when a new embedded chart must be created. When both <paramref name="figure"/> and
        ''' <paramref name="ws"/> are omitted, a new chart sheet is created in the active workbook.
        ''' </param>
        ''' <param name="topLeftCellAddress">Worksheet address of the upper-left chart anchor when a new embedded chart is created.</param>
        ''' <param name="chartWidth">Chart width, in Excel points, for a newly created embedded chart.</param>
        ''' <param name="chartHeight">Chart height, in Excel points, for a newly created embedded chart.</param>
        ''' <param name="labelMode">Controls how leaf labels are rendered.</param>
        ''' <param name="chartTitle">Optional chart title text.</param>
        ''' <param name="distanceAxisTitle">Optional title for the distance axis.</param>
        ''' <returns>
        ''' The Excel <see cref="Chart"/> object that was created or updated. The chart series are populated directly
        ''' from the coordinate arrays stored in <paramref name="layout"/>.
        ''' </returns>
        Public Shared Function CreateExcelChart(layout As DendrogramLayout,
                                                Optional figure As Chart = Nothing,
                                                Optional ws As Worksheet = Nothing,
                                                Optional topLeftCellAddress As String = "A1",
                                                Optional chartWidth As Double = 480.0,
                                                Optional chartHeight As Double = 320.0,
                                                Optional labelMode As DendrogramLabelMode = DendrogramLabelMode.DataLabels,
                                                Optional chartTitle As String = "Dendrogram",
                                                Optional distanceAxisTitle As String = Nothing) As Chart

            If layout Is Nothing Then CoreServices.Errors.LogAndThrow(New ArgumentNullException(NameOf(layout)))
            If layout.PolylineX Is Nothing OrElse layout.PolylineY Is Nothing OrElse layout.PolylineX.Length = 0 Then
                CoreServices.Errors.LogAndThrow(New ArgumentException("The supplied dendrogram layout does not contain any polyline coordinates."))
            End If

            Dim geometry As New DendrogramChartGeometry(layout)
            Dim presentation As New DendrogramChartPresentation(geometry, labelMode)

            Dim ownsFigure As Boolean = figure Is Nothing
            Dim ownedChartShape As Shape = Nothing
            Try
            If figure Is Nothing Then
                If ws Is Nothing Then
                    If AppGlobals.app Is Nothing Then
                        CoreServices.Errors.LogAndThrow(New InvalidOperationException("No active workbook is available for dendrogram chart creation."))
                    End If
                    Dim chartWorkbook As Workbook = AppGlobals.app.ActiveWorkbook
                    If chartWorkbook Is Nothing Then
                        CoreServices.Errors.LogAndThrow(New InvalidOperationException("No active workbook is available for dendrogram chart creation."))
                    End If
                    figure = DirectCast(chartWorkbook.Charts.Add(), Chart)
                Else
                    Dim anchor As Range = ws.Range(topLeftCellAddress)
                    ownedChartShape = ws.Shapes.AddChart(Left:=CDbl(anchor.Left), Top:=CDbl(anchor.Top), Width:=chartWidth, Height:=chartHeight)
                    figure = ownedChartShape.Chart
                End If
            End If

            With figure
                .ChartType = XlChartType.xlXYScatterLinesNoMarkers
                .HasLegend = False
                .HasTitle = False
                If Not String.IsNullOrWhiteSpace(chartTitle) Then
                    .HasTitle = True
                    .ChartTitle.Text = chartTitle
                End If

                Do Until .SeriesCollection.Count = 0
                    .SeriesCollection(1).Delete
                Loop

                .HasAxis(XlAxisType.xlCategory, XlAxisGroup.xlPrimary) = True
                .HasAxis(XlAxisType.xlValue, XlAxisGroup.xlPrimary) = True

                Dim nextSeriesIndex As Integer = 1

                Dim baseSeries = presentation.BaseSeries()
                .SeriesCollection.NewSeries()
                With .SeriesCollection(nextSeriesIndex)
                    .ChartType = XlChartType.xlXYScatterLinesNoMarkers
                    .Name = baseSeries.Name
                    .XValues = baseSeries.XValues
                    .Values = baseSeries.YValues
                    .Border.LineStyle = XlLineStyle.xlContinuous
                    .Border.Weight = XlBorderWeight.xlThin
                    .Border.Color = RGB(0, 0, 0)
                    .Format.Line.Visible = True
                    .Format.Line.ForeColor.RGB = RGB(0, 0, 0)
                    .Format.Line.Weight = 1.25
                End With
                nextSeriesIndex += 1

                For Each clusterSeries In presentation.Clusters()
                        Dim i As Integer = clusterSeries.SourceOrdinals(0)
                        Dim clr As Integer = ClusterAnalysisHelpers.GetClusterSeriesColor(i)
                        .SeriesCollection.NewSeries()
                        With .SeriesCollection(nextSeriesIndex)
                            .ChartType = XlChartType.xlXYScatterLinesNoMarkers
                            .Name = clusterSeries.Name
                            .XValues = clusterSeries.XValues
                            .Values = clusterSeries.YValues
                            .Border.LineStyle = XlLineStyle.xlContinuous
                            .Border.Weight = XlBorderWeight.xlThin
                            .Border.Color = clr
                            .Format.Line.Visible = True
                            .Format.Line.ForeColor.RGB = clr
                            .Format.Line.Weight = 2.0
                        End With
                        nextSeriesIndex += 1
                Next

                Dim cutSeries = presentation.CutSeries()
                If cutSeries IsNot Nothing Then
                    .SeriesCollection.NewSeries()
                    With .SeriesCollection(nextSeriesIndex)
                        .ChartType = XlChartType.xlXYScatterLinesNoMarkers
                        .Name = cutSeries.Name
                        .XValues = cutSeries.XValues
                        .Values = cutSeries.YValues
                        .Border.LineStyle = XlLineStyle.xlContinuous
                        .Border.Weight = XlBorderWeight.xlThin
                        .Border.Color = RGB(90, 90, 90)
                        .Format.Line.Visible = True
                        .Format.Line.ForeColor.RGB = RGB(90, 90, 90)
                        .Format.Line.Weight = 1.25
                        .Format.Line.DashStyle = 4
                    End With
                    nextSeriesIndex += 1
                End If

                Dim leafSeries = presentation.LeafSeries()
                If leafSeries IsNot Nothing Then
                    .SeriesCollection.NewSeries()
                    With .SeriesCollection(nextSeriesIndex)
                        .ChartType = XlChartType.xlXYScatter
                        .Name = leafSeries.Name
                        .XValues = leafSeries.XValues
                        .Values = leafSeries.YValues
                        .MarkerStyle = XlMarkerStyle.xlMarkerStyleNone
                        For i As Integer = 1 To leafSeries.Labels.Length
                            .Points(i).HasDataLabel = True
                            .Points(i).DataLabel.Text = leafSeries.Labels(i - 1)
                            .Points(i).DataLabel.Font.Size = 9
                            Select Case geometry.Orientation
                                Case DendrogramOrientation.Top
                                    .Points(i).DataLabel.Position = XlDataLabelPosition.xlLabelPositionBelow
                                Case DendrogramOrientation.Bottom
                                    .Points(i).DataLabel.Position = XlDataLabelPosition.xlLabelPositionAbove
                                Case DendrogramOrientation.Left
                                    .Points(i).DataLabel.Position = XlDataLabelPosition.xlLabelPositionRight
                                Case Else
                                    .Points(i).DataLabel.Position = XlDataLabelPosition.xlLabelPositionLeft
                            End Select
                        Next
                    End With
                    nextSeriesIndex += 1
                End If

                Dim bounds = geometry.Bounds()

                With .Axes(XlAxisType.xlCategory)
                    .MinimumScaleIsAuto = False
                    .MaximumScaleIsAuto = False
                    .MinimumScale = bounds.XMin
                    .MaximumScale = bounds.XMax
                    .HasMajorGridlines = False
                    .HasMinorGridlines = False
                    Try
                        .MajorGridlines.Delete()
                    Catch
                    End Try
                End With

                With .Axes(XlAxisType.xlValue)
                    .MinimumScaleIsAuto = False
                    .MaximumScaleIsAuto = False
                    .MinimumScale = bounds.YMin
                    .MaximumScale = bounds.YMax
                    .HasMajorGridlines = False
                    .HasMinorGridlines = False
                    Try
                        .MajorGridlines.Delete()
                    Catch
                    End Try
                End With

                If geometry.Orientation = DendrogramOrientation.Left OrElse geometry.Orientation = DendrogramOrientation.Right Then
                    With .Axes(XlAxisType.xlCategory)
                        .MajorTickMark = XlTickMark.xlTickMarkOutside
                        .MinorTickMark = XlTickMark.xlTickMarkNone
                        .TickLabelPosition = XlTickLabelPosition.xlTickLabelPositionNextToAxis
                        .Border.LineStyle = XlLineStyle.xlContinuous
                    End With
                    With .Axes(XlAxisType.xlValue)
                        .MajorTickMark = XlTickMark.xlTickMarkNone
                        .MinorTickMark = XlTickMark.xlTickMarkNone
                        .TickLabelPosition = XlTickLabelPosition.xlTickLabelPositionNone
                        .Border.LineStyle = XlLineStyle.xlLineStyleNone
                    End With
                Else
                    With .Axes(XlAxisType.xlCategory)
                        .MajorTickMark = XlTickMark.xlTickMarkNone
                        .MinorTickMark = XlTickMark.xlTickMarkNone
                        .TickLabelPosition = XlTickLabelPosition.xlTickLabelPositionNone
                        .Border.LineStyle = XlLineStyle.xlLineStyleNone
                    End With
                    With .Axes(XlAxisType.xlValue)
                        .MajorTickMark = XlTickMark.xlTickMarkOutside
                        .MinorTickMark = XlTickMark.xlTickMarkNone
                        .TickLabelPosition = XlTickLabelPosition.xlTickLabelPositionNextToAxis
                        .Border.LineStyle = XlLineStyle.xlContinuous
                    End With
                End If

                If geometry.UsesZeroBasedHeight Then
                    Dim scale = geometry.HeightAxis()
                    Dim heightAxis = DirectCast(.Axes(If(geometry.IsSideways, XlAxisType.xlCategory, XlAxisType.xlValue)), Axis)
                    heightAxis.MajorUnit = scale.MajorUnit
                    heightAxis.TickLabels.NumberFormat = scale.NumberFormat
                    heightAxis.CrossesAt = 0
                End If
                If geometry.IsSideways Then ExcelChartAxes.PlaceBottom(figure)
                ApplyDendrogramAxisTitles(figure, presentation, labelMode, distanceAxisTitle)
                If geometry.UsesZeroBasedHeight AndAlso leafSeries IsNot Nothing Then
                    ReserveLeafLabelMargin(figure, geometry, leafSeries.Labels)
                End If
            End With

            Dim embedded = TryCast(figure.Parent, ChartObject)
            If embedded IsNot Nothing Then ChartAccessibility.Apply(ChartSemanticDescription.Create(If(String.IsNullOrWhiteSpace(chartTitle), "Dendrogram", chartTitle),
                "Objects and merge height", presentation.DistanceTitle(distanceAxisTitle),
                "Dendrogram branches show the stored hierarchical merge geometry. The cut is the selected clustering cut, not a hypothesis threshold or confidence interval."),
                Sub(value) embedded.ShapeRange.AlternativeText = value)
            Return figure
            Catch failure As Exception
                If ownsFigure Then
                    Try
                        If ownedChartShape IsNot Nothing Then
                            ownedChartShape.Delete()
                        ElseIf figure IsNot Nothing Then
                            figure.Delete()
                        End If
                    Catch cleanup As Exception
                        failure.Data("OwnedChartCleanupFailure") = cleanup
                    End Try
                End If
                Throw
            End Try
        End Function
        Private Shared Sub ReserveLeafLabelMargin(chart As Chart, geometry As DendrogramChartGeometry, labels As String())
            Try
                chart.Refresh()
                Dim area As PlotArea = chart.PlotArea
                Dim left = area.InsideLeft, top = area.InsideTop, width = area.InsideWidth, height = area.InsideHeight
                Dim outerWidth = chart.ChartArea.Width, outerHeight = chart.ChartArea.Height
                If width <= 0 OrElse height <= 0 OrElse outerWidth <= 0 OrElse outerHeight <= 0 Then Return
                Dim orientation = geometry.Orientation
                Dim needed = If(geometry.IsSideways, Math.Min(outerWidth * 0.38, Math.Max(26, 13 + 5.3 * labels.Max(Function(text) text.Length))), 23)
                Dim space As Double
                Select Case orientation
                    Case DendrogramOrientation.Top : space = outerHeight - top - height
                    Case DendrogramOrientation.Bottom : space = top
                    Case DendrogramOrientation.Left : space = outerWidth - left - width
                    Case Else : space = left
                End Select
                Dim inset = needed - space
                If inset <= 0 OrElse If(geometry.IsSideways, width, height) - inset < 48 Then Return
                area.Position = XlChartElementPosition.xlChartElementPositionCustom
                area.InsideWidth = width - If(geometry.IsSideways, inset, 0)
                area.InsideHeight = height - If(geometry.IsSideways, 0, inset)
                area.InsideLeft = left + If(orientation = DendrogramOrientation.Right, inset, 0)
                area.InsideTop = top + If(orientation = DendrogramOrientation.Bottom, inset, 0)
                chart.Refresh()
            Catch unavailable As Runtime.InteropServices.COMException
                ' The host can keep its own plot margins when manual placement is unavailable.
            End Try
        End Sub

        Private Shared Sub ApplyDendrogramAxisTitles(figure As Chart,
                                             presentation As DendrogramChartPresentation,
                                             labelMode As DendrogramLabelMode,
                                             distanceAxisTitle As String)

            If figure Is Nothing OrElse presentation Is Nothing Then Return

            Dim geometry = presentation.Geometry
            Dim resolvedDistanceTitle As String = presentation.DistanceTitle(distanceAxisTitle)

            Select Case geometry.Orientation
                Case DendrogramOrientation.Top, DendrogramOrientation.Bottom
                    figure.Axes(XlAxisType.xlValue).HasTitle = True
                    figure.Axes(XlAxisType.xlValue).AxisTitle.Text = resolvedDistanceTitle
                    figure.Axes(XlAxisType.xlCategory).HasTitle = (labelMode = DendrogramLabelMode.AxisTitle)
                    If labelMode = DendrogramLabelMode.AxisTitle Then
                        figure.Axes(XlAxisType.xlCategory).AxisTitle.Text = geometry.SuggestedAxisTitle()
                    End If
                Case Else
                    figure.Axes(XlAxisType.xlCategory).HasTitle = True
                    figure.Axes(XlAxisType.xlCategory).AxisTitle.Text = resolvedDistanceTitle
                    figure.Axes(XlAxisType.xlValue).HasTitle = (labelMode = DendrogramLabelMode.AxisTitle)
                    If labelMode = DendrogramLabelMode.AxisTitle Then
                        figure.Axes(XlAxisType.xlValue).AxisTitle.Text = geometry.SuggestedAxisTitle()
                    End If
            End Select
        End Sub

        Public Shared Sub WriteObjectTable(ws As Worksheet,
                                    topLeftCellAddress As String,
                                    values As Object(,))
            If ws Is Nothing Then CoreServices.Errors.LogAndThrow(New ArgumentNullException(NameOf(ws)))
            If values Is Nothing Then Return
            Dim rows As Integer = values.GetUpperBound(0) + 1
            Dim cols As Integer = values.GetUpperBound(1) + 1
            Dim target As Range = ws.Range(topLeftCellAddress).Resize(rows, cols)
            target.Value = values
        End Sub
    End Class

End Namespace
