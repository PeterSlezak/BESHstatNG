Option Explicit On
Imports System
Imports System.Runtime.InteropServices
Imports BESHStatNG.Core
Imports BESHStatNG.Core.Multivariate

Imports System.Linq
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Core.AppInfrastructure, BESHStatNG.AppInfrastructure
Imports Microsoft.Office.Interop.Excel

Namespace graphics

    ''' <summary>
    ''' Excel-specific renderer for correspondence analysis charts.
    ''' </summary>
    ''' <remarks>
    ''' This adapter keeps Excel chart creation out of the CA/MCA statistical model class.
    ''' </remarks>
    Public NotInheritable Class CorrespondenceAnalysisPlotExcel

        Private Sub New()
        End Sub

        ''' <summary>
        ''' Creates an Excel chart of contributions to a selected CA/MCA axis.
        ''' </summary>
        Public Shared Sub ContributionPlot(model As Global.BESHStatNG.Core.Multivariate.CA,
                                           lAxis As Integer,
                                           bRow As Boolean,
                                           Optional ws As Worksheet = Nothing)
            ContributionPlotCaptured(model, lAxis, bRow, Function() DirectCast(AppGlobals.app.ActiveWorkbook.Charts.Add(), Chart), ws)
        End Sub

        Friend Shared Sub ContributionPlotCaptured(model As Global.BESHStatNG.Core.Multivariate.CA,
                                           lAxis As Integer,
                                           bRow As Boolean,
                                           create As Func(Of Object), Optional ws As Worksheet = Nothing)
            If model Is Nothing Then Throw New ArgumentNullException(NameOf(model))

            Dim figure As Chart = Nothing
            Dim chartShape As Shape = Nothing
            Dim seriesID As Integer
            Dim contrib() As Double

            Dim unavailable = MultivariateChartPresentation.CorrespondenceContributionDiagnostic(model, lAxis, bRow)
            If unavailable <> String.Empty Then Throw New InvalidOperationException(unavailable)
            contrib = MultivariatePlotGeometry.Contribution(model, lAxis, bRow)

            Try
            If ws Is Nothing Then
                If create Is Nothing Then Throw New ArgumentNullException(NameOf(create))
                figure = DirectCast(create(), Chart)
            Else
                chartShape = ws.Shapes.AddChart
                figure = chartShape.Chart
            End If

            With figure
                .ChartType = XlChartType.xlColumnClustered
                .HasTitle = False
                .HasTitle = True
                .ChartTitle.Text = MultivariateChartPresentation.ContributionTitle(lAxis) & If(bRow, " (Rows)", " (Columns)")
                If model.IsMultiple Then .Name = MultivariateChartPresentation.ContributionName(lAxis)
                .HasLegend = False

                Do Until .SeriesCollection.Count = 0
                    .SeriesCollection(1).Delete
                Loop

                seriesID = 1
                .SeriesCollection.NewSeries
                With .SeriesCollection(seriesID)
                    .XValues = MultivariateChartPresentation.ContributionLabels(model, bRow)
                    .Values = contrib
                    .HasDataLabels = False
                End With

                .Axes(XlAxisType.xlValue, XlAxisGroup.xlPrimary).HasTitle = False
                .Axes(XlAxisType.xlValue, XlAxisGroup.xlPrimary).HasTitle = True
                .Axes(XlAxisType.xlValue, XlAxisGroup.xlPrimary).AxisTitle.Text = MultivariateChartPresentation.ContributionAxisTitle
                .ChartTitle.Font.Bold = True
            End With
            If chartShape IsNot Nothing Then ChartAccessibility.Apply(ChartSemanticDescription.Create(
                MultivariateChartPresentation.ContributionTitle(lAxis), If(bRow, "Rows", "Columns"), MultivariateChartPresentation.ContributionAxisTitle,
                "Stored contributions to the selected correspondence axis; descriptive, not a significance threshold."),
                Sub(value) chartShape.AlternativeText = value)
            Catch failure As Exception
                Try
                    If chartShape IsNot Nothing Then
                        chartShape.Delete()
                    ElseIf figure IsNot Nothing Then
                        figure.Delete()
                    End If
                Catch cleanup As Exception
                    failure.Data("OwnedChartCleanupFailure") = cleanup
                End Try
                Throw
            End Try
        End Sub

        ''' <summary>
        ''' Creates a 2D correspondence map (Factor 1 vs Factor 2) in Excel.
        ''' </summary>
        Public Shared Sub CorrespondencePlot(model As Global.BESHStatNG.Core.Multivariate.CA,
                                             Optional ws As Worksheet = Nothing)
            CorrespondencePlotCaptured(model, Function() DirectCast(AppGlobals.app.ActiveWorkbook.Charts.Add(), Chart), ws)
        End Sub

        Friend Shared Sub CorrespondencePlotCaptured(model As Global.BESHStatNG.Core.Multivariate.CA,
                                             create As Func(Of Object), Optional ws As Worksheet = Nothing)
            If model Is Nothing Then Throw New ArgumentNullException(NameOf(model))
            If model.FactorCount < 2 Then Exit Sub
            Dim unavailable = MultivariateChartPresentation.CorrespondenceMapDiagnostic(model)
            If unavailable <> String.Empty Then Throw New InvalidOperationException(unavailable)

            Dim seriesID As Integer
            Dim figure As Chart = Nothing
            Dim chartShape As Shape = Nothing

            Dim axes = MultivariatePlotGeometry.CorrespondenceAxes(model)
            Dim udPlotAxisY As ChartAxisScaleResult = axes.Y
            Dim udPlotAxisX As ChartAxisScaleResult = axes.X

            Try
            If ws Is Nothing Then
                If create Is Nothing Then Throw New ArgumentNullException(NameOf(create))
                figure = DirectCast(create(), Chart)
            Else
                chartShape = ws.Shapes.AddChart
                figure = chartShape.Chart
            End If

            With figure
                .ChartType = XlChartType.xlXYScatter
                .ChartStyle = 1
                .HasTitle = False
                .HasTitle = True
                If model.IsMultiple Then .Name = MultivariateChartPresentation.CorrespondenceName

                Do Until .SeriesCollection.Count = 0
                    .SeriesCollection(1).Delete
                Loop

                seriesID = 1
                .SeriesCollection.NewSeries
                Dim columns = MultivariateChartPresentation.CorrespondenceSeries(model, False)
                With .SeriesCollection(seriesID)
                    .XValues = columns.XValues
                    .Values = columns.YValues
                    .Name = columns.Name
                    .MarkerStyle = XlMarkerStyle.xlMarkerStyleCircle
                    .MarkerSize = 6
                    .MarkerForegroundColor = GetColor(10)
                    .MarkerBackgroundColor = GetColor(10)

                    For i As Integer = 1 To model.ColumNames.Length
                        .Points(i).HasDataLabel = True
                        .Points(i).DataLabel.Text = MultivariateChartPresentation.CorrespondenceLabel(model, False, i - 1)
                    Next
                End With

                If MultivariateChartPresentation.ShowCorrespondenceRows(model) Then
                    seriesID += 1
                    .SeriesCollection.NewSeries
                    Dim rows = MultivariateChartPresentation.CorrespondenceSeries(model, True)
                    With .SeriesCollection(seriesID)
                        .XValues = rows.XValues
                        .Values = rows.YValues
                        .Name = rows.Name
                        .MarkerStyle = XlMarkerStyle.xlMarkerStyleTriangle
                        .MarkerSize = 6
                        .MarkerForegroundColor = RGB(0, 0, 150)
                        .MarkerBackgroundColor = RGB(0, 0, 150)

                        For i As Integer = 1 To model.rowNames.Length
                            .Points(i).HasDataLabel = True
                            .Points(i).DataLabel.Text = MultivariateChartPresentation.CorrespondenceLabel(model, True, i - 1)
                        Next
                    End With
                End If

                .SeriesCollection.NewSeries
                seriesID += 1
                With .SeriesCollection(seriesID)
                    .XValues = ChartReferenceSeries.Horizontal(udPlotAxisX.Min, udPlotAxisX.Max, 0).XValues
                    .Values = MultivariatePlotGeometry.ZeroPair()
                    .Name = MultivariateChartPresentation.YZeroName
                    .MarkerStyle = XlMarkerStyle.xlMarkerStyleNone
                    .Border.Color = RGB(0, 0, 0)
                    With .Format.Line
                        .Visible = True
                        .Weight = 0.5
                    End With
                End With

                .SeriesCollection.NewSeries
                seriesID += 1
                With .SeriesCollection(seriesID)
                    .XValues = MultivariatePlotGeometry.ZeroPair()
                    .Values = ChartReferenceSeries.Vertical(0, udPlotAxisY.Min, udPlotAxisY.Max).YValues
                    .Name = MultivariateChartPresentation.XZeroName
                    .MarkerStyle = XlMarkerStyle.xlMarkerStyleNone
                    .Border.Color = RGB(0, 0, 0)
                    With .Format.Line
                        .Visible = True
                        .Weight = 0.5
                    End With
                End With

                'Bind the actual coordinate/reference series before native axis setup.
                .Axes(XlAxisType.xlValue).MajorGridlines.Delete
                .Axes(XlAxisType.xlCategory).MinimumScale = udPlotAxisX.Min
                .Axes(XlAxisType.xlCategory).MaximumScale = udPlotAxisX.Max
                .Axes(XlAxisType.xlCategory).MajorUnit = udPlotAxisX.Scale
                .Axes(XlAxisType.xlValue).CrossesAt = -1.0E+100
                .Axes(XlAxisType.xlCategory).CrossesAt = -1.0E+100
                .Axes(XlAxisType.xlValue).MinimumScale = udPlotAxisY.Min
                .Axes(XlAxisType.xlValue).MaximumScale = udPlotAxisY.Max
                .Axes(XlAxisType.xlValue).MajorUnit = udPlotAxisY.Scale

                Try
                    If Not MultivariateChartPresentation.ShowCorrespondenceRows(model) Then
                        .HasLegend = False
                    Else
                        For i As Integer = 4 To 3 Step -1
                            .Legend.LegendEntries(i).Delete
                        Next
                    End If
                Catch
                End Try

                Dim pct As Double(,) = model.Percents
                .Axes(XlAxisType.xlValue, XlAxisGroup.xlPrimary).HasTitle = False
                .Axes(XlAxisType.xlValue, XlAxisGroup.xlPrimary).HasTitle = True
                .Axes(XlAxisType.xlValue, XlAxisGroup.xlPrimary).AxisTitle.Text = MultivariateChartPresentation.CorrespondenceCaption(pct(1, 0), 2)
                .Axes(XlAxisType.xlCategory, XlAxisGroup.xlPrimary).HasTitle = False
                .Axes(XlAxisType.xlCategory, XlAxisGroup.xlPrimary).HasTitle = True
                .Axes(XlAxisType.xlCategory, XlAxisGroup.xlPrimary).AxisTitle.Text = MultivariateChartPresentation.CorrespondenceCaption(pct(0, 0), 1)
                .ChartTitle.Text = MultivariateChartPresentation.CorrespondenceTitle
                .ChartTitle.Font.Bold = True
            End With
            FitMapPlotArea(figure, udPlotAxisX.Max - udPlotAxisX.Min, udPlotAxisY.Max - udPlotAxisY.Min)
            If chartShape IsNot Nothing Then ChartAccessibility.Apply(ChartSemanticDescription.Create(
                MultivariateChartPresentation.CorrespondenceTitle, "Axis 1", "Axis 2",
                "Columns use circles; rows, when present, use triangles. Zero guides mark coordinate origins, not significance thresholds. No confidence region is plotted.",
                seriesNames:=If(MultivariateChartPresentation.ShowCorrespondenceRows(model), New String(){"Columns", "Rows"}, New String(){"Columns"})),
                Sub(value) chartShape.AlternativeText = value)
            Catch failure As Exception
                Try
                    If chartShape IsNot Nothing Then
                        chartShape.Delete()
                    ElseIf figure IsNot Nothing Then
                        figure.Delete()
                    End If
                Catch cleanup As Exception
                    failure.Data("OwnedChartCleanupFailure") = cleanup
                End Try
                Throw
            End Try
        End Sub

        Private Shared Sub FitMapPlotArea(chart As Chart, xSpan As Double, ySpan As Double)
            'Measure after title, legend, native axes and labels have been set.
            Try
                chart.Refresh()
                Dim area As PlotArea = chart.PlotArea
                Dim width = area.InsideWidth
                Dim height = area.InsideHeight
                If width <= 0.0R OrElse height <= 0.0R Then Return
                Dim target = CorrespondenceMapLayout.EqualUnits(
                    New ChartLabelBounds(area.InsideLeft, area.InsideTop, width, height), xSpan, ySpan)
                area.Position = XlChartElementPosition.xlChartElementPositionCustom
                area.InsideWidth = target.Width
                area.InsideHeight = target.Height
                area.InsideLeft = target.X
                area.InsideTop = target.Y
                chart.Refresh()
            Catch unavailable As COMException
                'Keep the editable map on hosts that reject manual plot-area layout.
            End Try
        End Sub

    End Class

End Namespace
