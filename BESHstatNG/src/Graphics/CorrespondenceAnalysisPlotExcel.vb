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
                ExcelChartAxes.PlaceBottom(figure)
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
            ExcelChartAxes.PlaceBottom(figure)
            FitEqualPlotUnits(figure, udPlotAxisX.Max - udPlotAxisX.Min, udPlotAxisY.Max - udPlotAxisY.Min)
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

        Friend Shared Sub FitEqualPlotUnits(chart As Chart, xSpan As Double, ySpan As Double)
            'Measure after title, legend, native axes and labels have been set.
            Try
                chart.Refresh()
                Dim area As PlotArea = chart.PlotArea
                Dim width = area.InsideWidth
                Dim height = area.InsideHeight
                If width <= 0.0R OrElse height <= 0.0R Then Return
                ApplyEqualPlotArea(chart, area, New ChartLabelBounds(area.InsideLeft, area.InsideTop, width, height), xSpan, ySpan)
            Catch unavailable As COMException
                'Keep the editable chart when Excel declines explicit plot-area layout.
            End Try
        End Sub

        Friend Shared Sub FitPcaScorePlotArea(chart As Chart, xScale As ChartAxisScaleResult, yScale As ChartAxisScaleResult)
            Try
                chart.Refresh()
                Dim area As PlotArea = chart.PlotArea
                Dim width = area.InsideWidth, height = area.InsideHeight
                If Not FinitePositive(width) OrElse Not FinitePositive(height) Then Return
                Dim available As New ChartLabelBounds(area.InsideLeft, area.InsideTop, width, height)
                Dim limits = PcaAxisLayout.Expand(available, xScale.Min, xScale.Max, yScale.Min, yScale.Max, True, True)
                If limits.XMinimum = xScale.Min AndAlso limits.XMaximum = xScale.Max AndAlso
                   limits.YMinimum = yScale.Min AndAlso limits.YMaximum = yScale.Max Then
                    ApplyEqualPlotArea(chart, area, available, xScale.Max - xScale.Min, yScale.Max - yScale.Min)
                    Return
                End If

                Dim xAxis As Axis = DirectCast(chart.Axes(XlAxisType.xlCategory), Axis)
                Dim yAxis As Axis = DirectCast(chart.Axes(XlAxisType.xlValue), Axis)
                RequestPcaAxis(xAxis, limits.XMinimum, limits.XMaximum, xScale, width,
                               PcaHorizontalTickSpacing(limits.XMinimum, limits.XMaximum))
                RequestPcaAxis(yAxis, limits.YMinimum, limits.YMaximum, yScale, height, 18.0R)
                chart.Refresh()
                Dim acceptedX = ReadPcaAxis(xAxis, xScale), acceptedY = ReadPcaAxis(yAxis, yScale)
                If Not acceptedX.HasValue OrElse Not acceptedY.HasValue Then Return
                chart.Refresh()
                width = area.InsideWidth
                height = area.InsideHeight
                If Not FinitePositive(width) OrElse Not FinitePositive(height) Then Return
                ApplyEqualPlotArea(chart, area, New ChartLabelBounds(area.InsideLeft, area.InsideTop, width, height),
                                   acceptedX.Value, acceptedY.Value)
            Catch unavailable As COMException
                'The existing editable drawing retains its original data and eligible display limits.
            End Try
        End Sub

        Private Shared Function ReadPcaAxis(axis As Axis, original As ChartAxisScaleResult) As Double?
            Dim minimum = axis.MinimumScale, maximum = axis.MaximumScale
            If minimum <= original.Min AndAlso maximum >= original.Max AndAlso FinitePositive(maximum - minimum) Then
                Return maximum - minimum
            End If
            'Restore the previously configured display if the host clamped into the data.
            axis.MinimumScale = original.Min
            axis.MaximumScale = original.Max
            axis.MajorUnit = original.Scale
            minimum = axis.MinimumScale
            maximum = axis.MaximumScale
            If minimum <= original.Min AndAlso maximum >= original.Max AndAlso FinitePositive(maximum - minimum) Then
                Return maximum - minimum
            End If
            Return Nothing
        End Function

        Private Shared Sub RequestPcaAxis(axis As Axis, minimum As Double, maximum As Double,
                                          original As ChartAxisScaleResult, length As Double, spacing As Double)
            If minimum < original.Min Then axis.MinimumScale = minimum
            If maximum > original.Max Then axis.MaximumScale = maximum
            Dim major = PcaAxisLayout.AutomaticMajorUnit(minimum, maximum, length, spacing)
            If FinitePositive(major) Then axis.MajorUnit = major
        End Sub

        Private Shared Function PcaHorizontalTickSpacing(minimum As Double, maximum As Double) As Double
            Dim extreme = Math.Max(Math.Abs(minimum), Math.Abs(maximum))
            Return If(extreme >= 1000000.0R OrElse extreme < 0.001R, 100.0R, 52.0R)
        End Function

        Private Shared Function FinitePositive(value As Double) As Boolean
            Return value > 0.0R AndAlso Not Double.IsInfinity(value)
        End Function

        Private Shared Sub ApplyEqualPlotArea(chart As Chart, area As PlotArea, available As ChartLabelBounds,
                                              xSpan As Double, ySpan As Double)
            Dim target = CorrespondenceMapLayout.EqualUnits(available, xSpan, ySpan)
            area.Position = XlChartElementPosition.xlChartElementPositionCustom
            area.InsideWidth = target.Width
            area.InsideHeight = target.Height
            area.InsideLeft = target.X
            area.InsideTop = target.Y
            chart.Refresh()
        End Sub

    End Class

End Namespace
