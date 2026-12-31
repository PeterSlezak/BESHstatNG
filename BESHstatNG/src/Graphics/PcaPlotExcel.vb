Option Explicit On
Imports System
Imports BESHStatNG.Core
Imports BESHStatNG.Core.Multivariate

Imports System.Linq
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Core.AppInfrastructure, BESHStatNG.AppInfrastructure
Imports Microsoft.Office.Interop.Excel

Namespace graphics

    ''' <summary>
    ''' Excel-specific renderer for PCA plots.
    ''' </summary>
    ''' <remarks>
    ''' This adapter keeps worksheet/chart creation out of the PCA statistical model class.
    ''' The PCA class should compute scores, loadings, eigenvalues, and explained-variance
    ''' data only; Excel chart rendering belongs to the Excel-DNA graphics/front-end layer.
    ''' </remarks>
    Public NotInheritable Class PcaPlotExcel

        Private Sub New()
        End Sub

        ''' <summary>
        ''' Creates a 3D scatter plot of variable loadings on PC1, PC2, and PC3.
        ''' </summary>
        Public Shared Sub LoadingPlot3D(model As Global.BESHStatNG.Core.Multivariate.PCA)
            LoadingPlot3DCaptured(model, Function() DirectCast(AppGlobals.app.ActiveWorkbook.Charts.Add(), Chart))
        End Sub

        Friend Shared Sub LoadingPlot3DCaptured(model As Global.BESHStatNG.Core.Multivariate.PCA, create As Func(Of Object))
            If model Is Nothing Then Throw New ArgumentNullException(NameOf(model))
            If model.PlotComponentCount < 3 Then Exit Sub

            Dim loadings As Double(,) = model.GetLoadings
            Dim pc1() As Double = MultivariatePlotGeometry.Column(loadings, 0)
            Dim pc2() As Double = MultivariatePlotGeometry.Column(loadings, 1)
            Dim pc3() As Double = MultivariatePlotGeometry.Column(loadings, 2)
            Dim pct() As Double = model.PercentExpl
            Dim available() As Boolean = model.StandardizedColumnAvailable
            SetConstantOrigins(available, pc1, pc2, pc3)

            Dim XYZ As New XYZscatter
            With XYZ
                .ChartName = MultivariateChartPresentation.PcaLoading3DName
                .dataInputs(pc1, pc2, pc3)
                .axesLabelInputs(MultivariateChartPresentation.ComponentCaption(pct(0), 0, False),
                                 MultivariateChartPresentation.ComponentCaption(pct(1), 1, False),
                                 MultivariateChartPresentation.ComponentCaption(pct(2), 2, False))
                .showPlanePointInputs(True, True, True, 3, 3, 3)
                .ScaleAxis(False)
                .settingsInputs(True, True, True)
                .SetDataLabels(LoadingLabels(model.VariableNames, available))
                .DrawCaptured(Nothing, create)
            End With
        End Sub

        ''' <summary>
        ''' Creates a 2D scatter plot of variable loadings on PC1 vs PC2.
        ''' </summary>
        Public Shared Sub LoadingPlot2D(model As Global.BESHStatNG.Core.Multivariate.PCA)
            LoadingPlot2DCaptured(model, Function() DirectCast(AppGlobals.app.ActiveWorkbook.Charts.Add(), Chart))
        End Sub

        Friend Shared Sub LoadingPlot2DCaptured(model As Global.BESHStatNG.Core.Multivariate.PCA, create As Func(Of Object))
            If model Is Nothing Then Throw New ArgumentNullException(NameOf(model))
            If model.PlotComponentCount < 2 Then Exit Sub

            Dim loadings As Double(,) = model.GetLoadings
            Dim varNames() As String = model.VariableNames
            Dim available() As Boolean = model.StandardizedColumnAvailable
            Dim pct() As Double = model.PercentExpl

            Dim pc1() As Double = MultivariatePlotGeometry.Column(loadings, 0)
            Dim pc2() As Double = MultivariatePlotGeometry.Column(loadings, 1)
            SetConstantOrigins(available, pc1, pc2)
            Dim axes = MultivariatePlotGeometry.SymmetricAxes(pc1, pc2)
            Dim udAxisX As ChartAxisScaleResult = axes.X
            Dim udAxisY As ChartAxisScaleResult = axes.Y

            OwnedChartSheet.Render(create,
                Sub(figure)
            With figure
                .Name = MultivariateChartPresentation.PcaLoading2DName
                .ChartType = XlChartType.xlXYScatter

                Do Until .SeriesCollection.Count = 0
                    .SeriesCollection(1).Delete
                Loop

                ConfigureScatterAxes(.Axes(XlAxisType.xlCategory), udAxisX)
                ConfigureScatterAxes(.Axes(XlAxisType.xlValue), udAxisY)

                Dim series_id As Integer = 0
                AddLoadingSeries2D(.SeriesCollection, pc1, pc2, varNames, available, series_id)

                AddZeroLines(.SeriesCollection, series_id, udAxisX, udAxisY)
                DeleteLegendIfPresent(figure)
                SetAxisTitles(figure,
                              MultivariateChartPresentation.ComponentCaption(pct(0), 0, False),
                              MultivariateChartPresentation.ComponentCaption(pct(1), 1, False),
                              MultivariateChartPresentation.PcaLoadingTitle)
            End With
                CorrespondenceAnalysisPlotExcel.FitEqualPlotUnits(figure, udAxisX.Max - udAxisX.Min, udAxisY.Max - udAxisY.Min)
                End Sub)
        End Sub

        ''' <summary>
        ''' Creates a 3D scatter plot of observation scores on PC1, PC2, and PC3.
        ''' </summary>
        Public Shared Sub ScorePlot3D(model As Global.BESHStatNG.Core.Multivariate.PCA,
                                      Optional rowLabels() As String = Nothing,
                                      Optional groupLabels() As String = Nothing)
            ScorePlot3DCaptured(model, Function() DirectCast(AppGlobals.app.ActiveWorkbook.Charts.Add(), Chart), rowLabels, groupLabels)
        End Sub

        Friend Shared Sub ScorePlot3DCaptured(model As Global.BESHStatNG.Core.Multivariate.PCA, create As Func(Of Object),
                                      Optional rowLabels() As String = Nothing,
                                      Optional groupLabels() As String = Nothing,
                                      Optional groupKeys() As String = Nothing)
            If model Is Nothing Then Throw New ArgumentNullException(NameOf(model))
            If model.PlotComponentCount < 3 Then Exit Sub

            Dim scores As Double(,) = model.ReducedDataset
            Dim pc1() As Double = MultivariatePlotGeometry.Column(scores, 0)
            Dim pc2() As Double = MultivariatePlotGeometry.Column(scores, 1)
            Dim pc3() As Double = MultivariatePlotGeometry.Column(scores, 2)
            Dim pct() As Double = model.PercentExpl
            Dim n As Integer = model.ObservationCount

            Dim scoreLabels() As String = MultivariateChartPresentation.ScoreLabels(model, rowLabels)
            Dim normalizedGroups() As String = MultivariateChartPresentation.NormalizeGroups(groupLabels, n)

            Dim XYZ As New XYZscatter
            With XYZ
                .ChartName = MultivariateChartPresentation.PcaScore3DName
                .dataInputs(pc1, pc2, pc3)
                .axesLabelInputs(MultivariateChartPresentation.ComponentCaption(pct(0), 0, True),
                                 MultivariateChartPresentation.ComponentCaption(pct(1), 1, False),
                                 MultivariateChartPresentation.ComponentCaption(pct(2), 2, True))
                .showPlanePointInputs(True, True, True, 3, 3, 3)
                .ScaleAxis(False)
                .settingsInputs(True, True, True)
                .SetDataLabels(scoreLabels)
                If normalizedGroups IsNot Nothing Then
                    .SetPcaGroups(normalizedGroups, groupKeys)
                End If
                .DrawCaptured(Nothing, create)
            End With
        End Sub

        ''' <summary>
        ''' Creates a 2D scatter plot of observation scores on PC1 vs PC2.
        ''' </summary>
        Public Shared Sub ScorePlot2D(model As Global.BESHStatNG.Core.Multivariate.PCA,
                                      Optional rowLabels() As String = Nothing,
                                      Optional groupLabels() As String = Nothing)
            ScorePlot2DCaptured(model, Function() DirectCast(AppGlobals.app.ActiveWorkbook.Charts.Add(), Chart), rowLabels, groupLabels)
        End Sub

        Friend Shared Sub ScorePlot2DCaptured(model As Global.BESHStatNG.Core.Multivariate.PCA, create As Func(Of Object),
                                      Optional rowLabels() As String = Nothing,
                                      Optional groupLabels() As String = Nothing,
                                      Optional groupKeys() As String = Nothing)
            If model Is Nothing Then Throw New ArgumentNullException(NameOf(model))
            If model.PlotComponentCount < 2 Then Exit Sub

            Dim scores As Double(,) = model.ReducedDataset
            Dim n As Integer = model.ObservationCount
            Dim pct() As Double = model.PercentExpl
            Dim scoreLabels() As String = MultivariateChartPresentation.ScoreLabels(model, rowLabels)
            Dim normalizedGroups() As String = MultivariateChartPresentation.NormalizeGroups(groupLabels, n)

            Dim pc1() As Double = MultivariatePlotGeometry.Column(scores, 0)
            Dim pc2() As Double = MultivariatePlotGeometry.Column(scores, 1)
            Dim axes = MultivariatePlotGeometry.Axes(pc1, pc2)
            Dim udAxisX As ChartAxisScaleResult = axes.X
            Dim udAxisY As ChartAxisScaleResult = axes.Y

            OwnedChartSheet.Render(create,
                Sub(figure)
            With figure
                .Name = MultivariateChartPresentation.PcaScore2DName
                .ChartType = XlChartType.xlXYScatter

                Do Until .SeriesCollection.Count = 0
                    .SeriesCollection(1).Delete
                Loop

                ConfigureScatterAxes(.Axes(XlAxisType.xlCategory), udAxisX)
                ConfigureScatterAxes(.Axes(XlAxisType.xlValue), udAxisY)

                Dim seriesId As Integer = 0
                Dim groupSeriesCount As Integer = AddScoreSeries2D(.SeriesCollection,
                                                                    pc1,
                                                                    pc2,
                                                                    scoreLabels,
                                                                    normalizedGroups,
                                                                    seriesId,
                                                                    modelRowIds:=model.RowIds,
                                                                    groupKeys:=groupKeys)

                AddZeroLines(.SeriesCollection, seriesId, udAxisX, udAxisY)
                ConfigureScoreLegend(figure, groupSeriesCount)
                SetAxisTitles(figure,
                              MultivariateChartPresentation.ComponentCaption(pct(0), 0, True),
                              MultivariateChartPresentation.ComponentCaption(pct(1), 1, False),
                              MultivariateChartPresentation.PcaScoreTitle)
            End With
                CorrespondenceAnalysisPlotExcel.FitPcaScorePlotArea(figure, udAxisX, udAxisY)
                End Sub)
        End Sub

        ''' <summary>
        ''' Creates a PCA biplot (scores + loading vectors) in the PC1/PC2 plane.
        ''' </summary>
        Public Shared Sub Biplot(model As Global.BESHStatNG.Core.Multivariate.PCA,
                                 Optional c As Double = 1.0,
                                 Optional rowLabels() As String = Nothing,
                                 Optional groupLabels() As String = Nothing)
            BiplotCaptured(model, Function() DirectCast(AppGlobals.app.ActiveWorkbook.Charts.Add(), Chart), c, rowLabels, groupLabels)
        End Sub

        Friend Shared Sub BiplotCaptured(model As Global.BESHStatNG.Core.Multivariate.PCA, create As Func(Of Object),
                                 Optional c As Double = 1.0,
                                 Optional rowLabels() As String = Nothing,
                                 Optional groupLabels() As String = Nothing,
                                 Optional groupKeys() As String = Nothing)
            If model Is Nothing Then Throw New ArgumentNullException(NameOf(model))
            If model.PlotComponentCount < 2 Then Exit Sub
            If c < 0.0 Or c > 1.0 Then CoreServices.Errors.LogAndThrow(New ArgumentException("biplot 'scale' is outside of range [0, 1]"))

            Dim titl As String = MultivariateChartPresentation.BiplotDescription(c)

            Dim scores As Double(,) = model.ReducedDataset
            Dim loadings As Double(,) = model.GetLoadings
            Dim varNames() As String = model.VariableNames
            Dim available() As Boolean = model.StandardizedColumnAvailable
            Dim eigenvalues() As Double = model.Eigenvalues
            Dim pct() As Double = model.PercentExpl
            Dim n As Integer = model.ObservationCount
            Dim p As Integer = model.VariableCount
            Dim scoreLabels() As String = MultivariateChartPresentation.ScoreLabels(model, rowLabels)
            Dim normalizedGroups() As String = MultivariateChartPresentation.NormalizeGroups(groupLabels, n)

            Dim coordinates = MultivariatePlotGeometry.Biplot(scores, loadings, eigenvalues, n, p, c)
            Dim pc1() As Double = coordinates.ScoreX
            Dim pc2() As Double = coordinates.ScoreY
            Dim Load1() As Double = coordinates.LoadingX
            Dim Load2() As Double = coordinates.LoadingY
            SetConstantOrigins(available, Load1, Load2)
            Dim axes = MultivariatePlotGeometry.CombinedAxes(pc1, pc2, Load1, Load2)
            Dim udAxisX As ChartAxisScaleResult = axes.X
            Dim udAxisY As ChartAxisScaleResult = axes.Y

            OwnedChartSheet.Render(create,
                Sub(figure)
            With figure
                .Name = MultivariateChartPresentation.BiplotName(c)
                .ChartType = XlChartType.xlXYScatter

                Do Until .SeriesCollection.Count = 0
                    .SeriesCollection(1).Delete
                Loop

                ConfigureScatterAxes(.Axes(XlAxisType.xlCategory), udAxisX)
                ConfigureScatterAxes(.Axes(XlAxisType.xlValue), udAxisY)

                Dim series_id As Integer = 0
                Dim groupSeriesCount As Integer = AddScoreSeries2D(.SeriesCollection,
                                                                    pc1,
                                                                    pc2,
                                                                    scoreLabels,
                                                                    normalizedGroups,
                                                                    series_id,
                                                                    MultivariateChartPresentation.BiplotTitlePrefix & titl,
                                                                    model.RowIds,
                                                                    groupKeys)

                AddLoadingSeries2D(.SeriesCollection, Load1, Load2, varNames, available, series_id)

                AddZeroLines(.SeriesCollection, series_id, udAxisX, udAxisY)
                ConfigureScoreLegend(figure, groupSeriesCount)
                SetAxisTitles(figure,
                              MultivariateChartPresentation.ComponentCaption(pct(0), 0, False),
                              MultivariateChartPresentation.ComponentCaption(pct(1), 1, False),
                              MultivariateChartPresentation.BiplotTitlePrefix & titl)
            End With
                CorrespondenceAnalysisPlotExcel.FitPcaScorePlotArea(figure, udAxisX, udAxisY)
                End Sub)
        End Sub

        ''' <summary>
        ''' Creates a scree plot of eigenvalues versus component index.
        ''' </summary>
        Public Shared Sub ScreePlot(model As Global.BESHStatNG.Core.Multivariate.PCA)
            ScreePlotCaptured(model, Function() DirectCast(AppGlobals.app.ActiveWorkbook.Charts.Add(), Chart))
        End Sub

        Friend Shared Sub ScreePlotCaptured(model As Global.BESHStatNG.Core.Multivariate.PCA, create As Func(Of Object))
            If model Is Nothing Then Throw New ArgumentNullException(NameOf(model))
            If model.PlotComponentCount < 1 Then Exit Sub

            Dim pct() As Double = model.PercentExpl
            Dim p As Integer = model.VariableCount

            OwnedChartSheet.Render(create,
                Sub(figure)
            With figure
                .Name = MultivariateChartPresentation.ScreeName
                .ChartType = XlChartType.xlXYScatter

                Do Until .SeriesCollection.Count = 0
                    .SeriesCollection(1).Delete
                Loop

                .SeriesCollection.NewSeries
                With .SeriesCollection(1)
                    .XValues = model.XaxisComponents
                    .Values = pct
                    .Name = MultivariateChartPresentation.PercentSeriesName
                    .Format.Line.Weight = 1.5
                    .MarkerStyle = 8
                    .MarkerSize = 5
                    .Border.Color = RGB(100, 100, 100)
                    .MarkerForegroundColor = RGB(100, 100, 100)
                    .MarkerBackgroundColor = RGB(100, 100, 100)

                    For i = 0 To p - 1
                        .points(i + 1).HasDataLabel = True
                        .points(i + 1).DataLabel.text = MultivariateChartPresentation.PercentLabel(pct(i))
                        .points(i + 1).DataLabel.Position = XlDataLabelPosition.xlLabelPositionAbove
                        .points(i + 1).DataLabel.Font.Size = 12
                    Next
                End With

                DeleteLegendIfPresent(figure)
                SetAxisTitles(figure,
                              MultivariateChartPresentation.ComponentAxisTitle,
                              MultivariateChartPresentation.VarianceAxisTitle,
                              MultivariateChartPresentation.ScreeName)
            End With
                End Sub)
        End Sub

        Private Shared Sub SetConstantOrigins(available() As Boolean, x() As Double, y() As Double, Optional z() As Double = Nothing)
            If available Is Nothing Then Return
            For index = 0 To available.Length - 1
                If available(index) Then Continue For
                x(index) = 0.0R
                y(index) = 0.0R
                If z IsNot Nothing Then z(index) = 0.0R
            Next
        End Sub

        Private Shared Function LoadingLabels(names() As String, available() As Boolean) As String()
            If names Is Nothing OrElse available Is Nothing Then Return names
            Dim firstConstant = Array.IndexOf(available, False)
            If firstConstant < 0 Then Return names

            'Constant variables share the same origin. Keep their captions in source order without stacking individual labels.
            Dim labels = DirectCast(names.Clone(), String())
            Dim originLabels As New Collections.Generic.List(Of String)
            For index = firstConstant To labels.Length - 1
                If available(index) Then Continue For
                originLabels.Add(labels(index))
                labels(index) = String.Empty
            Next
            labels(firstConstant) = String.Join(vbLf, originLabels)
            Return labels
        End Function

        Private Shared Sub AddLoadingSeries2D(seriesCollection As Object, x() As Double, y() As Double, names() As String,
                                             available() As Boolean, ByRef seriesId As Integer)
            Dim labels = LoadingLabels(names, available)
            Dim firstConstant = If(available Is Nothing, -1, Array.IndexOf(available, False))
            For sourceIndex = 0 To x.Length - 1
                Dim atOrigin = firstConstant >= 0 AndAlso Not available(sourceIndex)
                If atOrigin AndAlso sourceIndex <> firstConstant Then Continue For

                seriesCollection.NewSeries
                seriesId += 1
                Dim series As Object = seriesCollection(seriesId)
                Dim point As Object
                If atOrigin Then
                    series.ChartType = XlChartType.xlXYScatter
                    series.XValues = New Double() {0.0R}
                    series.Values = New Double() {0.0R}
                    series.Name = MultivariateChartPresentation.LoadingSeriesName(sourceIndex)
                    series.MarkerStyle = XlMarkerStyle.xlMarkerStyleCircle
                    series.MarkerSize = 5
                    series.MarkerForegroundColor = RGB(0, 0, 150)
                    series.MarkerBackgroundColor = RGB(0, 0, 150)
                    point = series.points(1)
                Else
                    series.ChartType = XlChartType.xlXYScatterLinesNoMarkers
                    series.XValues = MultivariatePlotGeometry.LoadingVector(x(sourceIndex))
                    series.Values = MultivariatePlotGeometry.LoadingVector(y(sourceIndex))
                    series.Name = MultivariateChartPresentation.LoadingSeriesName(sourceIndex)
                    series.Format.Line.Weight = 1
                    series.Format.Line.Visible = True
                    series.Format.Line.ForeColor.RGB = RGB(0, 0, 150)
                    series.Format.Line.EndArrowheadStyle = 2 'msoArrowheadTriangle
                    point = series.points(2)
                End If
                point.HasDataLabel = True
                point.DataLabel.text = labels(sourceIndex)
                point.DataLabel.Position = If(atOrigin, XlDataLabelPosition.xlLabelPositionRight, XlDataLabelPosition.xlLabelPositionAbove)
                point.DataLabel.Font.Size = 11
                point.DataLabel.Font.Color = RGB(0, 0, 150)
            Next
        End Sub

        Private Shared Function AddScoreSeries2D(seriesCollection As Object,
                                                 xValues() As Double,
                                                 yValues() As Double,
                                                 pointLabels() As String,
                                                 groupLabels() As String,
                                                 ByRef seriesId As Integer,
                                                 Optional ungroupedSeriesName As String = "Score plot",
                                                 Optional modelRowIds() As Integer = Nothing,
                                                 Optional groupKeys() As String = Nothing) As Integer
            Dim prepared = MultivariateChartPresentation.PartitionedPcaScoreSeries(xValues, yValues, pointLabels,
                groupLabels, ungroupedSeriesName, modelRowIds, groupKeys)
            If groupLabels Is Nothing Then
                Dim ungrouped = prepared(0)
                seriesCollection.NewSeries
                seriesId += 1
                With seriesCollection(seriesId)
                    .XValues = ungrouped.XValues
                    .Values = ungrouped.YValues
                    .Name = ungrouped.Name
                    .MarkerStyle = 8
                    .MarkerSize = 5
                    .MarkerForegroundColor = RGB(100, 100, 100)
                    .Format.Fill.Visible = False
                    AddPointLabels(.points, ungrouped.Labels)
                End With
                Return 0
            End If

            'First four colors/styles follow the classic PCA grouping convention shown in
            'the UI example (blue circle, orange triangle, gray diamond, yellow square).
            'Additional groups continue with clearly separated colors.
            Dim colors() As Integer = {
                RGB(79, 129, 189), RGB(247, 150, 70), RGB(166, 166, 166), RGB(255, 192, 0), RGB(148, 103, 189),
                RGB(140, 86, 75), RGB(227, 119, 194), RGB(44, 160, 44), RGB(23, 190, 207), RGB(214, 39, 40)
            }
            Dim markers() As XlMarkerStyle = {
                XlMarkerStyle.xlMarkerStyleCircle,
                XlMarkerStyle.xlMarkerStyleTriangle,
                XlMarkerStyle.xlMarkerStyleDiamond,
                XlMarkerStyle.xlMarkerStyleSquare,
                XlMarkerStyle.xlMarkerStyleX,
                XlMarkerStyle.xlMarkerStyleStar,
                XlMarkerStyle.xlMarkerStylePlus,
                XlMarkerStyle.xlMarkerStyleDash
            }

            For g As Integer = 0 To prepared.Count - 1
                Dim pointSeries = prepared(g)

                seriesCollection.NewSeries
                seriesId += 1
                With seriesCollection(seriesId)
                    .ChartType = XlChartType.xlXYScatter
                    .XValues = pointSeries.XValues
                    .Values = pointSeries.YValues
                    .Name = pointSeries.Name
                    .MarkerStyle = markers(g Mod markers.Length)
                    .MarkerSize = 6
                    .MarkerForegroundColor = colors(g Mod colors.Length)
                    .MarkerBackgroundColor = colors(g Mod colors.Length)
                    .Format.Fill.Visible = True
                    AddPointLabels(.points, pointSeries.Labels)
                End With
            Next

            Return prepared.Count
        End Function

        Private Shared Sub AddPointLabels(points As Object, labels() As String)
            If labels Is Nothing Then Exit Sub

            For i As Integer = 1 To labels.Length
                If labels(i - 1) <> String.Empty Then
                    points(i).HasDataLabel = True
                    points(i).DataLabel.text = labels(i - 1)
                    points(i).DataLabel.Position = XlDataLabelPosition.xlLabelPositionAbove
                    points(i).DataLabel.Font.Size = 8
                End If
            Next
        End Sub

        Private Shared Sub ConfigureScoreLegend(chart As Chart, groupSeriesCount As Integer)
            If Not MultivariateChartPresentation.ShowScoreLegend(groupSeriesCount) Then
                DeleteLegendIfPresent(chart)
                Exit Sub
            End If

            chart.HasLegend = True
            Try
                chart.Legend.Position = XlLegendPosition.xlLegendPositionRight
                Do While chart.Legend.LegendEntries.Count > groupSeriesCount
                    chart.Legend.LegendEntries(chart.Legend.LegendEntries.Count).Delete()
                Loop
            Catch
            End Try
        End Sub

        Private Shared Sub ConfigureScatterAxes(axis As Object, scale As ChartAxisScaleResult)
            With axis
                .MinimumScale = scale.Min
                .MaximumScale = scale.Max
                .MajorUnit = scale.Scale
                .CrossesAt = -1.0E+100
                .MajorTickMark = XlTickMark.xlTickMarkOutside
                .MajorGridlines.Delete
            End With
        End Sub

        Private Shared Sub AddZeroLines(seriesCollection As Object,
                                        ByRef seriesId As Integer,
                                        axisX As ChartAxisScaleResult,
                                        axisY As ChartAxisScaleResult)
            seriesCollection.NewSeries
            seriesId += 1
            With seriesCollection(seriesId)
                .XValues = ChartReferenceSeries.Horizontal(axisX.Min, axisX.Max, 0).XValues
                .Values = MultivariatePlotGeometry.ZeroPair()
                .Name = MultivariateChartPresentation.YZeroName
                .MarkerStyle = -4142
                .Border.Color = RGB(0, 0, 0)
                With .Format.Line
                    .Visible = True
                    .Weight = 1
                End With
            End With

            seriesCollection.NewSeries
            seriesId += 1
            With seriesCollection(seriesId)
                .XValues = MultivariatePlotGeometry.ZeroPair()
                .Values = ChartReferenceSeries.Vertical(0, axisY.Min, axisY.Max).YValues
                .Name = MultivariateChartPresentation.XZeroName
                .MarkerStyle = -4142
                .Border.Color = RGB(0, 0, 0)
                With .Format.Line
                    .Visible = True
                    .Weight = 1
                End With
            End With
        End Sub

        Private Shared Sub DeleteLegendIfPresent(chart As Chart)
            Try
                chart.Legend.Delete()
            Catch
            End Try
        End Sub

        Private Shared Sub SetAxisTitles(chart As Chart,
                                         xTitle As String,
                                         yTitle As String,
                                         chartTitle As String)
            With chart
                .Axes(XlAxisType.xlValue, XlAxisGroup.xlPrimary).HasTitle = False
                .Axes(XlAxisType.xlValue, XlAxisGroup.xlPrimary).HasTitle = True
                .Axes(XlAxisType.xlValue, XlAxisGroup.xlPrimary).AxisTitle.text = yTitle
                .Axes(XlAxisType.xlValue, XlAxisGroup.xlPrimary).AxisTitle.Font.Size = 16
                .Axes(XlAxisType.xlValue, XlAxisGroup.xlPrimary).TickLabels.Font.Size = 14
                .Axes(XlAxisType.xlCategory, XlAxisGroup.xlPrimary).HasTitle = False
                .Axes(XlAxisType.xlCategory, XlAxisGroup.xlPrimary).HasTitle = True
                .Axes(XlAxisType.xlCategory, XlAxisGroup.xlPrimary).AxisTitle.text = xTitle
                .Axes(XlAxisType.xlCategory, XlAxisGroup.xlPrimary).AxisTitle.Font.Size = 16
                .Axes(XlAxisType.xlCategory, XlAxisGroup.xlPrimary).TickLabels.Font.Size = 14
                ExcelChartAxes.PlaceBottom(chart)
                .HasTitle = False
                .HasTitle = True
                .ChartTitle.Text = chartTitle
                .ChartTitle.Font.Size = 18
                .ChartTitle.Font.Bold = True
            End With
        End Sub

    End Class

    ''' <summary>Retains the new chart-sheet identity and retires only that chart on a rendering fault.</summary>
    Friend NotInheritable Class OwnedChartSheet
        Private Sub New()
        End Sub

        Friend Shared Sub Render(create As Func(Of Object), render As System.Action(Of Chart))
            If create Is Nothing Then Throw New ArgumentNullException(NameOf(create))
            If render Is Nothing Then Throw New ArgumentNullException(NameOf(render))
            Dim owned As Chart = Nothing
            Try
                owned = DirectCast(create(), Chart)
                If owned Is Nothing Then Throw New InvalidOperationException("The chart factory returned no chart.")
                render(owned)
            Catch failure As Exception
                If owned IsNot Nothing Then
                    Try
                        owned.Delete()
                    Catch cleanup As Exception
                        failure.Data("OwnedChartCleanupFailure") = cleanup
                    End Try
                End If
                Throw
            End Try
        End Sub
    End Class

End Namespace
