Option Explicit On
Option Strict Off
Imports BESHStatNG.Core
Imports BESHStatNG.Core.survival

Imports Microsoft.Office.Interop.Excel
Imports System.Runtime.CompilerServices
Imports BESHStatNG.Excel.Common

Namespace graphics

    ''' <summary>
    ''' Excel-specific renderer for Kaplan-Meier survival curves.
    ''' The statistical calculation layer supplies a host-neutral plotting payload.
    ''' </summary>
    Public NotInheritable Class KaplanMeierPlotExcel

        Private Sub New()
        End Sub

        Public Shared Sub Plot(analysis As Global.BESHStatNG.Core.survival.Survival_KM_LR,
                               ws As Worksheet,
                               bPlotCI As Boolean,
                               bLegend As Boolean,
                               sTitle As String,
                               sXaxisUnit As String,
                               Optional alpha As Double = 0.05)
            If analysis Is Nothing Then Throw New ArgumentNullException(NameOf(analysis))
            Plot(analysis.GetKaplanMeierPlotData(alpha), ws, bPlotCI, bLegend, sTitle, sXaxisUnit)
        End Sub

        ' Payload overload only. The shipping renderer below retains its original series
        ' indexing, clipping, markers and native operations; Common performs no rendering.
        Public Shared Sub Plot(plotData As Global.BESHStatNG.Core.survival.KaplanMeierPlotData,
                               ws As Worksheet, bPlotCI As Boolean, bLegend As Boolean,
                               sTitle As String, sXaxisUnit As String)
            CreateKaplanMeierPlot(plotData, ws, bPlotCI, bLegend, sTitle, sXaxisUnit)
        End Sub

        Friend Shared Function CreateKaplanMeierPlot(plotData As Global.BESHStatNG.Core.survival.KaplanMeierPlotData,
                                                     ws As Worksheet, bPlotCI As Boolean, bLegend As Boolean,
                                                     sTitle As String, sXaxisUnit As String) As Shape
            If ws Is Nothing Then Throw New ArgumentNullException(NameOf(ws))
            Dim noGroups As Integer = plotData.GroupLabels.Length
            Dim bCen As Boolean
            Dim cenProbability() As Double = Nothing
            Dim cenTimes() As Double = Nothing
            Dim upCI() As Double = Nothing
            Dim lowCI() As Double = Nothing
            Dim time() As Double = Nothing
            Dim probability() As Double = Nothing

            Dim chartShape = ws.Shapes.AddChart
            Try
            With chartShape
                With .Chart
                    .ChartType = XlChartType.xlXYScatterLinesNoMarkers

                    Do Until .SeriesCollection.Count = 0
                        .SeriesCollection(1).Delete
                    Loop

                    With .Axes(XlAxisType.xlValue)
                        .MinimumScale = 0
                        .MaximumScale = SurvivalChartPresentation.MaximumProbability
                        .MajorUnit = SurvivalChartPresentation.ProbabilityMajorUnit
                        .MajorGridlines.Delete
                    End With
                    .Axes(XlAxisType.xlCategory).MinimumScale = 0

                    For i As Integer = 0 To noGroups - 1
                        Dim prepared = KaplanMeierSeriesGeometry.Survival(plotData, i)
                        time = prepared.XValues
                        probability = prepared.YValues

                        .SeriesCollection.NewSeries
                        With .SeriesCollection(i + 1)
                            .Name = SurvivalChartPresentation.SeriesName(plotData, i, KaplanMeierSeriesRole.Survival)
                            .XValues = time
                            .Values = probability
                            .Border.Color = graphics.GetColor(i + 1)
                            With .Format.Line
                                .Visible = True
                                .ForeColor.TintAndShade = 0
                                .Weight = 2.25
                                .DashStyle = SurvivalGroupDashStyle(i)
                                .ForeColor.Brightness = 0
                            End With
                        End With
                    Next

                    For i As Integer = noGroups To 2 * noGroups - 1
                        Dim groupIndex As Integer = i - noGroups
                        Dim prepared = KaplanMeierSeriesGeometry.Censor(plotData, groupIndex)
                        cenTimes = prepared.XValues
                        cenProbability = prepared.YValues
                        bCen = prepared.AssignValues

                        .SeriesCollection.NewSeries
                        If bCen Then
                            With .SeriesCollection(i + 1)
                                .XValues = cenTimes
                                .Values = cenProbability
                                .Name = SurvivalChartPresentation.SeriesName(plotData, groupIndex, KaplanMeierSeriesRole.Censor)
                                With .Format.Line
                                    .Visible = True
                                    .ForeColor.TintAndShade = 0
                                    .ForeColor.Brightness = 0
                                End With
                                .MarkerStyle = 9
                                .MarkerSize = 5
                                .ChartType = XlChartType.xlXYScatter
                                .MarkerForegroundColor = graphics.GetColor(groupIndex + 1)
                            End With
                        End If
                    Next

                    If bPlotCI Then
                        For i As Integer = 2 * noGroups To 3 * noGroups - 1
                            Dim groupIndex As Integer = i - 2 * noGroups
                        Dim prepared = KaplanMeierSeriesGeometry.Confidence(plotData, groupIndex, True)
                        time = prepared.XValues
                            upCI = prepared.YValues

                        .SeriesCollection.NewSeries
                            With .SeriesCollection(i + 1)
                                .Name = SurvivalChartPresentation.SeriesName(plotData, groupIndex, KaplanMeierSeriesRole.UpperConfidence)
                                .XValues = time
                                .Values = upCI
                                .Border.Color = graphics.GetColor(groupIndex + 1)
                                With .Format.Line
                                    .Visible = True
                                    .ForeColor.TintAndShade = 0
                                    .ForeColor.Brightness = 0
                                    .Weight = 1
                                    .DashStyle = 4
                                End With
                            End With
                        Next

                        For i As Integer = 3 * noGroups To 4 * noGroups - 1
                            Dim groupIndex As Integer = i - 3 * noGroups
                        Dim prepared = KaplanMeierSeriesGeometry.Confidence(plotData, groupIndex, False)
                        time = prepared.XValues
                            lowCI = prepared.YValues

                        .SeriesCollection.NewSeries
                            With .SeriesCollection(i + 1)
                                .Name = SurvivalChartPresentation.SeriesName(plotData, groupIndex, KaplanMeierSeriesRole.LowerConfidence)
                                .XValues = time
                                .Values = lowCI
                                .Border.Color = graphics.GetColor(groupIndex + 1)
                                With .Format.Line
                                    .Visible = True
                                    .ForeColor.TintAndShade = 0
                                    .ForeColor.Brightness = 0
                                    .Weight = 1
                                    .DashStyle = 4
                                End With
                            End With
                        Next
                    End If

                    Try
                        .HasTitle = False
                        .HasTitle = True
                        If sTitle <> String.Empty Then .ChartTitle.Text = sTitle
                        If sTitle = String.Empty Then .HasTitle = False
                        .Axes(XlAxisType.xlValue, XlAxisGroup.xlPrimary).HasTitle = False
                        .Axes(XlAxisType.xlValue, XlAxisGroup.xlPrimary).HasTitle = True
                        .Axes(XlAxisType.xlValue, XlAxisGroup.xlPrimary).AxisTitle.Text = SurvivalChartPresentation.ProbabilityTitle
                        .Axes(XlAxisType.xlCategory, XlAxisGroup.xlPrimary).HasTitle = False
                        .Axes(XlAxisType.xlCategory, XlAxisGroup.xlPrimary).HasTitle = True
                        .Axes(XlAxisType.xlCategory, XlAxisGroup.xlPrimary).AxisTitle.Text = SurvivalChartPresentation.KmTimeTitle(sXaxisUnit)
                    Catch
                    End Try

                    .HasTitle = True
                    .ChartTitle.Text = If(String.IsNullOrEmpty(sTitle), "Kaplan-Meier survival", sTitle) & Environment.NewLine &
                        LegacyChartDescriptions.KaplanMeierAnnotation(plotData, bPlotCI)
                    .ChartTitle.Font.Size = 11

                    For i As Integer = .SeriesCollection.Count To noGroups + 1 Step -1
                        .Legend.LegendEntries(i).Delete
                    Next

                    ExcelChartAxes.PlaceBottom(chartShape.Chart)
                    ChartAccessibility.Apply(LegacyChartDescriptions.KaplanMeier(plotData, bPlotCI, SurvivalChartPresentation.KmTimeTitle(sXaxisUnit)),
                        Sub(value) chartShape.AlternativeText = value)

                    If SurvivalChartPresentation.DeleteLegend(noGroups, bLegend) Then
                        Try
                            .Legend.Delete()
                        Catch
                        End Try
                    End If
                End With
            End With
            Return chartShape
            Catch failure As Exception
                Try
                    chartShape.Delete()
                Catch cleanup As Exception
                    failure.Data("OwnedChartCleanupFailure") = cleanup
                End Try
                Throw
            End Try
        End Function

        Private Shared Function SurvivalGroupDashStyle(group As Integer) As Integer
            If group < 0 Then Throw New ArgumentOutOfRangeException(NameOf(group))
            'Supported Office dash values: solid, dash, round-dot, dash-dot, dash-dot-dot, long-dash, long-dash-dot.
            Dim styles As Integer() = {1, 4, 3, 5, 6, 7, 8}
            Return styles(group Mod styles.Length)
        End Function
    End Class

End Namespace

Namespace survival

    ''' <summary>
    ''' Windows-host compatibility extension for the historical <c>Survival_KM_LR.AddKMplot</c> call pattern.
    ''' The survival calculation type itself lives in BESHStat.Core; all Excel Interop remains here.
    ''' </summary>
    Public Module KaplanMeierPlotExcelCompatibility

        <Extension()>
        Public Sub AddKMplot(analysis As Survival_KM_LR,
                         ws As Worksheet,
                         bPlotCI As Boolean,
                         bLegend As Boolean,
                         sTitle As String,
                         sXaxisUnit As String,
                         Optional alpha As Double = 0.05)
            graphics.KaplanMeierPlotExcel.Plot(analysis, ws, bPlotCI, bLegend, sTitle, sXaxisUnit, alpha)
        End Sub

    End Module

End Namespace
