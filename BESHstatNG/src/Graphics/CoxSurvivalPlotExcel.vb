Option Explicit On
Imports BESHStatNG.Core

Imports Microsoft.Office.Interop.Excel
Imports BESHStatNG.Excel.Common

Namespace graphics

    ''' <summary>
    ''' Excel-specific renderer for Cox proportional hazards survival plots.
    ''' </summary>
    ''' <remarks>
    ''' This class intentionally lives in the graphics/Excel adapter layer rather than in
    ''' <c>CoxPH</c>.  The Cox model class should compute survival data only; worksheet
    ''' and chart creation belongs to the Excel-DNA front end.
    ''' </remarks>
    Public NotInheritable Class CoxSurvivalPlotExcel

        Private Sub New()
        End Sub

        ''' <summary>
        ''' Adds a Cox baseline survival plot to the supplied Excel worksheet.
        ''' </summary>
        Public Shared Sub PlotCox(ws As Worksheet,
                                  survTime() As Double,
                                  survProb() As Double,
                                  Optional lTop As Long = 100,
                                  Optional lLeft As Long = 100)
            CreateCoxPlot(ws, survTime, survProb, lTop, lLeft)
        End Sub

        Friend Shared Function CreateCoxPlot(ws As Worksheet, survTime() As Double, survProb() As Double,
                                             Optional lTop As Long = 100, Optional lLeft As Long = 100,
                                             Optional width As Double? = Nothing, Optional height As Double? = Nothing) As Chart
            If ws Is Nothing Then Throw New ArgumentNullException(NameOf(ws))
            CoxCurveGeometry.Validate(survTime, survProb)
            If survTime.Length = 0 Then Return Nothing

            'subroutine adds Adjusted survival and Cumulative hazards plots
            'inputs:
            '   survTime()      - array of distinct survival times
            '   survProb()      - corresponding array of survival probabilities
            '   lTop            - top coordinate of the plot
            '   lLeft           - left coordinate of the plot

            'compute optimal scaling
            Dim udPlotAxisX = CoxCurveGeometry.Axis(survTime)
            Dim yMax As Double = SurvivalChartPresentation.MaximumProbability
            Dim majorUnit As Double = SurvivalChartPresentation.ProbabilityMajorUnit

            Dim chartShape = If(width.HasValue AndAlso height.HasValue,
                ws.Shapes.AddChart(Left:=lLeft, Top:=lTop, Width:=width.GetValueOrDefault(), Height:=height.GetValueOrDefault()),
                ws.Shapes.AddChart(Left:=lLeft, Top:=lTop))
            Try
            With chartShape
                With .Chart
                    .ChartType = XlChartType.xlXYScatterLinesNoMarkers

                    'delete extra series
                    Do Until .SeriesCollection.Count = 0
                        .SeriesCollection(1).Delete
                    Loop

                    With .Axes(XlAxisType.xlValue)
                        .MinimumScale = 0
                        .MaximumScale = yMax
                        .MajorUnit = majorUnit
                        .MajorGridlines.Delete
                    End With
                    .Axes(XlAxisType.xlCategory).MinimumScale = 0
                    .Axes(XlAxisType.xlCategory).MaximumScale = udPlotAxisX.Max

                    .SeriesCollection.NewSeries
                    With .SeriesCollection(1)
                        .Name = SurvivalChartPresentation.BaselineName
                        .XValues = CoxCurveGeometry.Snapshot(survTime)
                        .Values = CoxCurveGeometry.Snapshot(survProb)
                        .Border.Color = RGB(155, 0, 0)
                        With .Format.Line
                            .Visible = True
                            .ForeColor.TintAndShade = 0
                            .ForeColor.Brightness = 0
                        End With
                    End With

                    Try 'add title and axis labels
                        .HasTitle = False
                        .HasTitle = True
                        .ChartTitle.Text = SurvivalChartPresentation.CoxTitle
                        .Axes(XlAxisType.xlValue, XlAxisGroup.xlPrimary).HasTitle = False
                        .Axes(XlAxisType.xlValue, XlAxisGroup.xlPrimary).HasTitle = True
                        .Axes(XlAxisType.xlValue, XlAxisGroup.xlPrimary).AxisTitle.Text = SurvivalChartPresentation.ProbabilityTitle
                        .Axes(XlAxisType.xlCategory, XlAxisGroup.xlPrimary).HasTitle = False
                        .Axes(XlAxisType.xlCategory, XlAxisGroup.xlPrimary).HasTitle = True
                        .Axes(XlAxisType.xlCategory, XlAxisGroup.xlPrimary).AxisTitle.Text = SurvivalChartPresentation.CoxTimeTitle
                    Catch
                    End Try
                End With
                ExcelChartAxes.PlaceBottom(chartShape.Chart)
                ChartAccessibility.Apply(LegacyChartDescriptions.Cox(False), Sub(value) chartShape.AlternativeText = value)
            End With
            Return chartShape.Chart
            Catch failure As Exception
                Try
                    chartShape.Delete()
                Catch cleanup As Exception
                    failure.Data("OwnedChartCleanupFailure") = cleanup
                End Try
                Throw
            End Try
        End Function

        Friend Shared Sub CompleteOwnedCoxPlot(appendAdjusted As System.Action, assignDescription As System.Action(Of String), retireOwned As System.Action)
            If appendAdjusted Is Nothing Then Throw New ArgumentNullException(NameOf(appendAdjusted))
            If assignDescription Is Nothing Then Throw New ArgumentNullException(NameOf(assignDescription))
            If retireOwned Is Nothing Then Throw New ArgumentNullException(NameOf(retireOwned))
            Try
                appendAdjusted()
                ChartAccessibility.Apply(LegacyChartDescriptions.Cox(True), assignDescription)
            Catch failure As Exception
                Try
                    retireOwned()
                Catch cleanup As Exception
                    failure.Data("OwnedChartCleanupFailure") = cleanup
                End Try
                Throw
            End Try
        End Sub

    End Class

End Namespace
