Option Explicit On
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Core.regression
Imports Microsoft.Office.Interop.Excel

Namespace graphics

    ''' <summary>
    ''' Creates a calibration plot for binary probabilistic models.
    ''' </summary>
    ''' <remarks>
    ''' <para>
    ''' A calibration plot compares the mean predicted probability in each bin with the
    ''' observed event rate in the same bin. Perfect calibration would place all points
    ''' on the diagonal reference line <c>y = x</c>.
    ''' </para>
    ''' <para>
    ''' This class is intentionally lightweight and mirrors the style of the existing
    ''' plotting helpers such as <see cref="ROC"/>. It expects pre-computed bin summaries,
    ''' typically produced by <c>regression.BinaryClassificationReporting.BuildCalibrationBins</c>.
    ''' </para>
    ''' <para>
    ''' The chart includes:
    ''' </para>
    ''' <list type="bullet">
    '''   <item><description>Calibration points: x = mean predicted probability, y = observed event rate.</description></item>
    '''   <item><description>Diagonal reference line <c>y = x</c>.</description></item>
    '''   <item><description>Axis scaling fixed to the probability range [0,1].</description></item>
    '''   <item><description>Chart title and axis labels suitable for workbook output.</description></item>
    ''' </list>
    ''' <para>
    ''' Confidence limits are carried in the input rows and can be surfaced later through
    ''' manual Excel error bars if desired. The first implementation focuses on the core
    ''' point-vs-reference-line plot.
    ''' </para>
    ''' </remarks>
    Public Class CalibrationPlot

        ''' <summary>Calibration rows used for plotting.</summary>
        Private ReadOnly pRows As IList(Of Global.BESHStatNG.Core.regression.CalibrationBinSummary)

        ''' <summary>Optional chart title.</summary>
        Private ReadOnly pTitle As String

        ''' <summary>
        ''' Initializes a new calibration plot from pre-computed calibration-bin summaries.
        ''' </summary>
        ''' <param name="rows">
        ''' Calibration-bin summaries. Each row should contain at least:
        ''' <list type="bullet">
        '''   <item><description><c>MeanPredicted</c> — mean fitted probability in the bin.</description></item>
        '''   <item><description><c>ObservedRate</c> — empirical event rate in the bin.</description></item>
        ''' </list>
        ''' </param>
        ''' <param name="title">Optional chart title. Default is <c>Calibration plot</c>.</param>
        Public Sub New(rows As IList(Of Global.BESHStatNG.Core.regression.CalibrationBinSummary), Optional title As String = "Calibration plot")
            Me.pRows = rows
            Me.pTitle = If(String.IsNullOrWhiteSpace(title), "Calibration plot", title)
        End Sub

        ''' <summary>
        ''' Adds a calibration plot to the supplied worksheet.
        ''' </summary>
        ''' <param name="ws">Worksheet that will receive the chart.</param>
        ''' <param name="left">Optional left position in points. Default 10.</param>
        ''' <param name="top">Optional top position in points. Default 10.</param>
        ''' <param name="width">Optional chart width in points. Default 320.</param>
        ''' <param name="height">Optional chart height in points. Default 270.</param>
        ''' <returns>
        ''' The created Excel chart, or <c>Nothing</c> when there are no plottable calibration points.
        ''' </returns>
        Friend Sub ReplaySeries(bind As BindRegressionChartSeries)
            Dim projection As New CalibrationSeriesData(Me.pRows)
            If projection.Count = 0 Then Return
            BindSeries(projection, bind)
        End Sub

        Private Shared Sub BindSeries(projection As CalibrationSeriesData, bind As BindRegressionChartSeries)
            Dim reference = projection.Reference
            bind(1, XlChartType.xlXYScatter, "Calibration", projection.XValues, projection.YValues)
            bind(2, XlChartType.xlXYScatterLinesNoMarkers, "Reference line", reference.XValues, reference.YValues)
        End Sub

        Public Function addCalibrationPlot(ws As Worksheet,
                                           Optional left As Double = 10,
                                           Optional top As Double = 10,
                                           Optional width As Double = 320,
                                           Optional height As Double = 270) As Chart
            If ws Is Nothing Then Return Nothing
            If Me.pRows Is Nothing OrElse Me.pRows.Count = 0 Then Return Nothing

            Dim projection As New CalibrationSeriesData(Me.pRows)
            If projection.Count = 0 Then Return Nothing
            Dim axis As ChartAxisScaleResult = projection.Axis

            Dim shp = ws.Shapes.AddChart(Left:=left, Top:=top, Width:=width, Height:=height)
            Try
            Dim chart = shp.Chart
            With chart
                .ChartType = XlChartType.xlXYScatter

                Do Until .SeriesCollection.Count = 0
                    .SeriesCollection(1).Delete
                Loop

                BindSeries(projection, Sub(index, kind, name, x, y)
                                           Dim target = chart.SeriesCollection.NewSeries()
                                           target.Name = name
                                           target.XValues = x
                                           target.Values = y
                                           target.ChartType = kind
                                       End Sub)

                With .SeriesCollection(1)
                    .MarkerStyle = 8
                    .MarkerSize = 6
                    .Format.Line.Visible = False
                    .MarkerForegroundColor = RGB(70, 70, 70)
                    .MarkerBackgroundColor = RGB(70, 70, 70)
                End With

                ' Reference line y = x
                With .SeriesCollection(2)
                    .Border.Color = RGB(0, 0, 0)
                    With .Format.Line
                        .Visible = True
                        .Weight = 1.25
                    End With
                End With

                With .Axes(XlAxisType.xlCategory)
                    .MinimumScale = axis.Min
                    .MaximumScale = axis.Max
                    .CrossesAt = 0
                    .MajorUnit = axis.Scale
                    .HasTitle = False
                    .HasTitle = True
                    .AxisTitle.Text = "Mean predicted probability"
                    Try
                        .MajorGridlines.Delete()
                    Catch
                    End Try
                End With

                With .Axes(XlAxisType.xlValue)
                    .MinimumScale = axis.Min
                    .MaximumScale = axis.Max
                    .MajorUnit = axis.Scale
                    .HasTitle = False
                    .HasTitle = True
                    .AxisTitle.Text = "Observed event rate"
                    Try
                        .MajorGridlines.Delete()
                    Catch
                    End Try
                End With

                Try
                    .Legend.Position = XlLegendPosition.xlLegendPositionBottom
                Catch
                End Try

                .HasTitle = False
                .HasTitle = True
                .ChartTitle.Text = Me.pTitle
            End With

            ExcelChartAxes.PlaceBottom(shp.Chart)
            ChartAccessibility.Apply(ChartSemanticDescription.Create(If(String.IsNullOrWhiteSpace(pTitle), "Calibration plot", pTitle), "Mean predicted probability", "Observed event rate",
                "The identity diagonal represents perfect calibration; points are the existing observed bin summaries, not confidence intervals."),
                Sub(value) shp.AlternativeText = value)
            Return shp.Chart
            Catch failure As Exception
                Try
                    shp.Delete()
                Catch cleanup As Exception
                    failure.Data("OwnedChartCleanupFailure") = cleanup
                End Try
                Throw
            End Try
        End Function
    End Class
End Namespace
