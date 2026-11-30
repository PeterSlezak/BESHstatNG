Option Explicit On
Imports BESHStatNG.Core
Imports BESHStatNG.Core.parametric
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Excel.Common.Chart34.ComparisonSeries

Imports Microsoft.Office.Interop.Excel

Namespace graphics

    ''' <summary>
    ''' Draws a forest-style confidence-interval chart for one-way ANOVA
    ''' multiple-comparison results. Each point is the estimated difference of means,
    ''' the horizontal error bar is its confidence interval, and the vertical reference
    ''' line at zero indicates no difference.
    ''' </summary>
    Public NotInheritable Class MultipleComparisonPlotExcel

        Private Sub New()
        End Sub

        Public Shared Function AddDunnettPlot55(ws As Worksheet, scene As Global.BESHStatNG.Excel.Common.DunnettPlotScene55, left As Double, top As Double,
                                               Optional cancellation As Func(Of Boolean)=Nothing) As Integer
            Dim diagnostic As String=""
            Dim data=DunnettMcp55.Prepare(scene?.Source,diagnostic)
            If data Is Nothing Then Return 0
            Return AddDunnettData55(ws,data,left,top,cancellation)
        End Function

        Friend Shared Function AddDunnettData55(ws As Worksheet, data As Global.BESHStatNG.Core.parametric.MultipleComparisonPlotData, left As Double, top As Double, cancellation As Func(Of Boolean)) As Integer
            If ws Is Nothing Then Throw New ArgumentNullException(NameOf(ws))
            RenderMcp55(data,left,top,560,Function() ws.Shapes.AddChart(),cancellation)
            Return 1
        End Function
        Friend Shared Function AddHsuMcbData58(ws As Worksheet, data As Global.BESHStatNG.Core.parametric.MultipleComparisonPlotData, left As Double, top As Double, cancellation As Func(Of Boolean)) As Integer
            If ws Is Nothing Then Throw New ArgumentNullException(NameOf(ws))
            RenderMcp55(data,left,top,560,Function() ws.Shapes.AddChart(),cancellation)
            Return 1
        End Function

        ''' <summary>
        ''' Adds a multiple-comparison confidence-interval chart to an Excel worksheet.
        ''' </summary>
        Public Shared Function AddPlot(ws As Worksheet,
                                       data As Global.BESHStatNG.Core.parametric.MultipleComparisonPlotData,
                                       left As Double,
                                       top As Double,
                                       Optional width As Double = 560.0) As Chart
            If ws Is Nothing Then Throw New ArgumentNullException(NameOf(ws))
            Return CType(RenderMcp55(data,left,top,width,Function() ws.Shapes.AddChart()),Chart)
        End Function

        ''' <summary>The existing MCP commands, shared by legacy and Dunnett routes.
        ''' The operation owns only the newly created shape, including on cancellation/fault.</summary>
        Friend Shared Function RenderMcp55(data As Global.BESHStatNG.Core.parametric.MultipleComparisonPlotData, left As Double, top As Double, width As Double,
                                           create As Func(Of Object), Optional cancellation As Func(Of Boolean)=Nothing) As Object
            Global.BESHStatNG.Excel.Common.ComparisonChartPolicy35.ValidatePlotData(data)

            Dim n As Integer = data.Estimates.Length
            Dim height As Double = SuggestedHeight(data)
            Dim prepared As New MultipleComparisonGeometry35(data.Estimates, data.LowerLimits, data.UpperLimits)
            Dim y As Double() = prepared.YValues
            Dim plusError As Double() = prepared.PlusError
            Dim minusError As Double() = prepared.MinusError
            Dim minCI As Double = prepared.MinimumX
            Dim maxCI As Double = prepared.MaximumX
            Dim xScale As CHARTscale = ChartScaling(minCI, maxCI)

            Dim shape As Object=Nothing
            Dim check As System.Action=Sub()
                                    If cancellation IsNot Nothing AndAlso cancellation() Then Throw New OperationCanceledException("MCP chart creation cancelled.")
                                End Sub
            Try
            check()
            shape=create()
            check()
            shape.Left = CSng(left)
            shape.Top = CSng(top)
            shape.Width = CSng(width)
            shape.Height = CSng(height)

            Dim ch As Object = shape.Chart
            ch.ChartType = XlChartType.xlXYScatter

            Do Until ch.SeriesCollection.Count = 0
                ch.SeriesCollection(1).Delete()
            Loop

            'Estimated mean differences with custom horizontal confidence intervals.
            ch.SeriesCollection.NewSeries()
            'Dim estimateSeries As Series = CType(ch.SeriesCollection(1), Series)
            With ch.SeriesCollection(1)
                .Name = Global.BESHStatNG.Excel.Common.ComparisonChartPolicy35.AxisTitle(data)
                .XValues = data.Estimates
                .Values = y
                .ChartType = XlChartType.xlXYScatter
                .MarkerStyle = XlMarkerStyle.xlMarkerStyleCircle
                .MarkerSize = 7
                .MarkerForegroundColor = RGB(31, 78, 121)
                .MarkerBackgroundColor = RGB(31, 78, 121)
                .Format.Line.Visible = False
                .ErrorBar(Direction:=XlErrorBarDirection.xlX,
                          Include:=Constants.xlBoth,
                          Type:=XlErrorBarType.xlErrorBarTypeCustom,
                          Amount:=plusError,
                          MinusValues:=minusError)
                Try
                    .ErrorBars.EndStyle = 1 'xlCap
                    .ErrorBars.Format.Line.Weight = 1.25F
                    .ErrorBars.Format.Line.ForeColor.RGB = RGB(31, 78, 121)
                Catch
                    'Formatting is cosmetic; retain the chart if a particular Excel version
                    'does not expose ErrorBars.Format through COM.
                End Try
            End With

            'Zero-difference reference line.
            ch.SeriesCollection.NewSeries()
            With ch.SeriesCollection(2)
                .Name = "No difference"
                .XValues = prepared.ZeroReference.XValues
                .Values = prepared.ZeroReference.YValues
                .ChartType = XlChartType.xlXYScatterLinesNoMarkers
                .MarkerStyle = XlMarkerStyle.xlMarkerStyleNone
                .Format.Line.Visible = True
                .Format.Line.Weight = 1.0F
                .Format.Line.DashStyle = 4 'MsoLineDashStyle.msoLineDash
                .Format.Line.ForeColor.RGB = RGB(120, 120, 120)
            End With

            ConfigureAxes(ch, data, xScale)
            'Attach comparison labels to the actual mean-difference points, not to
            'the two-point zero-reference series. This keeps each comparison name
            'visually associated with its estimate and CI.
            AddComparisonLabels(ch.SeriesCollection(1), data.Labels, strict:=data.ProcedureName="Dunnett" OrElse Global.BESHStatNG.Excel.Common.ComparisonChartPolicy35.IsHsuMcb(data))
            check()

            ch.HasLegend = False
            ch.HasTitle = True
            ch.ChartTitle.Text = Global.BESHStatNG.Excel.Common.ComparisonChartPolicy35.BuildTitle(data)
            ch.ChartTitle.Font.Size = 12
            check()
            Return ch
            Catch
                If shape IsNot Nothing Then
                    Try
                        shape.Delete()
                    Catch
                        'Preserve the originating fault; never delete another chart.
                    End Try
                End If
                Throw
            End Try
        End Function

        Public Shared Function SuggestedHeight(data As Global.BESHStatNG.Core.parametric.MultipleComparisonPlotData) As Double
            If data IsNot Nothing AndAlso data.ProcedureName="Dunnett" Then Return DunnettMcp55.Height(data)
            If Global.BESHStatNG.Excel.Common.ComparisonChartPolicy35.IsHsuMcb(data) Then Return HsuMcbMcp58.Height(data)
            Return Global.BESHStatNG.Excel.Common.Chart34.ComparisonSeries.ComparisonSeriesPreparation34.SuggestedHeight(data)
        End Function

        Private Shared Sub ConfigureAxes(ch As Object,
                                         data As Global.BESHStatNG.Core.parametric.MultipleComparisonPlotData,
                                         xScale As CHARTscale)
            With ch.Axes(XlAxisType.xlCategory, XlAxisGroup.xlPrimary)
                .MinimumScale = xScale.Min
                .MaximumScale = xScale.Max
                .MajorUnit = xScale.Scale
                .CrossesAt = xScale.Min
                .HasTitle = True
                .AxisTitle.Text = Global.BESHStatNG.Excel.Common.ComparisonChartPolicy35.AxisTitle(data)
            End With

            With ch.Axes(XlAxisType.xlValue, XlAxisGroup.xlPrimary)
                .MinimumScale = 0.5
                'Leave a little extra room above the first point for its data label.
                .MaximumScale = Global.BESHStatNG.Excel.Common.ComparisonChartPolicy35.ValueAxisMaximum(data.Estimates.Length)
                .MajorUnit = 1.0
                .TickLabelPosition = XlTickLabelPosition.xlTickLabelPositionNone
                .HasMajorGridlines = False
                .CrossesAt = 0.5
            End With

            Try
                ch.Axes(XlAxisType.xlCategory, XlAxisGroup.xlPrimary).MajorGridlines.Delete()
            Catch
            End Try
        End Sub

        Private Shared Sub AddComparisonLabels(series As Object, labels() As String, Optional strict As Boolean=False)
            Try
                For Each ordinal As Integer In Global.BESHStatNG.Excel.Common.ComparisonChartPolicy35.LabelOrdinals(series.Points.Count, labels.Length)
                    Dim i As Integer = Global.BESHStatNG.Excel.Common.ComparisonChartPolicy35.PointIndex(ordinal)
                    Dim point As Object = series.Points(i)
                    point.HasDataLabel = True
                    point.DataLabel.Text = Global.BESHStatNG.Excel.Common.ComparisonChartPolicy35.LabelAt(labels, ordinal).Text
                    point.DataLabel.Position = XlDataLabelPosition.xlLabelPositionAbove
                    point.DataLabel.Font.Size = 8
                Next
            Catch
                If strict Then Throw
                'The chart remains useful even if an older Excel version rejects
                'individual data-label positioning.
            End Try
        End Sub

    End Class

End Namespace
