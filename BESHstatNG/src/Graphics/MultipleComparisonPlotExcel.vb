Option Explicit On
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.parametric
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Excel.Common.ChartPreparation.ComparisonSeries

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

        Public Shared Function AddDunnettPlot(ws As Worksheet, scene As Global.BESHStatNG.Excel.Common.DunnettPlotScene, left As Double, top As Double,
                                               Optional cancellation As Func(Of Boolean)=Nothing) As Integer
            Dim diagnostic As String=""
            Dim data=DunnettMcp.Prepare(scene?.Source,diagnostic)
            If data Is Nothing Then Return 0
            Return AddDunnettData(ws,data,left,top,cancellation,ComparisonChartPolicy.DescribeDunnett(scene.Source),DunnettMcp.MarkerStyles(scene.Source))
        End Function

        Friend Shared Function AddDunnettData(ws As Worksheet, data As Global.BESHStatNG.Core.parametric.MultipleComparisonPlotData, left As Double, top As Double, cancellation As Func(Of Boolean)) As Integer
            If ws Is Nothing Then Throw New ArgumentNullException(NameOf(ws))
            RenderMcp(data,left,top,560,Function() ws.Shapes.AddChart(),cancellation)
            Return 1
        End Function
        Friend Shared Function AddHsuMcbData(ws As Worksheet, data As Global.BESHStatNG.Core.parametric.MultipleComparisonPlotData, left As Double, top As Double, cancellation As Func(Of Boolean)) As Integer
            If ws Is Nothing Then Throw New ArgumentNullException(NameOf(ws))
            RenderMcp(data,left,top,560,Function() ws.Shapes.AddChart(),cancellation)
            Return 1
        End Function

        Friend Shared Function AddDunnettData(ws As Worksheet, data As MultipleComparisonPlotData, left As Double, top As Double, cancellation As Func(Of Boolean), description As String, markerStyles As Integer()) As Integer
            If ws Is Nothing Then Throw New ArgumentNullException(NameOf(ws))
            RenderMcp(data,left,top,560,Function() ws.Shapes.AddChart(),cancellation,description,markerStyles)
            Return 1
        End Function
        Friend Shared Function AddHsuMcbData(ws As Worksheet, data As MultipleComparisonPlotData, left As Double, top As Double, cancellation As Func(Of Boolean), description As String) As Integer
            If ws Is Nothing Then Throw New ArgumentNullException(NameOf(ws))
            RenderMcp(data,left,top,560,Function() ws.Shapes.AddChart(),cancellation,description)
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
            Return CType(RenderMcp(data,left,top,width,Function() ws.Shapes.AddChart()),Chart)
        End Function

        ''' <summary>The existing MCP commands, shared by legacy and Dunnett routes.
        ''' The operation owns only the newly created shape, including on cancellation/fault.</summary>
        Friend Shared Function RenderMcp(data As Global.BESHStatNG.Core.parametric.MultipleComparisonPlotData, left As Double, top As Double, width As Double,
                                           create As Func(Of Object), Optional cancellation As Func(Of Boolean)=Nothing, Optional description As String=Nothing, Optional pointMarkerStyles As Integer()=Nothing) As Object
            Global.BESHStatNG.Excel.Common.ComparisonChartPolicy.ValidatePlotData(data)

            Dim n As Integer = data.Estimates.Length
            Dim markerStyles = If(pointMarkerStyles Is Nothing, Nothing, DirectCast(pointMarkerStyles.Clone(),Integer()))
            If markerStyles IsNot Nothing AndAlso (markerStyles.Length<>n OrElse markerStyles.Any(Function(style) style<>CInt(XlMarkerStyle.xlMarkerStyleCircle) AndAlso style<>CInt(XlMarkerStyle.xlMarkerStyleSquare) AndAlso style<>CInt(XlMarkerStyle.xlMarkerStyleDiamond))) Then
                Throw New ArgumentException("Dunnett marker roles must match the original ordered comparisons.",NameOf(pointMarkerStyles))
            End If
            Dim displayedLabels As String()=Nothing
            Dim height As Double = NativeLayoutHeight(data,displayedLabels)
            Dim prepared As New MultipleComparisonGeometry(data.Estimates, data.LowerLimits, data.UpperLimits)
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
                .Name = Global.BESHStatNG.Excel.Common.ComparisonChartPolicy.AxisTitle(data)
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
            AddComparisonLabels(ch.SeriesCollection(1), displayedLabels, strict:=data.ProcedureName="Dunnett" OrElse Global.BESHStatNG.Excel.Common.ComparisonChartPolicy.IsHsuMcb(data) OrElse
                {"Fisher's LSD", "Bonferroni", "Tukey-Kramer", "Games-Howell"}.Contains(data.ProcedureName))
            check()

            If markerStyles IsNot Nothing Then
                For index=0 To markerStyles.Length-1
                    ch.SeriesCollection(1).Points(index+1).MarkerStyle=markerStyles(index)
                Next
            End If
            ch.HasLegend = False
            ch.HasTitle = True
            ch.ChartTitle.Text = Global.BESHStatNG.Excel.Common.ComparisonChartPolicy.NativeTitle(data,markerStyles IsNot Nothing)
            ch.ChartTitle.Font.Size = 12
            ChartAccessibility.Apply(If(description, ComparisonChartPolicy.Describe(data)), Sub(value) shape.AlternativeText = value)
            check()
            Return ch
            Catch failure As Exception
                If shape IsNot Nothing Then
                    Try
                        shape.Delete()
                    Catch cleanup As Exception
                        failure.Data("OwnedChartCleanupFailure") = cleanup
                    End Try
                End If
                Throw
            End Try
        End Function

        Public Shared Function SuggestedHeight(data As Global.BESHStatNG.Core.parametric.MultipleComparisonPlotData) As Double
            Dim displayedLabels As String()=Nothing
            Return NativeLayoutHeight(data,displayedLabels)
        End Function

        Private Shared Function IsKnownLegacyComparison(data As MultipleComparisonPlotData) As Boolean
            Return data IsNot Nothing AndAlso {"Fisher's LSD", "Bonferroni", "Tukey-Kramer", "Games-Howell"}.Contains(data.ProcedureName)
        End Function

        Friend Shared Function PrepareLegacyCharts(data As System.Collections.Generic.IEnumerable(Of MultipleComparisonPlotData),
                                                   reports As System.Collections.Generic.ICollection(Of ResultTable)) As System.Collections.Generic.IReadOnlyList(Of MultipleComparisonPlotData)
            If data Is Nothing Then Throw New System.ArgumentNullException(NameOf(data))
            If reports Is Nothing Then Throw New System.ArgumentNullException(NameOf(reports))
            Dim available As New System.Collections.Generic.List(Of MultipleComparisonPlotData)
            For Each plot In data
                If IsKnownLegacyComparison(plot) Then
                    Try
                        Dim displayed As String()=Nothing
                        NativeLayoutHeight(plot,displayed)
                    Catch failure As System.Exception When TypeOf failure Is System.ArgumentException OrElse TypeOf failure Is System.InvalidOperationException
                        Dim warning As New ResultTable
                        warning.AddTitle(plot.ProcedureName & " chart unavailable")
                        warning.SetBody(New Object(,) {{failure.Message & " Statistical tables and other chart selections remain available."}})
                        reports.Add(warning)
                        Continue For
                    End Try
                End If
                available.Add(plot)
            Next
            Return available.AsReadOnly()
        End Function

        Private Shared Function NativeLayoutHeight(data As MultipleComparisonPlotData, ByRef displayedLabels As String()) As Double
            displayedLabels=If(data Is Nothing,Nothing,data.Labels)
            If IsKnownLegacyComparison(data) Then
                ComparisonChartPolicy.ValidatePlotData(data)
                displayedLabels=data.Labels.Select(AddressOf WrapLegacyLabel).ToArray()
                Dim lines=displayedLabels.Max(Function(label) label.Split(ChrW(10)).Length)
                Dim height=System.Math.Max(320.0,150.0+displayedLabels.Length*System.Math.Max(32.0,lines*11.0+12.0))
                If Double.IsNaN(height) OrElse Double.IsInfinity(height) OrElse height>6000.0 Then
                    Throw New System.InvalidOperationException("The selected comparison chart needs more than the supported 6000-point height to enclose all comparison labels; no chart was allocated.")
                End If
                Return height
            End If
            If data IsNot Nothing AndAlso data.ProcedureName="Dunnett" Then Return DunnettMcp.Height(data)
            If ComparisonChartPolicy.IsHsuMcb(data) Then Return HsuMcbMcp.Height(data)
            Return ComparisonSeriesPreparation.SuggestedHeight(data)
        End Function

        Private Shared Function WrapLegacyLabel(value As String) As String
            value=If(value,String.Empty)
            Dim index=0
            While index<value.Length
                Dim character=value(index)
                If Char.IsHighSurrogate(character) Then
                    If index+1>=value.Length OrElse Not Char.IsLowSurrogate(value(index+1)) Then Throw New System.InvalidOperationException("Comparison label contains invalid Unicode; no chart was allocated.")
                    index+=2
                Else
                    If Char.IsLowSurrogate(character) OrElse (Char.IsControl(character) AndAlso character<>ChrW(10) AndAlso character<>ChrW(13)) Then Throw New System.InvalidOperationException("Comparison label contains unsupported display characters; no chart was allocated.")
                    index+=1
                End If
            End While
            Dim lines As New System.Collections.Generic.List(Of String)
            For Each original In value.Replace(vbCrLf,vbLf).Replace(vbCr,vbLf).Split(ChrW(10))
                Dim remaining=original
                While remaining.Length>40
                    Dim cut=remaining.LastIndexOf(" "c,40,40)
                    If cut<16 Then cut=40
                    If Char.IsHighSurrogate(remaining(cut-1)) Then cut-=1
                    lines.Add(remaining.Substring(0,cut))
                    remaining=remaining.Substring(cut)
                    If remaining.StartsWith(" ",System.StringComparison.Ordinal) Then remaining=remaining.Substring(1)
                End While
                lines.Add(remaining)
            Next
            Return String.Join(vbLf,lines)
        End Function

        Private Shared Sub ConfigureAxes(ch As Object,
                                         data As Global.BESHStatNG.Core.parametric.MultipleComparisonPlotData,
                                         xScale As CHARTscale)
            With ch.Axes(XlAxisType.xlCategory, XlAxisGroup.xlPrimary)
                .MinimumScale = xScale.Min
                .MaximumScale = xScale.Max
                .MajorUnit = xScale.Scale
                .CrossesAt = xScale.Min
                .TickLabelPosition = XlTickLabelPosition.xlTickLabelPositionLow
                .MajorTickMark = XlTickMark.xlTickMarkOutside
                .HasTitle = True
                .AxisTitle.Text = Global.BESHStatNG.Excel.Common.ComparisonChartPolicy.AxisTitle(data)
            End With

            With ch.Axes(XlAxisType.xlValue, XlAxisGroup.xlPrimary)
                .MinimumScale = 0.5
                'Leave a little extra room above the first point for its data label.
                .MaximumScale = Global.BESHStatNG.Excel.Common.ComparisonChartPolicy.ValueAxisMaximum(data.Estimates.Length)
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
                For Each ordinal As Integer In Global.BESHStatNG.Excel.Common.ComparisonChartPolicy.LabelOrdinals(series.Points.Count, labels.Length)
                    Dim i As Integer = Global.BESHStatNG.Excel.Common.ComparisonChartPolicy.PointIndex(ordinal)
                    Dim point As Object = series.Points(i)
                    point.HasDataLabel = True
                    point.DataLabel.Text = Global.BESHStatNG.Excel.Common.ComparisonChartPolicy.LabelAt(labels, ordinal).Text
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
