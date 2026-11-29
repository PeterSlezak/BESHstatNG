Option Explicit On
' Host net48 project convention (NormalPlot.vb / ChartingFunc.vb): Option Explicit On only,
' because the Office PIA exposes late-bound members; portable Core/Common stay Option Strict On.

Imports System
Imports System.Linq
Imports Microsoft.Office.Interop.Excel

Namespace graphics

    ''' <summary>04A.69 Normal Plot output selection: ordinary chart, detrended chart
    ''' and/or the existing descriptive table. Pure validation used before any destination
    ''' creation; descriptive-only is valid when selected, no output at all is rejected.</summary>
    Public NotInheritable Class NormalPlotChartSelection69
        Public Sub New(ordinary As Boolean, detrended As Boolean, descriptive As Boolean)
            Me.Ordinary = ordinary : Me.Detrended = detrended : Me.Descriptive = descriptive
        End Sub

        Public ReadOnly Property Ordinary As Boolean
        Public ReadOnly Property Detrended As Boolean
        Public ReadOnly Property Descriptive As Boolean

        Public ReadOnly Property AnyChart As Boolean
            Get
                Return Ordinary OrElse Detrended
            End Get
        End Property

        Public ReadOnly Property AnyOutput As Boolean
            Get
                Return AnyChart OrElse Descriptive
            End Get
        End Property

        ''' <summary>Returns "" when the selection is valid, otherwise an explicit
        ''' user-facing validation message (shown before any destination creation).</summary>
        Public Function Validate() As String
            If Not AnyOutput Then Return "Select at least one output: Normal Q-Q Plot, Detrended Normal Q-Q Plot or Full Descriptive Statistics."
            Return ""
        End Function
    End Class

    ''' <summary>04A.69 pure, renderer-neutral detrended chart plan built from the reviewed
    ''' 68 spec (no second score/line/residual computation). Carries the marker-only data
    ''' series (observed X, signed delta), the two-point horizontal zero reference, titles,
    ''' and finite axis scales whose Y bounds always include zero and all deltas (valid for
    ''' positive-only, negative-only and all-zero residual series). All getters copy.</summary>
    Public NotInheritable Class DetrendedNormalPlotPlan69
        Private ReadOnly seriesXData() As Double, seriesYData() As Double, zeroXData() As Double, zeroYData() As Double
        Private ReadOnly xScaleData As Global.BESHStatNG.ChartAxisScaleResult, yScaleData As Global.BESHStatNG.ChartAxisScaleResult

        Private Sub New(seriesXData() As Double, seriesYData() As Double, zeroXData() As Double, zeroYData() As Double,
                        chartTitle As String, chartSubtitle As String, xAxisTitle As String, yAxisTitle As String,
                        xScaleData As Global.BESHStatNG.ChartAxisScaleResult, yScaleData As Global.BESHStatNG.ChartAxisScaleResult,
                        diagnostic As String, available As Boolean)
            Me.seriesXData = Copy(seriesXData) : Me.seriesYData = Copy(seriesYData) : Me.zeroXData = Copy(zeroXData) : Me.zeroYData = Copy(zeroYData)
            Me.ChartTitle = If(chartTitle, "") : Me.ChartSubtitle = If(chartSubtitle, "")
            Me.XAxisTitle = If(xAxisTitle, "") : Me.YAxisTitle = If(yAxisTitle, "")
            Me.xScaleData = xScaleData : Me.yScaleData = yScaleData
            Me.Diagnostic = If(diagnostic, "") : Me.Available = available
        End Sub

        Private Shared Function Copy(values() As Double) As Double()
            Return If(values Is Nothing, Nothing, DirectCast(values.Clone(), Double()))
        End Function

        Public Shared Function Build(spec As ExcelCommon.DetrendedNormalPlotSpec68, varName As String) As DetrendedNormalPlotPlan69
            If spec Is Nothing Then Return New DetrendedNormalPlotPlan69(Array.Empty(Of Double)(), Array.Empty(Of Double)(), Array.Empty(Of Double)(), Array.Empty(Of Double)(), "", "", "", "", Nothing, Nothing, "Detrended normal Q-Q: missing 68 spec.", False)
            If Not spec.Available Then Return New DetrendedNormalPlotPlan69(Array.Empty(Of Double)(), Array.Empty(Of Double)(), Array.Empty(Of Double)(), Array.Empty(Of Double)(), spec.ChartTitle, "", spec.XAxisTitle, spec.YAxisTitle, Nothing, Nothing, spec.Diagnostic, False)
            Dim x = spec.X, delta = spec.Delta
            Dim name = If(varName, "")
            Dim xLo = x(0), xHi = x(x.Length - 1)
            Dim yLo = Math.Min(0.0R, delta.Min()), yHi = Math.Max(0.0R, delta.Max())
            Dim xScale = Global.BESHStatNG.ChartAxisScalingCore.Compute(xLo, xHi)
            Dim yScale = Global.BESHStatNG.ChartAxisScalingCore.Compute(yLo, yHi)
            Dim subtitle = name & " — " & spec.ScoreMethod & " scores / " & spec.LineMethod & " reference line"
            Return New DetrendedNormalPlotPlan69(x, delta, spec.ZeroLineX, spec.ZeroLineY, spec.ChartTitle, subtitle,
                                                 "Observed: " & name, "Deviation from normal (signed delta, normal-score units)",
                                                 xScale, yScale, "", True)
        End Function

        Public ReadOnly Property Available As Boolean
        Public ReadOnly Property Diagnostic As String
        Public ReadOnly Property ChartTitle As String
        Public ReadOnly Property ChartSubtitle As String
        Public ReadOnly Property XAxisTitle As String
        Public ReadOnly Property YAxisTitle As String
        Public ReadOnly Property SeriesName As String = "Deviation from normal"
        Public ReadOnly Property ZeroLineName As String = "Zero reference"
        Public ReadOnly Property Width As Double = 480.0R
        Public ReadOnly Property Height As Double = 300.0R

        Public ReadOnly Property SeriesX As Double()
            Get
                Return Copy(seriesXData)
            End Get
        End Property

        Public ReadOnly Property SeriesY As Double()
            Get
                Return Copy(seriesYData)
            End Get
        End Property

        Public ReadOnly Property ZeroLineX As Double()
            Get
                Return Copy(zeroXData)
            End Get
        End Property

        Public ReadOnly Property ZeroLineY As Double()
            Get
                Return Copy(zeroYData)
            End Get
        End Property

        Public ReadOnly Property XScale As Global.BESHStatNG.ChartAxisScaleResult
            Get
                Return xScaleData
            End Get
        End Property

        Public ReadOnly Property YScale As Global.BESHStatNG.ChartAxisScaleResult
            Get
                Return yScaleData
            End Get
        End Property
    End Class

    ''' <summary>04A.69 narrow chart surface. PIA-free so managed tests can record it;
    ''' production implements it over a real Worksheet. Render returns the owned chart
    ''' identity (ChartObject in production).</summary>
    Public Interface IDetrendedChartSurface69
        Function Render(plan As DetrendedNormalPlotPlan69, left As Double, top As Double, width As Double, height As Double) As Object
    End Interface

    ''' <summary>04A.69 production route: guards availability (an unavailable spec never
    ''' yields a false empty/zero plot) and delegates rendering to the surface.</summary>
    Public Module DetrendedNormalPlotChart69
        Public Function RenderDetrendedChart(surface As IDetrendedChartSurface69, plan As DetrendedNormalPlotPlan69, left As Double, top As Double) As Object
            If surface Is Nothing Then Throw New ArgumentNullException(NameOf(surface))
            If plan Is Nothing Then Throw New ArgumentNullException(NameOf(plan))
            If Not plan.Available Then Throw New InvalidOperationException(plan.Diagnostic)
            Return surface.Render(plan, left, top, plan.Width, plan.Height)
        End Function
    End Module

    ''' <summary>04A.69 native renderer for the detrended normal Q-Q chart: one marker-only
    ''' XY scatter series (no connecting line) plus one two-point horizontal zero reference
    ''' series (line, no markers), finite axis bounds including zero, explicit anchor, and the
    ''' owned ChartObject returned for later positioning. Incomplete creations are deleted
    ''' before the exception propagates; unrelated charts/cells are never touched.</summary>
    Public NotInheritable Class ExcelDetrendedChartSurface69
        Implements IDetrendedChartSurface69

        Private ReadOnly ws As Worksheet

        Public Sub New(ws As Worksheet)
            If ws Is Nothing Then Throw New ArgumentNullException(NameOf(ws))
            Me.ws = ws
        End Sub

        Public Function Render(plan As DetrendedNormalPlotPlan69, left As Double, top As Double, width As Double, height As Double) As Object Implements IDetrendedChartSurface69.Render
            If plan Is Nothing Then Throw New ArgumentNullException(NameOf(plan))
            If Not plan.Available Then Throw New InvalidOperationException(plan.Diagnostic)
            Dim shape As Shape = ws.Shapes.AddChart()
            Try
                shape.Left = CSng(left) : shape.Top = CSng(top) : shape.Width = CSng(width) : shape.Height = CSng(height)
                Dim ch As Chart = shape.Chart
                With ch
                    .ChartType = XlChartType.xlXYScatter
                    Do Until .SeriesCollection.Count = 0
                        .SeriesCollection(1).Delete()
                    Loop
                    .Legend.Delete()
                    .Axes(XlAxisType.xlValue).MajorGridlines.Delete
                    .Axes(XlAxisType.xlCategory).MinimumScale = plan.XScale.Min
                    .Axes(XlAxisType.xlCategory).MaximumScale = plan.XScale.Max
                    .Axes(XlAxisType.xlCategory).MajorUnit = plan.XScale.Scale
                    .Axes(XlAxisType.xlValue).MinimumScale = plan.YScale.Min
                    .Axes(XlAxisType.xlValue).MaximumScale = plan.YScale.Max
                    .Axes(XlAxisType.xlValue).MajorUnit = plan.YScale.Scale
                    .Axes(XlAxisType.xlValue).CrossesAt = -1.0E+100
                    .Axes(XlAxisType.xlCategory).CrossesAt = -1.0E+100

                    .SeriesCollection.NewSeries()
                    With .SeriesCollection(1)
                        .XValues = plan.SeriesX
                        .Values = plan.SeriesY
                        .Name = plan.SeriesName
                        .MarkerStyle = 8
                        .MarkerSize = 5
                        .MarkerForegroundColor = RGB(100, 100, 100)
                        .Format.Fill.Visible = False
                    End With

                    .SeriesCollection.NewSeries()
                    With .SeriesCollection(2)
                        .XValues = plan.ZeroLineX
                        .Values = plan.ZeroLineY
                        .Name = plan.ZeroLineName
                        .MarkerStyle = XlMarkerStyle.xlMarkerStyleNone
                        .Border.Color = RGB(255, 0, 0)
                        With .Format.Line
                            .Visible = True
                            .ForeColor.RGB = RGB(255, 0, 0)
                            .Weight = 1.5
                        End With
                    End With

                    ApplyTitles(ch, plan)
                End With
                Return ch.Parent
            Catch
                Try
                    shape.Delete()
                Catch
                End Try
                Throw
            End Try
        End Function

        ' Separate method because a Try block cannot contain On Error statements.
        Private Shared Sub ApplyTitles(ch As Chart, plan As DetrendedNormalPlotPlan69)
            With ch
                On Error Resume Next
                .Axes(XlAxisType.xlValue, XlAxisGroup.xlPrimary).HasTitle = False
                .Axes(XlAxisType.xlValue, XlAxisGroup.xlPrimary).HasTitle = True
                .Axes(XlAxisType.xlValue, XlAxisGroup.xlPrimary).AxisTitle.Text = plan.YAxisTitle
                .Axes(XlAxisType.xlCategory, XlAxisGroup.xlPrimary).HasTitle = False
                .Axes(XlAxisType.xlCategory, XlAxisGroup.xlPrimary).HasTitle = True
                .Axes(XlAxisType.xlCategory, XlAxisGroup.xlPrimary).AxisTitle.Text = plan.XAxisTitle
                .HasTitle = False
                .HasTitle = True
                .ChartTitle.Text = plan.ChartTitle & vbLf & plan.ChartSubtitle
                On Error GoTo 0
            End With
        End Sub
    End Class
End Namespace
