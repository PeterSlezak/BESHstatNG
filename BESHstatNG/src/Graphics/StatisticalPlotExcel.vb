Option Explicit On
Option Strict On
Imports BESHStatNG.Core.AppInfrastructure

Imports System
Imports System.Linq
Imports BESHStatNG.Excel.Common
Imports Microsoft.Office.Interop.Excel

' Configure only real, visible Cartesian axes on charts created by this add-in.
' Excel stores each crossing on the perpendicular axis. Low labels alone leave ticks at zero.
Friend NotInheritable Class ExcelChartAxes
    Private Sub New()
    End Sub

    Friend Shared Sub PlaceBottom(chart As Chart)
        PlaceBottom(DirectCast(chart.Axes(XlAxisType.xlCategory, XlAxisGroup.xlPrimary), Axis),
                    DirectCast(chart.Axes(XlAxisType.xlValue, XlAxisGroup.xlPrimary), Axis))
    End Sub

    Friend Shared Sub PlaceBottom(horizontal As Axis, vertical As Axis, Optional leftLabels As Boolean = False)
        vertical.Crosses = XlAxisCrosses.xlAxisCrossesMinimum
        OuterTicks(horizontal)
        If leftLabels Then
            horizontal.Crosses = XlAxisCrosses.xlAxisCrossesMinimum
            OuterTicks(vertical)
        End If
    End Sub

    Private Shared Sub OuterTicks(target As Axis)
        target.TickLabelPosition = XlTickLabelPosition.xlTickLabelPositionLow
        target.MajorTickMark = XlTickMark.xlTickMarkOutside
    End Sub
End Class

''' <summary>Typed native adapter for prepared scatter points and CI/reference segments.
''' It does not calculate statistics, identify an outlier or change a stored interval.</summary>
Public NotInheritable Class StatisticalPlotExcel
    Private Sub New()
    End Sub

    Public Shared Function AddPlot(ws As Worksheet, spec As StatisticalPlotSpec,
                                   left As Double, top As Double,
                                   Optional width As Double = 560.0R,
                                   Optional height As Double = 340.0R) As OwnedStatisticalChart
        If ws Is Nothing Then Throw New ArgumentNullException(NameOf(ws))
        ValidatePosition(left, top)
        ValidateDimensions({width, height})
        Return Render(Of OwnedStatisticalChart, Series)(spec,
            Function(chartType)
                'This is the first identity available from the native allocation. Retain it
                'before reading Chart, dimensions or any subsequent initialization property.
                Dim allocated As Shape = Nothing
                Try
                    allocated = ws.Shapes.AddChart(CType(chartType, XlChartType), left, top, width, height)
                    Return New OwnedStatisticalChart(allocated)
                Catch failure As Exception
                    If allocated IsNot Nothing Then
                        Try
                            allocated.Delete()
                        Catch cleanup As Exception
                            failure.Data("OwnedChartCleanupFailure") = cleanup
                            ReportCleanupFailure(cleanup, AddressOf LogCleanupFailure)
                            If Not TypeOf failure Is OperationCanceledException AndAlso Not TypeOf failure Is DocumentLifecycleException Then
                                Throw New AggregateException("Native chart allocation failed and owned cleanup is incomplete.", failure, cleanup)
                            End If
                        End Try
                    End If
                    Throw
                End Try
            End Function,
            Sub(owned)
                Dim chart As Chart = owned.Chart
                chart.DisplayBlanksAs = XlDisplayBlanksAs.xlNotPlotted
                chart.PlotVisibleOnly = False
                chart.ChartArea.AutoScaleFont = False
                Dim collection = DirectCast(chart.SeriesCollection(), SeriesCollection)
                Do While collection.Count > 0
                    DirectCast(collection.Item(1), Series).Delete()
                Loop
            End Sub,
            Function(owned) DirectCast(owned.Chart.SeriesCollection(), SeriesCollection).NewSeries(),
            AddressOf BindSeries,
            Sub(owned, prepared) Configure(owned.Chart, prepared),
            Sub(owned) owned.Chart.Refresh(),
            Sub(owned) owned.CaptureDimensions(),
            Sub(owned) owned.Delete(),
            AddressOf LogCleanupFailure,
            Sub(owned, description) owned.ApplyDescription(description))
    End Function

    Friend Shared Sub ReplaySeries(spec As StatisticalPlotSpec, bind As BindRegressionChartSeries)
        For index = 0 To spec.Series.Count - 1
            BindSeriesValues(spec.Series(index), index + 1, bind)
        Next
    End Sub

    Private Shared Sub BindSeriesValues(prepared As StatisticalPlotSeries, index As Integer, bind As BindRegressionChartSeries)
        bind(index, XlChartType.xlXYScatterLinesNoMarkers, prepared.Name, prepared.XValues, prepared.YValues)
    End Sub

    Private Shared Sub BindSeries(series As Series, prepared As StatisticalPlotSeries)
        series.AxisGroup = XlAxisGroup.xlPrimary
        BindSeriesValues(prepared, 1, Sub(index, kind, name, x, y)
                                         series.Name = name
                                         series.XValues = x
                                         series.Values = y
                                     End Sub)
        series.Smooth = False
        series.MarkerStyle = If(prepared.Markers,
                                If(prepared.Emphasis, XlMarkerStyle.xlMarkerStyleDiamond, XlMarkerStyle.xlMarkerStyleCircle),
                                XlMarkerStyle.xlMarkerStyleNone)
        If prepared.Markers Then
            series.MarkerSize = If(prepared.Emphasis, 9, 6)
            series.MarkerForegroundColor = prepared.Color
            series.MarkerBackgroundColor = prepared.Color
        End If
        series.Border.LineStyle = If(prepared.Connect,
                                     If(prepared.Dashed, XlLineStyle.xlDash, XlLineStyle.xlContinuous),
                                     XlLineStyle.xlLineStyleNone)
        If prepared.Connect Then
            series.Border.Color = prepared.Color
            series.Border.Weight = If(prepared.Emphasis, XlBorderWeight.xlMedium, XlBorderWeight.xlThin)
        End If
        Dim labels = prepared.Labels
        For index = 0 To labels.Length - 1
            If String.IsNullOrEmpty(labels(index)) Then Continue For
            Dim point = DirectCast(series.Points(index + 1), Microsoft.Office.Interop.Excel.Point)
            point.HasDataLabel = True
            point.DataLabel.Text = labels(index)
            point.DataLabel.Position = XlDataLabelPosition.xlLabelPositionAbove
            point.DataLabel.Font.Name = "Calibri"
            point.DataLabel.Font.Size = 9
        Next
    End Sub

    Private Shared Sub Configure(chart As Chart, spec As StatisticalPlotSpec)
        chart.ChartArea.Interior.Color = 16777215
        chart.PlotArea.Interior.Color = 16777215
        chart.HasTitle = True
        chart.ChartTitle.Text = spec.Title
        chart.ChartTitle.Font.Name = "Calibri"
        chart.ChartTitle.Font.Size = 12
        chart.HasLegend = True
        chart.Legend.Position = XlLegendPosition.xlLegendPositionBottom
        chart.Legend.Font.Name = "Calibri"
        chart.Legend.Font.Size = 9
        Dim horizontal = DirectCast(chart.Axes(XlAxisType.xlCategory, XlAxisGroup.xlPrimary), Axis)
        horizontal.ScaleType = If(spec.Logarithmic, XlScaleType.xlScaleLogarithmic, XlScaleType.xlScaleLinear)
        If spec.Logarithmic Then
            horizontal.LogBase = 10.0R
        Else
            horizontal.MajorUnit = spec.XMajorUnit
        End If
        horizontal.MinimumScale = spec.XMinimum
        horizontal.MaximumScale = spec.XMaximum
        horizontal.CrossesAt = spec.XMinimum
        horizontal.HasTitle = True
        horizontal.AxisTitle.Text = spec.XAxisTitle
        horizontal.TickLabels.NumberFormat = "General"
        horizontal.HasMajorGridlines = False
        Dim vertical = DirectCast(chart.Axes(XlAxisType.xlValue, XlAxisGroup.xlPrimary), Axis)
        vertical.ScaleType = XlScaleType.xlScaleLinear
        vertical.MinimumScale = spec.YMinimum
        vertical.MaximumScale = spec.YMaximum
        vertical.MajorUnit = spec.YMajorUnit
        ExcelChartAxes.PlaceBottom(horizontal, vertical)
        vertical.HasTitle = True
        vertical.AxisTitle.Text = spec.YAxisTitle
        vertical.TickLabels.NumberFormat = "0.#########"
        vertical.HasMajorGridlines = False
    End Sub

    ''' <summary>The actual native command sequence with an allocation-owned recording seam.
    ''' The series passed to bind is exactly the object returned by NewSeries.</summary>
    Friend Shared Function Render(Of TOwned As Class, TSeries As Class)(
        spec As StatisticalPlotSpec, allocate As Func(Of Integer, TOwned),
        initialize As Action(Of TOwned), newSeries As Func(Of TOwned, TSeries),
        bind As Action(Of TSeries, StatisticalPlotSeries), configure As Action(Of TOwned, StatisticalPlotSpec),
        finish As Action(Of TOwned), captureDimensions As Action(Of TOwned), discard As Action(Of TOwned),
        Optional cleanupFailure As Action(Of Exception) = Nothing,
        Optional describe As Action(Of TOwned, String) = Nothing) As TOwned
        If spec Is Nothing Then Throw New ArgumentNullException(NameOf(spec))
        If Not spec.Available Then Throw New InvalidOperationException(spec.Diagnostic)
        If allocate Is Nothing OrElse initialize Is Nothing OrElse newSeries Is Nothing OrElse bind Is Nothing OrElse
           configure Is Nothing OrElse finish Is Nothing OrElse captureDimensions Is Nothing OrElse discard Is Nothing Then
            Throw New ArgumentNullException(NameOf(allocate), "All native command callbacks are required.")
        End If
        Dim owned As TOwned = Nothing
        Try
            owned = allocate(CInt(XlChartType.xlXYScatterLinesNoMarkers))
            If owned Is Nothing Then Throw New InvalidOperationException("Native allocation returned no owned chart identity.")
            initialize(owned)
            For Each prepared In spec.Series
                Dim series = newSeries(owned)
                If series Is Nothing Then Throw New InvalidOperationException("NewSeries returned no series identity.")
                bind(series, prepared)
            Next
            configure(owned, spec)
            If describe IsNot Nothing Then describe(owned, ChartSemanticDescription.ForStatisticalPlot(spec))
            finish(owned)
            captureDimensions(owned)
            Return owned
        Catch failure As Exception
            If owned IsNot Nothing Then
                Try
                    discard(owned)
                Catch cleanup As Exception
                    failure.Data("OwnedChartCleanupFailure") = cleanup
                    ReportCleanupFailure(cleanup, cleanupFailure)
                    If Not TypeOf failure Is OperationCanceledException AndAlso Not TypeOf failure Is DocumentLifecycleException Then
                        Throw New AggregateException("Statistical chart creation failed and its owned shape could not be deleted.", failure, cleanup)
                    End If
                End Try
            End If
            Throw
        End Try
    End Function

    Friend Shared Function ValidateDimensions(dimensions As Double()) As Double()
        If dimensions Is Nothing OrElse dimensions.Length <> 2 OrElse Not Positive(dimensions(0)) OrElse Not Positive(dimensions(1)) Then
            Throw New InvalidOperationException("Owned chart dimensions must be two finite positive values.")
        End If
        Return DirectCast(dimensions.Clone(), Double())
    End Function

    Friend Shared Sub ValidatePosition(left As Double, top As Double)
        If Not Finite(left) OrElse Not Finite(top) Then Throw New InvalidOperationException("Chart position must be finite.")
    End Sub

    Friend Shared Function Finite(value As Double) As Boolean
        Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
    End Function

    Private Shared Function Positive(value As Double) As Boolean
        Return Finite(value) AndAlso value > 0
    End Function

    Friend Shared Sub ReportCleanupFailure(failure As Exception, callback As Action(Of Exception))
        If callback Is Nothing Then Return
        Try
            callback(failure)
        Catch observer As Exception
            failure.Data("CleanupObserverFailure") = observer
        End Try
    End Sub

    Private Shared Sub LogCleanupFailure(failure As Exception)
        Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Logger.Warn("Owned statistical chart cleanup failed. Type=" & failure.GetType().Name)
    End Sub
End Class

''' <summary>Only this run's allocated native shape. No selection or collection discovery.</summary>
Public NotInheritable Class OwnedStatisticalChart
    Private ReadOnly _shape As Shape
    Private _width As Double
    Private _height As Double
    Private _captured As Boolean
    Private _deleted As Boolean

    Friend Sub New(shape As Shape)
        If shape Is Nothing Then Throw New ArgumentNullException(NameOf(shape))
        _shape = shape
    End Sub

    Friend ReadOnly Property Chart As Chart
        Get
            Return _shape.Chart
        End Get
    End Property

    Public ReadOnly Property Width As Double
        Get
            If Not _captured Then Throw New InvalidOperationException("Owned chart size has not been captured.")
            Return _width
        End Get
    End Property

    Public ReadOnly Property Height As Double
        Get
            If Not _captured Then Throw New InvalidOperationException("Owned chart size has not been captured.")
            Return _height
        End Get
    End Property

    Friend Sub ApplyDescription(description As String)
        ChartAccessibility.Apply(description, Sub(text) _shape.AlternativeText = text)
    End Sub

    Friend Sub CaptureDimensions()
        Dim dimensions = StatisticalPlotExcel.ValidateDimensions({CDbl(_shape.Width), CDbl(_shape.Height)})
        _width = dimensions(0) : _height = dimensions(1) : _captured = True
    End Sub

    Public Function Move(left As Double, top As Double) As Double
        StatisticalPlotExcel.ValidatePosition(left, top)
        If _deleted OrElse Not _captured Then Throw New InvalidOperationException("The owned chart is not available for positioning.")
        If CDbl(_shape.Width) <> _width Then _shape.Width = CSng(_width)
        If CDbl(_shape.Height) <> _height Then _shape.Height = CSng(_height)
        _shape.Left = CSng(left) : _shape.Top = CSng(top)
        Dim bottom = top + _height
        If Not StatisticalPlotExcel.Finite(bottom) Then Throw New InvalidOperationException("Owned chart bottom cannot be represented.")
        Return bottom
    End Function

    Public Sub Delete()
        If _deleted Then Return
        _shape.Delete()
        _deleted = True
    End Sub
End Class
