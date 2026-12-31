Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports BESHStatNG.Core, BESHStatNG
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports InteropExcel = Microsoft.Office.Interop.Excel

<TestClass>
Public Class HistogramRenderCommandTests
    <TestMethod>
    Public Sub SignedHistogramMarksFollowBinBoundariesAndResize()
        CollectionAssert.AreEqual({10.0R, 50.0R, 90.0R, 130.0R}, HistogramFloorTicks.Positions(10, 120, 3))
        CollectionAssert.AreEqual({24.0R, 264.0R}, HistogramFloorTicks.Positions(24, 240, 1))
        Dim dense = HistogramFloorTicks.Positions(25, 300, 10000)
        Assert.AreEqual(51, dense.Length)
        Assert.AreEqual(25.0R, dense.First())
        Assert.AreEqual(325.0R, dense.Last())
    End Sub

    Public Class HistogramColorRecord
        Public Property RGB As Integer
    End Class
    Public Class HistogramBorderRecord
        Public Property Color As Integer
    End Class
    Public Class HistogramFormatPartRecord
        Public Property Visible As Object
        Public Property Transparency As Double
        Public Property Weight As Double
        Public ReadOnly Property ForeColor As New HistogramColorRecord
        Public Sub Solid()
        End Sub
    End Class
    Public Class HistogramFormatRecord
        Public ReadOnly Property Fill As New HistogramFormatPartRecord
        Public ReadOnly Property Line As New HistogramFormatPartRecord
    End Class
    Public Class HistogramSeriesRecord
        Private ReadOnly remove As Action(Of HistogramSeriesRecord)
        Public Sub New(remove As Action(Of HistogramSeriesRecord))
            Me.remove = remove
        End Sub
        Public Property Name As String
        Public Property ChartType As Integer
        Public Property AxisGroup As Integer
        Public Property MarkerStyle As Integer
        Public Property MarkerSize As Integer
        Public Property MarkerForegroundColor As Integer
        Public Property MarkerBackgroundColor As Integer
        Public Property Values As Object
        Public Property XValues As Object
        Public ReadOnly Property Border As New HistogramBorderRecord
        Public ReadOnly Property Format As New HistogramFormatRecord
        Public Sub Delete()
            remove(Me)
        End Sub
    End Class
    Public Class HistogramSeriesCollectionRecord
        Private ReadOnly items As New List(Of HistogramSeriesRecord)
        Public ReadOnly Property Count As Integer
            Get
                Return items.Count
            End Get
        End Property
        Default Public ReadOnly Property Item(index As Integer) As HistogramSeriesRecord
            Get
                If index < 1 OrElse index > items.Count Then Throw New ArgumentOutOfRangeException(NameOf(index))
                Return items(index - 1)
            End Get
        End Property
        Public Function NewSeries() As HistogramSeriesRecord
            Dim item As New HistogramSeriesRecord(Sub(series) items.Remove(series))
            items.Add(item) : Return item
        End Function
    End Class
    Public Class HistogramTitleRecord
        Public Property Text As String
    End Class
    Public Class HistogramLabelsRecord
        Public Property NumberFormat As String
    End Class
    Public Class HistogramGridRecord
        Public Property Deleted As Boolean
        Public Sub Delete()
            Deleted = True
        End Sub
    End Class
    Public Class HistogramAxisRecord
        Public Property HasTitle As Boolean
        Public Property MinimumScale As Double
        Public Property MaximumScale As Double
        Public Property MajorUnit As Double
        Public Property CrossesAt As Double
        Public Property MajorTickMark As Integer
        Public Property MinorTickMark As Integer
        Public Property TickLabelPosition As Integer
        Public ReadOnly Property TickLabels As New HistogramLabelsRecord
        Public ReadOnly Property AxisTitle As New HistogramTitleRecord
        Public ReadOnly Property MajorGridlines As New HistogramGridRecord
        Public ReadOnly Property Format As New HistogramFormatRecord
    End Class
    Public Class HistogramChartGroupRecord
        Public Property GapWidth As Integer
    End Class
    Public Class HistogramChartRecord
        Public Property ChartType As Integer
        Public Property HasLegend As Boolean
        Public Property HasTitle As Boolean
        Public ReadOnly Property ChartTitle As New HistogramTitleRecord
        Public ReadOnly Property SeriesCollection As New HistogramSeriesCollectionRecord
        Private ReadOnly axisRecords As New Dictionary(Of String, HistogramAxisRecord)
        Private ReadOnly axisVisibility As New Dictionary(Of String, Boolean)
        Public ReadOnly Property Group As New HistogramChartGroupRecord
        Public Function ChartGroups(index As Integer) As HistogramChartGroupRecord
            If index <> 1 Then Throw New ArgumentOutOfRangeException(NameOf(index))
            Return Group
        End Function
        Public Function Axes(axisType As Integer, Optional group As Integer = 1) As HistogramAxisRecord
            Dim key = axisType & ":" & group
            If Not axisRecords.ContainsKey(key) Then axisRecords.Add(key, New HistogramAxisRecord)
            Return axisRecords(key)
        End Function
        Public Property HasAxis(axisType As Integer, group As Integer) As Boolean
            Get
                Dim result As Boolean : axisVisibility.TryGetValue(axisType & ":" & group, result) : Return result
            End Get
            Set(value As Boolean)
                axisVisibility(axisType & ":" & group) = value
            End Set
        End Property
    End Class

    Private Shared Function Tokens(value As Object) As String
        If value Is Nothing Then Return "Nothing"
        Dim array = TryCast(value, Array)
        If array IsNot Nothing Then Return "[" & String.Join(",", array.Cast(Of Object)().Select(Function(item) Tokens(item))) & "]"
        Return value.GetType().Name & ":" & If(TypeOf value Is Double, BitConverter.DoubleToInt64Bits(CDbl(value)).ToString(CultureInfo.InvariantCulture), Convert.ToString(value, CultureInfo.InvariantCulture))
    End Function

    Private Shared Function Render(histogram As graphics.Histogram, box As Boolean, ByRef boxBounds As Double()) As HistogramChartRecord
        Dim chart As New HistogramChartRecord, capturedBounds As Double() = Nothing
        chart.SeriesCollection.NewSeries() : chart.SeriesCollection.NewSeries()
        histogram.RenderAllocatedChart(chart, "Histogram", box, Sub(owned, q1, median, q3, low, high, outliers, xmin, xmax, ymin, ymax, centre, halfHeight)
            Assert.AreSame(chart, owned)
            capturedBounds = {xmin, xmax, ymin, ymax, centre, halfHeight, q1, median, q3, low, high}
        End Sub)
        boxBounds = capturedBounds : Return chart
    End Function

    Private Shared Function Commands(chart As HistogramChartRecord, boxBounds As Double()) As List(Of String)
        Dim lines As New List(Of String) From {chart.ChartTitle.Text, Tokens(boxBounds), "chart=" & chart.ChartType & ";gap=" & chart.Group.GapWidth}
        For index = 1 To chart.SeriesCollection.Count
            Dim series = chart.SeriesCollection(index)
            lines.Add(index & ":" & series.Name & ":" & series.ChartType & ":" & series.AxisGroup & ":" & Tokens(series.XValues) & ":" & Tokens(series.Values))
        Next
        For Each group In {1, 2}
            For Each kind In {1, 2}
                Dim axis = chart.Axes(kind, group)
                lines.Add("axis=" & kind & ":" & group & ":" & Tokens(New Double() {axis.MinimumScale, axis.MaximumScale, axis.MajorUnit}) & ":" & axis.TickLabels.NumberFormat)
            Next
        Next
        Return lines
    End Function

    <DataTestMethod> <DataRow("(Sturges)")> <DataRow("(Doane)")> <DataRow("(Scott)")> <DataRow("(Freedman-Diaconis)")>
    Public Sub ActualRawBarOverlayAndBoxCommandsUseAuthoritativeEdgesAndNumericMidpoints(rule As String)
        Dim histogram As New graphics.Histogram(New Double() {0, 1, 2, 3, 4, 5, 6, 7})
        histogram.compute(True, rule, True, False)
        Dim payload = histogram.PlotData(True), bounds As Double() = Nothing, chart = Render(histogram, True, bounds)
        Assert.AreEqual(2, chart.SeriesCollection.Count)
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Sub()
            Dim invalid = chart.SeriesCollection(0)
        End Sub)
        CollectionAssert.AreEqual(payload.Midpoints, DirectCast(chart.SeriesCollection(1).XValues, Double()))
        CollectionAssert.AreEqual(payload.Frequencies, DirectCast(chart.SeriesCollection(1).Values, Integer()))
        CollectionAssert.AreEqual(payload.NormalX, DirectCast(chart.SeriesCollection(2).XValues, Double()))
        CollectionAssert.AreEqual(payload.NormalY, DirectCast(chart.SeriesCollection(2).Values, Double()))
        Assert.AreEqual(1, chart.SeriesCollection(1).AxisGroup) : Assert.AreEqual(2, chart.SeriesCollection(2).AxisGroup)
        Assert.AreEqual(payload.ClassificationEdges.First(), chart.Axes(1, 2).MinimumScale)
        Assert.AreEqual(payload.ClassificationEdges.Last(), chart.Axes(1, 2).MaximumScale)
        Assert.AreEqual(payload.ClassificationEdges.First(), bounds(0)) : Assert.AreEqual(payload.ClassificationEdges.Last(), bounds(1))
        Assert.AreEqual(payload.Axis.YMinimum, chart.Axes(2, 1).MinimumScale)
        Assert.IsTrue(payload.Axis.YMinimum < 0)
        Assert.AreEqual(0.0R, chart.Axes(2, 1).CrossesAt)
        Assert.AreEqual(CInt(InteropExcel.XlTickLabelPosition.xlTickLabelPositionLow), chart.Axes(1, 1).TickLabelPosition)
        Assert.AreEqual(CInt(InteropExcel.XlTickMark.xlTickMarkNone), chart.Axes(1, 1).MajorTickMark)
        Assert.AreEqual(CInt(InteropExcel.XlTickLabelPosition.xlTickLabelPositionNone), chart.Axes(1, 2).TickLabelPosition)
        Assert.AreEqual(chart.Axes(2, 1).MinimumScale, chart.Axes(2, 2).MinimumScale)
        Assert.AreEqual(chart.Axes(2, 1).MaximumScale, chart.Axes(2, 2).MaximumScale)
        StringAssert.Contains(chart.ChartTitle.Text, "[raw bins")
        Capture("raw-commands-" & rule, Commands(chart, bounds))
    End Sub

    <TestMethod>
    Public Sub RawOneBinUsesItsActualWidthAndUndefinedOverlayLeavesBarsAndBoxAvailable()
        Dim histogram As New graphics.Histogram(New Double() {7, 7, 7, 7})
        histogram.compute(True, "(Freedman-Diaconis)", True, False)
        Dim payload = histogram.PlotData(True), bounds As Double() = Nothing, chart = Render(histogram, True, bounds)
        Assert.AreEqual(1, chart.SeriesCollection.Count)
        Assert.IsFalse(payload.HasOverlay) : Assert.IsTrue(payload.OverlayDiagnostic <> "")
        Assert.AreEqual(1, payload.Frequencies.Length) : Assert.AreEqual(4, payload.Frequencies(0))
        Assert.IsTrue(payload.BinWidth > 0)
        Assert.AreEqual(payload.ClassificationEdges.First(), bounds(0)) : Assert.AreEqual(payload.ClassificationEdges.Last(), bounds(1))
        Assert.AreEqual(payload.BinWidth, bounds(1) - bounds(0))
        Capture("raw-one-bin-commands", Commands(chart, bounds))
    End Sub

    <TestMethod>
    Public Sub RawHorizontalBoxProjectionAvoidsOverflowBeforePixelMapping()
        Dim minimum = -1.6E+308R, maximum = 1.6E+308R
        Assert.IsTrue(Double.IsPositiveInfinity(maximum - minimum))
        Assert.AreEqual(20.0R, graphics.Histogram.MapRawHorizontalCoordinate(minimum, minimum, maximum, 20, 480))
        Assert.AreEqual(260.0R, graphics.Histogram.MapRawHorizontalCoordinate(0, minimum, maximum, 20, 480))
        Assert.AreEqual(500.0R, graphics.Histogram.MapRawHorizontalCoordinate(maximum, minimum, maximum, 20, 480))
        Assert.AreEqual(260.0R, graphics.Histogram.MapRawHorizontalCoordinate(1.3E+308R, 1.0E+308R, 1.6E+308R, 20, 480), 0.000000000001R)
    End Sub

    <DataTestMethod> <DataRow("(Sturges)")> <DataRow("(Doane)")> <DataRow("(Scott)")> <DataRow("(Freedman-Diaconis)")>
    Public Sub ExplicitPrettyPreservesActualOriginalRendererCommandsForEveryOverlayBoxCombination(rule As String)
        For Each overlay In {False, True}
            For Each box In {False, True}
                Dim old As New graphics.Histogram(New Double() {0, 1, 2, 3, 4, 5, 6, 7}), explicitPretty As New graphics.Histogram(New Double() {0, 1, 2, 3, 4, 5, 6, 7})
                old.compute(overlay, rule, box) : explicitPretty.compute(overlay, rule, box, True)
                Dim oldBounds As Double() = Nothing, newBounds As Double() = Nothing
                Dim expected = Commands(Render(old, box, oldBounds), oldBounds), actual = Commands(Render(explicitPretty, box, newBounds), newBounds)
                CollectionAssert.AreEqual(expected, actual)
                Capture("pretty-commands-" & rule & "-overlay" & overlay & "-box" & box, actual)
            Next
        Next
    End Sub

    Private Shared Sub Capture(name As String, lines As IEnumerable(Of String))
        Dim captureDirectory = Environment.GetEnvironmentVariable("BESH_INPUT_CHART_CAPTURE")
        If String.IsNullOrWhiteSpace(captureDirectory) Then Return
        Directory.CreateDirectory(captureDirectory)
        File.WriteAllLines(Path.Combine(captureDirectory, name & ".txt"), lines)
    End Sub
End Class
