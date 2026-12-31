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
Public Class StandardBoxPlotCommandTests
    Private Shared Function CommandValue(value As Object) As String
        If value Is Nothing Then Return "Nothing"
        Dim array = TryCast(value, Array)
        If array IsNot Nothing Then Return "[" & String.Join(",", array.Cast(Of Object)().Select(Function(item) CommandValue(item))) & "]"
        Return value.GetType().Name & ":" & If(TypeOf value Is Double, BitConverter.DoubleToInt64Bits(CDbl(value)).ToString(CultureInfo.InvariantCulture), Convert.ToString(value, CultureInfo.InvariantCulture))
    End Function
    Public Class RecordedColor
        Public Property RGB As Integer
    End Class
    Public Class RecordedFormatPart
        Public Property Visible As Object
        Public Property Weight As Double
        Public ReadOnly Property ForeColor As New RecordedColor
    End Class
    Public Class RecordedFormat
        Public ReadOnly Property Fill As New RecordedFormatPart
        Public ReadOnly Property Line As New RecordedFormatPart
    End Class
    Public Class RecordedErrorBars
        Public Property EndStyle As Integer
        Public ReadOnly Property Format As New RecordedFormat
    End Class
    Public Class RecordedPoint
        Public Property MarkerStyle As Integer
        Public Property MarkerSize As Integer
        Public ReadOnly Property Format As New RecordedFormat
    End Class
    Public Class RecordedBoxSeries
        Private ReadOnly remove As Action(Of RecordedBoxSeries)
        Public Sub New(remove As Action(Of RecordedBoxSeries))
            Me.remove = remove
        End Sub
        Public Property Name As String
        Public Property Values As Object
        Public Property XValues As Object
        Public Property ChartType As Integer
        Public Property AxisGroup As Integer
        Public Property MarkerStyle As Integer
        Public Property MarkerSize As Integer
        Public Property MarkerBackgroundColor As Integer
        Public Property MarkerForegroundColor As Integer
        Public Property HasErrorBars As Boolean
        Public ReadOnly Property ErrorBars As New RecordedErrorBars
        Public ReadOnly Property Format As New RecordedFormat
        Public ReadOnly Property Errors As New List(Of Object())
        Public ReadOnly Property OutlierPoint As New RecordedPoint
        Public Function Points(index As Integer) As RecordedPoint
            If index <> 1 Then Throw New ArgumentOutOfRangeException(NameOf(index))
            Return OutlierPoint
        End Function
        Public Sub ErrorBar(Direction As Integer, Include As Integer, [Type] As Integer, amount As Object, Optional MinusValues As Object = Nothing)
            Errors.Add({Direction, Include, [Type], amount, MinusValues})
        End Sub
        Public Sub Delete()
            remove(Me)
        End Sub
    End Class
    Public Class RecordedBoxSeriesCollection
        Private ReadOnly items As New List(Of RecordedBoxSeries)
        Public ReadOnly Property Count As Integer
            Get
                Return items.Count
            End Get
        End Property
        Default Public ReadOnly Property Item(index As Integer) As RecordedBoxSeries
            Get
                If index < 1 OrElse index > items.Count Then Throw New ArgumentOutOfRangeException(NameOf(index))
                Return items(index - 1)
            End Get
        End Property
        Public Function NewSeries() As RecordedBoxSeries
            Dim item As New RecordedBoxSeries(Sub(series) items.Remove(series))
            items.Add(item) : Return item
        End Function
    End Class
    Public Class RecordedDeletion
        Public Property Deleted As Boolean
        Public Sub Delete()
            Deleted = True
        End Sub
    End Class
    Public Class RecordedTitle
        Public Property Text As String
    End Class
    Public Class RecordedBoxAxis
        Public Property MinimumScale As Double
        Public Property MaximumScale As Double
        Public Property MajorUnit As Double
        Public Property CrossesAt As Double
        Public Property TickLabelPosition As Integer
        Public Property MajorTickMark As Integer
        Public Property HasTitle As Boolean
        Public Property HasMajorGridlines As Boolean
        Public ReadOnly Property AxisTitle As New RecordedTitle
        Public ReadOnly Property MajorGridlines As New RecordedDeletion
    End Class
    Public Class RecordedBoxChart
        Public Property ChartType As Integer
        Public Property HasTitle As Boolean
        Public ReadOnly Property ChartTitle As New RecordedTitle
        Public ReadOnly Property SeriesCollection As New RecordedBoxSeriesCollection
        Public ReadOnly Property Legend As New RecordedDeletion
        Public ReadOnly Property VerticalAxis As New RecordedBoxAxis
        Public ReadOnly Property HorizontalAxis As New RecordedBoxAxis
        Public Function Axes(axisType As Integer, Optional group As Integer = 1) As RecordedBoxAxis
            Assert.AreEqual(1, group)
            If axisType = 1 Then Return HorizontalAxis
            Assert.AreEqual(2, axisType)
            Return VerticalAxis
        End Function
    End Class
    Public Class RecordedBoxShape
        Public FailAlternativeText As Boolean
        Public FailDelete As Boolean
        Public DeleteCount As Integer
        Private description As String
        Public Property AlternativeText As String
            Get
                Return description
            End Get
            Set(value As String)
                If FailAlternativeText Then Throw New InvalidOperationException("synthetic alternative-text failure")
                description=value
            End Set
        End Property
        Public Sub Delete()
            DeleteCount+=1
            If FailDelete Then Throw New InvalidOperationException("synthetic owned cleanup failure")
        End Sub
        Public ReadOnly Property Chart As New RecordedBoxChart
        Public Property Width As Double = 500
        Public Property Height As Double = 300
    End Class

    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub ActualStandardBoxCommandsPreserveOneBasedCollectionsQuartilesWhiskersOutliersAndZeroReference(paired As Boolean)
        Dim values = New Double() {1, 2, 3, 4, 50}, plot = PairedDifferencePlotData.Prepare(values, "Before", "After")
        Dim box As graphics.BoxPlot
        If paired Then
            box = WindowsPairedPlotOutput.CreateBox(plot, Nothing)
        Else
            box = New graphics.BoxPlot(New Double()() {values}, {plot.Label})
            box.Calculate() : box.CalcForPlotting()
        End If
        Dim shape As New RecordedBoxShape
        shape.Chart.SeriesCollection.NewSeries() : shape.Chart.SeriesCollection.NewSeries()
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Sub()
            Dim invalid = shape.Chart.SeriesCollection(0)
        End Sub)
        box.RenderAllocatedBox(shape, Nothing, If(paired, plot.Axis, BoxPlotDataCore.Axis({1.0R}, {50.0R})))
        Assert.AreEqual(shape.Chart.VerticalAxis.MinimumScale, shape.Chart.VerticalAxis.CrossesAt)
        Assert.AreEqual(CInt(InteropExcel.XlTickLabelPosition.xlTickLabelPositionLow), shape.Chart.HorizontalAxis.TickLabelPosition)
        Assert.AreEqual(CInt(InteropExcel.XlTickMark.xlTickMarkOutside), shape.Chart.HorizontalAxis.MajorTickMark)
        Dim series = shape.Chart.SeriesCollection
        Assert.AreEqual(If(paired, 11, 10), series.Count)
        CollectionAssert.AreEqual(New Double() {2}, DirectCast(series(7).Values, Double()))
        CollectionAssert.AreEqual(New Double() {4}, DirectCast(series(6).Values, Double()))
        CollectionAssert.AreEqual(New Double() {1}, DirectCast(series(7).Errors(0)(4), Double()))
        CollectionAssert.AreEqual(New Double() {0}, DirectCast(series(6).Errors(0)(3), Double()))
        Assert.AreEqual("Means", series(8).Name) : CollectionAssert.AreEqual(New Double() {12}, DirectCast(series(8).Values, Double()))
        Assert.AreEqual("Medians", series(9).Name) : CollectionAssert.AreEqual(New Double() {3}, DirectCast(series(9).Values, Double()))
        Assert.AreEqual(50.0R, CDbl(series(series.Count).Values))
        Assert.AreEqual(1.0R, CDbl(series(series.Count).XValues))
        Assert.IsTrue(shape.Chart.Legend.Deleted)
        StringAssert.Contains(shape.AlternativeText,"Whiskers describe spread, not confidence intervals")
        StringAssert.Contains(shape.AlternativeText,plot.Label)
        If paired Then
            Assert.AreEqual("Paired differences (0 = no difference)", shape.Chart.ChartTitle.Text)
            Assert.AreEqual(plot.Label, shape.Chart.VerticalAxis.AxisTitle.Text)
            Assert.AreEqual(plot.Axis.Min, shape.Chart.VerticalAxis.MinimumScale)
            Assert.AreEqual(plot.Axis.Max, shape.Chart.VerticalAxis.MaximumScale)
            Assert.AreEqual("No difference (0)", series(10).Name)
            CollectionAssert.AreEqual(New Double() {1}, DirectCast(series(10).XValues, Double()))
            CollectionAssert.AreEqual(New Double() {0}, DirectCast(series(10).Values, Double()))
            Assert.AreEqual(0.45R, CDbl(series(10).Errors(0)(3)))
        Else
            Assert.AreEqual("Box and Whiskers plot", shape.Chart.ChartTitle.Text)
            Assert.IsFalse(shape.Chart.VerticalAxis.HasTitle)
        End If
        Dim capture = Environment.GetEnvironmentVariable("BESH_INPUT_CHART_CAPTURE")
        If Not String.IsNullOrWhiteSpace(capture) Then Directory.CreateDirectory(capture)
        If Not String.IsNullOrWhiteSpace(capture) Then
            Dim commands As New List(Of String) From {shape.Chart.ChartTitle.Text, shape.Chart.VerticalAxis.AxisTitle.Text,
                "axis=" & CommandValue(New Double() {shape.Chart.VerticalAxis.MinimumScale, shape.Chart.VerticalAxis.MaximumScale, shape.Chart.VerticalAxis.MajorUnit}),
                "size=" & CommandValue(New Double() {shape.Width, shape.Height})}
            For index = 1 To series.Count
                Dim item = series(index)
                commands.Add(index & ":" & item.Name & ":values=" & CommandValue(item.Values) & ":x=" & CommandValue(item.XValues) &
                             ":chartType=" & item.ChartType & ":axisGroup=" & item.AxisGroup & ":marker=" & item.MarkerStyle)
                For Each errorCommand In item.Errors : commands.Add("errorbar=" & CommandValue(errorCommand)) : Next
            Next
            File.WriteAllLines(Path.Combine(capture, "paired-standard-box-commands-" & paired & ".txt"), commands)
        End If
    End Sub
End Class
