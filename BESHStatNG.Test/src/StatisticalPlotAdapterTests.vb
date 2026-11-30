Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Reflection
Imports BESHStatNG.Core, BESHStatNG
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class StatisticalPlotAdapterTests
    Private Class ReturnedSeries
        Friend Ordinal As Integer
    End Class
    Private Class OneBasedSeriesCollection
        Private ReadOnly _items As New List(Of ReturnedSeries)
        Friend ReadOnly Property Count As Integer
            Get
                Return _items.Count
            End Get
        End Property
        Default Friend ReadOnly Property Item(index As Integer) As ReturnedSeries
            Get
                If index < 1 OrElse index > _items.Count Then Throw New ArgumentOutOfRangeException(NameOf(index))
                Return _items(index - 1)
            End Get
        End Property
        Friend Function NewSeries() As ReturnedSeries
            Dim created As New ReturnedSeries With {.Ordinal = _items.Count + 1}
            _items.Add(created)
            Return created
        End Function
        Friend Sub Remove(series As ReturnedSeries)
            _items.Remove(series)
        End Sub
    End Class
    Private Class OwnedChart
        Friend ReadOnly Series As New OneBasedSeriesCollection
        Friend Deleted As Boolean
    End Class

    Friend Shared Function Prepared(Optional logarithmic As Boolean = True) As StatisticalPlotSpec
        Return New StatisticalPlotSpec("synthetic", "Prepared statistical interval", "Ratio (original units)", "Method",
            0.1R, 20.0R, 1.0R, 0.5R, 2.5R, 1.0R, logarithmic,
            {New StatisticalPlotSeries("estimate", {3.5R}, {1.0R}, True, False, {"Woolf"}),
             New StatisticalPlotSeries("interval", {0.9R, 13.0R}, {1.0R, 1.0R}, False, True),
             New StatisticalPlotSeries("null=1", {1.0R, 1.0R}, {0.5R, 2.5R}, False, True, dashed:=True)})
    End Function

    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub ShippingRendererBindsActualReturnedSeriesAndRetainsRawCoordinates(logarithmic As Boolean)
        Dim spec = Prepared(logarithmic), owned As New OwnedChart, preexisting As New OwnedChart
        Dim events As New List(Of String), current As ReturnedSeries = Nothing, binding = 0
        owned.Series.NewSeries()
        owned.Series.NewSeries()
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Sub()
            Dim invalid = owned.Series(0)
        End Sub)
        Dim actual = StatisticalPlotExcel.Render(Of OwnedChart, ReturnedSeries)(spec,
            Function(chartType)
                Assert.AreEqual(75, chartType)
                events.Add("allocate") : Return owned
            End Function,
            Sub(chart)
                Assert.AreSame(owned, chart)
                While chart.Series.Count > 0
                    Dim first = chart.Series(1)
                    chart.Series.Remove(first) : events.Add("delete auto series 1")
                End While
            End Sub,
            Function(chart)
                current = chart.Series.NewSeries()
                events.Add("NewSeries " & current.Ordinal)
                Return current
            End Function,
            Sub(series, preparedLine)
                Assert.AreSame(current, series)
                Assert.AreEqual(binding + 1, series.Ordinal)
                Assert.AreSame(spec.Series(binding), preparedLine)
                CollectionAssert.AreEqual(spec.Series(binding).XValues, preparedLine.XValues)
                CollectionAssert.AreEqual(spec.Series(binding).YValues, preparedLine.YValues)
                If binding = 0 Then Assert.AreEqual(3.5R, preparedLine.XValues(0), "Do not log-transform the stored ratio before using a native log axis.")
                events.Add("bind " & series.Ordinal) : binding += 1
            End Sub,
            Sub(chart, snapshot)
                Assert.AreSame(owned, chart) : Assert.AreSame(spec, snapshot)
                Assert.AreEqual(logarithmic, snapshot.Logarithmic)
                Assert.IsTrue(snapshot.XMinimum <= 0.9 AndAlso snapshot.XMaximum >= 13 AndAlso snapshot.XMinimum < 1 AndAlso snapshot.XMaximum > 1)
                events.Add("configure axes")
            End Sub,
            Sub(chart) events.Add("Refresh"),
            Sub(chart)
                CollectionAssert.AreEqual({560.0R, 340.0R}, StatisticalPlotExcel.ValidateDimensions({560.0R, 340.0R}))
                events.Add("capture dimensions")
            End Sub,
            Sub(chart) chart.Deleted = True)
        Assert.AreSame(owned, actual)
        Assert.IsFalse(owned.Deleted OrElse preexisting.Deleted)
        Assert.AreEqual(3, binding)
        CollectionAssert.AreEqual({"allocate", "delete auto series 1", "delete auto series 1", "NewSeries 1", "bind 1", "NewSeries 2", "bind 2", "NewSeries 3", "bind 3", "configure axes", "Refresh", "capture dimensions"}, events.ToArray())
    End Sub

    <DataTestMethod>
    <DataRow("initialize")> <DataRow("NewSeries")> <DataRow("bind")> <DataRow("configure")>
    <DataRow("Refresh")> <DataRow("dimensions")> <DataRow("cancel")>
    Public Sub EveryPostAllocationFaultDeletesOnlyTheOwnedIncompleteChart(stage As String)
        Dim owned As New OwnedChart, userChart As New OwnedChart, creates = 0, deletes = 0, notices = 0
        Dim fault As Exception = If(stage = "cancel", DirectCast(New OperationCanceledException(), Exception), New InvalidOperationException(stage))
        Dim fail As Action(Of String) = Sub(at)
            If stage = at OrElse (stage = "cancel" AndAlso at = "bind") Then Throw fault
        End Sub
        Dim caught As Exception = Nothing
        Try
            StatisticalPlotExcel.Render(Of OwnedChart, ReturnedSeries)(Prepared(),
                Function(chartType)
                    creates += 1 : Return owned
                End Function,
                Sub(chart) fail("initialize"),
                Function(chart)
                    fail("NewSeries") : Return New ReturnedSeries
                End Function,
                Sub(series, line) fail("bind"),
                Sub(chart, spec) fail("configure"),
                Sub(chart) fail("Refresh"),
                Sub(chart) fail("dimensions"),
                Sub(chart)
                    Assert.AreSame(owned, chart) : chart.Deleted = True : deletes += 1
                End Sub,
                Sub(ex) notices += 1)
        Catch ex As Exception
            caught = ex
        End Try
        Assert.AreSame(fault, caught)
        Assert.AreEqual(1, creates) : Assert.AreEqual(1, deletes)
        Assert.AreEqual(0, notices) : Assert.IsFalse(userChart.Deleted)
    End Sub

    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub CleanupFailureIsReportedWithoutPretendingDeletionSucceeded(cancel As Boolean)
        Dim owned As New OwnedChart, reported As Exception = Nothing, caught As Exception = Nothing
        Dim original As Exception = If(cancel, DirectCast(New OperationCanceledException(), Exception), New InvalidOperationException("format"))
        Try
            StatisticalPlotExcel.Render(Of OwnedChart, ReturnedSeries)(Prepared(),Function(chartType) owned,
                Sub(chart) Throw original,
                Function(chart) New ReturnedSeries,
                Sub(series, line) Assert.Fail("No bind after initialization fault"),
                Sub(chart, spec) Assert.Fail("No configure after initialization fault"),
                Sub(chart) Assert.Fail("No refresh after initialization fault"),
                Sub(chart) Assert.Fail("No capture after initialization fault"),
                Sub(chart) Throw New InvalidOperationException("native deletion fault"),
                Sub(ex) reported = ex)
        Catch ex As Exception
            caught = ex
        End Try
        Assert.IsNotNull(reported)
        Assert.IsFalse(owned.Deleted)
        If cancel Then
            Assert.AreSame(original, caught)
            Assert.IsTrue(caught.Data.Contains("OwnedChartCleanupFailure"))
        Else
            Assert.IsInstanceOfType(caught, GetType(AggregateException))
            Assert.AreSame(original, DirectCast(caught, AggregateException).InnerExceptions(0))
        End If
    End Sub

    <TestMethod>
    Public Sub MissingOrUnavailableSpecificationCannotAllocateAndDimensionsAreStrict()
        Dim creates = 0
        For Each spec In {Nothing, StatisticalPlotSpec.Unavailable("invalid", "Unavailable", "synthetic geometry unavailable")}
            Dim caught As Exception = Nothing
            Try
                StatisticalPlotExcel.Render(Of OwnedChart, ReturnedSeries)(spec,
                    Function(chartType)
                        creates += 1 : Return New OwnedChart
                    End Function,
                    Sub(chart) Assert.Fail("initialize"),Function(chart) New ReturnedSeries,
                    Sub(series, line) Assert.Fail("bind"),Sub(chart, preparedLine) Assert.Fail("configure"),
                    Sub(chart) Assert.Fail("Refresh"),Sub(chart) Assert.Fail("dimensions"),Sub(chart) Assert.Fail("delete"))
            Catch ex As Exception
                caught = ex
            End Try
            Assert.IsNotNull(caught)
        Next
        Assert.AreEqual(0, creates)
        For Each size In {Nothing, New Double() {}, New Double() {560}, New Double() {0, 340}, New Double() {560, Double.NaN}, New Double() {Double.PositiveInfinity, 340}}
            Assert.ThrowsException(Of InvalidOperationException)(Sub() StatisticalPlotExcel.ValidateDimensions(size))
        Next
        Dim original As Double() = {560, 340}, copied = StatisticalPlotExcel.ValidateDimensions(original)
        copied(0) = 999 : Assert.AreEqual(560.0R, original(0))
    End Sub

    <TestMethod>
    Public Sub NativeEntryUsesThisRecordedCommandPolicy()
        Dim method = GetType(StatisticalPlotExcel).GetMethod("AddPlot", BindingFlags.Static Or BindingFlags.Public)
        Assert.IsNotNull(method)
        Assert.AreEqual(GetType(OwnedStatisticalChart), method.ReturnType)
        Dim bytes = method.GetMethodBody().GetILAsByteArray(), found = False
        For index = 0 To bytes.Length - 5
            If bytes(index) <> &H28 AndAlso bytes(index) <> &H6F Then Continue For
            Try
                Dim called = method.Module.ResolveMethod(BitConverter.ToInt32(bytes, index + 1))
                If called.DeclaringType Is GetType(StatisticalPlotExcel) AndAlso called.Name = "Render" Then found = True
            Catch ex As ArgumentException
            End Try
        Next
        Assert.IsTrue(found, "Tests record the actual shipping AddPlot policy, not a parallel renderer.")
    End Sub
End Class
