Option Explicit On
Option Strict On
Imports BESHStatNG.Excel.Common.ChartPreparation.CdfSeries

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Reflection
Imports BESHStatNG.Core, BESHStatNG
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class KolmogorovSmirnovPlotRendererTests
    Private Shared Function Spec(Optional tied As Boolean = False) As KolmogorovSmirnovPlotSpec
        Dim values = If(tied, New Double() {0.1, 0.1, 0.8}, New Double() {0.1, 0.3, 0.8})
        Dim result = KolmogorovSmirnov.Compute(values, New FixedUniformCdf(0, 1))
        Return KolmogorovSmirnovPlotSpec.Build(result, "group-identity", "Synthetic group", "Fixed continuous uniform", result.CalibrationMethod, result.PValue)
    End Function
    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub ActualKsRendererPolicyRetainsFourPrecomputedPayloadsAndOwnedIdentity(tied As Boolean)
        Dim prepared = Spec(tied), owned As New Object, events As New List(Of String), index = 0
        Assert.IsTrue(prepared.Available, prepared.Diagnostic)
        Dim actual = CumulativeDistributionPlotExcel.RenderKolmogorovSmirnovPlot(prepared,
            Function(chartType)
                events.Add("create")
                Assert.AreEqual(75, chartType, "Excel XY scatter lines without markers")
                Return owned
            End Function,
            Sub(chart, line)
                Assert.AreSame(owned, chart)
                Assert.AreSame(prepared.Series(index), line)
                events.Add("series-" & index)
                CollectionAssert.AreEqual(prepared.Series(index).Payload.XValues, line.Payload.XValues)
                CollectionAssert.AreEqual(prepared.Series(index).Payload.YValues, line.Payload.YValues)
                Assert.AreEqual(prepared.Series(index).Name, line.Name)
                Assert.AreEqual(prepared.Series(index).Color, line.Color)
                Assert.AreEqual(prepared.Series(index).Dashed, line.Dashed)
                Assert.AreEqual(prepared.Series(index).Weight, line.Weight)
                Assert.IsTrue(line.Payload.YValues.All(Function(y) y >= 0 AndAlso y <= 1))
                index += 1
            End Sub,
            Sub(chart, snapshot)
                events.Add("configure")
                Assert.AreSame(owned, chart) : Assert.AreSame(prepared, snapshot)
                Assert.IsTrue(snapshot.XMinimum < 0.1 AndAlso snapshot.XMaximum > 0.8)
                StringAssert.Contains(snapshot.Title, "N=3")
                StringAssert.Contains(snapshot.Title, If(tied, "p (approx.; ties)=", "p="))
            End Sub,
            Sub(chart)
                events.Add("Refresh") : Assert.AreSame(owned, chart)
            End Sub,
            Sub(chart) Assert.Fail("A completed chart must not be discarded."))
        Assert.AreSame(owned, actual)
        CollectionAssert.AreEqual(New String() {"create", "series-0", "series-1", "series-2", "series-3", "configure", "Refresh"}, events.ToArray())
        Assert.AreEqual(4, index)
        Dim plus = prepared.Series(2).Payload, minus = prepared.Series(3).Payload
        Assert.AreEqual(prepared.Statistic.PositiveWitness.X, plus.XValues(0))
        Assert.AreEqual(plus.XValues(0), plus.XValues(1))
        Assert.AreEqual(prepared.Statistic.DPlus, plus.YValues(1) - plus.YValues(0))
        Assert.AreEqual(prepared.Statistic.NegativeWitness.X, minus.XValues(0))
        Assert.AreEqual(minus.XValues(0), minus.XValues(1))
        Assert.AreEqual(prepared.Statistic.DMinus, minus.YValues(1) - minus.YValues(0))
        Assert.AreEqual(prepared.Statistic.D, Math.Max(plus.YValues(1) - plus.YValues(0), minus.YValues(1) - minus.YValues(0)))
        Dim empirical = prepared.Series(0).Payload
        Assert.AreEqual(0.0, empirical.YValues.First()) : Assert.AreEqual(1.0, empirical.YValues.Last())
        Assert.IsTrue(prepared.Series(1).Dashed)
        Assert.AreEqual(3.0F, prepared.Series(2).Weight)
        Assert.IsTrue(prepared.Series(3).Dashed)
    End Sub
    <DataTestMethod>
    <DataRow("create")> <DataRow("series-0")> <DataRow("series-3")>
    <DataRow("configure")> <DataRow("Refresh")> <DataRow("cancel-series")>
    Public Sub RendererFailureDiscardsOnlyReturnedIncompleteChartWithoutRetry(mode As String)
        Dim prepared = Spec(), owned As New Object, preexisting As New Object, events As New List(Of String), index = 0
        Dim discarded = 0, factoryDiscarded = 0
        Dim failure As Exception = If(mode = "cancel-series", DirectCast(New OperationCanceledException("synthetic cancellation"), Exception), New InvalidOperationException("synthetic renderer failure"))
        Dim actualFailure As Exception = Nothing
        Try
            CumulativeDistributionPlotExcel.RenderKolmogorovSmirnovPlot(prepared,
                Function(chartType)
                    events.Add("create")
                    If mode = "create" Then
                        'The actual native factory owns cleanup before returning.
                        factoryDiscarded += 1
                        Throw failure
                    End If
                    Return owned
                End Function,
                Sub(chart, line)
                    Assert.AreSame(owned, chart)
                    events.Add("series-" & index)
                    If mode = "series-" & index OrElse mode = "cancel-series" Then Throw failure
                    index += 1
                End Sub,
                Sub(chart, snapshot)
                    events.Add("configure")
                    If mode = "configure" Then Throw failure
                End Sub,
                Sub(chart)
                    events.Add("Refresh")
                    If mode = "Refresh" Then Throw failure
                End Sub,
                Sub(chart)
                    events.Add("discard") : discarded += 1
                    Assert.AreSame(owned, chart) : Assert.AreNotSame(preexisting, chart)
                End Sub)
        Catch ex As Exception
            actualFailure = ex
        End Try
        Assert.AreSame(failure, actualFailure)
        Assert.AreEqual(If(mode = "create", 0, 1), discarded)
        Assert.AreEqual(If(mode = "create", 1, 0), factoryDiscarded)
        Assert.AreEqual(1, events.Where(Function(item) item = "create").Count())
        Assert.IsTrue(events.Where(Function(item) item = "Refresh").Count() <= 1)
        If mode <> "create" Then Assert.AreEqual("discard", events.Last())
        If mode = "series-0" OrElse mode = "cancel-series" Then Assert.IsFalse(events.Contains("configure"))
    End Sub
    <TestMethod>
    Public Sub UnavailableSpecOrMissingWorksheetDoesNotReachNativeFactory()
        Dim unavailable = KolmogorovSmirnovPlotSpec.Build(Nothing, "g", "group", "Fixed normal", "Unavailable", Nothing)
        Dim creates = 0
        Assert.ThrowsException(Of InvalidOperationException)(Sub() CumulativeDistributionPlotExcel.RenderKolmogorovSmirnovPlot(unavailable,
            Function(chartType)
                creates += 1 : Return New Object
            End Function,
            Sub(chart, line) Assert.Fail("Series reached for unavailable chart"),
            Sub(chart, snapshot) Assert.Fail("Axes reached for unavailable chart"),
            Sub(chart) Assert.Fail("Refresh reached for unavailable chart"),
            Sub(chart) Assert.Fail("No owned chart to discard")))
        Assert.AreEqual(0, creates)
        Try
            GetType(CumulativeDistributionPlotExcel).GetMethod("AddKsChart").Invoke(Nothing,New Object(){Nothing,Spec(),20.0,20.0,700.0,460.0})
            Assert.Fail("Missing worksheet must be rejected before native creation.")
        Catch ex As TargetInvocationException
            Assert.IsInstanceOfType(ex.InnerException,GetType(ArgumentNullException))
        End Try
    End Sub
    <TestMethod>
    Public Sub ShippingPrecomputedNativeEntryCallsTheRecordedPolicy()
        Dim method = GetType(CumulativeDistributionPlotExcel).GetMethod("AddKsChart", BindingFlags.Public Or BindingFlags.Static)
        Assert.IsNotNull(method)
        Assert.AreEqual("Microsoft.Office.Interop.Excel.Chart", method.ReturnType.FullName)
        Dim bytes = method.GetMethodBody().GetILAsByteArray(), found = False
        For i = 0 To bytes.Length - 5
            If bytes(i) <> &H28 AndAlso bytes(i) <> &H6F Then Continue For
            Try
                Dim called = method.Module.ResolveMethod(BitConverter.ToInt32(bytes, i + 1))
                If called.DeclaringType Is GetType(CumulativeDistributionPlotExcel) AndAlso called.Name = "RenderKolmogorovSmirnovPlot" Then found = True
            Catch ex As ArgumentException
            End Try
        Next
        Assert.IsTrue(found, "Actual AddKsChart must execute the shared recorded policy.")
    End Sub
End Class
