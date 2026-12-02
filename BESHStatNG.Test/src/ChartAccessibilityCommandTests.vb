Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class ChartAccessibilityCommandTests
    Private Class Owned
        Friend Description As String
        Friend Deletes As Integer
    End Class

    <TestMethod>
    Public Sub InvalidDescriptionsNeverInvokeTheNativeSetterAndSetterFaultIsNotHidden()
        Dim calls = 0
        Assert.ThrowsException(Of ArgumentException)(Sub() ChartAccessibility.Apply(" ", Sub(text) calls += 1))
        Assert.ThrowsException(Of ArgumentNullException)(Sub() ChartAccessibility.Apply("Named interval; null=1", Nothing))
        Assert.AreEqual(0, calls)
        Dim fault As New InvalidOperationException("synthetic annotation failure")
        Dim caught = Assert.ThrowsException(Of InvalidOperationException)(Sub() ChartAccessibility.Apply("Named interval; null=1", Sub(text) Throw fault))
        Assert.AreSame(fault, caught)
    End Sub

    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub ActualOwnedRendererCarriesSemanticsBeforeFinishAndRollsBackAnnotationFailure(failAnnotation As Boolean)
        Dim spec As New StatisticalPlotSpec("owned", "Woolf 90% CI", "Odds ratio", "Method", 0.1, 8, 1, 0.5, 1.5, 1, True,
            {New StatisticalPlotSeries("Point and interval", {0.25, 4.0}, {1.0, 1.0}, True, True),
             New StatisticalPlotSeries("No effect=1", {1.0, 1.0}, {0.5, 1.5}, False, True)}, "Conditional method qualification retained.")
        Dim owned As New Owned, prior As New Owned, events As New List(Of String), seriesCount = 0
        Dim run As Action = Sub()
            StatisticalPlotExcel.Render(Of Owned, Object)(spec,
                Function(kind)
                    events.Add("allocate") : Return owned
                End Function,
                Sub(chart) events.Add("initialize"),
                Function(chart)
                    seriesCount += 1 : Return New Object()
                End Function,
                Sub(series, prepared) events.Add("bind:" & prepared.Name),
                Sub(chart, prepared) events.Add("axes"),
                Sub(chart) events.Add("finish"),
                Sub(chart) events.Add("dimensions"),
                Sub(chart) chart.Deletes += 1,
                describe:=Sub(chart, description)
                    Assert.AreSame(owned, chart)
                    events.Add("describe")
                    ChartAccessibility.Apply(description, Sub(text)
                        If failAnnotation Then Throw New InvalidOperationException("synthetic annotation failure")
                        chart.Description = text
                    End Sub)
                End Sub)
        End Sub
        If failAnnotation Then
            Assert.ThrowsException(Of InvalidOperationException)(run)
            Assert.AreEqual(1, owned.Deletes)
            Assert.IsFalse(events.Contains("finish"))
        Else
            run()
            Assert.AreEqual(0, owned.Deletes)
            StringAssert.Contains(owned.Description, "Woolf 90% CI")
            StringAssert.Contains(owned.Description, "logarithmic scale")
            StringAssert.Contains(owned.Description, "No effect=1")
            StringAssert.Contains(owned.Description, "Conditional method qualification retained")
            Assert.IsTrue(events.IndexOf("axes") < events.IndexOf("describe"))
            Assert.IsTrue(events.IndexOf("describe") < events.IndexOf("finish"))
        End If
        Assert.AreEqual(0, prior.Deletes)
        Assert.AreEqual(2, seriesCount)
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(0.25), BitConverter.DoubleToInt64Bits(spec.Series(0).XValues(0)))
    End Sub
End Class
