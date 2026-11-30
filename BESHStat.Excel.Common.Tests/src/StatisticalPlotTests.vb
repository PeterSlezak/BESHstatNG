Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class StatisticalPlotTests
    <TestMethod>
    Public Sub SeriesAndSpecCopyInputsAndReturnedVectors()
        Dim x As Double() = {1, 2}, y As Double() = {2, 3}, labels As String() = {"first", "second"}
        Dim line As New StatisticalPlotSeries("sample", x, y, True, False, labels)
        Dim supplied As New List(Of StatisticalPlotSeries) From {line}
        Dim spec As New StatisticalPlotSpec("identity", "title", "measurement", "ordinal", 0, 3, 0.5, 1, 4, 1, False, supplied)
        x(0) = 999 : y(0) = 999 : labels(0) = "changed" : supplied.Clear()
        Dim returnedX = line.XValues, returnedY = line.YValues, returnedLabels = line.Labels
        returnedX(0) = 999 : returnedY(0) = 999 : returnedLabels(0) = "changed again"
        Assert.AreEqual(1.0, spec.Series(0).XValues(0))
        Assert.AreEqual(2.0, spec.Series(0).YValues(0))
        Assert.AreEqual("first", spec.Series(0).Labels(0))
        Assert.AreEqual(1, spec.Series.Count)
        Assert.IsTrue(spec.Series(0).Markers) : Assert.IsFalse(spec.Series(0).Connect)
        Assert.IsTrue(spec.Available) : Assert.IsFalse(spec.Logarithmic)
    End Sub

    <TestMethod>
    Public Sub InvalidCoordinatesLabelsAndInvisibleSeriesAreRejected()
        Assert.ThrowsException(Of ArgumentException)(Sub()
            Dim unused As New StatisticalPlotSeries("bad", {1.0}, {1.0, 2.0}, True, False)
        End Sub)
        Assert.ThrowsException(Of ArgumentException)(Sub()
            Dim unused As New StatisticalPlotSeries("bad", Array.Empty(Of Double)(), Array.Empty(Of Double)(), True, False)
        End Sub)
        Assert.ThrowsException(Of ArgumentException)(Sub()
            Dim unused As New StatisticalPlotSeries("bad", {Double.NaN}, {1.0}, True, False)
        End Sub)
        Assert.ThrowsException(Of ArgumentException)(Sub()
            Dim unused As New StatisticalPlotSeries("bad", {1.0}, {Double.PositiveInfinity}, True, False)
        End Sub)
        Assert.ThrowsException(Of ArgumentException)(Sub()
            Dim unused As New StatisticalPlotSeries("bad", {1.0}, {1.0}, True, False, {"one", "extra"})
        End Sub)
        Assert.ThrowsException(Of ArgumentException)(Sub()
            Dim unused As New StatisticalPlotSeries("bad", {1.0}, {1.0}, False, False)
        End Sub)
    End Sub

    <TestMethod>
    Public Sub AxesMustEncloseAllRawCoordinatesWithoutDoubleLogOrClipping()
        Dim line As New StatisticalPlotSeries("raw ratio", {0.1, 1.0, 10.0}, {1.0, 1.0, 1.0}, True, True)
        Dim spec As New StatisticalPlotSpec("ratio", "ratio", "original ratio", "method", 0.01, 100, 1, 0, 2, 1, True, {line})
        CollectionAssert.AreEqual(New Double() {0.1, 1, 10}, spec.Series(0).XValues)
        Assert.IsTrue(spec.Logarithmic)
        Assert.ThrowsException(Of ArgumentException)(Sub()
            Dim unused As New StatisticalPlotSpec("bad", "bad", "x", "y", 0.2, 100, 1, 0, 2, 1, True, {line})
        End Sub)
        Assert.ThrowsException(Of ArgumentException)(Sub()
            Dim unused As New StatisticalPlotSpec("bad", "bad", "x", "y", 0, 100, 1, 0, 2, 1, True, {line})
        End Sub)
        Assert.ThrowsException(Of ArgumentException)(Sub()
            Dim unused As New StatisticalPlotSpec("bad", "bad", "x", "y", 1, 1, 1, 0, 2, 1, False, {line})
        End Sub)
        Assert.ThrowsException(Of ArgumentException)(Sub()
            Dim unused As New StatisticalPlotSpec("bad", "bad", "x", "y", 0, 100, 0, 0, 2, 1, False, {line})
        End Sub)
        Assert.ThrowsException(Of ArgumentException)(Sub()
            Dim unused As New StatisticalPlotSpec("bad", "bad", "x", "y", 0, Double.PositiveInfinity, 1, 0, 2, 1, False, {line})
        End Sub)
        Assert.ThrowsException(Of ArgumentException)(Sub()
            Dim unused As New StatisticalPlotSpec("bad", "bad", "x", "y", 0, 100, 1, 0, 0.5, 1, False, {line})
        End Sub)
    End Sub

    <TestMethod>
    Public Sub UnavailableSpecHasReasonAndNoPartialDrawableSeries()
        Dim unavailable = StatisticalPlotSpec.Unavailable("group", "title", "finite limits unavailable")
        Assert.IsFalse(unavailable.Available)
        Assert.AreEqual(0, unavailable.Series.Count)
        StringAssert.Contains(unavailable.Diagnostic, "finite limits unavailable")
        Assert.ThrowsException(Of ArgumentException)(Sub()
            Dim unused As New StatisticalPlotSpec("bad", "bad", "x", "y", 0, 2, 1, 0, 2, 1, False,
                                                   {New StatisticalPlotSeries("point", {1.0}, {1.0}, True, False)}, available:=False)
        End Sub)
    End Sub
End Class
