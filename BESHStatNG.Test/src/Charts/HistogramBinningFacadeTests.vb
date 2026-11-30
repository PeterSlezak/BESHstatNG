Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BESHStatNG.Core, BESHStatNG

''' <summary>Checks the existing Windows chart/UDF helper signatures still forward to Core.</summary>
<TestClass>
Public Class HistogramBinningFacadeTests
    <TestMethod>
    <TestCategory("Histogram-Compatibility")>
    Public Sub HistogramBinsComputation_ForwardsSameBinTable()
        Dim sample As Double() = {0, 1, 2, 3, 4, 5, 6, 7}
        Dim actual As Object(,) = Global.BESHStatNG.Core.HistogramBinningCore.HistogramBinsComputation(DirectCast(sample.Clone(), Double()), "(Sturges)")
        Dim expected As Object(,) = {{1.0R, 2}, {3.0R, 2}, {5.0R, 2}, {7.0R, 2}}
        Assert.AreEqual(expected.GetLength(0), actual.GetLength(0))
        Assert.AreEqual(expected.GetLength(1), actual.GetLength(1))
        For i As Integer = 0 To actual.GetLength(0) - 1
            Assert.AreEqual(expected(i, 0), actual(i, 0))
            Assert.AreEqual(expected(i, 1), actual(i, 1))
        Next
    End Sub

    <TestMethod>
    <TestCategory("Histogram-Compatibility")>
    Public Sub GaussOverlayComputation_ForwardsSameCoordinates()
        Dim sample As Double() = {1, 2, 3, 4, 5, 6, 7, 8}
        Dim mids As Double() = {1, 3, 5, 7}
        Dim actual As Double(,) = Global.BESHStatNG.Core.HistogramBinningCore.GaussOverlayComputation(DirectCast(sample.Clone(), Double()), mids)
        Dim expected(99, 1) As Double
        ' Independent formula for this fixed fixture: Q1=2.5, Q3=6.5, n=8, bin width=2.
        Dim spread As Double = 4.0R / 1.34898R
        For referenceIndex As Integer = 0 To 99
            Dim coordinate As Double = 1.0R + 7.0R * referenceIndex / 99.0R
            Dim standardized As Double = (coordinate - 4.5R) / spread
            expected(referenceIndex, 0) = coordinate
            expected(referenceIndex, 1) = Math.Exp(-0.5R * standardized * standardized) * 16.0R / (spread * Math.Sqrt(2.0R * Math.PI))
        Next
        Assert.AreEqual(expected.GetLength(0), actual.GetLength(0))
        Assert.AreEqual(expected.GetLength(1), actual.GetLength(1))
        For i As Integer = 0 To expected.GetLength(0) - 1
            Assert.AreEqual(expected(i, 0), actual(i, 0), 0.000000000001R)
            Assert.AreEqual(expected(i, 1), actual(i, 1), 0.000000000001R)
        Next
    End Sub
End Class
