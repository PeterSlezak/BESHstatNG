Option Explicit On
Option Strict On

Imports System
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.assumptions
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class ShapiroWilkTailTests
    Public Shared Function RetainedSample() As Double()
        Return File.ReadAllLines(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "TestData", "ShapiroWilk", "retained-4999.csv")).Skip(1).
            Select(Function(line) BitConverter.Int64BitsToDouble(CLng(Convert.ToUInt64(ReverseHex(line.Split(","c)(2)), 16)))).ToArray()
    End Function

    Private Shared Function ReverseHex(hex As String) As String
        Return String.Concat(Enumerable.Range(0, 8).Reverse().Select(Function(i) hex.Substring(2 * i, 2)))
    End Function

    <TestMethod>
    Public Sub RetainedTinyTailIsPositiveAndMatchesIndependentR()
        Dim errorText As String = "", x = RetainedSample()
        Assert.AreEqual(4999, x.Length)
        Dim actual = Assumptions.ShapiroWilk(x, errorText)
        Assert.AreEqual("", errorText)
        Assert.AreEqual(0.95492905747488332R, actual.TestStatistics1, 0.00000000000005R)
        Assert.IsTrue(actual.Pvalue > 0.0R, "Representable tiny p must survive cancellation.")
        'R W rounding and AS R94 approximation are separate from erfc rounding.
        Assert.AreEqual(Math.Log(9.6406770638211072E-37R), Math.Log(actual.Pvalue), 0.0000000002R)
    End Sub

    <DataTestMethod>
    <DataRow(3, 0.96428571428571419R, 0.6368868450289632R)>
    <DataRow(4, 0.96212403759749954R, 0.79226858783220777R)>
    <DataRow(11, 0.91863204475925186R, 0.30741084749323166R)>
    <DataRow(12, 0.91629244147428457R, 0.25667346766162569R)>
    Public Sub SizeBranchesMatchR(n As Integer, w As Double, p As Double)
        Dim x = If(n = 3, New Double() {0, 1, 3}, Enumerable.Range(1, n).Select(Function(i) CDbl(i * i)).ToArray())
        Dim errorText As String = "", actual = Assumptions.ShapiroWilk(x, errorText)
        Assert.AreEqual(w, actual.TestStatistics1, 0.000000000001R)
        Assert.AreEqual(p, actual.Pvalue, 0.0000000001R)
    End Sub

    <TestMethod>
    Public Sub TiesPermutationAndAffineControlsRetainInference()
        Dim x As Double() = {0, 0, 1, 1, 1, 2, 2, 3, 7, 9, 9, 12}, errorText As String = ""
        For Each values In {x, x.Reverse().ToArray(), x.Select(Function(v) -3.0R + 8.0R * v).ToArray()}
            Dim actual = Assumptions.ShapiroWilk(values, errorText)
            Assert.AreEqual(0.82849669077217669R, actual.TestStatistics1, 0.00000000001R)
            Assert.AreEqual(Math.Log(0.020123625217047084R), Math.Log(actual.Pvalue), 0.000000002R)
        Next
    End Sub

    <DataTestMethod>
    <DataRow(4999)> <DataRow(5000)>
    Public Sub ExtremeSingleOutlierRetainsRepresentableTail(n As Integer)
        Dim x(n - 1) As Double, errorText As String = ""
        x(n - 1) = 1.0R
        Dim actual = Assumptions.ShapiroWilk(x, errorText)
        Assert.IsTrue(actual.Pvalue > 0.0R)
        Assert.IsTrue(actual.Pvalue < 1.0E-90R)
        Dim expected = If(n = 4999, 8.9291057394699349E-96R, 8.8189130807390106E-96R)
        Assert.AreEqual(Math.Log(expected), Math.Log(actual.Pvalue), 0.0000000002R)
    End Sub

    <DataTestMethod>
    <DataRow(12.0R, 1.776482112077679E-33R)>
    <DataRow(20.0R, 2.7536241186062337E-89R)>
    <DataRow(37.0R, 5.7255712225245771E-300R)>
    Public Sub DirectNormalTailMatchesIndependentUpperTail(z As Double, expected As Double)
        Dim actual = Global.BESHStatNG.Core.distributions.PNorm(-z)
        Assert.IsTrue(actual > 0.0R)
        Assert.IsTrue(Math.Abs(actual / expected - 1.0R) < 0.0000000000002R)
    End Sub

    <TestMethod>
    Public Sub NormalSubnormalAndUnderflowAreDistinguished()
        'erfc followed by scaling can double-round a subnormal by one binary64 quantum.
        Assert.IsTrue(Math.Abs(13L - BitConverter.DoubleToInt64Bits(Global.BESHStatNG.Core.distributions.PNorm(-38.4R))) <= 1L)
        Assert.AreEqual(0.0R, Global.BESHStatNG.Core.distributions.PNorm(-38.5R))
        Assert.AreEqual(0.5R, Global.BESHStatNG.Core.distributions.PNorm(0.0R))
    End Sub

    <TestMethod>
    Public Sub ExistingUnavailableInputPolicyIsPreserved()
        Dim errorText As String = ""
        For Each n In {2, 5001}
            Assert.IsNull(Assumptions.ShapiroWilk(Enumerable.Range(1, n).Select(Function(i) CDbl(i)).ToArray(), errorText))
            Assert.IsFalse(String.IsNullOrEmpty(errorText))
        Next
        For Each n In {3, 4, 11, 12, 4999, 5000}
            Assert.IsNull(Assumptions.ShapiroWilk(Enumerable.Repeat(7.0R, n).ToArray(), errorText))
            Assert.IsFalse(String.IsNullOrEmpty(errorText))
        Next
    End Sub
End Class
