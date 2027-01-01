Option Explicit On
Option Strict On
Imports BESHStatNG.Core
Imports BESHStatNG.Core.distributions
Imports BESHStatNG.Core.nonparametric

Imports System
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BESHStatNG.Core.Matrix

<TestClass()>
Public Class CorrelationMatrixCoreTests

    <TestMethod()>
    Public Sub PearsonMatrixUsesTwoSidedInferenceWithAdmittedDegreesOfFreedom()
        Const tolerance As Double = 0.000000000001R
        Dim data(,) As Double = {{1, 2, 1}, {2, 4, -1}, {3, 4, -1}, {4, 6, 1}}
        Dim result = CorrelationMatrixCore.Compute(data, "r")
        Dim correlation = 3.0R / Math.Sqrt(10.0R)
        Dim probability = 1.0R - correlation
        Console.WriteLine(FormattableString.Invariant($"GC1 Core r={result(0, 1):R} p={result(1, 0):R}, expected r={correlation:R} p={probability:R}"))
        Assert.AreEqual(1.0R, result(0, 0), tolerance)
        Assert.AreEqual(1.0R, result(1, 1), tolerance)
        Assert.AreEqual(correlation, result(0, 1), tolerance)
        Assert.AreEqual(probability, result(1, 0), tolerance)
        Assert.AreEqual(0.0R, result(0, 2), tolerance)
        Assert.AreEqual(0.0R, result(1, 2), tolerance)
        Assert.AreEqual(1.0R, result(2, 0), tolerance)
        Assert.AreEqual(1.0R, result(2, 1), tolerance)

        Dim six = CorrelationMatrixCore.Compute(New Double(,) {{1, 1, -1}, {2, 2, -2}, {3, 3, -3}, {4, 4, -4}, {5, 6, -6}, {6, 5, -5}}, "r")
        Assert.AreEqual(33.0R / 35.0R, six(0, 1), tolerance)
        Assert.AreEqual(-33.0R / 35.0R, six(0, 2), tolerance)
        Assert.AreEqual(206.0R / 42875.0R, six(1, 0), tolerance)
        Assert.AreEqual(206.0R / 42875.0R, six(2, 0), tolerance)

        Dim two = CorrelationMatrixCore.Compute(New Double(,) {{1, 4}, {2, 2}}, "r")
        Assert.AreEqual(-1.0R, two(0, 1), tolerance)
        Assert.IsTrue(Double.IsNaN(two(1, 0)))

        Dim degenerate = CorrelationMatrixCore.Compute(New Double(,) {{1, -1, 7}, {2, -2, 7}, {3, -3, 7}, {4, -4, 7}}, "r")
        Assert.AreEqual(-1.0R, degenerate(0, 1))
        Assert.AreEqual(0.0R, degenerate(1, 0))
        Assert.IsTrue(Double.IsNaN(degenerate(0, 2)))
        Assert.IsTrue(Double.IsNaN(degenerate(2, 0)))

        ' For x=1..120 and y equal except for adding 1/16 to the first value, 1-r^2 is
        ' below 3e-8. With df=118, the beta tail is at most (1-u)^(-1/2)*u^59
        ' for u=1-r^2 and therefore below the smallest positive Double.
        Dim almostPerfect(119, 1) As Double
        For index As Integer = 0 To 119
            almostPerfect(index, 0) = index + 1
            almostPerfect(index, 1) = index + 1
        Next
        almostPerfect(0, 1) += 1.0R / 16.0R
        Dim underflow = CorrelationMatrixCore.Compute(almostPerfect, "r")
        Assert.IsTrue(underflow(0, 1) < 1.0R AndAlso underflow(0, 1) > 0.99999997R)
        Assert.IsTrue(Double.IsNaN(underflow(1, 0)), "A nonperfect pair below Double range must not report exact zero.")
    End Sub

    <TestMethod()>
    Public Sub SpearmanMatrix_MatchesDirectSpearmanCalculation()
        Dim x() As Double = {1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12}
        Dim y() As Double = {2, 1, 4, 3, 6, 5, 8, 7, 10, 9, 12, 11}
        Dim data(x.Length - 1, 1) As Double
        For i As Integer = 0 To x.Length - 1
            data(i, 0) = x(i)
            data(i, 1) = y(i)
        Next

        Dim direct As New Global.BESHStatNG.Core.nonparametric.SpearmanRho(x, y, "X", "Y")
        Dim directResult As Global.BESHStatNG.Core.TestResult = direct.Compute()
        Dim result(,) As Double = CorrelationMatrixCore.Compute(data, "rho")

        Assert.AreEqual(1.0R, result(0, 0), 0.000000000001R)
        Assert.AreEqual(1.0R, result(1, 1), 0.000000000001R)
        Assert.AreEqual(directResult.TestStatistics1, result(0, 1), 0.000000000001R)
        Assert.AreEqual(directResult.Pvalue, result(1, 0), 0.000000000001R)
    End Sub

    <TestMethod()>
    Public Sub SpearmanMatrixDeterminesAvailabilityFromEachOrderedPairwiseOverlap()
        Dim data(,) As Double = {
            {1, 5, 7, 9},
            {1, 4, 7, 7},
            {2, Double.NaN, 7, 8},
            {3, Double.NaN, 7, 6}
        }
        Dim result = CorrelationMatrixCore.Compute(data, "rho")

        For Each variable As Integer In {0, 1, 3}
            Assert.AreEqual(1.0R, result(variable, variable))
            Assert.IsTrue(Double.IsNaN(result(variable, 2)))
            Assert.IsTrue(Double.IsNaN(result(2, variable)))
        Next
        Assert.IsTrue(Double.IsNaN(result(2, 2)))
        Assert.IsTrue(Double.IsNaN(result(0, 1)))
        Assert.IsTrue(Double.IsNaN(result(1, 0)))

        ' Two admitted varying pairs still define rho, but not the primary t probability.
        Assert.AreEqual(1.0R, result(1, 3))
        Assert.IsTrue(Double.IsNaN(result(3, 1)))
        Assert.AreEqual(-Math.Sqrt(0.4R), result(0, 3), 0.00000000000001R)
        Assert.AreEqual(1.0R - Math.Sqrt(0.4R), result(3, 0), 0.00000000000001R)

        Dim reversed(3, 3) As Double
        For row As Integer = 0 To 3
            For column As Integer = 0 To 3
                reversed(row, column) = data(row, 3 - column)
            Next
        Next
        Dim reverseResult = CorrelationMatrixCore.Compute(reversed, "rho")
        Assert.IsTrue(Double.IsNaN(reverseResult(2, 3)))
        Assert.IsTrue(Double.IsNaN(reverseResult(3, 2)))
        Assert.AreEqual(result(0, 3), reverseResult(0, 3))
        Assert.AreEqual(result(3, 0), reverseResult(3, 0))
    End Sub

    <TestMethod()>
    Public Sub KendallMatrix_MatchesDirectKendallCalculation()
        Dim x() As Double = {1, 2, 2, 3, 4, 4}
        Dim y() As Double = {1, 1, 2, 3, 3, 4}
        Dim data(x.Length - 1, 1) As Double
        For i As Integer = 0 To x.Length - 1
            data(i, 0) = x(i)
            data(i, 1) = y(i)
        Next

        Dim direct As New Global.BESHStatNG.Core.nonparametric.KendallsTau(x, y, "X", "Y")
        Dim directResult As Global.BESHStatNG.Core.TestResult = direct.compute()
        Dim result(,) As Double = CorrelationMatrixCore.Compute(data, "tau")

        Assert.AreEqual(1.0R, result(0, 0), 0.000000000001R)
        Assert.AreEqual(1.0R, result(1, 1), 0.000000000001R)
        Assert.AreEqual(directResult.TestStatistics1, result(0, 1), 0.000000000001R)
        Assert.AreEqual(directResult.Pvalue, result(1, 0), 0.000000000001R)
    End Sub

End Class
