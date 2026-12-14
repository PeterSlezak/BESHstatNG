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
    Public Sub PearsonMatrix_PreservesTriangleContractAndLegacyPValueFormula()
        Dim data(,) As Double = {
            {1.0R, 2.0R},
            {2.0R, 1.0R},
            {3.0R, 4.0R},
            {4.0R, 3.0R},
            {5.0R, 6.0R},
            {6.0R, 5.0R}
        }

        Dim result(,) As Double = CorrelationMatrixCore.Compute(data, "r")
        Dim x() As Double = {1.0R, 2.0R, 3.0R, 4.0R, 5.0R, 6.0R}
        Dim y() As Double = {2.0R, 1.0R, 4.0R, 3.0R, 6.0R, 5.0R}
        Dim coefficient As Double = Global.BESHStatNG.Core.StatFunc.Correl(x, y)
        Dim statistic As Double = Math.Abs(coefficient * Math.Sqrt(data.GetLength(0) - 2) /
                                                (1.0R - Math.Sqrt(coefficient ^ 2)))
        Dim pValue As Double = Global.BESHStatNG.Core.distributions.T_2T(statistic, data.GetLength(0))

        Assert.AreEqual(1.0R, result(0, 0), 0.000000000001R)
        Assert.AreEqual(1.0R, result(1, 1), 0.000000000001R)
        Assert.AreEqual(coefficient, result(0, 1), 0.000000000001R)
        Assert.AreEqual(pValue, result(1, 0), 0.000000000001R)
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
