Option Explicit On
Option Strict On

Imports System
Imports System.Threading
Imports BESHStatNG.Core.Multivariate
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class PcaPortableTests
    Private Const Tolerance As Double = 0.0000000001R

    Private Shared Function Observations() As Double(,)
        Return {{1.0R, 9.0R}, {3.0R, 8.0R}, {5.0R, 10.0R}, {7.0R, 12.0R}, {9.0R, 11.0R}}
    End Function

    <TestMethod>
    Public Sub CorrelationControlHasMatchingCoefficientsScoresAndCorrelations()
        Dim fit = PCA.FitPortable(Observations(), True, "Fixed", 2.0R)
        Assert.AreEqual(5, fit.ObservationCount)
        Assert.AreEqual(2, fit.NumericalRank)
        Assert.AreEqual(2, fit.RetainedCount)
        Assert.AreEqual(5.0R, fit.Means(0), Tolerance)
        Assert.AreEqual(10.0R, fit.Means(1), Tolerance)
        Assert.AreEqual(Math.Sqrt(10.0R), fit.SampleScales(0), Tolerance)
        Assert.AreEqual(Math.Sqrt(2.5R), fit.SampleScales(1), Tolerance)
        Assert.AreEqual(0.8R, fit.MatrixEntry(0, 1), Tolerance)
        Assert.AreEqual(1.8R, fit.Eigenvalues(0), Tolerance)
        Assert.AreEqual(0.2R, fit.Eigenvalues(1), Tolerance)
        Assert.AreEqual(90.0R, fit.ExplainedPercent(0), Tolerance)
        Assert.AreEqual(100.0R, fit.CumulativePercent(1), Tolerance)

        Dim expectedCoefficients(,) As Double = {{1.0R, 1.0R}, {1.0R, -1.0R}}
        Dim expectedScores(,) As Double = {{-3.0R, -1.0R}, {-3.0R, 1.0R}, {0.0R, 0.0R}, {3.0R, -1.0R}, {3.0R, 1.0R}}
        Dim expectedCorrelations(,) As Double = {{3.0R, 1.0R}, {3.0R, -1.0R}}
        For k = 0 To 1
            Dim polarity = Math.Sign(fit.Coefficient(0, k))
            For j = 0 To 1
                Assert.AreEqual(expectedCoefficients(j, k) / Math.Sqrt(2.0R), fit.Coefficient(j, k) * polarity, Tolerance)
                Assert.AreEqual(expectedCorrelations(j, k) / Math.Sqrt(10.0R), fit.VariableComponentCorrelation(j, k).Value * polarity, Tolerance)
            Next
            For i = 0 To 4
                Assert.AreEqual(expectedScores(i, k) / Math.Sqrt(5.0R), fit.Score(i, k) * polarity, Tolerance)
            Next
            Assert.AreEqual(0.0R, fit.Score(2, k))
        Next
        CheckBasisAndReconstruction(Observations(), fit)
    End Sub

    <TestMethod>
    Public Sub CovarianceControlUsesTheSampleDivisorAndRetainsThresholdEquality()
        Dim fit = PCA.FitPortable(Observations(), False, "Fixed", 2.0R)
        Assert.AreEqual(10.0R, fit.MatrixEntry(0, 0), Tolerance)
        Assert.AreEqual(4.0R, fit.MatrixEntry(0, 1), Tolerance)
        Assert.AreEqual(4.0R, fit.MatrixEntry(1, 0), Tolerance)
        Assert.AreEqual(2.5R, fit.MatrixEntry(1, 1), Tolerance)
        Assert.AreEqual((25.0R + Math.Sqrt(481.0R)) / 4.0R, fit.Eigenvalues(0), Tolerance)
        Assert.AreEqual((25.0R - Math.Sqrt(481.0R)) / 4.0R, fit.Eigenvalues(1), Tolerance)
        Assert.AreEqual(2, PCA.FitPortable(Observations(), False, "Eigenvalue", fit.Eigenvalues(1)).RetainedCount)
        Assert.AreEqual(1, PCA.FitPortable(Observations(), False, "Eigenvalue", fit.Eigenvalues(1) + 0.000000000001R).RetainedCount)
        Assert.AreEqual(1, PCA.FitPortable(Observations(), False, "Fixed", 1.0R).RetainedCount)
        Assert.AreEqual(2, PCA.FitPortable(Observations(), False, "Fixed", 99.0R).RetainedCount)
        CheckBasisAndReconstruction(Observations(), fit)
    End Sub

    <TestMethod>
    Public Sub VarianceSelectionUsesTheUnroundedCumulativeThreshold()
        Dim fit = PCA.FitPortable(Observations(), True, "Fixed", 2.0R)
        Dim cutoff = fit.CumulativePercent(0)
        Assert.AreEqual(1, PCA.FitPortable(Observations(), True, "Variance", 89.999999999999R).RetainedCount)
        Assert.AreEqual(1, PCA.FitPortable(Observations(), True, "Variance", cutoff).RetainedCount)
        Assert.AreEqual(If(cutoff >= 90.0R, 1, 2), PCA.FitPortable(Observations(), True, "Variance", 90.0R).RetainedCount)
        Assert.AreEqual(2, PCA.FitPortable(Observations(), True, "Variance", 90.000000000001R).RetainedCount)
    End Sub

    <TestMethod>
    Public Sub WideCovarianceFitRetainsAnOrthonormalNullSpaceAndConstantVariable()
        Dim wide(,) As Double = {{1.0R, 2.0R, 7.0R, 5.0R}, {2.0R, 4.0R, 7.0R, 1.0R}, {4.0R, 8.0R, 7.0R, 6.0R}}
        Dim fit = PCA.FitPortable(wide, False, "Fixed", 4.0R)
        Assert.AreEqual(2, fit.NumericalRank)
        Assert.AreEqual(4, fit.RetainedCount)
        Assert.AreEqual(0.0R, fit.MatrixEntry(2, 2))
        Assert.IsFalse(fit.VariableComponentCorrelation(2, 0).HasValue)
        Assert.IsFalse(fit.VariableComponentCorrelation(0, 2).HasValue)
        Assert.AreEqual(0.0R, fit.Eigenvalues(2), Tolerance)
        Assert.AreEqual(0.0R, fit.Eigenvalues(3), Tolerance)
        CheckBasisAndReconstruction(wide, fit)
        Assert.ThrowsException(Of ArgumentException)(Sub() PCA.FitPortable(wide, True, "Fixed", 2.0R))
    End Sub

    <TestMethod>
    Public Sub TiedEigenpairsReconstructTheWholeDegenerateSubspace()
        Dim tied(,) As Double = {{1.0R, 0.0R}, {-1.0R, 0.0R}, {0.0R, 1.0R}, {0.0R, -1.0R}}
        Dim fit = PCA.FitPortable(tied, True, "Fixed", 2.0R)
        For i = 0 To 1
            Assert.AreEqual(1.0R, fit.Eigenvalues(i), Tolerance)
            For j = 0 To 1
                Dim projector = fit.Coefficient(i, 0) * fit.Coefficient(j, 0) + fit.Coefficient(i, 1) * fit.Coefficient(j, 1)
                Assert.AreEqual(If(i = j, 1.0R, 0.0R), projector, Tolerance)
            Next
        Next
        CheckBasisAndReconstruction(tied, fit)
    End Sub

    <TestMethod>
    Public Sub ScaledCenteringSupportsExtremeFiniteCorrelationAndNearConstantVariables()
        Dim scaled(,) As Double = {{-8.0E307R, -8.0E-307R}, {-4.0E307R, -2.0E-307R}, {0.0R, 0.0R},
                                  {4.0E307R, 2.0E-307R}, {8.0E307R, 8.0E-307R}}
        Dim fit = PCA.FitPortable(scaled, True, "Fixed", 2.0R)
        Dim expected = (8.0R * 8.0R + 4.0R * 2.0R) / Math.Sqrt((8.0R * 8.0R + 4.0R * 4.0R) * (8.0R * 8.0R + 2.0R * 2.0R))
        Assert.AreEqual(expected, fit.MatrixEntry(0, 1), Tolerance)
        Assert.AreEqual(1.0R + expected, fit.Eigenvalues(0), Tolerance)
        Assert.ThrowsException(Of ArgumentException)(Sub() PCA.FitPortable(scaled, False, "Fixed", 2.0R))
        Dim near(,) As Double = {{1000000000000000.0R, 2.0R}, {1000000000000000.125R, 3.0R}, {1000000000000000.25R, 5.0R}}
        Assert.AreEqual(0.125R, PCA.FitPortable(near, True, "Fixed", 2.0R).SampleScales(0), Tolerance)
    End Sub

    <TestMethod>
    Public Sub InvalidDataAndCancelledWorkFailBeforePublishingAnyFit()
        Assert.ThrowsException(Of ArgumentException)(Sub() PCA.FitPortable(New Double(,) {{1.0R, 2.0R}}, True, "Fixed", 1.0R))
        Assert.ThrowsException(Of ArgumentException)(Sub() PCA.FitPortable(New Double(,) {{Double.NaN}, {2.0R}}, True, "Fixed", 1.0R))
        Assert.ThrowsException(Of ArgumentException)(Sub() PCA.FitPortable(New Double(,) {{4.0R}, {4.0R}}, False, "Fixed", 1.0R))
        Assert.ThrowsException(Of OperationCanceledException)(Sub() PCA.FitPortable(Observations(), True, "Fixed", 2.0R, New CancellationToken(True)))
    End Sub

    Private Shared Sub CheckBasisAndReconstruction(data(,) As Double, fit As PcaFitResult)
        Dim variables = data.GetLength(1)
        Dim rows = data.GetLength(0)
        Dim eigenSum As Double = 0.0R
        Dim trace As Double = 0.0R
        For firstComponent = 0 To variables - 1
            trace += fit.MatrixEntry(firstComponent, firstComponent)
            eigenSum += fit.Eigenvalues(firstComponent)
            For secondComponent = 0 To variables - 1
                Dim coefficientDot As Double = 0.0R
                Dim scoreDot As Double = 0.0R
                Dim residual As Double = 0.0R
                For i = 0 To variables - 1
                    coefficientDot += fit.Coefficient(i, firstComponent) * fit.Coefficient(i, secondComponent)
                    residual += fit.MatrixEntry(secondComponent, i) * fit.Coefficient(i, firstComponent)
                Next
                For i = 0 To rows - 1
                    scoreDot += fit.Score(i, firstComponent) * fit.Score(i, secondComponent)
                Next
                Assert.AreEqual(If(firstComponent = secondComponent, 1.0R, 0.0R), coefficientDot, Tolerance)
                Assert.AreEqual(If(firstComponent = secondComponent, fit.Eigenvalues(firstComponent), 0.0R), scoreDot / (rows - 1), Tolerance)
                Assert.AreEqual(fit.Eigenvalues(firstComponent) * fit.Coefficient(secondComponent, firstComponent), residual, Tolerance)
            Next
        Next
        Assert.AreEqual(trace, eigenSum, Tolerance)
        For i = 0 To rows - 1
            For j = 0 To variables - 1
                Dim restored As Double = 0.0R
                For k = 0 To variables - 1
                    restored += fit.Score(i, k) * fit.Coefficient(j, k)
                Next
                Assert.AreEqual(data(i, j), fit.Means(j) + restored * If(fit.Correlation, fit.SampleScales(j), 1.0R), Tolerance)
            Next
        Next
    End Sub
End Class
