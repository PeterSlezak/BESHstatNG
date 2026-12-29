Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.Multivariate
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class FactorWorkingRankTests
    Private Shared ReadOnly ScoreMethods() As FactorAnalysisScoreMethod = {
        FactorAnalysisScoreMethod.Regression, FactorAnalysisScoreMethod.Bartlett, FactorAnalysisScoreMethod.None
    }

    <TestMethod>
    Public Sub FixedRetentionQualifiesBeforeAllocationAcrossScoresAndRefit()
        Dim fit As New FactorAnalysis
        For Each scores In ScoreMethods
            SetData(fit, independentFourth:=False)
            Configure(fit, scores, FactorAnalysisRetentionMethod.Fixed, 3.0)
            fit.CalculatePortable(CancellationToken.None, Sub(factors) Assert.AreEqual(3, factors))
            Assert.AreEqual(3, fit.NumericalRank)
            Assert.AreEqual(3, fit.NumberOfFactors)
            Assert.AreEqual(4, fit.InitialEigenvalues.Length)
            Dim workingSystem As FactorRegressionSystem = Nothing
            Dim qualificationFailure As String = Nothing
            Assert.IsTrue(FactorRegressionSystem.TryCreate(fit.WorkingMatrix, CancellationToken.None, workingSystem, qualificationFailure),
                          qualificationFailure)
            Assert.AreEqual(3, workingSystem.Rank)
            Console.WriteLine($"scores={scores}; signed rank={workingSystem.Rank}; normalized floor={workingSystem.Resolution:R}; initial magnitudes={String.Join(", ", fit.InitialEigenvalues)}")
            Assert.IsNotNull(fit.PatternMatrix)
            Dim eigenvalues() As Double = {2.40680325, 1.26465829, 0.32853846, 0.0}
            For i = 0 To 3
                Assert.AreEqual(eigenvalues(i), fit.InitialEigenvalues(i), 5.0E-7)
            Next

            Configure(fit, scores, FactorAnalysisRetentionMethod.Fixed, 4.0)
            Dim refused = Assert.ThrowsException(Of FactorRetentionRankException)(
                Sub() fit.CalculatePortable(CancellationToken.None, Sub(factors) Assert.Fail("Rank must be checked before allocation.")))
            Assert.AreEqual(3, refused.WorkingRank)
            Assert.AreEqual(4, refused.SelectedCount)
            Assert.AreEqual(3, fit.NumericalRank)
            Assert.AreEqual(4, fit.RuleSelectedFactors)
            Assert.AreEqual(0, fit.NumberOfFactors)
            Assert.IsNull(fit.PatternMatrix)
            Assert.IsNull(fit.ScoreCoefficientMatrix)
            Assert.IsNull(fit.Scores)

            SetData(fit, independentFourth:=True)
            fit.Calculate()
            Assert.AreEqual(4, fit.NumericalRank)
            Assert.AreEqual(4, fit.NumberOfFactors)
            Assert.IsNotNull(fit.PatternMatrix)
        Next
    End Sub

    <TestMethod>
    Public Sub DynamicRetentionCountsAndRefusalsAreIndependentOfScores()
        Dim fit As New FactorAnalysis
        Dim failures As New List(Of String)
        Dim n As Integer
        For Each matrixType In {FactorAnalysisMatrixType.Correlation, FactorAnalysisMatrixType.Covariance}
            For Each scores In ScoreMethods
                For Each order In VariableOrders()
                    SetData(fit, independentFourth:=False, order:=order)
                    Configure(fit, scores, FactorAnalysisRetentionMethod.Variance, 100.0, matrixType)
                    Dim expectedNames = order.Select(Function(i) $"X{i + 1}").ToArray()
                    Dim orderName = String.Join(",", expectedNames)
                    Dim outcome As String = "Fit"
                    Dim allocated As Integer = 0
                    Try
                        fit.CalculatePortable(CancellationToken.None, Sub(factors) allocated = factors)
                    Catch ex As ArgumentException
                        outcome = ex.GetType().Name & " " & ex.Message
                    End Try
                    Dim trace As Double = 0.0
                    For i = 0 To fit.WorkingMatrix.GetUpperBound(0)
                        trace += fit.WorkingMatrix(i, i)
                    Next
                    Dim legacyPrefix As Double = 0.0
                    For i = 0 To 2
                        legacyPrefix += 100.0 * fit.InitialEigenvalues(i) / trace
                    Next
                    Console.WriteLine($"100% order={orderName}; matrix={matrixType}; scores={scores}; legacy three-prefix={legacyPrefix:R}; rank={fit.NumericalRank}; selected={fit.RuleSelectedFactors}; fitted={fit.NumberOfFactors}; outcome={outcome}")
                    If outcome <> "Fit" OrElse fit.NumericalRank <> 3 OrElse fit.RuleSelectedFactors <> 3 OrElse
                        fit.NumberOfFactors <> 3 OrElse allocated <> 3 OrElse Not fit.VariableNames.SequenceEqual(expectedNames) Then
                        failures.Add($"{orderName} {matrixType} {scores}: {outcome}")
                    End If
                    n += 1
                Next
            Next
        Next
        Assert.AreEqual(144, n)
        Assert.AreEqual(0, failures.Count, String.Join(Environment.NewLine, failures))
        SetData(fit, independentFourth:=False)
        For Each scores In ScoreMethods
            Configure(fit, scores, FactorAnalysisRetentionMethod.Eigenvalue, 0.5)
            fit.Calculate()
            Assert.AreEqual(3, fit.NumericalRank)
            Assert.AreEqual(2, fit.RuleSelectedFactors)
            Assert.AreEqual(2, fit.NumberOfFactors)

            Configure(fit, scores, FactorAnalysisRetentionMethod.Eigenvalue, 0.0)
            Dim refused = Assert.ThrowsException(Of FactorRetentionRankException)(Sub() fit.Calculate())
            Assert.AreEqual(4, refused.SelectedCount)
            Assert.AreEqual(3, refused.WorkingRank)
            Assert.AreEqual(0, fit.NumberOfFactors)

            For Each order In {New Integer() {0, 1, 2, 3}, New Integer() {1, 2, 0, 3}}
                SetData(fit, independentFourth:=False, order:=order)
                AssertVarianceCount(fit, scores, FactorAnalysisMatrixType.Correlation, 99.999, rank:=3, expected:=3)
                AssertVarianceCount(fit, scores, FactorAnalysisMatrixType.Correlation, 70.0, rank:=3, expected:=2)
            Next
            Console.WriteLine($"scores={scores}; eigenvalue(0.5)=2; eigenvalue(0) refused selected=4 rank=3; cumulative(99.999)=3; cumulative(70)=2")
            SetData(fit, independentFourth:=False)
        Next
    End Sub

    <TestMethod>
    Public Sub CumulativeVarianceInteriorRespectsRoundoffAndRealShortfalls()
        Dim fit As New FactorAnalysis
        For Each reversed In {False, True}
            SetCovariancePair(fit, 3.0, 1.0, reversed)
            For Each scoring In ScoreMethods
                ' Exact first share is 9/10. One ULP above 90 is within
                ' binary64 comparison uncertainty on this diagonal control.
                For Each target In {89.999999, 90.0, Math.BitIncrement(90.0)}
                    AssertVarianceCount(fit, scoring, FactorAnalysisMatrixType.Covariance, target, rank:=2, expected:=1)
                Next
                AssertVarianceCount(fit, scoring, FactorAnalysisMatrixType.Covariance, 90.000001, rank:=2, expected:=2)
            Next
        Next
    End Sub

    <TestMethod>
    Public Sub CumulativeEndpointKeepsSmallPositiveAndIndependentDirections()
        Dim fit As New FactorAnalysis
        For Each scores In ScoreMethods
            SetData(fit, independentFourth:=True)
            AssertVarianceCount(fit, scores, FactorAnalysisMatrixType.Correlation, 100.0, rank:=4, expected:=4)
            SetCovariancePair(fit, 1.0, 1.0 / 32768.0, reversed:=False)
            AssertVarianceCount(fit, scores, FactorAnalysisMatrixType.Covariance, 100.0, rank:=2, expected:=2)
            AssertVarianceCount(fit, scores, FactorAnalysisMatrixType.Covariance, 99.999, rank:=2, expected:=1)
        Next
        For Each invalid In {Double.NaN, Double.PositiveInfinity, Double.NegativeInfinity, 0.0, 100.000001}
            Configure(fit, FactorAnalysisScoreMethod.None, FactorAnalysisRetentionMethod.Variance, invalid, FactorAnalysisMatrixType.Covariance)
            Assert.ThrowsException(Of ArgumentOutOfRangeException)(Sub() fit.Calculate())
            Assert.AreEqual(0, fit.NumberOfFactors)
        Next
    End Sub

    <TestMethod>
    Public Sub CumulativeVarianceRefinesAnInconclusiveInitialSpectrum()
        Dim system As FactorRegressionSystem = Nothing
        Dim reason As String = Nothing
        Dim covariance(,) As Double = {{9.0, 0.0}, {0.0, 1.0}}
        Assert.IsTrue(FactorRegressionSystem.TryCreate(covariance, CancellationToken.None, system, reason), reason)
        Dim initialVectors(,) As Double = {{1.0, 0.0}, {0.0, 1.0}}
        Dim driftingSpectrum() As Double = {9.01, 0.99}
        ' Both approximations drift across the true 90% boundary. The
        ' qualified eigenvalues of diag(9,1) resolve each comparison.
        Assert.AreEqual(2, system.CumulativeVarianceCount(90.000001, driftingSpectrum, initialVectors, CancellationToken.None))
        driftingSpectrum = {8.99, 1.01}
        Assert.AreEqual(1, system.CumulativeVarianceCount(90.0, driftingSpectrum, initialVectors, CancellationToken.None))
        driftingSpectrum(0) = Double.NaN
        Assert.ThrowsException(Of FactorVarianceRetentionException)(
            Sub() system.CumulativeVarianceCount(90.0, driftingSpectrum, initialVectors, CancellationToken.None))
    End Sub

    <TestMethod>
    Public Sub CenteredSampleBoundUsesRetainedObservations()
        Dim fit As New FactorAnalysis
        fit.dataInputs(New Double(,) {{-1, 0, -1, -2}, {0, 1, 1, -1}, {1, -1, 0, 3},
                       {Double.NaN, 0, 5, 6}}, {13, 14, 15, 16}, {"A", "B", "C", "D"})
        fit.settingsInputs(extractionMethod:=FactorAnalysisExtractionMethod.PrincipalComponents,
                           retentionValue:=2.0, scoreMethod:=FactorAnalysisScoreMethod.None,
                           missingValuePolicy:=FactorAnalysisMissingValuePolicy.ListwiseDeletion)
        fit.Calculate()
        CollectionAssert.AreEqual(New Integer() {13, 14, 15}, fit.AnalysisRowIds)
        Assert.AreEqual(2, fit.NumericalRank)
        Assert.AreEqual(2, fit.NumberOfFactors)
    End Sub

    Private Shared Sub Configure(fit As FactorAnalysis, scores As FactorAnalysisScoreMethod,
                                 retention As FactorAnalysisRetentionMethod, value As Double,
                                 Optional matrixType As FactorAnalysisMatrixType = FactorAnalysisMatrixType.Correlation)
        fit.settingsInputs(extractionMethod:=FactorAnalysisExtractionMethod.PrincipalComponents,
                           retentionMethod:=retention, retentionValue:=value, scoreMethod:=scores,
                           analyzedMatrixType:=matrixType)
    End Sub

    Private Shared Sub AssertVarianceCount(fit As FactorAnalysis, scores As FactorAnalysisScoreMethod,
                                           matrixType As FactorAnalysisMatrixType, target As Double,
                                           rank As Integer, expected As Integer)
        Configure(fit, scores, FactorAnalysisRetentionMethod.Variance, target, matrixType)
        fit.CalculatePortable(CancellationToken.None, Sub(factors) Assert.AreEqual(expected, factors))
        Dim context = $"{matrixType}, {scores}, {target:R}%"
        Assert.AreEqual(rank, fit.NumericalRank, context)
        Assert.AreEqual(expected, fit.RuleSelectedFactors, context)
        Assert.AreEqual(expected, fit.NumberOfFactors, context)
    End Sub

    Private Shared Sub SetCovariancePair(fit As FactorAnalysis, firstScale As Double, secondScale As Double, reversed As Boolean)
        Dim data(7, 1) As Double
        For i = 0 To 7
            Dim a = If((i And 4) = 0, -firstScale, firstScale)
            Dim b = If((i And 2) = 0, -secondScale, secondScale)
            data(i, 0) = If(reversed, b, a)
            data(i, 1) = If(reversed, a, b)
        Next
        fit.dataInputs(data, Nothing, If(reversed, New String() {"B", "A"}, New String() {"A", "B"}))
    End Sub

    Private Shared Iterator Function VariableOrders() As IEnumerable(Of Integer())
        For firstIndex = 0 To 3
            For secondIndex = 0 To 3
                If firstIndex = secondIndex Then Continue For
                For thirdIndex = 0 To 3
                    If thirdIndex <> firstIndex AndAlso thirdIndex <> secondIndex Then
                        Yield New Integer() {firstIndex, secondIndex, thirdIndex, 6 - firstIndex - secondIndex - thirdIndex}
                    End If
                Next
            Next
        Next
    End Function

    Private Shared Sub SetData(fit As FactorAnalysis, independentFourth As Boolean, Optional order() As Integer = Nothing)
        Dim indices = If(order, New Integer() {0, 1, 2, 3})
        Dim data(7, 3) As Double
        For i = 0 To 7
            Dim a = If((i And 4) = 0, -1.0, 1.0)
            Dim b = If((i And 2) = 0, -1.0, 1.0)
            Dim c = If((i And 1) = 0, -1.0, 1.0)
            Dim measurements() As Double = {a, b, a + b + If(independentFourth, a * b, 0.0), a + c}
            For j = 0 To 3
                data(i, j) = measurements(indices(j))
            Next
        Next
        fit.dataInputs(data, Nothing, indices.Select(Function(i) $"X{i + 1}").ToArray())
    End Sub
End Class
