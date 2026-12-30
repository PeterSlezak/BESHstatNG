Option Explicit On
Option Strict On

Imports System.Threading
Imports BESHStatNG.Core.Multivariate
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class FactorWalshClosureTests
    Private Const IndependentColumns As Integer = 24
    Private Const VariableCount As Integer = 2 * IndependentColumns
    Private Const ObservationCount As Integer = 64
    Private Const Tolerance As Double = 1.0E-10

    <TestMethod>
    Public Sub WalshDuplicatesPreserveWorkingRankAndEligibleSubspace()
        Dim pairedProjector(,) As Double = Nothing
        For Each interleaved In {True, False}
            Dim fit = FitInput(interleaved)
            For Each percent In {100, 95}
                Dim expectedCount = If(percent = 100, 24, 23)
                For Each scoring In {FactorAnalysisScoreMethod.Regression, FactorAnalysisScoreMethod.Bartlett,
                                     FactorAnalysisScoreMethod.None}
                    Configure(fit, FactorAnalysisRetentionMethod.Variance, percent, scoring)
                    Dim allocated As Integer = 0
                    fit.CalculatePortable(CancellationToken.None, Sub(factors) allocated = factors)
                    Assert.AreEqual(IndependentColumns, fit.NumericalRank)
                    Assert.AreEqual(expectedCount, fit.RuleSelectedFactors)
                    Assert.AreEqual(expectedCount, fit.NumberOfFactors)
                    Assert.AreEqual(expectedCount, allocated)
                    Assert.AreEqual(VariableCount, fit.VariableCount)
                    Assert.AreEqual(ObservationCount, fit.AnalysisData.GetLength(0))
                    AssertSpectrumAndSubspace(fit, interleaved, expectedCount, pairedProjector)
                    AssertScores(fit, scoring, expectedCount)
                    Console.WriteLine($"interleaved={interleaved}; target={percent}; rank={fit.NumericalRank}; selected={fit.RuleSelectedFactors}; fitted={fit.NumberOfFactors}; method={scoring}; scores available={fit.Scores IsNot Nothing}; score code={fit.ScoreAvailabilityCode}")
                Next
            Next

            Configure(fit, FactorAnalysisRetentionMethod.Fixed, 25, FactorAnalysisScoreMethod.None)
            Dim refused = Assert.ThrowsException(Of FactorRetentionRankException)(
                Sub() fit.CalculatePortable(CancellationToken.None, Sub(count) Assert.Fail($"Allocated {count} factors before refusal.")))
            Assert.AreEqual(IndependentColumns, refused.WorkingRank)
            Assert.AreEqual(25, refused.SelectedCount)
            Assert.AreEqual(0, fit.NumberOfFactors)
            Assert.IsNull(fit.PatternMatrix)
            Console.WriteLine($"interleaved={interleaved}; fixed 25 refused at rank {refused.WorkingRank}")
        Next
    End Sub

    Private Shared Function FitInput(interleaved As Boolean) As FactorAnalysis
        Dim data(ObservationCount - 1, VariableCount - 1) As Double
        Dim names(VariableCount - 1) As String
        For col = 0 To VariableCount - 1
            Dim mask = If(interleaved, col \ 2, col Mod IndependentColumns) + 1
            names(col) = $"W{mask}-{col + 1}"
            For row = 0 To ObservationCount - 1
                Dim evenParity = True
                Dim masked = row And mask
                While masked <> 0
                    evenParity = Not evenParity
                    masked = masked And (masked - 1)
                End While
                data(row, col) = If(evenParity, 1.0, -1.0)
            Next
        Next
        Dim fit As New FactorAnalysis
        fit.dataInputs(data, Nothing, names)
        Return fit
    End Function

    Private Shared Sub Configure(fit As FactorAnalysis, method As FactorAnalysisRetentionMethod, value As Double,
                                 scoring As FactorAnalysisScoreMethod)
        fit.settingsInputs(analyzedMatrixType:=FactorAnalysisMatrixType.Correlation,
                           extractionMethod:=FactorAnalysisExtractionMethod.PrincipalComponents,
                           retentionMethod:=method, retentionValue:=value,
                           rotationMethod:=FactorAnalysisRotationMethod.None, scoreMethod:=scoring)
    End Sub

    Private Shared Sub AssertSpectrumAndSubspace(fit As FactorAnalysis, interleaved As Boolean, count As Integer,
                                                 ByRef pairedProjector(,) As Double)
        Assert.AreEqual(VariableCount, fit.InitialEigenvalues.Length)
        For i = 0 To VariableCount - 1
            Assert.AreEqual(If(i < IndependentColumns, 2.0, 0.0), fit.InitialEigenvalues(i), Tolerance)
        Next

        Dim pattern = fit.PatternMatrix
        Assert.AreEqual(VariableCount, pattern.GetLength(0))
        Assert.AreEqual(count, pattern.GetLength(1))
        For factor = 0 To count - 1
            ' Tied roots permit different bases. Every retained vector must be in the pair-equal subspace.
            For variable = 0 To IndependentColumns - 1
                Dim first = FitColumn(variable, interleaved)
                Dim second = FitColumn(variable + IndependentColumns, interleaved)
                Assert.AreEqual(pattern(first, factor), pattern(second, factor), Tolerance)
            Next
            For other = 0 To factor
                Dim crossProduct As Double = 0
                For variable = 0 To VariableCount - 1
                    crossProduct += pattern(variable, factor) * pattern(variable, other)
                Next
                Assert.AreEqual(If(factor = other, 2.0, 0.0), crossProduct, Tolerance)
            Next
        Next
        If count <> IndependentColumns Then Return

        Dim projector(VariableCount - 1, VariableCount - 1) As Double
        For i = 0 To VariableCount - 1
            For j = 0 To VariableCount - 1
                For factor = 0 To count - 1
                    projector(i, j) += pattern(FitColumn(i, interleaved), factor) *
                                       pattern(FitColumn(j, interleaved), factor) / 2.0
                Next
                Assert.AreEqual(If(i Mod IndependentColumns = j Mod IndependentColumns, 0.5, 0.0), projector(i, j), Tolerance)
                If Not interleaved Then Assert.AreEqual(pairedProjector(i, j), projector(i, j), Tolerance)
            Next
        Next
        If interleaved Then pairedProjector = projector
    End Sub

    Private Shared Function FitColumn(separatedColumn As Integer, interleaved As Boolean) As Integer
        If Not interleaved Then Return separatedColumn
        Return 2 * (separatedColumn Mod IndependentColumns) + separatedColumn \ IndependentColumns
    End Function

    Private Shared Sub AssertScores(fit As FactorAnalysis, scoring As FactorAnalysisScoreMethod, count As Integer)
        If scoring = FactorAnalysisScoreMethod.None Then
            Assert.IsNull(fit.Scores)
            Assert.IsNull(fit.ScoreCoefficientMatrix)
            Assert.IsFalse(fit.ScoresUnavailable)
            Return
        End If
        Assert.IsFalse(fit.ScoresUnavailable, $"{scoring}: {fit.ScoreAvailabilityReason}")
        Assert.IsNotNull(fit.ScoreCoefficientMatrix)
        Assert.IsNotNull(fit.Scores)
        Assert.AreEqual(ObservationCount, fit.Scores.GetLength(0))
        Assert.AreEqual(count, fit.Scores.GetLength(1))
        Assert.AreEqual(VariableCount, fit.ScoreCoefficientMatrix.GetLength(0))
        Assert.AreEqual(count, fit.ScoreCoefficientMatrix.GetLength(1))
        For Each value As Double In fit.Scores
            Assert.IsTrue(Double.IsFinite(value))
        Next
    End Sub
End Class
