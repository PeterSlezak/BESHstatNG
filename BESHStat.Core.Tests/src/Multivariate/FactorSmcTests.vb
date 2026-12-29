Option Explicit On
Option Strict On

Imports System
Imports System.Threading
Imports BESHStatNG.Core.Multivariate
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class FactorSmcTests
    <TestMethod>
    Public Sub AdvancedDefaultStartsPreserveRedundantAndCorrelatedBlocks()
        ' Variables 1 and 2 predict each other. In the independent 3-4
        ' block, the two single-predictor R-squared values are 0.6^2.
        Dim correlation(,) As Double = {{1.0, 1.0, 0.0, 0.0},
                                        {1.0, 1.0, 0.0, 0.0},
                                        {0.0, 0.0, 1.0, 0.6},
                                        {0.0, 0.0, 0.6, 1.0}}
        Dim covariance(,) As Double = {{1.0, 2.0, 0.0, 0.0},
                                       {2.0, 4.0, 0.0, 0.0},
                                       {0.0, 0.0, 9.0, 7.2},
                                       {0.0, 0.0, 7.2, 16.0}}
        Dim starts = FactorAnalysisAdvancedExtraction.GetStartingCommunalities(covariance, correlation)
        Console.WriteLine("Bounded covariance SMC starts: " & String.Join(", ", starts))
        Dim expected() As Double = {0.999999, 3.999996, 3.24, 5.76}
        For i = 0 To expected.Length - 1
            Assert.AreEqual(expected(i), starts(i), 1.0E-12, $"Bounded covariance SMC start for variable {i + 1}")
        Next
    End Sub

    <DataTestMethod>
    <DataRow(FactorAnalysisExtractionMethod.PrincipalAxis, FactorAnalysisCommunalityInitialization.SquaredMultipleCorrelation)>
    <DataRow(FactorAnalysisExtractionMethod.Alpha, FactorAnalysisCommunalityInitialization.SquaredMultipleCorrelation)>
    <DataRow(FactorAnalysisExtractionMethod.PrincipalAxis, FactorAnalysisCommunalityInitialization.One)>
    Public Sub FittedFactorStartsPreserveSaturationAndIndependentZero(
        extraction As FactorAnalysisExtractionMethod, initialization As FactorAnalysisCommunalityInitialization)
        Dim data(,) As Double = {{-1.0, -1.0, -1.0}, {-1.0, -1.0, 1.0},
                                 {-1.0, -1.0, -1.0}, {-1.0, -1.0, 1.0},
                                 {1.0, 1.0, -1.0}, {1.0, 1.0, 1.0},
                                 {1.0, 1.0, -1.0}, {1.0, 1.0, 1.0}, {0.0, 0.0, 0.0}}
        Dim fit As New FactorAnalysis
        fit.dataInputs(data, Nothing, {"Reading", "Reading", "Third"})
        fit.settingsInputs(extractionMethod:=extraction, scoreMethod:=FactorAnalysisScoreMethod.None,
                           communalityInitialization:=initialization)
        fit.CalculatePortable(CancellationToken.None, Sub(factors) Assert.AreEqual(1, factors))
        Dim one = initialization = FactorAnalysisCommunalityInitialization.One
        Assert.AreEqual(If(one, 1.0, 0.999999), fit.InitialCommunalities(0), 1.0E-12)
        Assert.AreEqual(If(one, 1.0, 0.999999), fit.InitialCommunalities(1), 1.0E-12)
        Assert.AreEqual(If(one, 1.0, 0.0), fit.InitialCommunalities(2), 1.0E-12)
    End Sub

    <TestMethod>
    Public Sub FullRankStartsAndSuppliedBoundsRemainCompatible()
        Dim correlation(,) As Double = {{1.0, 0.8, 0.0, 0.0},
                                        {0.8, 1.0, 0.0, 0.0},
                                        {0.0, 0.0, 1.0, 0.6},
                                        {0.0, 0.0, 0.6, 1.0}}
        Dim starts = FactorAnalysisAdvancedExtraction.GetStartingCommunalities(correlation, correlation)
        Dim expected() As Double = {0.64, 0.64, 0.36, 0.36}
        For i = 0 To expected.Length - 1
            Assert.AreEqual(expected(i), starts(i), 1.0E-12)
        Next
        Dim supplied() As Double = {1.0, 0.125, 1.5, -1.0}
        Dim bounded = FactorAnalysisAdvancedExtraction.GetStartingCommunalities(correlation, correlation, supplied)
        CollectionAssert.AreEqual(New Double() {0.999999, 0.125, 0.999999, 0.0}, bounded)
        CollectionAssert.AreEqual(New Double() {1.0, 0.125, 1.5, -1.0}, supplied)
    End Sub

    <TestMethod>
    Public Sub RawProjectionDistinguishesPerfectPredictionIndependentZeroAndUnresolved()
        Dim singular(,) As Double = {{1.0, 1.0, 0.0}, {1.0, 1.0, 0.0}, {0.0, 0.0, 1.0}}
        Dim squared() As Double = Nothing
        Assert.IsTrue(FactorSmc.TrySquaredMultipleCorrelations(singular, CancellationToken.None, squared))
        Console.WriteLine("Duplicate fixture raw SMCs: " & String.Join(", ", squared))
        CollectionAssert.AreEqual(New Double() {1.0, 1.0, 0.0}, squared)
        ' If X3 = 0.6 X1 + 0.8 X2 with orthogonal X1 and X2, each
        ' variable is predicted exactly by the other two.
        Dim dependent(,) As Double = {{1.0, 0.0, 0.6}, {0.0, 1.0, 0.8}, {0.6, 0.8, 1.0}}
        Assert.IsTrue(FactorSmc.TrySquaredMultipleCorrelations(dependent, CancellationToken.None, squared))
        CollectionAssert.AreEqual(New Double() {1.0, 1.0, 1.0}, squared)
        Dim indefinite(,) As Double = {{1.0, 1.1}, {1.1, 1.0}}
        Assert.IsFalse(FactorSmc.TrySquaredMultipleCorrelations(indefinite, CancellationToken.None, squared))
        Assert.IsNull(squared)
        Dim cancelled As New CancellationToken(canceled:=True)
        Assert.ThrowsException(Of OperationCanceledException)(
            Sub() FactorSmc.TrySquaredMultipleCorrelations(singular, cancelled, squared))
    End Sub
End Class
