Option Explicit On
Option Strict On

Imports System
Imports System.Threading
Imports BESHStatNG.Core.Multivariate
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class FactorSignedSpectrumTests
    <DataTestMethod>
    <DataRow(1.0)>
    <DataRow(1.0E-200)>
    <DataRow(1.0E200)>
    Public Sub RepeatedAndOppositeSignDirectionsStayDistinctAcrossScales(scale As Double)
        ' Each 2 × 2 block has one +2 eigenvalue. The first block also
        ' has −2, with the same singular magnitude as the positive pair.
        Dim reduced(,) As Double = {{0.0, 2.0 * scale, 0.0, 0.0},
                                     {2.0 * scale, 0.0, 0.0, 0.0},
                                     {0.0, 0.0, scale, scale},
                                     {0.0, 0.0, scale, scale}}
        Dim loadings = FactorSignedSpectrum.PositiveLoadings(reduced, 2, CancellationToken.None)
        Dim rootScale = Math.Sqrt(scale)
        For i = 0 To 3
            For j = 0 To 3
                Dim common = 0.0
                For k = 0 To 1
                    common += (loadings(i, k) / rootScale) * (loadings(j, k) / rootScale)
                Next
                Assert.AreEqual(If(i \ 2 = j \ 2, 1.0, 0.0), common, 0.000000000001)
            Next
        Next
        Dim rankFailure = Assert.ThrowsException(Of FactorSpectrumException)(
            Sub() FactorSignedSpectrum.PositiveLoadings(reduced, 3, CancellationToken.None))
        Assert.AreEqual(FactorSpectrumFailure.InsufficientPositiveRank, rankFailure.Reason)
    End Sub

    <TestMethod>
    Public Sub ReducedSpectrumRefusesFailedRankDomainAndCancellation()
        Dim nearlyNull(,) As Double = {{1.0, 0.0}, {0.0, 0.000000000000001}}
        Dim rankFailure = Assert.ThrowsException(Of FactorSpectrumException)(
            Sub() FactorSignedSpectrum.PositiveLoadings(nearlyNull, 2, CancellationToken.None))
        Assert.AreEqual(FactorSpectrumFailure.InsufficientPositiveRank, rankFailure.Reason)
        Dim asymmetric(,) As Double = {{1.0, 0.3}, {0.4, 1.0}}
        Dim domainFailure = Assert.ThrowsException(Of FactorSpectrumException)(
            Sub() FactorSignedSpectrum.PositiveLoadings(asymmetric, 1, CancellationToken.None))
        Assert.AreEqual(FactorSpectrumFailure.EigensolverUnresolved, domainFailure.Reason)
        Dim cancelled As New CancellationToken(canceled:=True)
        Assert.ThrowsException(Of OperationCanceledException)(
            Sub() FactorSignedSpectrum.PositiveLoadings(nearlyNull, 1, cancelled))
    End Sub
End Class
