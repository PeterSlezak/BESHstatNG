Option Strict On
Option Explicit On
Imports BESHStatNG.Core.WorksheetCompatibility
Imports BESHStatNG.Core.distributions

Imports System
Imports D = BESHStatNG.Core.distributions.Distributions
Imports I = BESHStatNG.Core.distributions.StudentizedRangeIntegration
Imports P = BESHStatNG.Core.WorksheetCompatibility.UdfNumericPreparation
Imports BESHStatNG.Core.AppInfrastructure
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class StudentizedRangeTargetedCloseoutTests
    <DataTestMethod>
    <DataRow(1.0, 0.589667044522382)>
    <DataRow(2.0, 0.711650017234974)>
    <DataRow(5.0, 0.820107738173435)>
    <DataRow(120.0, 0.910201280107295)>
    <DataRow(121.0, 0.910236382955892)>
    <DataRow(10000.0, 0.914406256176864)>
    Public Sub FiniteThreeGroupCdf_MatchesIndependentChiTailIntegral(df As Double, expected As Double)
        ' B independent base-R normal-range density/chi-tail single integral v2.
        Dim fault As Integer = 0
        Assert.AreEqual(expected, D.PRTRNG(3.0, df, 3.0, fault), 0.00000000002)
        Assert.AreEqual(0, fault)
    End Sub

    <TestMethod>
    Public Sub FiniteDfAbove120_IsDistinctFromInfiniteDf()
        Dim fault As Integer = 0
        Dim finite As Double = D.PRTRNG(3.0, 121.0, 3.0, fault)
        Assert.AreEqual(0, fault)
        Dim limit As Double = D.PRTRNG(3.0, Double.PositiveInfinity, 3.0, fault)
        Assert.AreEqual(0, fault)
        Assert.IsTrue(limit - finite > 0.004)
    End Sub

    <DataTestMethod>
    <DataRow(1000000000000.0)>
    <DataRow(1.0E+100)>
    <DataRow(1.0E+200)>
    Public Sub ThreeGroupDfOne_DirectSurvivalRetainsHeavyTail(q As Double)
        ' Exact SF = 6/pi asin(1/sqrt(4+2q^2)); leading form has O(q^-3) error.
        Dim expected As Double = (3.0 * Math.Sqrt(2.0) / Math.PI) / q
        Dim value As Double? = UdfNumericPreparation.PrepareStudentizedRangeTail(q, 1.0, 3.0)
        Assert.IsTrue(value.HasValue)
        Assert.AreEqual(expected, value.Value, expected * 0.00000001)
    End Sub

    <TestMethod>
    Public Sub TwoGroupTinyQ_RespectsSubnormalRounding()
        Dim fault As Integer = 0
        Assert.AreEqual(0.0, D.PRTRNG(Double.Epsilon, 1.0, 2.0, fault))
        Assert.AreEqual(0, fault)
        For Each df As Double In New Double() {120.0, 1000000.0, Double.PositiveInfinity}
            Assert.AreEqual(Double.Epsilon, D.PRTRNG(Double.Epsilon, df, 2.0, fault))
            Assert.AreEqual(0, fault)
        Next
    End Sub

    <DataTestMethod>
    <DataRow(0.001)>
    <DataRow(0.2)>
    <DataRow(0.9)>
    Public Sub DirectAlphaCriticalValue_UsesExistingOpenAlphaDomain(alpha As Double)
        ' Exact nu1,r3 inverse of the closed-form angular survival probability.
        Dim angle As Double = Math.PI * alpha / 6.0
        Dim expected As Double = Math.Sqrt(0.5 / Math.Pow(Math.Sin(angle), 2.0) - 2.0)
        Dim fault As Integer = 0
        Assert.AreEqual(expected, D.StudentizedRangeCriticalValue(alpha, 1.0, 3.0, fault), expected * 0.00000002)
        Assert.AreEqual(0, fault)
    End Sub

    <TestMethod>
    Public Sub PublicDomainFaultsRemainDistinctFromDirectAlphaRoute()
        Dim fault As Integer = 0
        Assert.AreEqual(0.0, D.QTRNG(0.5, 13.0, 3.0, fault))
        Assert.AreEqual(2, fault)
        Assert.IsFalse(UdfNumericPreparation.PrepareStudentizedRangeTail(3.0, 0.5, 3.0).HasValue)
    End Sub

    <TestMethod, Timeout(10000)>
    Public Sub ControlledIntegral_ReportsBoundedWorkAndPosteriorUncertainty()
        Dim result As I.Result = I.EvaluateProbability(3.0, 5.0, 5.0, False)
        Assert.IsTrue(result.Converged)
        Assert.IsTrue(result.Evaluations > 0 AndAlso result.Evaluations <= 4000000)
        Assert.IsTrue(result.EstimatedRelativeError <= 0.00000000001)
        Assert.IsTrue(result.Value > 0.0 AndAlso result.Value < 1.0)
    End Sub

    <TestMethod>
    Public Sub IntegralCancellation_PropagatesThroughExistingCoordinator()
        Dim previous As Func(Of Boolean) = CoreServices.Regression.CancellationRequested
        Try
            CoreServices.Regression.CancellationRequested = Function() True
            Assert.ThrowsException(Of OperationCanceledException)(Sub() I.EvaluateProbability(3.0, 5.0, 5.0, False))
        Finally
            CoreServices.Regression.CancellationRequested = previous
        End Try
    End Sub
End Class