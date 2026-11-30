Option Strict On
Option Explicit On
Imports BESHStatNG.Core
Imports BESHStatNG.Core.distributions

Imports D = BESHStatNG.Core.distributions.Distributions
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class DistributionScientificCorrectionTests
    <DataTestMethod>
    <DataRow(100.0, 0)>
    <DataRow(100.0, 1)>
    <DataRow(100.0, 4)>
    <DataRow(250.0, 0)>
    <DataRow(250.0, 4)>
    Public Sub PoissonBelowMode_MatchesFiniteProbabilitySum(rate As Double, count As Integer)
        ' Independent finite sum, including both historical rate branches.
        Dim term As Double = Math.Exp(-rate), expected As Double = term
        For j As Integer = 1 To count
            term *= rate / j
            expected += term
        Next
        Assert.AreEqual(expected, D.PoissonCDF(count, rate), expected * 0.000000001)
    End Sub

    <DataTestMethod>
    <DataRow(20.0, 0.001)>
    <DataRow(100.0, 0.25)>
    <DataRow(200.0, 0.99999999999999)>
    <DataRow(250.0, 0.999)>
    <DataRow(1000.0, 0.001)>
    <DataRow(1000000.0, 0.9)>
    <Timeout(10000)>
    Public Sub PoissonQuantile_IsBoundedAndHasDefiningNeighbors(rate As Double, probability As Double)
        Dim q As Integer = D.PoissonInv(probability, rate)
        Assert.IsTrue(q >= 0)
        If probability > 0.5 Then
            Assert.IsTrue(D.PoissonUpperTail(q, rate) <= 1.0 - probability)
            Assert.IsTrue(q = 0 OrElse D.PoissonUpperTail(q - 1, rate) > 1.0 - probability)
        Else
            Assert.IsTrue(D.PoissonCDF(q, rate) >= probability)
            Assert.IsTrue(q = 0 OrElse D.PoissonCDF(q - 1, rate) < probability)
        End If
        Assert.AreEqual(1.0, D.PoissonCDF(q, rate) + D.PoissonUpperTail(q, rate), 0.000000000001)
        If rate = 1000.0 Then Assert.AreEqual(904, q) ' R 4.5.1 qpois(.001,1000).
    End Sub

    <TestMethod>
    Public Sub BetaInverse_SmallShapeMatchesIndependentReference()
        ' R 4.5.1 qbeta(.5,.2,3.5), reference-grid-v4.
        Assert.AreEqual(0.00664241212541143, D.InverseRegularizedIncompleteBeta(0.5, 0.2, 3.5), 0.00000000000001)
        For Each p As Double In New Double() {0.0000000001, 0.001, 0.5, 0.999}
            Dim q As Double = D.InverseRegularizedIncompleteBeta(p, 0.2, 3.5)
            Assert.IsTrue(q > 0.0 AndAlso q < 1.0)
            Assert.AreEqual(p, D.RegularizedIncompleteBeta(q, 0.2, 3.5), 0.000000000001)
        Next
    End Sub

    <TestMethod>
    Public Sub StudentT_CauchyAndCentralTwoSidedIdentities()
        For Each p As Double In New Double() {0.001, 0.025, 0.25}
            Dim expected As Double = -1.0 / Math.Tan(Math.PI * p)
            Assert.AreEqual(expected, D.T_Inv(p, 1.0), Math.Abs(expected) * 0.000000001)
            Assert.AreEqual(p, D.T_CDF(expected, 1.0), p * 0.000000001)
            Assert.AreEqual(p, D.T_RT(-expected, 1.0), p * 0.000000001)
        Next
        Dim probability As Double = 1.0 - 0.00000000000001
        Dim q As Double = D.T_Inv_2T(probability, 1.0)
        Assert.IsTrue(q > 0.0)
        Assert.AreEqual(1.0 / Math.Tan(Math.PI * probability / 2.0), q, 0.000000000000001)
    End Sub

    <TestMethod>
    Public Sub GammaAndChiSquare_ExponentialIdentities()
        For Each p As Double In New Double() {0.0000000001, 0.001, 0.5, 0.975}
            Dim expected As Double = -2.0 * Math.Log(1.0 - p)
            Assert.AreEqual(expected, D.ChiSquareInv(p, 2.0), 0.000000001 * expected + 0.000000000000001)
        Next
        Assert.AreEqual(0.5, D.ChiSquareCDF(1000000.0, 1000000.0), 0.0002)
        Assert.AreEqual(1.0, D.ChiSquareCDF(10000000000000.0, 2.0))
    End Sub

    <TestMethod>
    Public Sub F_BoundariesAndDirectRightTail()
        Assert.IsTrue(Double.IsPositiveInfinity(D.F_PDF(0.0, 1.0, 11.0)))
        Assert.AreEqual(1.0, D.F_PDF(0.0, 2.0, 11.0))
        Assert.AreEqual(0.0, D.F_PDF(0.0, 3.0, 11.0))
        Dim q As Double = D.F_Inv_RT(0.00000000000000000001, 1.0, 11.0)
        Assert.IsTrue(q > 0.0 AndAlso Not Double.IsInfinity(q))
        Assert.AreEqual(0.00000000000000000001, D.F_RT(q, 1.0, 11.0), 0.0000000000000000000000000001)
        Assert.IsTrue(D.F_Inv(0.0000000001, 1.0, 11.0) > 0.0)
    End Sub

    <TestMethod>
    Public Sub RetainedEndpointsAndInvalidDomains()
        Assert.AreEqual(0, D.PoissonInv(0.0, 100.0))
        Assert.AreEqual(Integer.MaxValue, D.PoissonInv(1.0, 0.0))
        Assert.AreEqual(Integer.MinValue, D.PoissonInv(-0.1, 100.0))
        Assert.AreEqual(0.0, D.InverseRegularizedIncompleteBeta(0.0, -1.0, -1.0))
        Assert.AreEqual(1.0, D.InverseRegularizedIncompleteBeta(1.0, -1.0, -1.0))
        Assert.IsTrue(Double.IsNaN(D.F_CDF(0.0, Double.NaN, 11.0)))
        Assert.IsTrue(Double.IsNaN(D.F_RT(0.0, 2.0, Double.PositiveInfinity)))
        Assert.IsTrue(Double.IsNaN(D.F_PDF(0.0, 2.0, Double.NaN)))
        Assert.IsTrue(Double.IsNaN(D.ChiSquareInv(0.5, -1.0)))
        Assert.IsTrue(Double.IsNaN(D.T_Inv(0.5, 0.0)))
    End Sub

    <TestMethod>
    Public Sub SmallShapeGamma_PreservesBothSevereTails()
        ' Independent R pgamma and upper-tail log-probability root.
        Dim lower As Double = Global.BESHStatNG.Core.StatFunc.LowerIncompleteGamma(0.1, 1.0E-100)
        Assert.AreEqual(0.000000000105113700611178, lower, 0.0000000000000000001)
        Assert.AreEqual(0.529474018105229, D.ChiSquareInv(1.0 - 0.00000001, 0.00000002), 0.0000000001)
        For Each df As Double In New Double() {0.1, 1.0, 2.0, 5.5, 1000.0}
            Assert.AreEqual(0.0, D.ChiSquarePDF(Double.PositiveInfinity, df))
        Next
        Assert.IsTrue(Double.IsNaN(D.ChiSquarePDF(Double.PositiveInfinity, Double.NaN)))
        Assert.IsTrue(Double.IsNaN(D.ChiSquarePDF(Double.PositiveInfinity, Double.PositiveInfinity)))
    End Sub

    <TestMethod>
    Public Sub StudentizedQuantile_RetainsItsTrueProbabilityBracket()
        Dim fault As Integer = 0
        Dim q As Double = D.QTRNG(0.95, 13.0, 3.0, fault)
        Assert.AreEqual(0, fault)
        ' Independent R 4.5.1 qtukey(.95,3,13); old result had actual CDF .95079146.
        Assert.AreEqual(3.73414198505262, q, 0.0000003)
        Assert.AreEqual(0.95, D.PRTRNG(q, 13.0, 3.0, fault), 0.000000000002)
        ' Independent two-group t-range identity and R pt, not an inverted product value.
        Assert.AreEqual(0.946308662316818, D.PRTRNG(3.0, 13.0, 2.0, fault), 0.00000001)
        For Each probability As Double In New Double() {0.9, 0.95, 0.99}
            Dim expected As Double = Math.Sqrt(2.0) / Math.Tan(Math.PI * (1.0 - probability) / 2.0)
            Assert.AreEqual(expected, D.QTRNG(probability, 1.0, 2.0, fault), expected * 0.000000001)
            Assert.AreEqual(0, fault)
        Next
        Assert.AreEqual(1.0, D.PRTRNG(Double.PositiveInfinity, 1.0, 2.0, fault))
        Assert.AreEqual(0.0, D.QTRNG(0.5, 13.0, 3.0, fault))
        Assert.AreEqual(2, fault)
    End Sub
End Class
