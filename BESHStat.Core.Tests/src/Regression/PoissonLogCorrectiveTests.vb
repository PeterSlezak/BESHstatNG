Option Strict On

Imports System
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.regression
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class PoissonLogCorrectiveTests
    <DataTestMethod>
    <DataRow(0.0R, 1, 1.0R)>
    <DataRow(1.0R, 1, 0.3173105078629141R)>
    <DataRow(14.0R, 7, 0.05118135341306545R)>
    <DataRow(44.098130097934664R, 1, 3.1231915304852205E-11R)>
    <DataRow(386.38626980637844R, 1, 5.065239437009418E-86R)>
    <DataRow(1400.0R, 1, 2.1010145162642176E-306R)>
    <DataRow(1450.0R, 1, 2.867198E-317R)>
    <DataRow(1480.0R, 1, 1E-323R)>
    <DataRow(1500.0R, 1, 0.0R)>
    <DataRow(1488.0R, 2, 1E-323R)>
    <DataRow(1490.0R, 2, 5E-324R)>
    <DataRow(1492.0R, 2, 0.0R)>
    <DataRow(1490.0R, 4, 2.105E-321R)>
    <DataRow(1500.0R, 4, 1.5E-323R)>
    <DataRow(1510.0R, 9, 1.30873E-319R)>
    <DataRow(1530.0R, 9, 5E-324R)>
    <DataRow(1600.0R, 10, 0.0R)>
    Public Sub DirectChiSquareTailUsesTheActualBinary64Statistic(statistic As Double, df As Integer, expected As Double)
        Dim actual = PoissonLogDiagnostics.Survival(statistic, df)
        If expected = 0.0R Then
            Assert.AreEqual(0.0R, actual)
        ElseIf expected < 2.2250738585072014E-308R Then
            Assert.IsTrue(actual > 0.0R)
            Assert.IsTrue(Math.Abs(BitConverter.DoubleToInt64Bits(actual) - BitConverter.DoubleToInt64Bits(expected)) <= 1)
        Else
            Assert.IsTrue(Math.Abs(actual / expected - 1.0R) <= 3.0E-12R, $"df={df}, statistic={statistic:R}, actual={actual:R}")
        End If
    End Sub

    <DataTestMethod>
    <DataRow(0.0R, 2.0R, -2.0R)>
    <DataRow(0.0R, 1.7976931348623157E+308R, -1.8961503816218352E+154R)>
    <DataRow(1.0R, 1.0R, 0.0R)>
    <DataRow(0.9999999999999999R, 1.0R, -1.1102230246251565E-16R)>
    <DataRow(1.0000000000000002R, 1.0R, 2.220446049250313E-16R)>
    <DataRow(0.875R, 1.0R, -0.12775000159328925R)>
    <DataRow(0.8749999999999999R, 1.0R, -0.1277500015932894R)>
    <DataRow(1.125R, 1.0R, 0.12252277431915576R)>
    <DataRow(1.1250000000000002R, 1.0R, 0.12252277431915597R)>
    <DataRow(1E-300R, 1E+300R, -1.4142135623730951E+150R)>
    <DataRow(1E+300R, 1E-300R, 5.254619026716261E+151R)>
    <DataRow(9.999999999999999E-301R, 1E-300R, -1.657809211691619E-166R)>
    <DataRow(1.0000000000000002E+300R, 1E+300R, 1.487016908477783E+134R)>
    <DataRow(1.0R, 1.000000000009633R, -9.632961095431701E-12R)>
    <DataRow(2.0R, 2.000000000000051R, -3.611212654972652E-14R)>
    Public Sub SignedResidualMatchesIndependentFiniteInputReference(y As Double, mean As Double, expected As Double)
        Dim actual = PoissonLogDiagnostics.SignedDeviance(y, mean)
        If expected = 0.0R Then
            Assert.AreEqual(0.0R, actual)
        Else
            Assert.AreEqual(Math.Sign(expected), Math.Sign(actual))
            Assert.IsTrue(Math.Abs(actual / expected - 1.0R) <= 3.0E-12R, $"y={y:R}, mean={mean:R}, actual={actual:R}")
        End If
    End Sub

    <TestMethod>
    Public Sub UndefinedTestsAndDiagnosticsRemainUnavailable()
        Assert.IsTrue(Double.IsNaN(PoissonLogDiagnostics.Survival(1.0R, 0)))
        Assert.IsTrue(Double.IsNaN(PoissonLogDiagnostics.Survival(-1.0R, 1)))
        Assert.IsTrue(Double.IsNaN(PoissonLogDiagnostics.Survival(Double.PositiveInfinity, 2)))
        Assert.IsTrue(Double.IsNaN(PoissonLogDiagnostics.SignedDeviance(1.0R, 0.0R)))
        Assert.IsTrue(Double.IsNaN(PoissonLogDiagnostics.SignedDeviance(-1.0R, 2.0R)))
    End Sub

    <DataTestMethod>
    <DataRow(0.0R, False)>
    <DataRow(1.0E-9R, False)>
    <DataRow(1.0E-9R, True)>
    Public Sub StructuralAndNearUnitLeverageHaveDifferentAvailability(bridge As Double, weighted As Boolean)
        Dim data As Double(,) = {{1.0R, 0.0R}, {2.0R, 0.0R}, {4.0R, 0.0R}, {0.0R, bridge}, {3.0R, 1.0R}}
        Dim w() As Double = If(weighted, New Double() {1, 2, 3, 4, 5}, New Double() {1, 1, 1, 1, 1})
        Dim fit As New GLM(New Poisson(), New Log()) With {.bComputeResiduals = True}
        fit.data(data, Weights:=w)
        fit.settingInputs(0.05R, 50, 0.000001R)
        fit.Fit(1)
        Assert.IsTrue(fit.Converged)
        Assert.IsFalse(fit.PoissonProjectionFault)
        Dim out = fit.AllResiduals
        Assert.AreEqual(2.0R, Enumerable.Range(1, 5).Sum(Function(r) CDbl(out(r, 3))), 3.0E-14R)
        Dim mu = fit.PredictedResponses
        Dim combined = Enumerable.Range(0, 3).Sum(Function(i) w(i) * mu(i))
        Dim pivotWeight = w(3) * mu(3)
        Dim lastWeight = w(4) * mu(4)
        ' With rows grouped at 0, bridge and 1, the null-space vector is
        ' proportional to ((1-bridge)/sqrt(m0), -1/sqrt(mBridge), bridge/sqrt(m1)).
        Dim norm = (1 - bridge) ^ 2 / combined + 1 / pivotWeight + bridge ^ 2 / lastWeight
        Dim gap = (bridge ^ 2 / lastWeight) / norm
        For r As Integer = 0 To 4
            Dim expectedH = If(r < 3, (w(r) * mu(r) / combined) * (1 - (1 - bridge) ^ 2 / (combined * norm)),
                               If(r = 3, 1 - 1 / (pivotWeight * norm), 1 - gap))
            Assert.AreEqual(expectedH, CDbl(out(r + 1, 3)), 5.0E-15R)
        Next
        If bridge = 0 Then
            Assert.IsTrue(fit.PoissonUnitLeverage)
            For j As Integer = 4 To 6 : Assert.IsNull(out(5, j)) : Next
        Else
            Assert.IsFalse(fit.PoissonUnitLeverage)
            Assert.IsNotNull(out(5, 5))
            Dim expected = CDbl(out(5, 2)) / Math.Sqrt(gap)
            Assert.AreEqual(expected, CDbl(out(5, 5)), 1.0E-13R * Math.Max(1.0R, Math.Abs(expected)))
        End If
    End Sub
End Class
