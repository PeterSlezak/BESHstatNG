Option Explicit On
Option Strict On
Imports System
Imports System.Globalization
Imports BESHStatNG, BESHStatNG.Core
Imports BESHStatNG.Core.parametric
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class NestedAnovaApprovedPolicyTests
    Private Shared Function Balanced(Optional scale As Double = 1.0) As Object(,)
        Dim x As Object(,) = {{"G1", "S1", 0.0}, {"G1", "S1", 1.0}, {"G1", "S2", 3.0}, {"G1", "S2", 4.0},
                             {"G2", "S3", 2.0}, {"G2", "S3", 4.0}, {"G2", "S4", 6.0}, {"G2", "S4", 7.0}}
        For i As Integer = 0 To 7
            x(i, 2) = CDbl(x(i, 2)) * scale
        Next
        Return x
    End Function

    <DataTestMethod>
    <DataRow("")>
    <DataRow("sk-SK")>
    Public Sub BalancedEmsUsesRawComponentBeforeTruncation(culture As String)
        Dim before = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim model As New Global.BESHStatNG.Core.parametric.TwoWayNestedANOVA(Balanced(), {"A", "B", "Y"})
            Dim a = model.compute()
            Assert.AreEqual(4, a.GetLength(0))
            Assert.AreEqual(6, a.GetLength(1))
            ' EMS: rawB=(10.625-.875)/2=4.875; rawA=(15.125-.875-2*4.875)/4=1.125.
            Assert.AreEqual(16.36, CDbl(a(0, 5)), 0.00000000001)
            Assert.AreEqual(70.91, CDbl(a(1, 5)), 0.00000000001)
            Assert.AreEqual(12.73, CDbl(a(2, 5)), 0.00000000001)
            Assert.AreEqual(15.125, CDbl(a(0, 0)), 0.00000000001)
            Assert.AreEqual(0.355168580063396, CDbl(a(0, 4)), 0.00000000001)
            Assert.AreEqual(0.0199979593918989, CDbl(a(1, 4)), 0.00000000001)
        Finally
            CultureInfo.CurrentCulture = before
        End Try
    End Sub

    <TestMethod>
    Public Sub UnequalReplicationRetainsDescriptiveRatioAndWithholdsAInference()
        Dim data As Object(,) = {{"G1", "S1", 1.25}, {"G1", "S2", 2.5}, {"G2", "S3", 4.0}, {"G2", "S3", 6.5}}
        Dim model As New Global.BESHStatNG.Core.parametric.TwoWayNestedANOVA(data, {"A", "B", "Y"})
        Dim a = model.compute()
        Assert.IsTrue(CDbl(a(0, 3)) > 0.0)
        Assert.IsInstanceOfType(a(0, 4), GetType(Double))
        Assert.IsTrue(Double.IsNaN(CDbl(a(0, 4))))
        Assert.IsTrue(CDbl(a(1, 4)) >= 0.0 AndAlso CDbl(a(1, 4)) <= 1.0)
        Assert.IsTrue(model.wrapResults().Count > 0)
    End Sub

    <TestMethod>
    Public Sub ZeroTotalPercentagesAreDoubleNaNIncludingTotal()
        Dim data = Balanced()
        For i As Integer = 0 To 7
            data(i, 2) = 1.0
        Next
        Dim a = New Global.BESHStatNG.Core.parametric.TwoWayNestedANOVA(data, {"A", "B", "Y"}).compute()
        For i As Integer = 0 To 3
            Assert.IsInstanceOfType(a(i, 5), GetType(Double))
            Assert.IsTrue(Double.IsNaN(CDbl(a(i, 5))))
        Next
        Assert.AreEqual(0.0, CDbl(a(3, 0)))
        Assert.IsTrue(Double.IsNaN(CDbl(a(1, 4))))
    End Sub

    <TestMethod>
    Public Sub RatioFirstPercentagesAvoidNeedlessHighScaleOverflow()
        Dim ordinary = New Global.BESHStatNG.Core.parametric.TwoWayNestedANOVA(Balanced(), {"A", "B", "Y"}).compute()
        Dim large = New Global.BESHStatNG.Core.parametric.TwoWayNestedANOVA(Balanced(2.0E+152), {"A", "B", "Y"}).compute()
        For i As Integer = 0 To 3
            Assert.AreEqual(CDbl(ordinary(i, 5)), CDbl(large(i, 5)), 0.00000000001)
        Next
    End Sub

    <TestMethod>
    Public Sub NoResidualDegreesOfFreedomPreservesRawSsAndWithholdsB()
        Dim data As Object(,) = {{"G1", "S1", 1.0}, {"G1", "S2", 3.0}, {"G2", "S3", 6.0}, {"G2", "S4", 8.0}}
        Dim a = New Global.BESHStatNG.Core.parametric.TwoWayNestedANOVA(data, {"A", "B", "Y"}).compute()
        Assert.AreEqual(0, Convert.ToInt32(a(2, 1)))
        Assert.IsTrue(CDbl(a(3, 0)) > 0.0)
        Assert.IsTrue(Double.IsNaN(CDbl(a(1, 3))))
        Assert.IsTrue(Double.IsNaN(CDbl(a(1, 4))))
        For i As Integer = 0 To 3
            Assert.IsTrue(Double.IsNaN(CDbl(a(i, 5))))
        Next
    End Sub
End Class
