Option Explicit On
Option Strict On

Imports System
Imports System.Linq
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class ConfidenceIntervalSnapshotTests
    <TestMethod>
    Public Sub SnapshotRetainsExactRawFieldsAndHasNoWritableProperties()
        Dim estimate = 1.2345678901234567, lower = 0.012345678901234567, upper = 19.876543210987654, alpha = 0.01
        Dim snapshot As New ConfidenceIntervalSnapshot("method", "original label", estimate, lower, upper, alpha, 0.2345678901234567, "original diagnostic")
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(estimate), BitConverter.DoubleToInt64Bits(snapshot.Estimate))
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(lower), BitConverter.DoubleToInt64Bits(snapshot.LowerLimit))
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(upper), BitConverter.DoubleToInt64Bits(snapshot.UpperLimit))
        Assert.AreEqual(alpha, snapshot.Alpha)
        Assert.AreEqual("original label", snapshot.Label)
        Assert.AreEqual("original diagnostic", snapshot.Diagnostic)
        Assert.AreEqual(0.2345678901234567, snapshot.StandardError.Value)
        Assert.IsTrue(snapshot.Available)
        Assert.IsTrue(GetType(ConfidenceIntervalSnapshot).GetProperties().All(Function(item) Not item.CanWrite))
    End Sub

    <TestMethod>
    Public Sub UnavailableOrInvalidOriginalFieldsAreRetainedRatherThanRepaired()
        Dim snapshot As New ConfidenceIntervalSnapshot("method", "label", Double.NaN, 0, Double.PositiveInfinity, -0.1, -2, "original unavailable status", False)
        Assert.IsTrue(Double.IsNaN(snapshot.Estimate))
        Assert.AreEqual(0.0, snapshot.LowerLimit)
        Assert.AreEqual(Double.PositiveInfinity, snapshot.UpperLimit)
        Assert.AreEqual(-0.1, snapshot.Alpha)
        Assert.AreEqual(-2.0, snapshot.StandardError.Value)
        Assert.IsFalse(snapshot.Available)
        StringAssert.Contains(snapshot.Diagnostic, "original unavailable")
    End Sub
End Class
