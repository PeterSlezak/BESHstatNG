Option Explicit On
Option Strict On
Imports System
Imports BESHStatNG.Core.parametric
Imports Microsoft.VisualStudio.TestTools.UnitTesting
<TestClass>
Public Class UnpairedPreparedInferenceTests
    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub SnapshotCopiesAlreadyComputedInferenceAndRefusesBeforeCompute(pooled As Boolean)
        Dim engine As New UnpairedTtest({New Double() {1, 2, 3, 4, 5}, New Double() {2, 2, 5, 9}}, {"A", "B"})
        Assert.ThrowsException(Of InvalidOperationException)(Function() engine.PreparedResult(pooled))
        Dim old = engine.compute(0.05), snapshot = engine.PreparedResult(pooled)
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(If(pooled, old.TestStatistics1, old.TestStatistics2)), BitConverter.DoubleToInt64Bits(snapshot.TestStatistic))
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(If(pooled, old.Pvalue, old.Pvalue2)), BitConverter.DoubleToInt64Bits(snapshot.PValue))
        Assert.AreEqual(If(pooled, old.DF1, old.DF2), snapshot.DegreesOfFreedom, 0.0)
        Assert.AreEqual(-1.5, snapshot.Estimate, 0.0)
        Assert.IsTrue(snapshot.LowerLimit < snapshot.Estimate AndAlso snapshot.UpperLimit > snapshot.Estimate)
        old.Pvalue = -1 : old.Pvalue2 = -1
        Assert.IsTrue(snapshot.PValue > 0) : Assert.AreEqual(0.05, snapshot.Alpha, 0.0)
        Assert.IsFalse(GetType(UnpairedTTestSnapshot).GetProperties().Any(Function(p) p.CanWrite))
    End Sub
End Class
