Option Explicit On
Option Strict On
Imports System
Imports BESHStatNG.Core.nonparametric
Imports Microsoft.VisualStudio.TestTools.UnitTesting
<TestClass>
Public Class MannWhitneySnapshotTests
    <TestMethod>
    Public Sub ExistingRanksRetainOriginalOrdinalsAcrossReportSortingAndRepeat()
        Dim engine As New MannWhitney({New Double(){5,2,1,2},New Double(){6,2,4}},"a","b")
        Assert.ThrowsException(Of InvalidOperationException)(Function() engine.PreparedRanks)
        Dim raw=engine.Compute(),snapshot=engine.PreparedRanks
        CollectionAssert.AreEqual(New Double(){6,3,1,3},snapshot.FirstRanks)
        CollectionAssert.AreEqual(New Double(){7,3,5},snapshot.SecondRanks)
        Assert.AreEqual(raw.TestStatistics1,snapshot.U1) : Assert.AreEqual(35L,snapshot.ExactAllocationCount)
        engine.wrapResults()
        CollectionAssert.AreEqual(New Double(){6,3,1,3},snapshot.FirstRanks)
        Assert.AreEqual(snapshot.U1,engine.Compute().TestStatistics1)
    End Sub
    <TestMethod>
    Public Sub LegacyShiftRefusalAndInvalidNormalRemainUnchangedRawObservations()
        Dim engine As New MannWhitney({New Double(){1,2,2,5},New Double(){2,4,6}},"a","b")
        engine.Compute() : Assert.ThrowsException(Of IndexOutOfRangeException)(Function() engine.ComputeShift(.05))
        Assert.AreEqual(-1.5R,engine.PreparedShift.Estimate) : Assert.IsFalse(engine.PreparedShift.IntervalAvailable)
        Dim equal As New MannWhitney({New Double(){1,1},New Double(){1,1}},"a","b"),result=equal.Compute()
        Assert.AreEqual(0R,result.Pvalue,"Inherited invalid normal raw behavior, not scientific endorsement")
        Assert.AreEqual(1R,result.PvalueExact) : Assert.IsFalse(equal.PreparedRanks.NormalAvailable)
    End Sub
End Class
