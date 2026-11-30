Option Strict On
Imports BESHStatNG.Core.assumptions
Imports System
Imports System.Linq
Imports System.Reflection
Imports BESHStatNG, BESHStatNG.Core
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class GrubbsResultTests
    <TestMethod>
    Public Sub EveryExtremePositionUsesIndependentReferencesAtBothLevels()
        For Each alpha In {0.05,0.01}
            For Each high In {True,False}
                For index=0 To 4
                    Dim values As New Collections.Generic.List(Of Double) From {10,12,11,13}
                    values.Insert(index,If(high,50,-50))
                    Dim before=values.ToArray(),result=Global.BESHStatNG.Core.assumptions.GrubbsDetailed(before,alpha)
                    Assert.AreEqual(If(high,1.785094858736063,1.787378210054608),result.ObservedStatistic,2E-13+1E-11*2)
                    Assert.AreEqual(If(alpha=.05,1.715037312343364,1.7636784794978),result.CriticalStatistic,2E-13+1E-11*2)
                    Assert.IsTrue(result.Rejected) : Assert.AreEqual(index,result.SelectedIndex.Value)
                    Assert.AreEqual(If(high,"Maximum","Minimum"),result.SelectedExtreme)
                    CollectionAssert.AreEqual(Enumerable.Range(0,5).ToArray(),result.ConsideredIndices)
                    CollectionAssert.AreEqual(New Integer(){index},result.MaximumCandidateIndices)
                    CollectionAssert.AreEqual(before,result.Values)
                    Dim copy=result.Values : copy(0)=999 : CollectionAssert.AreEqual(before,result.Values)
                    Dim legacy=Global.BESHStatNG.Core.assumptions.Grubbs(before,alpha)
                    Assert.AreEqual(result.ObservedStatistic,legacy.TestStatistics2) : Assert.AreEqual(result.CriticalStatistic,legacy.TestStatistics1)
                    Assert.AreEqual(result.LegacyConclusion,legacy.strSpecialInformation)
                Next
            Next
        Next
    End Sub
    <TestMethod>
    Public Sub CorrectedStatisticCanIncreaseWithoutChangingTheConclusion()
        Dim result=Global.BESHStatNG.Core.assumptions.GrubbsDetailed({4.0,0,1,1,2})
        Assert.AreEqual(1.58251313614989,result.ObservedStatistic,2E-12)
        Assert.IsFalse(result.Rejected OrElse result.SelectedIndex.HasValue)
        Assert.AreEqual("No outlier present in the data.",result.LegacyConclusion)
    End Sub
    <TestMethod>
    Public Sub ExactComparisonBoundaryAndAdjacentBinaryValuesAreStrict()
        Dim stored=Global.BESHStatNG.Core.assumptions.GrubbsDetailed({10.0,12,11,13,50}),critical=stored.CriticalStatistic
        Dim ctor=GetType(GrubbsResult).GetConstructors(BindingFlags.NonPublic Or BindingFlags.Instance).Single()
        For Each value In {BitConverter.Int64BitsToDouble(BitConverter.DoubleToInt64Bits(critical)-1),critical,BitConverter.Int64BitsToDouble(BitConverter.DoubleToInt64Bits(critical)+1)}
            Dim result=DirectCast(ctor.Invoke({stored.Values,stored.Mean,stored.StandardDeviation,value,critical,stored.Alpha,New Integer(){4},stored.LegacyConclusion,"Maximum"}),GrubbsResult)
            Assert.AreEqual(value>critical,result.Rejected)
            Assert.AreEqual(value>critical,result.SelectedIndex.HasValue)
        Next
    End Sub
    <TestMethod>
    Public Sub InvalidAndAmbiguousResultsNeverManufactureAUniqueFlag()
        Assert.ThrowsException(Of InvalidOperationException)(Sub() Global.BESHStatNG.Core.assumptions.Grubbs(Array.Empty(Of Double)()))
        Assert.ThrowsException(Of IndexOutOfRangeException)(Sub() Global.BESHStatNG.Core.assumptions.Grubbs({7.0}))
        For Each sample In {New Double(){7,7,7},New Double(){1,2,Double.NaN},New Double(){1,2,Double.PositiveInfinity}}
            Dim result=Global.BESHStatNG.Core.assumptions.GrubbsDetailed(sample)
            Assert.IsFalse(result.StatisticAvailable OrElse result.SelectedIndex.HasValue)
            Assert.AreEqual("No outlier present in the data.",result.LegacyConclusion)
        Next
        Dim duplicated=Global.BESHStatNG.Core.assumptions.GrubbsDetailed(Enumerable.Repeat(0.0,18).Concat({10.0,10}).ToArray())
        Assert.IsTrue(duplicated.Rejected) : Assert.IsFalse(duplicated.SelectedIndex.HasValue)
        CollectionAssert.AreEqual(New Integer(){18,19},duplicated.MaximumCandidateIndices)
        Assert.AreEqual("Maximum value 10 Is an outlier.",duplicated.LegacyConclusion)
    End Sub
End Class
