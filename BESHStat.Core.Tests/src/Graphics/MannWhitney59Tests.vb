Option Strict On
Imports System
Imports System.Linq
Imports BESHStatNG
Imports BESHStatNG.nonparametric
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class MannWhitney59Tests
    Private Class CancelReporter
        Implements BESHStatNG.AppInfrastructure.IProgressReporter
        Public Sub Report(percent As Integer,Optional message As String=Nothing) Implements BESHStatNG.AppInfrastructure.IProgressReporter.Report
            Throw New OperationCanceledException("injected computation cancellation")
        End Sub
    End Class
    <TestMethod>
    Public Sub WorkedRanksAreCapturedFromCompletedTestWithZerosAndPercentages()
        Dim mw As New MannWhitney({New Double(){1,2,2,5},New Double(){2,4,6}},"same","same")
        Assert.IsNull(mw.RankHistogram)
        Dim result=mw.Compute(),spec=mw.RankHistogram
        Assert.IsTrue(spec.Available,spec.Diagnostic)
        CollectionAssert.AreEqual(New Double(){1,3,5,6,7},spec.Categories.ToArray())
        CollectionAssert.AreEqual(New Integer(){1,2,0,1,0},spec.Series(0).Counts.ToArray())
        CollectionAssert.AreEqual(New Integer(){0,1,1,0,1},spec.Series(1).Counts.ToArray())
        Assert.AreEqual(3.0,result.TestStatistics1) : Assert.AreEqual(9.0,result.TestStatistics2)
        For i=0 To 1
            Dim row=spec.Series(i)
            Assert.AreEqual(row.Count,row.Counts.Sum())
            Assert.AreEqual(100.0,row.PerGroupPercent.Sum(),1E-12)
            Dim rankSum=spec.Categories.Select(Function(rank,c) rank*row.Counts(c)).Sum()
            Assert.AreEqual(If(i=0,13.0,15.0),rankSum)
            Assert.AreEqual(If(i=0,result.TestStatistics1,result.TestStatistics2),rankSum-row.Count*(row.Count+1)/2.0)
        Next
        Assert.AreNotEqual(spec.Series(0).Name,spec.Series(1).Name)
        Dim copy=spec.BinMidpoints : copy(0)=999
        Dim perc=spec.Series(0).PerGroupPercent : perc(0)=999
        Assert.AreEqual(1.0,spec.Categories(0)) : Assert.AreEqual(25.0,spec.Series(0).PerGroupPercent(0))
        Assert.AreEqual(CategoricalHistogramComparativeOrientation.Vertical,spec.Options.ComparativeOrientation)
    End Sub
    <DataTestMethod> <DataRow("en-US")> <DataRow("sk-SK")>
    Public Sub IndependentPairOracleTiesSwapsAndRepeat(culture As String)
        Dim old=Globalization.CultureInfo.CurrentCulture
        Try
            Globalization.CultureInfo.CurrentCulture=Globalization.CultureInfo.GetCultureInfo(culture)
            For Each pair In {New Double()(){New Double(){1},New Double(){1}},New Double()(){New Double(){-1E100,0,1E100},New Double(){-1E100,1E100}},New Double()(){New Double(){1,1,1},New Double(){1,1}},New Double()(){New Double(){1,2},New Double(){3,4,5}}}
                Dim mw As New MannWhitney(pair,"","") : Dim test=mw.Compute()
                Dim expected=pair(0).Sum(Function(a) pair(1).Sum(Function(b) If(a>b,1.0,If(a=b,.5,0.0))))
                Assert.AreEqual(expected,test.TestStatistics1)
                Dim snapshot=mw.RankHistogram
                Assert.IsTrue(snapshot.Available)
                Dim swap As New MannWhitney({pair(1),pair(0)},"","")
                Assert.AreEqual(test.TestStatistics2,swap.Compute().TestStatistics1)
                CollectionAssert.AreEqual(snapshot.Series(0).Counts.ToArray(),swap.RankHistogram.Series(1).Counts.ToArray())
                mw.Compute() : CollectionAssert.AreEqual(snapshot.Categories.ToArray(),mw.RankHistogram.Categories.ToArray())
                Assert.AreEqual((pair(0).Length+pair(1).Length)*(pair(0).Length+pair(1).Length+1)/2.0,snapshot.Series.Sum(Function(s) snapshot.Categories.Select(Function(v,c) v*s.Counts(c)).Sum()))
            Next
        Finally
            Globalization.CultureInfo.CurrentCulture=old
        End Try
    End Sub
    <TestMethod>
    Public Sub PlotLimitDoesNotAlterInferenceAndFailureClearsSnapshot()
        Dim x=Enumerable.Range(0,101).Select(Function(i) CDbl(i*2)).ToArray(),y=Enumerable.Range(0,101).Select(Function(i) CDbl(i*2+1)).ToArray()
        Dim mw As New MannWhitney({x,y},"x","y")
        Dim result=mw.Compute()
        Assert.IsFalse(mw.RankHistogram.Available)
        Assert.IsTrue(result.Pvalue>=0 AndAlso result.Pvalue<=1)
        Dim data={New Double(){1,2},New Double(){3,4}},valid As New MannWhitney(data,"a","b")
        valid.Compute() : data(0)=Nothing
        Assert.ThrowsException(Of NullReferenceException)(Sub() valid.Compute())
        Assert.IsNull(valid.RankHistogram)
        Dim cancelled As New MannWhitney({New Double(){1,2,2,5},New Double(){2,4,6}},"x","y")
        cancelled.Compute()
        Assert.ThrowsException(Of OperationCanceledException)(Sub() cancelled.Compute(New CancelReporter))
        Assert.IsNull(cancelled.RankHistogram)
        Dim unicode As New MannWhitney({New Double(){1,2},New Double(){3,4}},"Žluťoučký " & Char.ConvertFromUtf32(&H1F600),"")
        unicode.Compute() : Assert.IsTrue(unicode.RankHistogram.Available)
        Dim invalidLabel As New MannWhitney({New Double(){1,2},New Double(){3,4}},ChrW(&HD800),"")
        invalidLabel.Compute() : Assert.IsFalse(invalidLabel.RankHistogram.Available)
    End Sub
End Class
