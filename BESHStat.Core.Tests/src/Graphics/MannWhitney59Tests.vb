Option Strict On
Imports BESHStatNG.Core.AppInfrastructure
Imports System
Imports System.Linq
Imports BESHStatNG, BESHStatNG.Core
Imports BESHStatNG.Core.nonparametric
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class MannWhitney59Tests
    Private Class CancelReporter
        Implements Global.BESHStatNG.Core.AppInfrastructure.IProgressReporter
        Public Sub Report(percent As Integer,Optional message As String=Nothing) Implements Global.BESHStatNG.Core.AppInfrastructure.IProgressReporter.Report
            Throw New OperationCanceledException("injected computation cancellation")
        End Sub
    End Class
    <TestMethod>
    Public Sub WorkedTiedNumericsRemainIndependentOfChartPreparation()
        Dim mw As New MannWhitney({New Double(){1,2,2,5},New Double(){2,4,6}},"same","same")
        Dim result=mw.Compute()
        Assert.AreEqual(3.0,result.TestStatistics1) : Assert.AreEqual(9.0,result.TestStatistics2)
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
                Dim swap As New MannWhitney({pair(1),pair(0)},"","")
                Assert.AreEqual(test.TestStatistics2,swap.Compute().TestStatistics1)
                Assert.AreEqual(expected,mw.Compute().TestStatistics1)
            Next
        Finally
            Globalization.CultureInfo.CurrentCulture=old
        End Try
    End Sub
    <TestMethod>
    Public Sub LargeAdmissionCancellationAndRepeatRemainIndependentOfCharts()
        Dim x=Enumerable.Range(0,101).Select(Function(i) CDbl(i*2)).ToArray(),y=Enumerable.Range(0,101).Select(Function(i) CDbl(i*2+1)).ToArray()
        Dim mw As New MannWhitney({x,y},"x","y"),result=mw.Compute()
        Assert.IsTrue(result.Pvalue>=0 AndAlso result.Pvalue<=1)
        Dim data={New Double(){1,2},New Double(){3,4}},valid As New MannWhitney(data,"a","b")
        valid.Compute() : data(0)=Nothing
        Assert.ThrowsException(Of NullReferenceException)(Sub() valid.Compute())
        Dim cancelled As New MannWhitney({New Double(){1,2,2,5},New Double(){2,4,6}},"x","y")
        cancelled.Compute()
        Assert.ThrowsException(Of OperationCanceledException)(Sub() cancelled.Compute(New CancelReporter))
    End Sub
End Class
