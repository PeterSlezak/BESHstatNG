Option Strict On
Imports System
Imports System.Linq
Imports BESHStatNG.Core, BESHStatNG
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class KolmogorovSmirnovChartPreparationTests
    Public Shared Function Groups(count As Integer) As Collections.Generic.IReadOnlyList(Of KolmogorovSmirnovGroupResult)
        Dim values=Enumerable.Range(0,count).Select(Function(g) New Double(){-0.3+g*0.01,-0.1+g*0.01,0.2+g*0.01,0.5+g*0.01,1.0+g*0.01}).ToArray()
        Return KolmogorovSmirnovNormalityPreparation.Prepare(New AssumptionReportInput(values,Enumerable.Range(1,count).Select(Function(g) "sample " & g).ToArray()),New KolmogorovSmirnovNormalityOptions(KolmogorovSmirnovNormalityMode.FixedNormal,0,1),0.05)
    End Function
    <TestMethod>
    Public Sub ExactStoredGroupSnapshotsRemainOrderedAndReported()
        Dim groups=KolmogorovSmirnovChartPreparationTests.Groups(3),prepared=KolmogorovSmirnovChartPreparation.Prepare(groups)
        Assert.IsFalse(prepared.HasUnavailable) : Assert.AreEqual(3,prepared.Specs.Count)
        For i=0 To 2
            Assert.AreSame(groups(i).Statistic,prepared.Specs(i).Statistic)
            Assert.AreEqual(groups(i).GroupId,prepared.Specs(i).GroupId)
            Assert.AreEqual(groups(i).PValue,prepared.Specs(i).PValue)
        Next
        Assert.AreEqual(5,prepared.StatusTable.ToLegacyTable().ToOutputModel().RowCount) 'Header, three groups, explanatory footnote.
    End Sub
    <TestMethod>
    Public Sub QuotaIsChartOnlyAndDoesNotSilentlyTakeFirstTwenty()
        Dim groups=KolmogorovSmirnovChartPreparationTests.Groups(21),prepared=KolmogorovSmirnovChartPreparation.Prepare(groups)
        Assert.IsTrue(prepared.HasUnavailable) : Assert.AreEqual(0,prepared.Specs.Count)
        Assert.IsTrue(groups.All(Function(g) g.Statistic.StatisticAvailable AndAlso g.Table IsNot Nothing))
        Dim status=prepared.StatusTable.ToLegacyTable().ToOutputModel()
        Assert.AreEqual(23,status.RowCount) 'Header, all 21 groups, explanatory footnote.
        For i=1 To 21 : Assert.AreEqual(False,status.Values(i,1)) : StringAssert.Contains(CStr(status.Values(i,2)),"quota") : Next
    End Sub
    <TestMethod>
    Public Sub FittedUnavailableAndValidGroupsUseSameStoredFitAndState()
        Dim input As New AssumptionReportInput({New Double(){2,2,2,2},New Double(){1,2,3,4,5,6}},{"constant","valid"})
        Dim groups=KolmogorovSmirnovNormalityPreparation.Prepare(input,New KolmogorovSmirnovNormalityOptions(replicates:=1999),0.05)
        Dim prepared=KolmogorovSmirnovChartPreparation.Prepare(groups)
        Assert.IsTrue(prepared.HasUnavailable) : Assert.IsFalse(prepared.Specs(0).Available) : Assert.IsTrue(prepared.Specs(1).Available)
        Assert.AreSame(groups(1).Fitted,prepared.Specs(1).FittedResult) : Assert.AreSame(groups(1).Fitted.Fit,prepared.Specs(1).Fit)
        Assert.AreEqual(groups(1).Reject,prepared.Specs(1).Reject)
    End Sub
End Class
