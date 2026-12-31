Option Strict On
Imports System
Imports System.Linq
Imports BESHStatNG.Core, BESHStatNG
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class KolmogorovSmirnovNormalityReportTests
    Private Shared Function SampleInput() As AssumptionReportInput
        Return New AssumptionReportInput({New Double(){7,1,5,2,4,3},New Double(){15,12,16,11,14,13}},{"same","same"},{New UnivariateObservationSource(0,1,9,2,19,2,"book","sheet","Sheet","B19")})
    End Function
    Public Shared Sub SameTable(expected As AssumptionTableSpecification,actual As AssumptionTableSpecification)
        Dim a=expected.ToLegacyTable().ToOutputModel(),b=actual.ToLegacyTable().ToOutputModel()
        Assert.AreEqual(a.RowCount,b.RowCount) : Assert.AreEqual(a.ColumnCount,b.ColumnCount)
        For row=0 To a.RowCount-1 : For col=0 To a.ColumnCount-1
            Assert.AreEqual(a.Values(row,col),b.Values(row,col),"cell " & row & "," & col)
            If a.Values(row,col) IsNot Nothing Then Assert.AreEqual(a.Values(row,col).GetType(),b.Values(row,col).GetType())
        Next : Next
        Assert.AreEqual(a.PvalueCells.Count,b.PvalueCells.Count)
    End Sub
    <DataTestMethod> <DataRow(False,False)> <DataRow(True,False)> <DataRow(False,True)> <DataRow(True,True)>
    Public Sub OffRetainsAllLegacyTablesStagesAndDefaults(desc As Boolean,box As Boolean)
        Dim old=AssumptionReportPolicy.Build(SampleInput(),New AssumptionReportOptions(AssumptionReportKind.Normality,descriptive:=desc,boxSummary:=box))
        Dim current=AssumptionReportPolicy.Build(SampleInput(),New AssumptionReportOptions(AssumptionReportKind.Normality,DirectCast(Nothing,KolmogorovSmirnovNormalityOptions),desc,box,0.05D))
        Assert.IsTrue(old.Success AndAlso current.Success)
        Assert.AreEqual(0,current.KolmogorovSmirnov.Count)
        Assert.AreEqual(16, current.Tables(0).ToLegacyTable().ToOutputModel().RowCount)
        For i=0 To old.Tables.Count-1 : SameTable(old.Tables(i),current.Tables(i)) : Next
        CollectionAssert.AreEqual(old.Stages.ToArray(),current.Stages.ToArray())
    End Sub
    <TestMethod>
    Public Sub FixedSelectionUsesOriginalSnapshotSourcesAndUnchangedLegacyValues()
        Dim input=SampleInput(),before=input.Groups
        Dim old=AssumptionReportPolicy.Build(input,New AssumptionReportOptions(AssumptionReportKind.Normality))
        Dim current=AssumptionReportPolicy.Build(input,New AssumptionReportOptions(AssumptionReportKind.Normality,New KolmogorovSmirnovNormalityOptions(KolmogorovSmirnovNormalityMode.FixedNormal,3,2),False,False,0.01D))
        Assert.IsTrue(current.Success,current.Validation.ToString()) : Assert.AreEqual(2,current.KolmogorovSmirnov.Count)
        SameTable(old.Tables(0),current.Tables(0))
        For g=0 To 1
            Dim item=current.KolmogorovSmirnov(g),direct=KolmogorovSmirnov.Compute(before(g),New FixedNormalCdf(3,2),0.01)
            CollectionAssert.AreEqual(before(g),item.Statistic.OriginalValues)
            Assert.AreEqual(direct.D,item.Statistic.D) : Assert.AreEqual(direct.PValue,item.PValue)
            Assert.AreEqual("group-" & (g+1),item.GroupId) : Assert.AreEqual("same",item.GroupLabel)
        Next
        Assert.AreEqual(19,current.KolmogorovSmirnov(0).Sources.Single().WorksheetRow)
        Assert.AreEqual(0,current.KolmogorovSmirnov(1).Sources.Count)
        CollectionAssert.AreEqual(before(0),input.Groups(0))
    End Sub
    <TestMethod>
    Public Sub FittedResultHasItsOwnCalibrationAndTypedReportMetadata()
        Dim input=SampleInput(),options As New KolmogorovSmirnovNormalityOptions(replicates:=1999)
        Dim result=AssumptionReportPolicy.Build(input,New AssumptionReportOptions(AssumptionReportKind.Normality,options,False,False,0.05D))
        Assert.IsTrue(result.Success)
        Dim item=result.KolmogorovSmirnov(0)
        Assert.IsNotNull(item.Fitted.Fit) : Assert.IsTrue(item.Fitted.CalibrationAvailable)
        Assert.IsNull(item.Statistic.PValue,"Statistic-only fitted path must not invoke ordinary KS p.")
        Assert.AreEqual((item.Fitted.Exceedances.Value+1.0)/2000,item.PValue.Value)
        Dim report=item.Table.ToLegacyTable().ToOutputModel()
        Assert.AreEqual(6,report.Values(1,1)) : Assert.AreEqual(item.Fitted.Mean.Value,CDbl(report.Values(3,1)))
        Assert.AreEqual(item.PValue.Value,CDbl(report.Values(8,1))) : Assert.AreEqual(1,report.PvalueCells.Count)
        StringAssert.Contains(item.CalibrationMethod,"Monte Carlo")
    End Sub
    <TestMethod>
    Public Sub InvalidTiedConstantAndInsufficientGroupsDoNotDiscardOthers()
        Dim groups={New Double(){2,2,2,2},New Double(){1,2,2,4,5},New Double(){1,2,3,4,5,6}},input As New AssumptionReportInput(groups,{"short constant","tied","valid"})
        Dim result=AssumptionReportPolicy.Build(input,New AssumptionReportOptions(AssumptionReportKind.Normality,New KolmogorovSmirnovNormalityOptions(replicates:=1999),False,False,0.05D))
        Assert.IsTrue(result.Success,result.Validation.ToString()) : Assert.AreEqual(3,result.KolmogorovSmirnov.Count)
        Assert.AreEqual(4,result.KolmogorovSmirnov(0).N) : Assert.IsFalse(result.KolmogorovSmirnov(0).Fitted.CalibrationAvailable)
        Assert.IsTrue(result.KolmogorovSmirnov(1).Statistic.HasTies) : Assert.IsTrue(result.KolmogorovSmirnov(1).PValue.HasValue)
        Assert.IsTrue(result.KolmogorovSmirnov(2).Fitted.CalibrationAvailable)
        Dim bad=AssumptionReportPolicy.Build(SampleInput(),New AssumptionReportOptions(AssumptionReportKind.Normality,New KolmogorovSmirnovNormalityOptions(KolmogorovSmirnovNormalityMode.FixedNormal,Double.NaN,-1),False,False,0.05D))
        Assert.IsTrue(bad.Success) : Assert.IsTrue(bad.KolmogorovSmirnov.All(Function(g) Not g.Statistic.StatisticAvailable))
        Assert.AreEqual(3,bad.Tables.Count)
    End Sub
    <DataTestMethod> <DataRow(0.01)> <DataRow(1.0E-100)> <DataRow(-0.1)>
    Public Sub ExplicitKsAlphaRetainsDoubleRangeAndDoesNotReplaceLegacyAlpha(alpha As Double)
        Dim result=AssumptionReportPolicy.Build(SampleInput(),New AssumptionReportOptions(AssumptionReportKind.Normality,New KolmogorovSmirnovNormalityOptions(KolmogorovSmirnovNormalityMode.FixedNormal,8,10),False,False,alpha))
        Assert.IsTrue(result.Success)
        For Each group In result.KolmogorovSmirnov
            Assert.AreEqual(alpha,group.Alpha) : Assert.AreEqual(alpha,group.Statistic.Alpha)
            Assert.AreEqual(alpha>0,group.Statistic.CalibrationAvailable)
        Next
    End Sub
    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub TiedReportsUseTypedStoredProbabilityAndNominalDecisionInBothModes(fixed As Boolean)
        Dim input As New AssumptionReportInput({New Double(){1,1,2,3,4},New Double(){7,7,7,7,7},New Double(){1,2,3,4,5}}, {"tied","constant","untied"})
        Dim mode=If(fixed,KolmogorovSmirnovNormalityMode.FixedNormal,KolmogorovSmirnovNormalityMode.FittedNormalMonteCarlo)
        Dim result=AssumptionReportPolicy.Build(input,New AssumptionReportOptions(AssumptionReportKind.Normality,New KolmogorovSmirnovNormalityOptions(mode,2,2,1999),False,True,0.05))
        Assert.IsTrue(result.Success) : Assert.AreEqual(3,result.KolmogorovSmirnov.Count)
        Dim item=result.KolmogorovSmirnov(0),table=item.Table.ToLegacyTable().ToOutputModel()
        Assert.IsInstanceOfType(table.Values(8,1),GetType(Double)) : Assert.AreEqual(item.PValue.Value,CDbl(table.Values(8,1)))
        Assert.IsInstanceOfType(table.Values(11,1),GetType(Boolean)) : Assert.AreEqual(item.Reject.Value,CBool(table.Values(11,1)))
        Assert.AreEqual(1,table.PvalueCells.Count)
        StringAssert.Contains(CStr(table.Values(9,1)),"Approximate")
        StringAssert.Contains(CStr(table.Values(12,1)),"unrounded continuous reference")
        Assert.AreEqual(fixed,result.KolmogorovSmirnov(1).PValue.HasValue)
        Assert.IsTrue(result.KolmogorovSmirnov(2).PValue.HasValue)
        Dim charts=KolmogorovSmirnovChartPreparation.Prepare(result.KolmogorovSmirnov)
        StringAssert.Contains(charts.Specs(0).Title,"p (approx.; ties)=")
        StringAssert.Contains(charts.StatusTable.ToLegacyTable().ToOutputModel().Values(1,2).ToString(),"unrounded continuous reference")
        Assert.IsTrue(result.Stages.Contains(AssumptionOutputStage.WindowsBoxSummaryAndChart))
    End Sub
    <TestMethod>
    Public Sub MixedRequestUsesRealDefaultCapInAdmittedOrderWithoutSilentDowngrade()
        Dim input As New AssumptionReportInput({New Double(){1,1,2,3,4},Enumerable.Range(0,2000).Select(Function(i) CDbl(i)).ToArray()},{"tied first","different size later"})
        Dim groups=KolmogorovSmirnovNormalityPreparation.Prepare(input,New KolmogorovSmirnovNormalityOptions(),0.05)
        Assert.IsTrue(groups(0).PValue.HasValue) : Assert.AreEqual(9999,groups(0).Fitted.B)
        Assert.IsTrue(groups(1).Statistic.StatisticAvailable) : Assert.IsFalse(groups(1).PValue.HasValue)
        Assert.AreEqual(9999,groups(1).Fitted.B) : StringAssert.Contains(groups(1).Diagnostic,"budget")
        Assert.AreEqual("group-1",groups(0).GroupId) : Assert.AreEqual("group-2",groups(1).GroupId)
    End Sub
    <TestMethod>
    Public Sub ExistingConstantDescriptiveFaultStillClearsTablesWithoutFalseSuccess()
        Dim input As New AssumptionReportInput({New Double(){1,1,2,3,4},New Double(){7,7,7,7,7},New Double(){1,2,3,4,5}},{"tied","constant","untied"})
        Dim result=AssumptionReportPolicy.Build(input,New AssumptionReportOptions(AssumptionReportKind.Normality,New KolmogorovSmirnovNormalityOptions(replicates:=1999),True,True,0.05))
        Assert.IsTrue(result.Success) : Assert.AreEqual(5,result.Tables.Count)
        Assert.IsTrue(result.Validation.Issues.Any(Function(i) i.Code="NORMALITY_SW_UNAVAILABLE"))
        Assert.IsFalse(result.Validation.HasErrors)
        Assert.IsInstanceOfType(result.Tables(0).ToArtifact(0).Model.Values(3,3),GetType(Double))
        Assert.IsTrue(result.KolmogorovSmirnov(0).PValue.HasValue)
    End Sub
End Class
