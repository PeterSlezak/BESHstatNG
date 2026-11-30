Option Strict On
Imports BESHStatNG.Core.parametric
Imports System
Imports System.Linq
Imports BESHStatNG.Core, BESHStatNG
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class Dunnett54Tests
    Public Shared Function Worked() As AssumptionReportInput
        Return New AssumptionReportInput({New Double() {11,12,13,14}, New Double() {8,9,10,11,12}, New Double() {7,8,9,10,11,12}, New Double() {13,14,15,16,17,18,19}}, {"A", "C", "B", "D"})
    End Function
    <DataTestMethod> <DataRow(0.05)> <DataRow(0.01)>
    Public Sub ActualPreparedReportUsesTheSameFamilyAndLegacyPooledError(alpha As Double)
        Dim input = Worked(), selection = DunnettControlSelection54.Choices(input)(1)
        Dim result = AnovaWorkflowPolicy.RunGrouped(input, New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova, alpha:=alpha, dunnett:=New DunnettOptions54(selection)))
        Assert.IsTrue(result.Success, String.Join(";", result.Validation.Issues.Select(Function(i) i.Message)))
        Dim prepared = result.Dunnett, family = prepared.Result
        Assert.IsTrue(family.Available, family.Diagnostic)
        Assert.AreEqual("admitted:1", family.Control.Id)
        Assert.AreEqual(18.0, family.DegreesOfFreedom)
        Assert.AreEqual(3.36111111111112, family.MeanSquareError, 1.0E-12)
        Assert.AreEqual(If(alpha=0.05,2.55726956848721,3.32657010776145), family.Critical, 0.0000044)
        Assert.AreEqual(alpha,family.Alpha)
        Dim expectedP = {0.136056477208045, 0.940489978730415, 0.0000747700748703039}
        Dim report = prepared.Tables(1).Artifact.Model
        Assert.AreEqual(13, report.ColumnCount)
        CollectionAssert.AreEqual(New Integer() {8}, report.PvalueColumns)
        For i=0 To 2
            Dim row=family.Comparisons(i), r=report.TitleRows+report.HeaderTopRows+i
            Assert.AreEqual(expectedP(i), row.AdjustedProbability.Value, 0.0000001)
            Assert.AreEqual(row.Difference, CDbl(report.Values(r,4)))
            Assert.AreEqual(row.AdjustedProbability.Value, CDbl(report.Values(r,7)))
            Assert.AreEqual(row.Lower, CDbl(report.Values(r,8)))
            Assert.AreEqual(row.Upper, CDbl(report.Values(r,9)))
        Next
    End Sub
    <TestMethod>
    Public Sub DefaultOffIsExactlyTheLegacyTableAndNoDunnettResult()
        Dim signature As Type()={GetType(SpreadsheetAnalysisKind),GetType(Double),GetType(Boolean),GetType(Boolean),GetType(Boolean),GetType(Boolean),GetType(Boolean),GetType(Boolean),GetType(HomogeneityMethods),GetType(Boolean),GetType(Boolean)}
        Assert.IsNotNull(GetType(AnovaGroupedWorkflowOptions).GetConstructor(signature),"Original binary constructor must remain available.")
        Dim input=Worked()
        Dim expected=OneWayAnovaApplicationService.Run(New GroupedNumericData(input.Names,input.Groups))
        Dim result=AnovaWorkflowPolicy.RunGrouped(input,New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova))
        Assert.IsTrue(result.Success)
        Assert.IsNull(result.Dunnett)
        CollectionAssert.AreEqual(expected.Table.Values,result.LegacyAnalysis.Tables(0).Values)
        Assert.AreEqual(1,result.LegacyAnalysis.Tables.Count)
    End Sub
    <TestMethod>
    Public Sub DuplicateBlankUnicodeLabelsHaveDistinctExplicitIdentitiesAndTextAmbiguityIsRejected()
        Dim input=New AssumptionReportInput({New Double(){1,2},New Double(){3,4},New Double(){5,6}}, {"", "", "žltý"})
        Dim choices=DunnettControlSelection54.Choices(input)
        Assert.AreNotEqual(choices(0).GroupId,choices(1).GroupId)
        Assert.ThrowsException(Of ArgumentException)(Sub() DunnettControlSelection54.FromExactLabel(input,""))
        Assert.ThrowsException(Of ArgumentException)(Sub() DunnettControlSelection54.FromExactLabel(input,"absent"))
        choices(1).Validate(input)
        Assert.AreEqual(2,DunnettControlSelection54.FromExactLabel(input,"žltý").Ordinal)
    End Sub
    <DataTestMethod> <DataRow(0)> <DataRow(1)> <DataRow(2)> <DataRow(3)>
    Public Sub MissingControlStaleValuesReorderingAndOtherMethodFailBeforePrimaryOutput(which As Integer)
        Dim input=Worked(), selection=DunnettControlSelection54.Choices(input)(1)
        Dim kind=SpreadsheetAnalysisKind.OneWayAnova
        Select Case which
            Case 0: selection=Nothing
            Case 1
                Dim values=input.Groups : values(0)(0)+=1
                input=New AssumptionReportInput(values,input.Names)
            Case 2
                input=New AssumptionReportInput(input.Groups.Reverse().ToArray(),input.Names.Reverse().ToArray())
            Case 3: kind=SpreadsheetAnalysisKind.KruskalWallis
        End Select
        Dim result=AnovaWorkflowPolicy.RunGrouped(input,New AnovaGroupedWorkflowOptions(kind,dunnett:=New DunnettOptions54(selection)))
        Assert.IsFalse(result.Success)
        Assert.IsNull(result.LegacyAnalysis)
        Assert.IsNull(result.Dunnett)
    End Sub
    <TestMethod>
    Public Sub ZeroVarianceKeepsLegacyOutputAndOnlyADunnettDiagnostic()
        Dim input=New AssumptionReportInput({New Double(){1,1},New Double(){2,2}}, {"control","treatment"})
        Dim result=AnovaWorkflowPolicy.RunGrouped(input,New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova,dunnett:=New DunnettOptions54(DunnettControlSelection54.Choices(input)(0))))
        Assert.IsTrue(result.Success)
        Assert.IsNotNull(result.LegacyAnalysis)
        Assert.IsFalse(result.Dunnett.Result.Available)
        Assert.AreEqual(1,result.Dunnett.Tables.Count)
    End Sub
    <TestMethod>
    Public Sub FamilyLimitPreservesSelectedControlAndDiagnosticReport()
        Dim input=New AssumptionReportInput(Enumerable.Range(0,22).Select(Function(i) New Double(){i,i+1}).ToArray(),Enumerable.Range(0,22).Select(Function(i) "G" & i.ToString()).ToArray())
        Dim result=AnovaWorkflowPolicy.RunGrouped(input,New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova,dunnett:=New DunnettOptions54(DunnettControlSelection54.Choices(input)(5))))
        Assert.IsTrue(result.Success)
        Assert.IsFalse(result.Dunnett.Result.Available)
        Assert.AreEqual("admitted:5",result.Dunnett.Result.Control.Id)
        Assert.AreEqual(1,result.Dunnett.Tables.Count)
    End Sub
End Class
