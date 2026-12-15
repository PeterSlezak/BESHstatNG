Option Explicit On
Option Strict On
Imports BESHStatNG.Core.contingencytable
Imports System
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core, BESHStatNG
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class ProportionsPolicyTests
    <DataTestMethod> <DataRow(0)> <DataRow(45)> <DataRow(50)> <DataRow(100)>
    Public Sub Single_ExactLegacySnapshotAndCap(responders As Integer)
        Dim request = ProportionsInputPolicy.Validate(ProportionsMode.SingleSample, IndependentProportionsHypothesis.Superiority, 100, responders, Double.NaN, Double.NaN, Double.NaN, 0.05, Double.NaN).Data
        Dim result = ProportionsReportPolicy.Analyze(request)
        Dim actual = CDbl(result.Tables(0).Body(4, 1))
        Dim independent = If(responders = 50, 1.0, If(responders = 45, 0.36820161732669626, 1.5777218104420236E-30))
        Assert.IsTrue(actual > 0.0 AndAlso Math.Abs(actual / independent - 1.0) <= 1.0E-14)
        ' The approved exact-binomial successor changes this scalar. Retain the
        ' original characterized render, types and roles for every other cell.
        Dim expected = ContingencyLegacyCharacterization.Proportions(request)
        Dim expectedBody = CopyLegacyBody(expected(0), 0)
        expectedBody(4, 1) = actual
        expected(0).SetBody(expectedBody)
        ContingencyPolicyTests.SameTables(expected, result)
        Assert.AreEqual(Global.BESHStatNG.Core.contingencytable.SingleProportion(responders,100).Estimate, CDbl(result.Tables(0).Body(2,1)))
        Assert.IsTrue(CDbl(result.Tables(0).Body(4,1)) <= 1)
        If responders = 50 Then Assert.AreEqual(1.0, CDbl(result.Tables(0).Body(4,1)))
    End Sub

    <DataTestMethod> <DataRow(0, "")> <DataRow(1, "")> <DataRow(2, "")> <DataRow(0, "sk-SK")> <DataRow(1, "sk-SK")> <DataRow(2, "sk-SK")>
    Public Sub Independent_AllHypothesesLegacyTablesSignsCIAndMarkers(hypothesis As Integer, culture As String)
        Dim saved = Thread.CurrentThread.CurrentCulture
        Try
            Thread.CurrentThread.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            For Each alpha In {0.05,0.1}
                Dim request = ProportionsInputPolicy.Validate(ProportionsMode.Independent, CType(hypothesis,IndependentProportionsHypothesis), 100,45,80,52,0,alpha,0.3).Data
                Dim result = ProportionsReportPolicy.Analyze(request)
                Dim expected = ContingencyLegacyCharacterization.Proportions(request)
                If hypothesis = CInt(IndependentProportionsHypothesis.Equivalence) Then
                    ' Independent Newcombe upper endpoints are .3138108959 at
                    ' alpha=.05 and .2899132384 at alpha=.1, at margin .3.
                    Dim expectedBody = CopyLegacyBody(expected(0), 1)
                    Dim last = expectedBody.GetUpperBound(0)
                    expectedBody(last, 0) = "Newcombe confidence interval within the margins"
                    expectedBody(last, 1) = If(alpha = 0.05, "No", "Yes")
                    expected(0).SetBody(expectedBody)
                End If
                ContingencyPolicyTests.SameTables(expected, result)
                CollectionAssert.AreEqual(New Integer() {45,52,55,28}, request.IndependentFisherTable().Cast(Of Integer)().ToArray())
                If hypothesis = 0 Then
                    Assert.AreEqual(-0.2, CDbl(result.Tables(0).Body(6,1)),0.000000000001)
                    Assert.AreEqual(Global.BESHStatNG.Core.contingencytable.TwoIndependentProportions(45,100,52,80,alpha).LowerLimit, result.Metrics.Single(Function(m) m.Name="independent.lower").Value)
                Else
                    Assert.AreEqual(0.2, CDbl(result.Tables(0).Body(6,1)),0.000000000001)
                    Assert.AreEqual($"{100*(1-2*alpha):0.##}% CI for proportion difference", CStr(result.Tables(0).Body(9,0)))
                    Dim swapped = ProportionsInputPolicy.Validate(ProportionsMode.Independent, CType(hypothesis,IndependentProportionsHypothesis),80,52,100,45,0,alpha,0.3).Data
                    Assert.AreEqual(-0.2, CDbl(ProportionsReportPolicy.Analyze(swapped).Tables(0).Body(6,1)),0.000000000001)
                End If
            Next
        Finally
            Thread.CurrentThread.CurrentCulture = saved
        End Try
    End Sub

    <TestMethod>
    Public Sub IndependentProportionWaldCorrectionSurvivesReportsAndUdfShapes()
        Dim noninferiority = ProportionsInputPolicy.Validate(ProportionsMode.Independent, IndependentProportionsHypothesis.Noninferiority,
                                                           10000, 5000, 10000, 5000, 0, 0.05, 0.1).Data
        Dim ni = ProportionsReportPolicy.Analyze(noninferiority).Tables.Single()
        Dim niUdf = UdfContingencyPreparation.ProportionsNonInferiorityBody(5000, 10000, 5000, 10000, 0.1, 0.05)
        Assert.AreEqual(20, niUdf.GetLength(0))
        Assert.AreEqual(2, niUdf.GetLength(1))
        Dim niP = CDbl(ni.Body(12, 1))
        Assert.IsTrue(niP > 0.0 AndAlso Math.Abs(niP / 1.04424379188123E-45 - 1.0) <= 1.0E-10)
        Assert.AreEqual(niP, CDbl(niUdf(12, 1)))

        Dim equivalence = ProportionsInputPolicy.Validate(ProportionsMode.Independent, IndependentProportionsHypothesis.Equivalence,
                                                         10, 0, 10, 1, 0, 0.05, 0.3).Data
        Dim eq = ProportionsReportPolicy.Analyze(equivalence).Tables.Single()
        Dim eqUdf = UdfContingencyPreparation.ProportionsEquivalenceBody(0, 10, 1, 10, -0.3, 0.3, 0.05)
        Assert.AreEqual(23, eqUdf.GetLength(0))
        Assert.AreEqual(2, eqUdf.GetLength(1))
        Assert.AreEqual("The two one-sided Wald tests support equivalence.", eq.Body(15, 1))
        Assert.AreEqual(eq.Body(15, 1), eqUdf(22, 1))
        Assert.AreEqual("Newcombe confidence interval within the margins", eq.Body(16, 0))
        Assert.AreEqual("No", eq.Body(16, 1))
        Assert.AreEqual(False, CBool(eqUdf(18, 1)))
        Assert.AreEqual(True, CBool(eqUdf(21, 1)))
        Assert.AreEqual(0.01750749, CDbl(eq.Body(14, 1)), 1.0E-8)
        CollectionAssert.AreEqual({12, 14, 15}, eq.ToCoreTable().ToOutputModel().PvalueCells.Select(Function(cell) cell.BodyRow).ToArray())
    End Sub

    Private Shared Function CopyLegacyBody(table As ResultTable, additionalRows As Integer) As Object(,)
        Dim original = table.ToOutputModel()
        Dim body(original.RowCount - original.HeaderTopRows + additionalRows - 1, original.ColumnCount - 1) As Object
        For row = original.HeaderTopRows To original.RowCount - 1
            For column = 0 To original.ColumnCount - 1
                body(row - original.HeaderTopRows, column) = original.Values(row, column)
            Next
        Next
        Return body
    End Function

    <DataTestMethod> <DataRow(0)> <DataRow(1)> <DataRow(2)> <DataRow(3)> <DataRow(4)> <DataRow(5)> <DataRow(6)> <DataRow(7)> <DataRow(8)> <DataRow(9)> <DataRow(10)>
    Public Sub InvalidModeCountsAlphaAndMarginsProduceNoRequest(kind As Integer)
        Dim mode = ProportionsMode.Independent, hypothesis = IndependentProportionsHypothesis.Noninferiority
        Dim n1 As Double = 100, r1 As Double = 45, n2 As Double = 80, r2 As Double = 52, alpha As Double = 0.05, margin As Double = 0.1
        Select Case kind
            Case 0 : n1=0
            Case 1 : r1=101
            Case 2 : r1=-1
            Case 3 : r2=1.5
            Case 4 : margin=0
            Case 5 : margin=-1
            Case 6 : alpha=0.5
            Case 7 : alpha=Double.NaN
            Case 8 : n2=CDbl(Integer.MaxValue)+1
            Case 9 : mode=CType(99,ProportionsMode)
            Case 10 : hypothesis=CType(99,IndependentProportionsHypothesis)
        End Select
        Dim input = ProportionsInputPolicy.Validate(mode,hypothesis,n1,r1,n2,r2,0,alpha,margin)
        Assert.IsFalse(input.Success)
        Assert.IsNull(input.Data)
        Assert.IsTrue(input.Validation.Issues.All(Function(i) i.FieldPath.Length>0))
    End Sub

    <TestMethod>
    Public Sub IndependentZeroRespondersAndDisabledMarginPolicy()
        Dim request = ProportionsInputPolicy.Validate(ProportionsMode.Independent,IndependentProportionsHypothesis.Superiority,20,0,30,12,0,0.05,Double.NaN)
        Assert.IsTrue(request.Success)
        Assert.IsTrue(ProportionsReportPolicy.Analyze(request.Data).Success)
        Assert.IsTrue(ProportionsInputPolicy.ValidateMargin(IndependentProportionsHypothesis.Superiority, Double.NaN).IsValid)
        Assert.IsFalse(ProportionsInputPolicy.ValidateMargin(IndependentProportionsHypothesis.Equivalence,Double.PositiveInfinity).IsValid)
        Dim degenerate = ProportionsInputPolicy.Validate(ProportionsMode.Independent,IndependentProportionsHypothesis.Noninferiority,20,0,30,0,0,0.05,0.1)
        Dim result = ProportionsReportPolicy.Analyze(degenerate.Data)
        Assert.IsFalse(result.Success) ' Existing Core requires nonzero SE. No invented CI repair.
        Assert.AreEqual(0,result.Tables.Count)
    End Sub

    <DataTestMethod> <DataRow(20,15,40)> <DataRow(0,0,0)> <DataRow(20,30,50)>
    Public Sub PairedDisjointCountContractAndPureSemanticProjection(firstOnly As Integer,secondOnly As Integer,both As Integer)
        Dim input = ProportionsInputPolicy.Validate(ProportionsMode.Paired,IndependentProportionsHypothesis.Superiority,100,firstOnly,0,secondOnly,both,0.05,0)
        Assert.IsTrue(input.Success)
        CollectionAssert.AreEqual(New Integer() {both,firstOnly,secondOnly,100-firstOnly-secondOnly-both},input.Data.PairedOutcomeTable().Cast(Of Integer)().ToArray())
        Assert.AreEqual(100,input.Data.PairedOutcomeTable().Cast(Of Integer)().Sum())
        ' Accepted disjoint-count mapping: the exact test uses only first/second-only discordants.
        Dim actual = ProportionsReportPolicy.Analyze(input.Data)
        Assert.IsTrue(actual.Success)
        Dim expectedP = If(firstOnly = 0, 1.0, If(secondOnly = 15, 0.49955983320251107, 0.20263875106454066))
        Dim expectedLower = If(firstOnly = 0, -0.03699349820698566, If(secondOnly = 15, -0.06621645084685057, -0.23344652337644076))
        Dim expectedUpper = If(firstOnly = 0, 0.03699349820698566, If(secondOnly = 15, 0.16406403959847038, 0.03846740737044596))
        Assert.AreEqual(expectedP, CDbl(actual.Tables(0).Body(8, 1)), 2.0E-12, "Independent two-sided integer-binomial McNemar tail")
        Assert.AreEqual((firstOnly + both) / 100.0, CDbl(actual.Tables(0).Body(2, 1)))
        Assert.AreEqual((secondOnly + both) / 100.0, CDbl(actual.Tables(0).Body(4, 1)))
        Assert.AreEqual((firstOnly - secondOnly) / 100.0, CDbl(actual.Tables(0).Body(6, 1)), 1.0E-15)
        Assert.AreEqual(expectedLower, actual.Metrics.Single(Function(m) m.Name = "paired.lower").Value, 2.0E-10)
        Assert.AreEqual(expectedUpper, actual.Metrics.Single(Function(m) m.Name = "paired.upper").Value, 2.0E-10)
        Dim interval=Global.BESHStatNG.Core.contingencytable.PairedProportions(100,firstOnly,secondOnly,both)
        Dim test As New Global.BESHStatNG.Core.TestResult With {.Pvalue=0.123}
        Dim projected=ProportionsReportPolicy.ProjectPaired(input.Data,interval,test)
        Assert.IsTrue(projected.Success)
        Assert.AreEqual(0.123,CDbl(projected.Tables(0).Body(8,1)))
        Assert.AreEqual(interval.Estimate,CDbl(projected.Tables(0).Body(6,1)))
        Assert.AreEqual(9,projected.Tables(0).ToCoreTable().ToOutputModel().PvalueCells(0).BodyRow)
    End Sub

    <TestMethod>
    Public Sub PairedScientificCandidate_MinimalDiscordanceIsNotLegacyBothNeither()
        ' SC-PROPORTIONS-PAIRED-01: executable discrepancy, NOT a new approved p-value golden.
        Dim request=ProportionsInputPolicy.Validate(ProportionsMode.Paired,IndependentProportionsHypothesis.Superiority,100,20,0,15,40,0.05,0).Data
        Dim expectedExclusive=request.PairedOutcomeTable()
        Dim legacy As Integer(,)={{20-40,40},{100-20-15+40,15-40}}
        Assert.AreEqual(-20,legacy(0,0))
        Assert.AreEqual(-25,legacy(1,1))
        Dim legacyP=Global.BESHStatNG.Core.contingencytable.Liddell_McNemar(legacy).Item1.Pvalue
        Dim discordantP=Global.BESHStatNG.Core.contingencytable.Liddell_McNemar(expectedExclusive).Item1.Pvalue
        Assert.IsTrue(Math.Abs(legacyP-discordantP)>0.01,"Candidate needs owner correction decision, not parity approval")
        Assert.IsFalse(ProportionsInputPolicy.Validate(ProportionsMode.Paired,IndependentProportionsHypothesis.Superiority,100,60,0,50,0,0.05,0).Success)
        Assert.IsFalse(ProportionsReportPolicy.ProjectPaired(request,Nothing,Nothing).Success)
    End Sub

    <TestMethod>
    Public Sub ExistingEquivalenceCoreDomainAndPairedOverflowAreNotReinterpreted()
        Dim outside = ProportionsInputPolicy.Validate(ProportionsMode.Independent, IndependentProportionsHypothesis.Equivalence,100,45,80,52,0,0.05,0.15)
        Assert.IsTrue(outside.Success)
        Dim result=ProportionsReportPolicy.Analyze(outside.Data)
        Assert.IsFalse(result.Success)
        Assert.AreEqual(0,result.Tables.Count)
        Assert.AreEqual("proportions.core",result.Validation.Issues(0).Code)
        ' Accepted widening preserves the correlated Wilson/Newcombe interval without Integer overflow.
        Dim paired = Global.BESHStatNG.Core.contingencytable.PairedProportions(1000,100,80,300)
        Assert.AreEqual(0.02, paired.Estimate, 1.0E-15)
        Assert.AreEqual(-0.00632864323784765, paired.LowerLimit, 2.0E-10)
        Assert.AreEqual(0.04627639527407369, paired.UpperLimit, 2.0E-10)
    End Sub

    <TestMethod>
    Public Sub ExclusiveModeChoicesAndFreshRequestsHaveNoSharedMutableState()
        Assert.AreEqual(ProportionsMode.SingleSample,ProportionsInputPolicy.ModeFromChoices(True,False,False))
        Assert.AreEqual(ProportionsMode.Independent,ProportionsInputPolicy.ModeFromChoices(False,True,False))
        Assert.AreEqual(ProportionsMode.Paired,ProportionsInputPolicy.ModeFromChoices(False,False,True))
        Assert.AreEqual(-1,CInt(ProportionsInputPolicy.ModeFromChoices(False,False,False)))
        Assert.AreEqual(-1,CInt(ProportionsInputPolicy.ModeFromChoices(True,True,False)))
        Threading.Tasks.Parallel.For(0,16,Sub(index)
            Dim request=ProportionsInputPolicy.Validate(ProportionsMode.SingleSample,IndependentProportionsHypothesis.Superiority,100,index,0,0,0,0.05,0)
            Assert.AreEqual(index,request.Data.Responders1)
            Assert.IsTrue(ProportionsReportPolicy.Analyze(request.Data).Success)
        End Sub)
    End Sub
End Class
