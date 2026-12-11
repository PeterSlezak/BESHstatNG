Option Explicit On
Option Strict On
Imports System
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.parametric
Imports BESHStatNG.Core.equivalencetests
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting
<TestClass> <DoNotParallelize>
Public Class IndependentMeanWindowsTests
    <DataTestMethod>
    <DataRow(0, False, False, False)>
    <DataRow(0, False, False, True)>
    <DataRow(0, False, True, False)>
    <DataRow(0, False, True, True)>
    <DataRow(0, True, False, False)>
    <DataRow(0, True, False, True)>
    <DataRow(0, True, True, False)>
    <DataRow(0, True, True, True)>
    <DataRow(1, False, False, False)>
    <DataRow(1, False, False, True)>
    <DataRow(1, False, True, False)>
    <DataRow(1, False, True, True)>
    <DataRow(1, True, False, False)>
    <DataRow(1, True, False, True)>
    <DataRow(1, True, True, False)>
    <DataRow(1, True, True, True)>
    <DataRow(2, False, False, False)>
    <DataRow(2, False, False, True)>
    <DataRow(2, False, True, False)>
    <DataRow(2, False, True, True)>
    <DataRow(2, True, False, False)>
    <DataRow(2, True, False, True)>
    <DataRow(2, True, True, False)>
    <DataRow(2, True, True, True)>
    Public Sub ActualNativePreparationPreservesEveryOldReportCellAndPreparedBox(mode As Integer, pooled As Boolean, descriptive As Boolean, box As Boolean)
        Dim data As New MultiGroupsUnpairedData With {.X = {New Double() {1, 2, 3, 4, 5}, New Double() {2, 2, 5, 9}}, .varNames = {"Control", "Experimental"}}
        Dim options As New UnpairedTTestAnalysisOptions(CType(mode, IndependentMeanHypothesis), If(pooled, IndependentVariance.Pooled, IndependentVariance.Welch), 0.05, If(mode = 0, CType(Nothing, Nullable(Of Double)), 6.0), descriptive, box, mode <> 0)
        Dim native = WindowsUnpairedTTestAdapter.Prepare(data, options), expected As ResultTable
        If mode = 0 Then
            Dim old As New UnpairedTtest(data.X, data.varNames) : old.compute(0.05) : expected = old.wrapResults()(If(pooled, 0, 1))
        ElseIf mode = 1 Then
            expected = OriginalNonInferiority(EquivalenceNonInferiorityMethods.TestUnpairedMeansNonInferiority(data.X(0), data.X(1), 6, 0.05, pooled), data.varNames)
        Else
            expected = OriginalEquivalence(EquivalenceNonInferiorityMethods.TestUnpairedMeansEquivalence(data.X(0), data.X(1), -6, 6, 0.05, pooled), data.varNames)
        End If
        IndependentMeanWorkflowTests.SameBits(expected.ToOutputModel(), native.Tables(0).ToOutputModel())
        Assert.AreEqual(1 + If(descriptive, 1, 0) + If(box, 1, 0), native.Tables.Count)
        For i = 0 To native.Tables.Count - 1
            IndependentMeanWorkflowTests.SameBits(native.Result.Tables(i).Artifact.Model, native.Tables(i).ToOutputModel())
        Next
        Assert.AreEqual(box, native.Box IsNot Nothing)
        If box Then
            CollectionAssert.AreEqual(native.Result.BoxPlot.Groups.Select(Function(g) g.Aggregate.LQuartile).ToArray(), native.Box.Q1)
            CollectionAssert.AreEqual(native.Result.BoxPlot.Groups.Select(Function(g) g.Aggregate.UQuartile).ToArray(), native.Box.Q3)
        End If
    End Sub
    Private Shared Function OriginalNonInferiority(resNi As Global.BESHStatNG.Core.equivalencetests.MeanNonInferiorityResult, groupNames() As String) As ResultTable
        Dim t = New ResultTable
        Dim varianceLabel As String = If(resNi.AssumeEqualVariances, "Equal variances (pooled)", "Welch unequal variances")

        t.AddHeaderTopRow({"Unpaired T-test", ""})
        t.AddHeaderTopRow({"Noninferiority", ""})
        t.SetBody({
                {"Control / Reference group", groupNames(0)},
                {"Experimental / Test group", groupNames(1)},
                {"Variance assumption", varianceLabel},
                {"Mean difference (Experimental - Control)", resNi.DifferenceExperimentalMinusControl},
                {"SE", resNi.StandardError},
                {"df", resNi.DegreesOfFreedom},
                {"One-sided alpha", resNi.AlphaOneSided},
                {"NI margin", resNi.NonInferiorityMargin},
                {"NI limit", resNi.NonInferiorityLimit},
                {"t", resNi.TestStatistic},
                {"One-sided p-value", resNi.PValue},
                {"Lower one-sided confidence limit", resNi.LowerOneSidedConfidenceLimit},
                {"Two-sided confidence interval", resNi.TwoSidedEquivalentConfidenceInterval.strConfidenceInterval(CIformat.LL_to_UL)},
                {"Conclusion", resNi.Conclusion}
            })
        t.AddPvalueCellToFormat(11, 2)
        Return t
    End Function

    Private Shared Function OriginalEquivalence(resEq As Global.BESHStatNG.Core.equivalencetests.MeanEquivalenceResult, groupNames() As String) As ResultTable
        Dim t = New ResultTable
        Dim varianceLabel As String = If(resEq.AssumeEqualVariances, "Equal variances (pooled)", "Welch unequal variances")

        t.AddHeaderTopRow({"Unpaired T-test", ""})
        t.AddHeaderTopRow({"Equivalence (TOST)", ""})
        t.SetBody({
                {"Control / Reference group", groupNames(0)},
                {"Experimental / Test group", groupNames(1)},
                {"Variance assumption", varianceLabel},
                {"Mean difference (Experimental - Control)", resEq.DifferenceExperimentalMinusControl},
                {"SE", resEq.StandardError},
                {"df", resEq.DegreesOfFreedom},
                {"One-sided alpha", resEq.AlphaOneSided},
                {"Lower margin", resEq.LowerMargin},
                {"Upper margin", resEq.UpperMargin},
                {"Lower-component t", resEq.LowerComponentStatistic},
                {"Lower-component p-value", resEq.LowerComponentPValue},
                {"Upper-component t", resEq.UpperComponentStatistic},
                {"Upper-component p-value", resEq.UpperComponentPValue},
                {"TOST p-value", resEq.TostPValue},
                {"Equivalent confidence interval", resEq.EquivalentConfidenceInterval.strConfidenceInterval(CIformat.LL_to_UL)},
                {"Conclusion", resEq.Conclusion}
            })
        t.AddPvalueCellToFormat(11, 2)
        t.AddPvalueCellToFormat(13, 2)
        t.AddPvalueCellToFormat(14, 2)
        Return t
    End Function

End Class
