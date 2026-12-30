Option Explicit On
Option Strict On

Imports System
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.parametric
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class CatalystAnovaWorkflowTests
    Private Shared Function Catalyst() As AssumptionReportInput
        Return New AssumptionReportInput({New Double() {50.7, 51.5, 49.2, 53.1, 52.7},
            New Double() {54.1, 53.8, 53.1, 52.5, 54}, New Double() {52.7, 53.9, 57, 54.1, 52.5},
            New Double() {51.2, 50.8, 49.7, 48, 47.2}}, {"Control", "Catalyst 1", "Catalyst 2", "Catalyst 3"})
    End Function

    <DataTestMethod>
    <DataRow(0)> <DataRow(1)> <DataRow(-1)>
    Public Sub CatalystProducesThreeSimultaneousIntervalsWithOneRejection(which As Integer)
        Dim input = Catalyst()
        Dim control = DunnettControlSelection.Choices(input)(0)
        Dim hsu = If(which = 0, Nothing, New HsuMcbOptions(CType(which, BestDirection), simultaneousBoundPlot:=True))
        Dim options As New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova, New DunnettOptions(control, True), hsu,
            lsd:=which <> 0, bonferroni:=which <> 0, tukey:=which <> 0)
        Dim output = AnovaWorkflowPolicy.RunGrouped(input, options)
        Assert.IsTrue(output.Success, String.Join(", ", output.Validation.Issues.Select(Function(issue) issue.Message)))
        Dim primary = output.LegacyAnalysis.Tables(0)
        Dim residual = primary.TitleRows + primary.HeaderTopRows + 1
        Dim mse = CDbl(primary.Values(residual, primary.HeaderLeftColumns + 2))
        Assert.AreEqual(2.30075, mse, 1.0E-12)
        Dim prepared = output.Dunnett
        Dim result = prepared.Result
        Assert.IsTrue(result.Available, result.Diagnostic)
        Assert.AreEqual(mse, result.MeanSquareError)
        Assert.AreEqual(16.0, result.DegreesOfFreedom)
        Assert.AreEqual("admitted:0", result.Control.Id)
        CollectionAssert.AreEqual(New Double() {51.44, 53.50, 54.04, 49.38}, result.Groups.Select(Function(g) Math.Round(g.Mean, 10)).ToArray())
        Dim sses = {9.912, 1.860, 12.952, 12.088}
        For i = 0 To 3
            Assert.AreEqual(5, result.Groups(i).Count)
            Assert.AreEqual(sses(i), result.Groups(i).WithinSse, 1.0E-12)
        Next

        Const critical As Double = 2.59232073606427
        Assert.AreEqual(critical, result.Critical, 1.0E-7)
        Assert.IsTrue(result.CriticalLower <= critical AndAlso critical <= result.CriticalUpper)
        Assert.IsTrue(result.CriticalUpper - result.CriticalLower <= 2.0E-6 * result.Critical)
        Assert.IsTrue(prepared.Scene.Available, prepared.Scene.Diagnostic)
        Assert.AreSame(result, prepared.Scene.Source)
        Assert.AreEqual(1, prepared.Scene.Primitives.Count(Function(p) p.Role = "zero"))
        Assert.AreEqual(3, prepared.Scene.Primitives.Count(Function(p) p.Role = "interval"))
        Dim report = prepared.Tables(1).Artifact.Model
        Dim firstRow = report.TitleRows + report.HeaderTopRows
        CollectionAssert.AreEqual(New Integer() {8}, report.PvalueColumns)
        Dim contrasts = {2.06, 2.60, -2.06}
        Dim ts = {2.147348382176, 2.710245530901, -2.147348382176}
        Dim ps = {0.115447874742, 0.039683084305, 0.115447874742}
        Dim plot = output.Supplements.PlotArtifacts.Single(Function(p) p.Id = "plot-dunnett").Data.ComparisonData
        For i = 0 To 2
            Dim comparison = result.Comparisons(i)
            Dim cells = report.Values
            Dim r = firstRow + i
            Assert.AreEqual("admitted:" & (i + 1), comparison.Group.Id)
            Assert.AreEqual(input.Names(i + 1), comparison.Group.Label)
            Assert.AreEqual(contrasts(i), comparison.Difference, 1.0E-12)
            Assert.AreEqual(0.959322677726322, comparison.StandardError, 1.0E-12)
            Assert.AreEqual(ts(i), comparison.Statistic, 1.0E-10)
            Assert.AreEqual(ps(i), comparison.AdjustedProbability.Value, 1.0E-7)
            Assert.IsTrue(comparison.AdjustedProbability.ErrorBound < 1.0E-7)
            Assert.IsTrue(Math.Abs(ps(i) - comparison.AdjustedProbability.Value) <= comparison.AdjustedProbability.ErrorBound)
            Assert.AreEqual(contrasts(i) - 2.48687207004665, comparison.Lower, 1.0E-7)
            Assert.AreEqual(contrasts(i) + 2.48687207004665, comparison.Upper, 1.0E-7)
            Assert.AreEqual(i = 1, comparison.Reject)
            Assert.AreEqual(Math.Abs(comparison.Statistic) > result.Critical, comparison.Reject)
            Assert.IsFalse(comparison.BoundaryUnresolved)
            Assert.IsInstanceOfType(cells(r, 7), GetType(Double))
            Assert.AreEqual(comparison.AdjustedProbability.Value, CDbl(cells(r, 7)))
            Assert.AreEqual(comparison.Lower, CDbl(cells(r, 8)))
            Assert.AreEqual(comparison.Upper, CDbl(cells(r, 9)))
            Assert.AreEqual(comparison.Lower, plot.LowerLimits(i))
            Assert.AreEqual(comparison.Upper, plot.UpperLimits(i))
            StringAssert.Contains(plot.Labels(i), comparison.Group.Label)
            Assert.AreEqual(0.5, result.Correlation(i, (i + 1) Mod 3), 1.0E-15)
        Next
        If hsu IsNot Nothing Then
            Dim best = output.HsuMcb.Result
            Assert.IsTrue(best.Available, best.Diagnostic)
            Assert.AreEqual(mse, best.MeanSquareError)
            Assert.AreEqual(16.0, best.DegreesOfFreedom)
            Assert.IsTrue(output.Supplements.PlotArtifacts.Any(Function(p) p.Id = "plot-hsu"))
            Dim lsd = output.ComparisonPlots.Single(Function(p) p.ProcedureName = "Fisher's LSD")
            Dim bonferroni = output.ComparisonPlots.Single(Function(p) p.ProcedureName = "Bonferroni")
            Dim tukey = output.ComparisonPlots.Single(Function(p) p.ProcedureName = "Tukey-Kramer")
            Assert.AreEqual(-contrasts(0), lsd.Estimates(0), 1.0E-12)
            Assert.AreEqual(lsd.Estimates(0), bonferroni.Estimates(0))
            Assert.AreEqual(lsd.Estimates(0), tukey.Estimates(0))
            Dim se = result.Comparisons(0).StandardError
            Assert.AreEqual(2.11990529922125 * se, lsd.UpperLimits(0) - lsd.Estimates(0), 1.0E-10)
            Assert.AreEqual(3.00833385009552 * se, bonferroni.UpperLimits(0) - bonferroni.Estimates(0), 1.0E-10)
            Assert.AreEqual(4.04609303678795 * se / Math.Sqrt(2), tukey.UpperLimits(0) - tukey.Estimates(0), 1.0E-7)
        End If
    End Sub

    <TestMethod>
    Public Sub IndependentlySuppliedTableCanRefuseInferenceAndKeepsPrimaryOutput()
        Dim input = Catalyst()
        Dim primary = OneWayAnovaApplicationService.Run(New GroupedNumericData(input.Names, input.Groups))
        Dim table = primary.Table
        Dim values = DirectCast(table.Values.Clone(), Object(,))
        Dim row = table.TitleRows + table.HeaderTopRows + 1, col = table.HeaderLeftColumns
        Dim external As New OneWayAnovaApplicationResult(New ResultTableOutputModel(values, table.HeaderTopRows,
            table.HeaderLeftColumns, titleRows:=table.TitleRows), primary.FStatistic, primary.PValue, input.Names, primary.GroupCounts)
        Dim dunnettOptions As New DunnettOptions(DunnettControlSelection.Choices(input)(0), True)
        Dim hsuOptions As New HsuMcbOptions(BestDirection.HighestMean, True)
        values(row, col + 2) = 2.5
        Dim refusedDunnett = DunnettPrepared.Prepare(input, dunnettOptions, 0.05, external)
        Dim refusedHsu = HsuMcbPrepared.Prepare(input, hsuOptions, 0.05, external)
        Assert.AreEqual(1, refusedDunnett.Tables.Count)
        Assert.AreEqual(1, refusedHsu.Tables.Count)
        StringAssert.StartsWith(refusedDunnett.Result.Diagnostic, "DUNNETT_POOLED_DISAGREEMENT:")
        StringAssert.StartsWith(refusedHsu.Result.Diagnostic, "HSU_MCB_POOLED_DISAGREEMENT:")
        Assert.IsFalse(refusedDunnett.Scene.Available)
        Assert.IsFalse(refusedHsu.BoundSpec.Available)
        Assert.AreEqual(9.820855518128146, primary.FStatistic, 1.0E-10)

        values(row, col + 1) = 15
        StringAssert.StartsWith(Assert.ThrowsException(Of InvalidOperationException)(
            Function() DunnettPrepared.Prepare(input, dunnettOptions, 0.05, external)).Message, "DUNNETT_DF:")
        StringAssert.StartsWith(Assert.ThrowsException(Of InvalidOperationException)(
            Function() HsuMcbPrepared.Prepare(input, hsuOptions, 0.05, external)).Message, "HSU_MCB_DF:")
    End Sub
End Class
