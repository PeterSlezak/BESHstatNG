Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.parametric
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class AnovaProjectionReconciliationTests
    ' Independently computed from the k=3 normal-range-density / chi-CDF
    ' positive survival integral, not from a BESHStat-generated snapshot.
    Private Shared ReadOnly TukeyP As Double() = {0.482727279503119R, 0.00649372115386592R, 0.0242290534124256R}
    Private Shared ReadOnly GhP As Double() = {0.501468985591419R, 0.017522539892067R, 0.0454649809759956R}

    <DataTestMethod>
    <DataRow("", 0)> <DataRow("sk-SK", 0)>
    <DataRow("", 1)> <DataRow("sk-SK", 1)>
    <DataRow("", 2)> <DataRow("sk-SK", 2)>
    Public Sub NamedInferenceAndAllCellsReachExactPreparedGeometry(culture As String, destination As Integer)
        Dim saved = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim groups = {New Double() {1, 2, 3}, New Double() {2, 3, 4}, New Double() {5, 6, 7}}
            Dim names = {"Žltý", "B", "C"}
            Dim physical = {101, 103, 107, 109, 113, 127, 131, 137, 139}
            Dim sources As New List(Of UnivariateObservationSource)
            For g As Integer = 0 To 2
                For row As Integer = 0 To 2
                    sources.Add(New UnivariateObservationSource(g, row, row + 1, g + 1, physical(g * 3 + row), g + 1, "Input", "Book", "synthetic", ""))
                Next
            Next
            Dim input As New AssumptionReportInput(groups, names, sources)
            Dim run = AnovaWorkflowPolicy.RunGrouped(input, New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova,
                welch:=True, lsd:=True, bonferroni:=True, tukey:=True, gamesHowell:=True))
            Assert.IsTrue(run.Success, String.Join(";", run.Validation.Issues.Select(Function(i) i.Message)))
            CollectionAssert.AreEqual(physical, run.Input.Sources.Select(Function(s) s.WorksheetRow).ToArray())
            Dim result = run.LegacyAnalysis, detail = DirectCast(result.Detail, OneWayAnovaApplicationResult)
            Assert.AreEqual(5, result.Tables.Count)
            Assert.AreEqual(26.0R, CDbl(result.Tables(0).Values(1, 1)))
            Assert.AreEqual(6.0R, CDbl(result.Tables(0).Values(2, 1)))
            Assert.AreEqual(32.0R, CDbl(result.Tables(0).Values(3, 1)))
            Assert.AreEqual(13.0R, detail.FStatistic)
            Assert.AreEqual(0.006591796875R, detail.PValue, 2.0E-12 * 0.006591796875R + 2.0E-16)
            Assert.AreEqual(78.0R / 7.0R, detail.WelchFStatistic, 4.0E-12 * (1.0R + 78.0R / 7.0R))
            Assert.AreEqual(4.0R, detail.WelchDenominatorDf)
            Assert.AreEqual(0.0231568998109641R, detail.WelchPValue, 2.0E-12 * 0.0231568998109641R + 2.0E-16)
            VerifyPlot(detail.TukeyKramerPlotData, result.Tables(3), TukeyP, 4.33919547652031R, False)
            VerifyPlot(detail.GamesHowellPlotData, result.Tables(4), GhP, 5.04024125498338R, True)
            Assert.AreEqual(2, result.Tables(4).FooterRows)
            Assert.AreEqual("Bounded Games-Howell numerical route: direct studentized-range survival, fractional Welch DF; unavailable outside the declared numerical/work domain. No additional multiplicity correction.", CStr(result.Tables(4).Values(5, 0)))
            Assert.IsNull(run.Dunnett) : Assert.IsNull(run.HsuMcb)

            Dim document = OutputDocument.FromResult(result)
            Dim semantics = OutputSemanticPlanner.Create(document, Nothing, 0.05, culture)
            Dim target As New SpreadsheetOutputTarget With {.Destination = CType(destination, SpreadsheetOutputDestination), .WorksheetName = "Výsledok", .StartRow = 6, .StartColumn = 3}
            Dim layout = OutputLayoutPlanner.Create(document, target, semanticPlan:=semantics)
            Assert.AreEqual(destination, CInt(layout.Destination))
            Dim prepared As OfficeOutputPlan
            If destination = CInt(SpreadsheetOutputDestination.NewWorkbook) Then
                ' Windows/Common support NewWorkbook layout. Office refuses it;
                ' keep that boundary explicit without enabling a new capability.
                Assert.ThrowsException(Of ArgumentException)(Function() OfficeOutputPlanAdapter.Prepare(document, semantics, layout))
                Dim supportedTarget As New SpreadsheetOutputTarget With {.Destination = SpreadsheetOutputDestination.CurrentWorksheet,
                    .WorksheetName = "Výsledok", .StartRow = 6, .StartColumn = 3}
                prepared = OfficeOutputPlanAdapter.Prepare(document, semantics, OutputLayoutPlanner.Create(document, supportedTarget, semanticPlan:=semantics))
                Assert.AreEqual(CInt(SpreadsheetOutputDestination.CurrentWorksheet), prepared.Target.Destination)
            Else
                prepared = OfficeOutputPlanAdapter.Prepare(document, semantics, layout)
                Assert.AreEqual(destination, prepared.Target.Destination)
            End If
            Assert.AreEqual(6, prepared.UsedBounds.StartRow) : Assert.AreEqual(34, prepared.UsedBounds.EndRow)
            Assert.AreEqual(3, prepared.UsedBounds.StartColumn) : Assert.AreEqual(11, prepared.UsedBounds.EndColumn)
            Dim starts = {6, 11, 17, 23, 29}, ends = {9, 15, 21, 27, 34}, widths = {9, 5, 5, 5, 6}
            Dim occupied As New HashSet(Of Tuple(Of Integer, Integer))
            For tableIndex As Integer = 0 To 4
                Dim source = result.Tables(tableIndex), artifact = DirectCast(document.Artifacts(tableIndex), OutputTableArtifact)
                Dim table = prepared.Tables(tableIndex), styles = semantics.Artifacts(tableIndex).Cells
                Assert.AreEqual("table-" & tableIndex.ToString(CultureInfo.InvariantCulture), table.ArtifactId)
                Assert.AreEqual(starts(tableIndex), table.Bounds.StartRow)
                Assert.AreEqual(ends(tableIndex), table.Bounds.EndRow)
                Assert.AreEqual(3, table.Bounds.StartColumn) : Assert.AreEqual(2 + widths(tableIndex), table.Bounds.EndColumn)
                Assert.AreEqual(table.Bounds.StartRow, layout.Placements(tableIndex).Bounds.StartRow)
                Assert.AreEqual(table.Bounds.EndRow, layout.Placements(tableIndex).Bounds.EndRow)
                Assert.AreEqual(table.Bounds.StartColumn, layout.Placements(tableIndex).Bounds.StartColumn)
                Assert.AreEqual(table.Bounds.EndColumn, layout.Placements(tableIndex).Bounds.EndColumn)
                Assert.AreEqual(If(tableIndex = 0, 0, 1), layout.Placements(tableIndex).BlankRowsBefore)
                Assert.AreEqual(source.RowCount * source.ColumnCount, table.Cells.Count)
                Assert.AreEqual(source.HeaderTopRows, artifact.Model.HeaderTopRows)
                Assert.AreEqual(source.FooterRows, artifact.Model.FooterRows)
                CollectionAssert.AreEqual(source.PvalueColumns, artifact.Model.PvalueColumns)
                For cellIndex As Integer = 0 To table.Cells.Count - 1
                    Dim cell = table.Cells(cellIndex), raw = source.Values(cell.Row, cell.Column), projected = artifact.Model.Values(cell.Row, cell.Column)
                    Assert.AreEqual(raw, projected)
                    If raw IsNot Nothing Then Assert.AreEqual(raw.GetType(), projected.GetType())
                    If TypeOf raw Is Double Then Assert.AreEqual(BitConverter.DoubleToInt64Bits(CDbl(raw)), BitConverter.DoubleToInt64Bits(CDbl(projected)))
                    Assert.IsTrue(occupied.Add(Tuple.Create(table.Bounds.StartRow + cell.Row, table.Bounds.StartColumn + cell.Column)), "No overlapping physical cells")
                    Assert.AreEqual(styles(cellIndex).Row, cell.Row) : Assert.AreEqual(styles(cellIndex).Column, cell.Column)
                    Assert.AreEqual(styles(cellIndex).Role.ToString(), cell.Role)
                    Assert.AreEqual(styles(cellIndex).IsPValue, cell.IsPValue)
                    Assert.AreEqual(styles(cellIndex).IsSignificant, cell.IsSignificant)
                    Select Case styles(cellIndex).Cell.Kind
                        Case OutputCellKind.Blank : Assert.AreEqual("blank", cell.Value.Kind)
                        Case OutputCellKind.Text : Assert.AreEqual(styles(cellIndex).Cell.TextValue, cell.Value.TextValue)
                        Case OutputCellKind.Number
                            Dim typed = styles(cellIndex).Cell
                            Dim value = If(typed.NumberKind = OutputNumberKind.Binary64, typed.BinaryValue.Value, CDbl(typed.DecimalValue.Value))
                            Assert.AreEqual("number", cell.Value.Kind)
                            Assert.AreEqual(BitConverter.DoubleToInt64Bits(value), BitConverter.DoubleToInt64Bits(cell.Value.NumberValue.Value), "Same prepared numeric bits")
                        Case Else : Assert.Fail("Unexpected ANOVA source kind")
                    End Select
                Next
            Next
            Assert.AreEqual(147, occupied.Count)
            For Each gap As Integer In {10, 16, 22, 28}
                Assert.IsFalse(occupied.Any(Function(p) p.Item1 = gap), "Every original intertable gap remains empty")
            Next
        Finally
            CultureInfo.CurrentCulture = saved
        End Try
    End Sub

    Private Shared Sub VerifyPlot(plot As MultipleComparisonPlotData, table As ResultTableOutputModel, probabilities As Double(), critical As Double, gh As Boolean)
        CollectionAssert.AreEqual(New String() {"Žltý vs. B", "Žltý vs. C", "B vs. C"}, plot.Labels)
        CollectionAssert.AreEqual(New Double() {-1, -4, -3}, plot.Estimates)
        Assert.AreEqual(0.05R, plot.Alpha)
        Assert.AreEqual(3, plot.LowerLimits.Length) : Assert.AreEqual(3, plot.UpperLimits.Length)
        Dim seQ = 1.0R / Math.Sqrt(3.0R), qBudget = If(gh, 2.0E-6, 2.0E-8)
        Assert.AreEqual("Confidence interval level = 95% (alpha = " & 0.05R.ToString("0.####", CultureInfo.CurrentCulture) & ").", CStr(table.Values(4, 0)))
        For row As Integer = 0 To 2
            Dim margin = critical * seQ
            Assert.AreEqual(plot.Estimates(row) - margin, plot.LowerLimits(row), margin * qBudget + 4.0E-12)
            Assert.AreEqual(plot.Estimates(row) + margin, plot.UpperLimits(row), margin * qBudget + 4.0E-12)
            Dim actualP = CDbl(table.Values(row + 1, If(gh, 5, 4)))
            Assert.AreEqual(probabilities(row), actualP, If(gh, probabilities(row) * 1.0E-7, probabilities(row) * 1.0E-11 - 1.0E-14))
            Assert.AreEqual(probabilities(row) < 0.05R, actualP < 0.05R)
            Assert.AreEqual(probabilities(row) < 0.05R, plot.UpperLimits(row) < 0.0R OrElse plot.LowerLimits(row) > 0.0R)
            ' Derive report text from the same authoritative unrounded plot result;
            ' parsing below verifies presentation only and never feeds inference.
            Dim expectedCi As String
            If gh Then
                expectedCi = plot.Estimates(row).ToString("G17", CultureInfo.CurrentCulture) & " (" &
                    plot.LowerLimits(row).ToString("G17", CultureInfo.CurrentCulture) & " to " & plot.UpperLimits(row).ToString("G17", CultureInfo.CurrentCulture) & ")"
                Assert.AreEqual(Math.Sqrt(2.0R / 3.0R), Double.Parse(CStr(table.Values(row + 1, 2)), CultureInfo.CurrentCulture), 4.0E-12)
                Assert.AreEqual(Math.Abs(plot.Estimates(row)) / seQ, Double.Parse(CStr(table.Values(row + 1, 3)), CultureInfo.CurrentCulture), 4.0E-12 * (1.0R + Math.Abs(plot.Estimates(row)) / seQ))
                Assert.AreEqual(4.0R, Double.Parse(CStr(table.Values(row + 1, 4)), CultureInfo.CurrentCulture))
            Else
                expectedCi = CSng(plot.Estimates(row)).ToString(CultureInfo.CurrentCulture) & " (" &
                    CSng(plot.LowerLimits(row)).ToString(CultureInfo.CurrentCulture) & " to " & CSng(plot.UpperLimits(row)).ToString(CultureInfo.CurrentCulture) & ")"
                Assert.AreEqual(CSng(Math.Sqrt(2.0R / 3.0R)).ToString(CultureInfo.CurrentCulture), CStr(table.Values(row + 1, 2)))
                Assert.AreEqual(CSng(Math.Abs(plot.Estimates(row)) / seQ).ToString(CultureInfo.CurrentCulture), CStr(table.Values(row + 1, 3)))
            End If
            Assert.AreEqual(expectedCi, CStr(table.Values(row + 1, 1)))
        Next
    End Sub

    <DataTestMethod> <DataRow(1)> <DataRow(2)> <DataRow(3)>
    Public Sub IndependentlyEnabledControlAndBestComparisonsDoNotAlterLegacyOrder(flags As Integer)
        Dim input As New AssumptionReportInput({New Double() {1, 2, 3}, New Double() {4, 5, 6}}, {"A", "B"})
        Dim selection = DunnettControlSelection.Choices(input)(0)
        Dim dunnett As DunnettOptions = If((flags And 1) <> 0, New DunnettOptions(selection), Nothing)
        Dim hsu As HsuMcbOptions = If((flags And 2) <> 0, New HsuMcbOptions(BestDirection.HighestMean), Nothing)
        Dim result = AnovaWorkflowPolicy.RunGrouped(input, New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova, dunnett, hsu, tukey:=True))
        Assert.IsTrue(result.Success, String.Join(";", result.Validation.Issues.Select(Function(i) i.Message)))
        Assert.AreEqual(2, result.LegacyAnalysis.Tables.Count)
        Assert.AreEqual("Source of Variation", CStr(result.LegacyAnalysis.Tables(0).Values(0, 0)))
        Assert.AreEqual("Tukey-Kramer multiple comparisons", CStr(result.LegacyAnalysis.Tables(1).Values(0, 0)))
        Assert.AreEqual(1, result.ComparisonPlots.Count)
        Assert.AreEqual("Tukey-Kramer", result.ComparisonPlots(0).ProcedureName)
        Assert.AreEqual((flags And 1) <> 0, result.Dunnett IsNot Nothing)
        Assert.AreEqual((flags And 2) <> 0, result.HsuMcb IsNot Nothing)
        If result.Dunnett IsNot Nothing Then Assert.IsTrue(result.Dunnett.Result.Available)
        If result.HsuMcb IsNot Nothing Then Assert.IsTrue(result.HsuMcb.Result.Available)
    End Sub
End Class
