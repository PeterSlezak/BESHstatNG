Option Explicit On
Option Strict On

Imports System
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.nonparametric
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class FriedmanApplicationServiceTests
    <TestMethod>
    Public Sub SharedWideAdmissionKeepsCompleteRowsAndTreatmentOrder()
        Dim source As New SpreadsheetRangeData With {.RowCount = 6, .ColumnCount = 3, .StartRow = 58, .StartColumn = 7}
        source.Rows.Add({SpreadsheetCellValue.TextCell("βeta"), SpreadsheetCellValue.TextCell("Tři"),
            SpreadsheetCellValue.TextCell("Follow-up visit")}.ToList())
        Dim values As Double(,) = {{2, 2, 2}, {0, 4, 6}, {1, 1, 2}, {7, 0, 8}, {1, 2, 2}}
        For row = 0 To 4
            Dim capturedRow = row
            source.Rows.Add(Enumerable.Range(0, 3).
                Select(Function(column) SpreadsheetCellValue.NumberCell(values(capturedRow, column))).ToList())
        Next
        source.Rows(2)(0) = SpreadsheetCellValue.BlankCell()
        source.Rows(4)(1) = SpreadsheetCellValue.BlankCell()
        Dim parsing As New SpreadsheetBlockParseOptions With {
            .Header = SpreadsheetHeaderMode.Required, .Missing = SpreadsheetIncompleteObservationPolicy.Skip,
            .MinimumBlocks = 2, .MinimumTreatments = 3
        }
        Dim policy As New BlockedSubjectOptions(BlockedSubjectMissingPolicy.SkipIncompleteBlocks, 2, 3)
        Dim captured = BlockedSubjectInputAdapter.PrepareWide(source, parsing, policy, UnexpectedNumericCellPolicy.Error)
        Assert.IsTrue(captured.Success)
        Dim result = FriedmanApplicationService.Run(captured.Data, New FriedmanAnalysisOptions(0.1, False, False))

        Assert.AreSame(captured.Data, result.Input)
        CollectionAssert.AreEqual(New Integer() {59, 61, 63},
            result.Input.IncludedSubjects.Select(Function(subject) result.Input.Cell(subject, 0).Response.WorksheetRow).ToArray())
        CollectionAssert.AreEqual(New Integer() {7, 8, 9},
            Enumerable.Range(0, 3).Select(Function(column) result.Input.Cell(result.Input.IncludedSubjects(0), column).Response.WorksheetColumn).ToArray())
        CollectionAssert.AreEqual(New String() {"βeta", "Tři", "Follow-up visit"}, result.Input.TreatmentNames.ToArray())
        Assert.AreEqual(2, result.Input.ExcludedSubjects.Count)
        Assert.AreEqual(3.0, result.ChiSquare.Value)
        Assert.AreEqual(2.0, result.FApproximation.Statistic.Value)
        Assert.AreEqual(0.25, result.FApproximation.UpperTailProbability.Value, 1.0E-15)
        Assert.AreEqual(0.1, result.Nemenyi.Alpha)
        Assert.AreEqual("Rank sum difference", CStr(result.Tables(2).Model.Values(0, 1)))
        Assert.AreEqual("Rank sum difference", CStr(result.Tables(3).Model.Values(0, 1)))
    End Sub

    <TestMethod>
    Public Sub SupplementsAreIndependentAndRetainTheSameInference()
        Dim input = BlockedSubjectInputAdapter.FromComplete(
            New Double(,) {{2, 2, 2}, {1, 1, 2}, {1, 2, 2}}, {"A", "B", "C"})
        Dim defaults = New FriedmanAnalysisOptions()
        Assert.IsTrue(defaults.IncludeDescriptive)
        Assert.IsTrue(defaults.IncludeBoxPlot)
        Assert.IsFalse(defaults.CriticalDifference)
        Assert.IsFalse(defaults.MeanRank)
        Assert.IsTrue(defaults.IncludeNemenyi)
        For mask = 0 To 15
            Dim describe = (mask And 1) <> 0
            Dim box = (mask And 2) <> 0
            Dim criticalDifference = (mask And 4) <> 0
            Dim meanRank = (mask And 8) <> 0
            Dim options As New FriedmanAnalysisOptions(0.1, describe, box, criticalDifference, meanRank)
            Dim result = FriedmanApplicationService.Run(input, options)
            Assert.AreSame(input, result.Input)
            Assert.AreSame(options, result.Options)
            Assert.AreEqual(6 + If(describe, 1, 0) + If(box, 1, 0), result.Tables.Count)
            Assert.AreEqual(box, result.BoxPlot IsNot Nothing)
            Assert.AreEqual(criticalDifference, result.RankScenes.Any(Function(scene) Not scene.MeanRankPlot))
            Assert.AreEqual(meanRank, result.RankScenes.Any(Function(scene) scene.MeanRankPlot))
            Assert.IsTrue(result.RankScenes.All(Function(scene) scene.SourceSpec.Alpha = options.Alpha))
            Assert.AreEqual(Friedman.FApproximationStatus.Finite, result.FApproximation.Status)
            Assert.AreEqual(2.0, result.FApproximation.Statistic.Value)
            Assert.AreEqual(0.25, result.FApproximation.UpperTailProbability.Value, 1.0E-15)
        Next

        Dim meanOnly = FriedmanApplicationService.Run(input, New FriedmanAnalysisOptions(0.1, False, False, False, True, False))
        Assert.AreEqual(4, meanOnly.Tables.Count)
        Assert.AreEqual(1, meanOnly.RankScenes.Count)
        Assert.IsTrue(meanOnly.RankScenes(0).MeanRankPlot)
    End Sub

    <TestMethod>
    Public Sub UnvalidatedLegacyZeroTailsDoNotBecomeSignificantCells()
        Dim data(39, 2) As Double
        For row = 0 To 39
            data(row, 0) = If(row = 39, 2.0, 1.0)
            data(row, 1) = If(row = 39, 1.0, 2.0)
            data(row, 2) = 3.0
        Next
        Dim input = BlockedSubjectInputAdapter.FromComplete(data, {"A", "B", "C"})
        Dim result = FriedmanApplicationService.Run(input, New FriedmanAnalysisOptions(includeDescriptive:=False, includeBoxPlot:=False))
        Assert.AreEqual(78.05, result.ChiSquare.Value, 1.0E-13)
        ' Both tails were zero in the historical implementation. The relative
        ' checks reject zero or any earlier unavailable-mask projection.
        Assert.AreEqual(1.0R, result.ChiSquareUpperTailProbability.Value / 1.12630975022675E-17, 5.0E-10)
        Assert.AreEqual(result.ChiSquareUpperTailProbability.Value, CDbl(result.Tables(0).Model.Values(4, 1)))
        Assert.AreEqual(1.0R, CDbl(result.Tables(3).Model.Values(2, 3)) / 3.071716594486237E-18, 5.0E-10)
        Assert.IsTrue(result.Tables(0).Model.PvalueCells.Any(Function(cell) cell.BodyRow = 4 AndAlso cell.BodyColumn = 2))
        Assert.IsTrue(result.Tables(3).Model.PvalueCells.Any(Function(cell) cell.BodyRow = 2 AndAlso cell.BodyColumn = 4))
        Assert.AreEqual(Friedman.FApproximationStatus.Finite, result.FApproximation.Status)
        Assert.AreEqual(1.0, result.FApproximation.UpperTailProbability.Value / 1.23265161897681E-63, 2.0E-12)
        Assert.IsFalse(result.Warnings.Any(Function(warning) warning.Code = "friedman.chi-square-unavailable"))
    End Sub

    <TestMethod>
    Public Sub OneCompleteBlockRetainsRanksAndSelectedDescriptions()
        Dim input = BlockedSubjectInputAdapter.FromComplete(New Double(,) {{3, 3, 7}}, {"A", "B", "C"})
        Dim result = FriedmanApplicationService.Run(input, New FriedmanAnalysisOptions(0.05, True, False, False, False, False))
        Assert.AreEqual(5, result.Tables.Count)
        Assert.IsFalse(result.ChiSquare.HasValue)
        Assert.IsFalse(result.ChiSquareUpperTailProbability.HasValue)
        Assert.AreEqual(Friedman.FApproximationStatus.Unavailable, result.FApproximation.Status)
        For Each index In New Integer() {0, 2, 3}
            Assert.AreEqual(0, result.Tables(index).Model.PvalueCells.Count)
        Next
        CollectionAssert.AreEqual(New Double() {1.5, 1.5, 3.0},
            Enumerable.Range(1, 3).Select(Function(row) CDbl(result.Tables(1).Model.Values(row, 2))).ToArray())
        Assert.AreEqual(-1.5, CDbl(result.Tables(3).Model.Values(2, 1)))
        Assert.AreEqual("Unavailable", CStr(result.Tables(3).Model.Values(2, 3)))
        Assert.IsTrue(result.Warnings.Any(Function(warning) warning.Message.Contains("at least two blocks")))
    End Sub

    <TestMethod>
    Public Sub FHasAQualifiedLimitWhenConoverInferenceIsUnavailable()
        Dim input = BlockedSubjectInputAdapter.FromComplete(
            New Double(,) {{1, 2, 3}, {4, 5, 6}, {7, 8, 9}}, {"A", "B", "C"})
        Dim result = FriedmanApplicationService.Run(input, New FriedmanAnalysisOptions(includeDescriptive:=False, includeBoxPlot:=False))
        Assert.AreEqual(Friedman.FApproximationStatus.Limit, result.FApproximation.Status)
        Assert.AreEqual(0.0, result.FApproximation.UpperTailProbability.Value)
        Assert.AreEqual("Unavailable", CStr(result.Tables(2).Model.Values(1, 2)))
        Assert.AreEqual("Unavailable", CStr(result.Tables(2).Model.Values(1, 3)))
        Assert.AreEqual(0, result.Tables(2).Model.PvalueCells.Count)
        Assert.IsTrue(result.Warnings.Any(Function(warning) warning.Code = "friedman.conover-unavailable"))
    End Sub

    <TestMethod>
    Public Sub InvalidAlphaAndCancellationDoNotProduceAResult()
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(
            Sub()
                Dim invalid As New FriedmanAnalysisOptions(Double.NaN)
            End Sub)
        Dim input = BlockedSubjectInputAdapter.FromComplete(
            New Double(,) {{1, 2, 3}, {3, 1, 2}}, {"A", "B", "C"})
        Using canceled As New CancellationTokenSource()
            canceled.Cancel()
            Assert.ThrowsException(Of OperationCanceledException)(
                Sub() FriedmanApplicationService.Run(input, New FriedmanAnalysisOptions(), canceled.Token))
        End Using
    End Sub
End Class
