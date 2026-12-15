Option Explicit On
Option Strict On

Imports System
Imports System.Linq
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
<DoNotParallelize>
Public Class CategoricalAnalysisTests
    <TestMethod>
    Public Sub FisherTieBlocksTheExactClaimsWhileIndependentRateEstimatesSurvive()
        Dim tab = RunRange(AnalysisIds.TwoByTwoTable, {{0R, 5R}, {2R, 9R}})
        Dim fisher = FindTable(tab, "Fisher's Exact Test")
        ' The held projection withheld this field. Exact fixed-margin arithmetic gives 1.
        Assert.AreEqual(1.0R, CDbl(fisher.Values(2, 1)))
        Assert.AreEqual(4, fisher.PvalueCells.Count)
        Dim directional = FindTable(RunRange(AnalysisIds.TwoByTwoTable, {{1R, 1R}, {1R, 5R}}), "Fisher's Exact Test")
        Assert.AreEqual(12.0R / 28.0R, CDbl(directional.Values(1, 1)), 1.0E-15)
        Assert.AreEqual(13.0R / 28.0R, CDbl(directional.Values(2, 1)), 1.0E-15)
        StringAssert.Contains(CStr(directional.Values(1, 0)), "smaller probability-filtered tail")
        Dim request = ProportionsReportPreparationRequest(ProportionsMode.Independent, 600, 180, 401, 90)
        Assert.IsTrue(ProportionsReportPolicy.Analyze(request).Success, "An unsupported exact result must not remove estimated rates.")
        Dim detail = DirectCast(SharedAnalysisApplicationService.Run(AnalysisIds.Proportions, request).Detail, CategoricalAnalysisResult)
        Assert.IsTrue(detail.Tables.All(Function(t) t.Model.PvalueCells.Count = 0))
        Assert.AreEqual(0.3R - 90.0R / 401.0R, CDbl(detail.Tables(0).Model.Values(7, 1)), 1.0E-14)
    End Sub

    <TestMethod>
    Public Sub NativeSingleRateReferenceAndOfficeWorkBudgetRetainUsableOutputs()
        Dim ordinary = ProportionsReportPreparationRequest(ProportionsMode.SingleSample, 20, 7, 0, 0)
        Dim detail = DirectCast(SharedAnalysisApplicationService.Run(AnalysisIds.Proportions, ordinary).Detail, CategoricalAnalysisResult)
        Assert.AreEqual(0.26317596435546875R, CDbl(detail.Tables(0).Model.Values(5, 1)), 1.0E-14)
        Dim expensive = ProportionsReportPreparationRequest(ProportionsMode.SingleSample, 10000000, 4999999, 0, 0)
        detail = DirectCast(SharedAnalysisApplicationService.Run(AnalysisIds.Proportions, expensive).Detail, CategoricalAnalysisResult)
        Assert.AreEqual(0.4999999R, CDbl(detail.Tables(0).Model.Values(3, 1)), 1.0E-14)
        Assert.AreEqual(0.999747686754107R, CDbl(detail.Tables(0).Model.Values(5, 1)), 1.0E-12)
        Assert.AreEqual(1, detail.Tables(0).Model.PvalueCells.Count)
        Assert.IsFalse(detail.Warnings.Any(Function(w) w.Code = "proportions.binomial-work"))

        Dim beyond = ProportionsReportPreparationRequest(ProportionsMode.SingleSample, 10000001, 5000000, 0, 0)
        detail = DirectCast(SharedAnalysisApplicationService.Run(AnalysisIds.Proportions, beyond).Detail, CategoricalAnalysisResult)
        Assert.AreEqual(0, detail.Tables(0).Model.PvalueCells.Count)
        Assert.IsTrue(detail.Warnings.Any(Function(w) w.Code = "proportions.binomial-work"))
    End Sub

    <TestMethod>
    Public Sub PearsonSuppressionRetainsStatisticAndUsesNoProbabilityRole()
        Dim input = RunRange(AnalysisIds.RxCTable, {{80R, 20R}, {20R, 80R}})
        Dim pearson = input.Tables(1).Model
        Assert.AreEqual(72.0R, CDbl(pearson.Values(1, 1)), 1.0E-14)
        AssertRelative(2.151973671249891E-17, CDbl(pearson.Values(2, 1)))
        Assert.AreEqual(1, pearson.PvalueCells.Count)
        Dim ordinal = FindTable(input, "Measures of Ordinal Association")
        For Each row In {4, 8, 12, 16}
            AssertRelative(2.77664938603E-26, CDbl(ordinal.Values(row, 1)))
        Next
        Assert.AreEqual(4, ordinal.PvalueCells.Count)
    End Sub

    <TestMethod>
    Public Sub SharedOrdinalScaleAndPortableFamilySurviveRoundTrip()
        Dim range = ContingencyInputPolicy.NumericSnapshot({{1R, 2R, 0R}, {2R, 0R, 3R}})
        Dim result = SharedAnalysisApplicationService.Run(AnalysisIds.RxCTable, range)
        Dim doc = OutputDocument.FromResult(result)
        Dim old = PortableOutputCodec.WriteDocument(doc)
        Dim restored = PortableOutputCodec.ReadDocument(old)
        Assert.AreEqual(old, PortableOutputCodec.WriteDocument(restored))
        Dim plots = restored.Artifacts.OfType(Of OutputPlotArtifact)().ToArray()
        CollectionAssert.AreEqual({"ordinal.tau-b", "ordinal.tau-c", "ordinal.gamma", "ordinal.somers"}, plots.Select(Function(a) a.ReferenceKey).ToArray())
        Dim available = plots.Select(Function(artifact) artifact.Data.ScatterGeometry).Where(Function(spec) spec.Available).ToArray()
        Assert.IsTrue(available.All(Function(spec) spec.XMinimum = available(0).XMinimum AndAlso spec.XMaximum = available(0).XMaximum))
        Assert.IsTrue(available.Any(Function(spec) spec.XMaximum > 1.0R))
        Dim other = OutputDocument.FromResult(SharedAnalysisApplicationService.Run(AnalysisIds.TwoByTwoTable,
            ContingencyInputPolicy.NumericSnapshot({{2R, 3R}, {5R, 7R}})))
        Dim mixed As New OutputDocument(other.Artifacts.Concat(plots))
        Dim rejected = Assert.ThrowsException(Of ArgumentException)(Function() PortableOutputCodec.WriteDocument(mixed))
        StringAssert.Contains(rejected.Message, "different analysis")
    End Sub

    <TestMethod>
    Public Sub OrdinalOverflowPreservesOtherRectangularOutputs()
        Dim detail = RunRange(AnalysisIds.RxCTable, {{50000R, 50001R}, {50001R, 50000R}}, New RxCAnalysisOptions(exact:=False))
        Dim ordinal = FindTable(detail, "Measures of Ordinal Association")
        Assert.AreEqual(-9.99990000099999E-6, CDbl(ordinal.Values(1, 1)), 1.0E-14)
        Assert.AreEqual(-1.999980000000004E-5, CDbl(ordinal.Values(9, 1)), 1.0E-14)
        Assert.AreEqual(0.9964317815025701, CDbl(ordinal.Values(16, 1)), 1.0E-12)
        Assert.AreEqual(4, ordinal.PvalueCells.Count)
        Assert.AreEqual(4, detail.Plots.Count)
    End Sub

    <TestMethod>
    Public Sub MantelZeroMarginWithholdsPooledResultAndDoesNotMutateCounts()
        Dim range = ContingencyInputPolicy.NumericSnapshot({{1R, 0R}, {0R, 0R}, {2R, 5R}, {3R, 7R}})
        range.StartRow = 9
        range.StartColumn = 4
        Dim parsed = MantelHaenszelInput.Prepare(range)
        Assert.IsTrue(parsed.Success)
        Assert.AreEqual(9, parsed.Validation.Issues.First(Function(issue) issue.Code = "mantel-haenszel.uninformative-stratum").WorksheetRow)
        Dim detail = MantelHaenszelApplicationService.Run(parsed.Data, New MantelHaenszelAnalysisOptions(), Nothing)
        Assert.AreEqual(2, detail.Tables.Count)
        Assert.AreEqual("Excluded: original empty margin", detail.Tables(0).Model.Values(1, 4))
        Assert.AreEqual(14.0R / 15.0R, CDbl(detail.Tables(1).Model.Values(3, 1)), 1.0E-15)
        Assert.AreEqual(0L, parsed.Data.Counts.Table.Counts(1)(0))
    End Sub

    <TestMethod>
    Public Sub FfhTiedOrderingAndSomersZeroStandardErrorKeepDistinctAvailability()
        Dim result = RunRange(AnalysisIds.RxCTable, {{0R, 0R, 1R}, {2R, 2R, 0R}})
        Dim exact = FindTable(result, "Fisher-Freeman-Halton Exact Test")
        Assert.AreEqual(0.2R, CDbl(exact.Values(1, 1)), 1.0E-14)
        Dim ordinal = FindTable(result, "Measures of Ordinal Association")
        Assert.AreEqual(-1.0R, CDbl(ordinal.Values(13, 1)), 1.0E-14)
        Assert.AreEqual(0.0R, CDbl(ordinal.Values(14, 1)))
        StringAssert.Contains(CStr(ordinal.Values(15, 1)), "standard error")
        StringAssert.Contains(CStr(ordinal.Values(16, 1)), "standard error")
        Assert.IsFalse(ordinal.PvalueCells.Any(Function(cell) cell.BodyRow = 16))
        Assert.IsFalse(result.Plots.Any(Function(plot) plot.ReferenceKey = "ordinal.somers"))
    End Sub

    <TestMethod>
    Public Sub DisplayedTrendKeepsOriginalScoresAndAdmitsDepartureWithEffectiveGroups()
        Dim result = RunRange(AnalysisIds.RxCTable, {{1R, 2R}, {0R, 0R}, {2R, 0R}, {0R, 3R}},
            New RxCAnalysisOptions(exact:=False, ordinal:=False))
        Dim trend = FindTable(result, "Cochran-Armitage Test for Linear Trend")
        Assert.AreEqual(392.0R / 1665.0R, CDbl(trend.Values(1, 1)), 1.0E-13)
        Assert.AreEqual(8192.0R / 1665.0R, CDbl(trend.Values(3, 1)), 1.0E-13)
        StringAssert.Contains(CStr(trend.Values(4, 0)), "Departure")
        AssertRelative(0.026545671406813614R, CDbl(trend.Values(4, 1)))
        Assert.AreEqual(2, trend.PvalueCells.Count)
        result = RunRange(AnalysisIds.RxCTable, {{1R, 2R}, {0R, 0R}, {2R, 1R}}, New RxCAnalysisOptions(exact:=False, ordinal:=False))
        trend = FindTable(result, "Cochran-Armitage Test for Linear Trend")
        Assert.IsInstanceOfType(trend.Values(2, 1), GetType(Double))
        StringAssert.Contains(CStr(trend.Values(4, 1)), "three positive-size groups")
        Assert.AreEqual(1, trend.PvalueCells.Count)
    End Sub

    <TestMethod>
    Public Sub MantelZeroInformationIsVisibleAndUnusedWhenAppendedToEligibleStrata()
        Dim alone = RunRange(AnalysisIds.MantelHaenszel, {{0R, 0R}, {0R, 0R}})
        Assert.AreEqual("Excluded: original empty margin", alone.Tables(0).Model.Values(1, 4))
        StringAssert.Contains(CStr(alone.Tables(1).Model.Values(2, 1)), "no informative strata")
        Assert.AreEqual(0, alone.Tables(1).Model.PvalueCells.Count)
        Dim mixed = RunRange(AnalysisIds.MantelHaenszel, {{80R, 20R}, {20R, 80R}, {0R, 0R}, {0R, 0R},
            {90R, 30R}, {25R, 60R}})
        Assert.AreEqual("Excluded: original empty margin", mixed.Tables(0).Model.Values(3, 4))
        Assert.AreEqual(109.46124513326444R, CDbl(mixed.Tables(1).Model.Values(1, 1)), 1.0E-12)
        AssertRelative(1.2859429801946553E-25, CDbl(mixed.Tables(1).Model.Values(2, 1)))
    End Sub

    <TestMethod>
    Public Sub NumericUnderflowRetainsTheProbabilityRole()
        Dim result = RunRange(AnalysisIds.RxCTable, {{5000R, 0R}, {0R, 5000R}}, New RxCAnalysisOptions(exact:=False, ordinal:=False))
        Dim pearson = FindTable(result, "Pearson's Chi-squared Test")
        Assert.AreEqual(10000.0R, CDbl(pearson.Values(1, 1)))
        Assert.AreEqual(0.0R, CDbl(pearson.Values(2, 1)))
        Assert.AreEqual(1, pearson.PvalueCells.Count)
    End Sub

    <TestMethod>
    Public Sub FisherAndPearsonBothRetainRepresentableExtremeTails()
        Dim result = RunRange(AnalysisIds.TwoByTwoTable, {{0R, 500R}, {500R, 0R}},
            New TwoByTwoAnalysisOptions(fisher:=True, chiSquare:=True, association:=False, oddsRatio:=False, riskRatio:=False))
        Dim fisher = FindTable(result, "Fisher's Exact Test")
        Dim pearson = FindTable(result, "Pearson's Chi-squared Test")
        AssertRelative(7.399507995628054E-300, CDbl(fisher.Values(2, 1)))
        AssertRelative(1.79583278480074E-219, CDbl(pearson.Values(2, 1)))
        Assert.AreEqual(4, fisher.PvalueCells.Count)
        Assert.AreEqual(1, pearson.PvalueCells.Count)
    End Sub

    Private Shared Function FindTable(result As CategoricalAnalysisResult, title As String) As Global.BESHStatNG.Core.ResultTableOutputModel
        Return result.Tables.Single(Function(table) CStr(table.Model.Values(0, 0)) = title).Model
    End Function

    Private Shared Sub AssertRelative(expected As Double, actual As Double)
        Assert.IsTrue(actual > 0.0R)
        Assert.AreEqual(1.0R, actual / expected, 1.0E-8)
    End Sub

    Private Shared Function RunRange(id As String, matrix As Double(,), Optional options As SpreadsheetAnalysisOptions = Nothing) As CategoricalAnalysisResult
        Return DirectCast(SharedAnalysisApplicationService.Run(id, ContingencyInputPolicy.NumericSnapshot(matrix), options).Detail, CategoricalAnalysisResult)
    End Function

    Private Shared Function ProportionsReportPreparationRequest(mode As ProportionsMode, first As Integer, r1 As Integer,
                                                              second As Integer, r2 As Integer) As ProportionsRequest
        Return CategoricalReportPreparation.PrepareProportions(mode, IndependentProportionsHypothesis.Superiority,
            first, r1, second, r2, 0, 0.05, 0.1).Data.Request
    End Function
End Class
