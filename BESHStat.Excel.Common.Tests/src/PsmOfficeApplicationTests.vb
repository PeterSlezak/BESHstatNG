Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.CausalInference
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class PsmOfficeApplicationTests
    <TestMethod>
    Public Sub SuppliedScoresMatchOriginalRowsAroundMissingObservation()
        Dim source = Example()
        Dim output = PsmApplicationService.Run(source, Supplied())
        Dim pairs = Table(output, "psm-pairs")
        Assert.AreEqual(12, pairs(2, 1))
        Assert.AreEqual(13, pairs(2, 2))
        Assert.AreEqual(0.02R, CDbl(pairs(2, 5)), 0.000000000001R)
        Assert.AreEqual(15, pairs(3, 1))
        Assert.AreEqual(16, pairs(3, 2))
        Assert.AreEqual(0.03R, CDbl(pairs(3, 5)), 0.000000000001R)
        Dim audit = Table(output, "psm-audit")
        Assert.AreEqual(14, audit(4, 0))
        Assert.AreEqual("Missing selected value", audit(4, 7))
        Assert.AreEqual(18, audit(8, 0))
        Assert.AreEqual(0.0R, audit(8, 5))
        Assert.AreEqual("Supplied scores", Table(output, "psm-score-model")(2, 0))
    End Sub

    <TestMethod>
    Public Sub TieUsesFirstControlAndReplacementReusesThePhysicalRow()
        Dim source = Range(12, {{1.0R, 1.0R, 0.5R}, {0.0R, 2.0R, 0.25R}, {0.0R, 3.0R, 0.75R}, {1.0R, 4.0R, 0.5R}})
        Dim options = Supplied()
        options.Replacement = True
        Dim pairs = Table(PsmApplicationService.Run(source, options), "psm-pairs")
        Assert.AreEqual(13, pairs(2, 2))
        Assert.AreEqual(13, pairs(3, 2))
        options.Replacement = False
        pairs = Table(PsmApplicationService.Run(source, options), "psm-pairs")
        Assert.AreEqual(13, pairs(2, 2))
        Assert.AreEqual(14, pairs(3, 2))
    End Sub

    <TestMethod>
    Public Sub SaturatedTwoLevelLogisticScoresMatchObservedArmProportions()
        Dim source = Range(20, {{1.0R, 0.0R, 1000.0R}, {0.0R, 0.0R, 1.0R}, {0.0R, 0.0R, 2.0R}, {0.0R, 0.0R, 3.0R},
            {1.0R, 1.0R, 4.0R}, {1.0R, 1.0R, 5.0R}, {1.0R, 1.0R, 6.0R}, {0.0R, 1.0R, 7.0R}})
        Dim options As New PsmAnalysisOptions With {.Header = SpreadsheetHeaderMode.None, .OutcomeColumn = 2,
            .CategoricalCovariates = {1}, .Order = PsmMatchingOrder.AsInput, .Standardize = False, .Ridge = 0.0R}
        Dim output = PsmApplicationService.Run(source, options)
        Dim audit = Table(output, "psm-audit")
        'Each X level has its own binomial probability; the model has two parameters.
        For i = 0 To 7
            Assert.AreEqual(If(i < 4, 0.25R, 0.75R), CDbl(audit(i + 2, 3)), 0.00000001R)
        Next
        Dim model = Table(output, "psm-score-model")
        Assert.AreEqual(-Math.Log(3.0R), CDbl(model(2, 1)), 0.0000001R)
        Assert.AreEqual(2.0R * Math.Log(3.0R), CDbl(model(3, 1)), 0.0000001R)
        Assert.AreEqual("0", Table(output, "psm-reference-levels")(2, 1))
    End Sub

    <TestMethod>
    Public Sub InvalidScoresAndRoleOverlapRefuseWithWorksheetCoordinates()
        Dim source = Example()
        source.Rows(1)(2) = SpreadsheetCellValue.NumberCell(1.0R)
        Dim options = Supplied()
        Dim invalid = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() PsmApplicationService.Run(source, options))
        Assert.AreEqual("psm.score-range", invalid.Report.Issues(0).Code)
        Assert.AreEqual(13, invalid.Report.Issues(0).WorksheetRow)
        Assert.AreEqual(3, invalid.Report.Issues(0).WorksheetColumn)
        options.Covariates = {2}
        invalid = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() PsmApplicationService.Run(source, options))
        Assert.AreEqual("psm.columns", invalid.Report.Issues(0).Code)
    End Sub

    <TestMethod>
    Public Sub MatchingSeedReplaysPartnerRowsAndHonorsCancellation()
        Dim options = Supplied()
        options.Order = PsmMatchingOrder.Random
        options.Seed = 90703
        Dim first = Table(PsmApplicationService.Run(Example(), options), "psm-pairs")
        Dim replay = Table(PsmApplicationService.Run(Example(), options), "psm-pairs")
        CollectionAssert.AreEqual(first.Cast(Of Object)().ToArray(), replay.Cast(Of Object)().ToArray())
        Assert.ThrowsException(Of OperationCanceledException)(
            Sub() PsmApplicationService.Run(Example(), options, New CancellationToken(True)))
    End Sub

    <DataTestMethod, DataRow(0.25R, True), DataRow(0.2500000000000001R, True), DataRow(0.2499999999999999R, False)>
    Public Sub RawCaliperIncludesExactBoundaryAndRefusesJustOutside(control As Double, matches As Boolean)
        Dim options = Supplied()
        options.CaliperScale = PsmCaliperScale.RawPropensityScore
        options.Caliper = 0.25R
        Dim source = Range(12, {{1.0R, 1.0R, 0.5R}, {0.0R, 2.0R, control}})
        If matches Then
            Assert.AreEqual(13, Table(PsmApplicationService.Run(source, options), "psm-pairs")(2, 2))
        Else
            Dim invalid = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() PsmApplicationService.Run(source, options))
            Assert.AreEqual("psm.no-matches", invalid.Report.Issues(0).Code)
        End If
    End Sub

    <TestMethod>
    Public Sub OptimalAssignmentMinimizesTotalDistanceThenRefusesEmptySupport()
        Dim source = Range(40, {{1.0R, 1.0R, 0.5R}, {1.0R, 2.0R, 0.875R}, {0.0R, 3.0R, 0.125R}, {0.0R, 4.0R, 0.625R}})
        Dim options = Supplied()
        options.Method = PsmBackendRunMethod.OptimalPairMatching
        Dim pairs = Table(PsmApplicationService.Run(source, options), "psm-pairs")
        'The two possible assignments have total distances of .625 and .875.
        Assert.AreEqual(42, pairs(2, 2))
        Assert.AreEqual(43, pairs(3, 2))
        Assert.AreEqual(0.625R, CDbl(pairs(2, 5)) + CDbl(pairs(3, 5)), 0.000000000001R)
        options.CommonSupport = PsmCommonSupportMode.DropOutsideOverlapRange
        source.Rows(1)(2) = SpreadsheetCellValue.NumberCell(0.625R)
        source.Rows(3)(2) = SpreadsheetCellValue.NumberCell(0.25R)
        Dim invalid = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() PsmApplicationService.Run(source, options))
        Assert.AreEqual("psm.no-matches", invalid.Report.Issues(0).Code)
    End Sub

    <TestMethod>
    Public Sub ExactStratumWithoutOppositeArmRemainsDistinctAfterTrimming()
        Dim source = Range(5, {{1.0R, 1.0R, 0.5R, 1.0R}, {0.0R, 2.0R, 0.5R, 1.0R},
            {1.0R, 2.0R, 0.5R, 2.0R}, {0.0R, 2.0R, 0.1R, 2.0R}})
        Dim options = Supplied()
        options.ExactColumns = {3}
        options.LowerTrim = 0.2R
        Dim output = PsmApplicationService.Run(source, options)
        Dim audit = Table(output, "psm-audit")
        Assert.AreEqual(7, audit(4, 0))
        Assert.AreEqual("No eligible opposite group", audit(4, 7))
        Assert.AreEqual(8, audit(5, 0))
        Assert.AreEqual("Excluded by trimming", audit(5, 7))
        Dim retention = Table(output, "psm-retention")
        Assert.AreEqual(2, retention(2, 2))
        Assert.AreEqual(1, retention(3, 2))
    End Sub

    <TestMethod>
    Public Sub AtoWeightsUseFinalDirectionAndApplySupportRestriction()
        Dim source = Range(30, {{1.0R, 1.0R, 0.25R}, {0.0R, 2.0R, 0.25R}, {1.0R, 3.0R, 0.75R}, {0.0R, 4.0R, 0.75R}})
        Dim options = Supplied()
        options.Method = PsmBackendRunMethod.WeightingOnly
        options.Estimand = PsmEstimand.ATO
        options.Normalize = False
        Dim audit = Table(PsmApplicationService.Run(source, options), "psm-audit")
        CollectionAssert.AreEqual(New Double() {0.75R, 0.25R, 0.25R, 0.75R},
            Enumerable.Range(2, 4).Select(Function(i) CDbl(audit(i, 11))).ToArray())
        source.Rows(0)(2) = SpreadsheetCellValue.NumberCell(0.8R)
        options.CommonSupport = PsmCommonSupportMode.DropOutsideOverlapRange
        audit = Table(PsmApplicationService.Run(source, options), "psm-audit")
        CollectionAssert.AreEqual(New Double() {0.0R, 0.0R, 0.25R, 0.75R},
            Enumerable.Range(2, 4).Select(Function(i) CDbl(audit(i, 11))).ToArray())
        Assert.AreEqual("Outside common support", audit(2, 7))
    End Sub

    <TestMethod>
    Public Sub CoarsenedExactWeightsZeroAnIsolatedStratum()
        Dim source = Range(30, {{1.0R, 2.0R, 0.2R, 1.0R}, {0.0R, 2.0R, 0.3R, 1.0R},
                              {0.0R, 2.0R, 0.4R, 1.0R}, {1.0R, 2.0R, 0.5R, 2.0R}})
        Dim options = Supplied()
        options.Method = PsmBackendRunMethod.CoarsenedExactMatching
        options.ExactColumns = {3}
        options.Normalize = False
        Dim audit = Table(PsmApplicationService.Run(source, options), "psm-audit")
        CollectionAssert.AreEqual(New Double() {1.0R, 0.5R, 0.5R, 0.0R},
            Enumerable.Range(2, 4).Select(Function(i) CDbl(audit(i, 11))).ToArray())
        Assert.AreEqual(audit(2, 12), audit(4, 12))
        Assert.AreNotEqual(audit(2, 12), audit(5, 12))
    End Sub

    <TestMethod>
    Public Sub MatchedOutcomeBalanceLovePlotAndSensitivityShareOneDesign()
        Dim source = Range(12, {{1.0R, 2.0R, 0.2R, 8.0R, 1.0R}, {0.0R, 1.0R, 0.18R, 5.0R, 1.0R},
            {1.0R, 4.0R, 0.8R, 13.0R, 1.0R}, {0.0R, 3.0R, 0.77R, 9.0R, 1.0R}, {0.0R, 2.0R, 0.46R, 100.0R, 1.0R}})
        Dim options = Supplied()
        options.OutcomeColumn = 3
        options.IncludeSensitivity = True
        options.MaxGamma = 1.0R
        Dim output = PsmApplicationService.Run(source, options)
        Dim effects = Table(output, "psm-effect")
        Assert.AreEqual(3.5R, CDbl(effects(2, 1)), 0.000000000001R)
        Assert.AreEqual(0.5R, CDbl(effects(2, 2)), 0.000000000001R)
        Dim balance = Table(output, "psm-balance")
        'X means differ by one. Average sample variances are (2+1)/2 and (2+2)/2.
        Assert.AreEqual(1.0R / Math.Sqrt(1.5R), CDbl(balance(2, 6)), 0.000000000001R)
        Assert.IsNull(balance(3, 6))
        Assert.AreEqual(1.0R / Math.Sqrt(2.0R), CDbl(balance(4, 6)), 0.000000000001R)
        Assert.IsNull(balance(5, 6))
        Dim love = Table(output, "psm-love-data")
        Assert.AreEqual(balance(2, 1), love(2, 1))
        Assert.AreEqual(balance(4, 6), love(2, 3))
        Assert.IsNull(love(2, 4))
        Dim plot = output.Artifacts.OfType(Of OutputPlotArtifact)().Single(Function(artifact) artifact.Id = "psm-love")
        Dim points = plot.Data.PreparedXY.Series(1).Points
        Assert.AreEqual(1, points.Count)
        Assert.AreEqual(CDbl(love(2, 3)), points(0).X.Value, 0.000000000001R)
        Assert.AreEqual(love(2, 1), points(0).Label)
        Dim sensitivity = Table(output, "psm-sensitivity")
        Assert.AreEqual(1.0R, sensitivity(2, 0))
        Assert.AreEqual(0.5R, CDbl(sensitivity(2, 3)), 0.000000000001R)
        Assert.AreEqual(0.5R, CDbl(sensitivity(2, 4)), 0.000000000001R)
        options.Culture = "sk"
        Dim localized = PsmApplicationService.Run(source, options)
        Dim slovak = Table(localized, "psm-sensitivity")
        Assert.AreEqual("Horná p-hodnota", slovak(1, 4))
        Assert.AreEqual(sensitivity(2, 4), slovak(2, 4))
        Assert.AreEqual("Citlivé pri zvolenej hladine alfa", slovak(2, 7))
        Assert.AreEqual("Informatívne páry", Table(localized, "psm-sensitivity-summary")(3, 0))
    End Sub

    <TestMethod>
    Public Sub ReusedControlProducesPointEffectAndActualEffectiveSampleSize()
        Dim source = Range(12, {{1.0R, 0.0R, 0.5R, 8.0R}, {1.0R, 2.0R, 0.5R, 13.0R}, {0.0R, 1.0R, 0.5R, 5.0R}})
        Dim options = Supplied()
        options.OutcomeColumn = 3
        options.Replacement = True
        Dim output = PsmApplicationService.Run(source, options)
        Assert.AreEqual(5.5R, Table(output, "psm-effect")(2, 1))
        Assert.IsNull(Table(output, "psm-effect")(2, 2))
        Dim weights = Table(output, "psm-weights")
        Dim all = Enumerable.Range(2, weights.GetLength(0) - 2).Single(Function(row) CStr(weights(row, 1)) = "All")
        Assert.AreEqual(16.0R / 6.0R, CDbl(weights(all, 9)), 0.000000000001R)
        options.IncludeSensitivity = True
        Dim invalid = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() PsmApplicationService.Run(source, options))
        Assert.AreEqual("psm.sensitivity-design", invalid.Report.Issues(0).Code)
    End Sub

    <DataTestMethod, DataRow(PsmEstimand.ATT, 4.666666666666667R), DataRow(PsmEstimand.ATC, 6.75R),
        DataRow(PsmEstimand.ATE, 5.5R), DataRow(PsmEstimand.ATO, 6.0R), DataRow(PsmEstimand.ATM, 6.333333333333333R)>
    Public Sub SubclassEffectsUseTheSelectedEstimandAndWorkWithoutOutcome(estimand As PsmEstimand, expected As Double)
        Dim source = Range(31, {{1.0R, 1.0R, 0.1R, 4.0R}, {1.0R, 1.0R, 0.15R, 4.0R}, {1.0R, 2.0R, 0.2R, 6.0R},
            {1.0R, 2.0R, 0.25R, 6.0R}, {0.0R, 2.0R, 0.3R, 2.0R}, {1.0R, 2.0R, 0.7R, 13.0R}, {1.0R, 2.0R, 0.75R, 15.0R},
            {0.0R, 2.0R, 0.8R, 5.0R}, {0.0R, 2.0R, 0.85R, 6.0R}, {0.0R, 2.0R, 0.9R, 7.0R}})
        Dim options = Supplied()
        options.Covariates = {1}
        options.OutcomeColumn = 3
        options.Method = PsmBackendRunMethod.StandardSubclassification
        options.Estimand = estimand
        options.Strata = 2
        options.Normalize = False
        Dim output = PsmApplicationService.Run(source, options)
        'Two strata have arm counts (4,1) and (2,3) and mean differences of 3 and 8.
        'ATO uses masses 4*1/5 = 0.8 and 2*3/5 = 1.2. ATM uses min(4,1)=1 and min(2,3)=2.
        Assert.AreEqual(expected, CDbl(Table(output, "psm-effect")(2, 1)), 0.000000000001R)
        Assert.IsNull(Table(output, "psm-effect")(2, 2))
        If estimand = PsmEstimand.ATO OrElse estimand = PsmEstimand.ATM Then
            Dim subclasses = Table(output, "psm-subclasses")
            Dim first = If(estimand = PsmEstimand.ATO, 0.8R, 1.0R)
            Dim second = If(estimand = PsmEstimand.ATO, 1.2R, 2.0R)
            Assert.AreEqual(first, CDbl(subclasses(2, 8)), 0.000000000001R)
            Assert.AreEqual(first, CDbl(subclasses(2, 9)), 0.000000000001R)
            Assert.AreEqual(second, CDbl(subclasses(3, 8)), 0.000000000001R)
            Assert.AreEqual(second, CDbl(subclasses(3, 9)), 0.000000000001R)
            ' Only two first-stratum treated rows have X=1. All control X values are 2.
            Dim total = first + second
            Dim fractionAtOne = (first / 2.0R) / total
            Dim sumSquaredWeights = first * first / 4.0R + second * second / 2.0R
            Dim treatedVariance = total * fractionAtOne * (1.0R - fractionAtOne) /
                (total - sumSquaredWeights / total)
            Dim expectedSmd = fractionAtOne / Math.Sqrt(treatedVariance / 2.0R)
            Dim love = Table(output, "psm-love-data")
            Assert.AreEqual(expectedSmd, CDbl(love(2, 4)), 0.000000000001R)
            Dim plot = output.Artifacts.OfType(Of OutputPlotArtifact)().Single(Function(artifact) artifact.Id = "psm-love")
            Dim marker = plot.Data.PreparedXY.Series.Single(Function(series) series.Id = "psm-channel-2").Points.Single()
            Assert.AreEqual(expectedSmd, marker.X.Value, 0.000000000001R)
            Assert.AreEqual(1.0R, marker.Y.Value)
            Console.WriteLine(FormattableString.Invariant($"{estimand}: mass {first:R}, {second:R}, |SMD| {expectedSmd:R}, effect {expected:R}"))
        End If
        options.OutcomeColumn = -1
        Dim designOnly = PsmApplicationService.Run(source, options)
        Assert.IsFalse(designOnly.Artifacts.Any(Function(artifact) artifact.Id = "psm-effect"))
        Assert.AreEqual(1, Table(designOnly, "psm-audit")(6, 12))
        Assert.AreEqual(2, Table(designOnly, "psm-audit")(7, 12))
    End Sub

    <TestMethod>
    Public Sub BootstrapCountsFailedRowsReplaysAndCancelsBetweenResamples()
        Dim source = Range(12, {{1.0R, 1.0R, 0.5R, 8.0R}, {0.0R, 2.0R, 0.5R, 5.0R}})
        Dim options = Supplied()
        options.OutcomeColumn = 3
        options.Method = PsmBackendRunMethod.WeightingOnly
        options.Estimand = PsmEstimand.ATO
        options.IncludeAipw = False
        options.BootstrapReplicates = 5
        Dim work As New List(Of Integer)
        Dim output = PsmApplicationService.Run(source, options, fitProgress:=AddressOf work.Add)
        Dim summary = Table(output, "psm-bootstrap")
        'Seed 12345 produces [0,0], [1,1], [1,1], [0,1], [0,1].
        Assert.AreEqual(5, summary(7, 1))
        Assert.AreEqual(2, summary(8, 1))
        Assert.AreEqual(3, summary(9, 1))
        Assert.AreEqual(0.0R, summary(12, 1))
        Assert.IsNull(summary(13, 1))
        Assert.IsNull(summary(14, 1))
        Assert.AreEqual(5, summary(15, 1))
        Assert.AreEqual(100, summary(16, 1))
        Assert.AreEqual(0.8R, summary(17, 1))
        StringAssert.Contains(CStr(summary(5, 1)), "Too few")
        Dim draws = Table(output, "psm-bootstrap-draws")
        For row As Integer = 2 To 4
            Assert.IsNull(draws(row, 1))
            Assert.AreEqual("One treatment arm is absent.", draws(row, 2))
        Next
        Assert.AreEqual(3.0R, draws(5, 1))
        Assert.AreEqual(3.0R, draws(6, 1))
        CollectionAssert.AreEqual({1, 2, 3, 4, 5}, work.ToArray())
        Dim replay = Table(PsmApplicationService.Run(source, options), "psm-bootstrap")
        CollectionAssert.AreEqual(summary.Cast(Of Object)().ToArray(), replay.Cast(Of Object)().ToArray())
        Using canceled As New CancellationTokenSource
            Assert.ThrowsException(Of OperationCanceledException)(Sub() PsmApplicationService.Run(source, options, canceled.Token,
                Sub(completed)
                    If completed = 2 Then canceled.Cancel()
                End Sub))
        End Using
    End Sub

    <TestMethod>
    Public Sub AipwAndScorePlotUseTheFullUntrimmedWeightingCohort()
        Dim source = Range(12, {{1.0R, 1.0R, 0.5R, 2.0R}, {0.0R, 1.0R, 0.5R, 1.0R},
            {1.0R, 2.0R, 0.5R, 3.0R}, {0.0R, 2.0R, 0.5R, 2.0R}, {1.0R, 3.0R, 0.5R, 4.0R}, {0.0R, 3.0R, 0.5R, 3.0R}})
        Dim options = Supplied()
        options.OutcomeColumn = 3
        options.Method = PsmBackendRunMethod.WeightingOnly
        options.Estimand = PsmEstimand.ATE
        options.OverlapBins = 2
        Dim output = PsmApplicationService.Run(source, options)
        Assert.AreEqual(1.0R, CDbl(Table(output, "psm-effect")(2, 1)), 0.000000000001R)
        Assert.AreEqual(1.0R, CDbl(Table(output, "psm-aipw")(2, 2)), 0.00000001R)
        Dim bins = Table(output, "psm-overlap-bins")
        Dim plot = output.Artifacts.OfType(Of OutputPlotArtifact)().Single(Function(artifact) artifact.Id = "psm-score-distribution")
        Assert.AreEqual(0, bins(2, 3))
        Assert.AreEqual(3, bins(3, 3))
        Assert.AreEqual(3, bins(3, 4))
        Assert.AreEqual(0.75R, plot.Data.PreparedXY.Series(0).Points(1).X.Value)
        Assert.AreEqual(CDbl(bins(3, 3)), plot.Data.PreparedXY.Series(0).Points(1).Y.Value)
        options.LowerTrim = 0.2R
        Dim trimmed = PsmApplicationService.Run(source, options)
        Assert.IsFalse(trimmed.Artifacts.Any(Function(artifact) artifact.Id = "psm-aipw"))
    End Sub

    <TestMethod>
    Public Sub SubclassWorkGuardCountsExactTuplesInsteadOfFlattenedLabels()
        Dim matrix(201, 4) As Double
        For i As Integer = 0 To 201
            matrix(i, 0) = i Mod 2
            matrix(i, 1) = i
            matrix(i, 2) = 0.5R
        Next
        Dim source = Range(12, matrix)
        Dim tokens = Enumerable.Repeat("x", 102).ToArray()
        For i As Integer = 0 To 201
            Dim split = i \ 2 + 1
            source.Rows(i)(3) = SpreadsheetCellValue.TextCell(String.Join(" | ", tokens.Take(split)))
            source.Rows(i)(4) = SpreadsheetCellValue.TextCell(String.Join(" | ", tokens.Skip(split)))
        Next
        Dim options = Supplied()
        options.Method = PsmBackendRunMethod.StandardSubclassification
        options.Strata = 1000
        options.ExactColumns = {3, 4}
        Dim validation = PsmApplicationService.Validate(source, options)
        Assert.IsTrue(validation.Issues.Any(Function(issue) issue.Code = "psm.work-limit"))
    End Sub

    Private Shared Function Example() As SpreadsheetRangeData
        Return Range(12, {{1.0R, 2.0R, 0.2R}, {0.0R, 1.0R, 0.18R}, {1.0R, Double.NaN, 0.3R}, {1.0R, 4.0R, 0.8R},
                          {0.0R, 3.0R, 0.77R}, {Double.NaN, 1.0R, 0.1R}, {0.0R, 2.0R, 0.46R}})
    End Function

    Private Shared Function Supplied() As PsmAnalysisOptions
        Return New PsmAnalysisOptions With {.Header = SpreadsheetHeaderMode.None, .ScoreColumn = 2,
            .ScoreMethod = PsmScoreMethod.Supplied, .Order = PsmMatchingOrder.AsInput}
    End Function

    Private Shared Function Range(firstRow As Integer, data As Double(,)) As SpreadsheetRangeData
        Dim source As New SpreadsheetRangeData With {.WorkbookName = "Fixture.xlsx", .WorksheetName = "Data",
            .StartRow = firstRow, .StartColumn = 1, .RowCount = data.GetLength(0), .ColumnCount = data.GetLength(1)}
        For r = 0 To data.GetUpperBound(0)
            Dim cells As New List(Of SpreadsheetCellValue)
            For c = 0 To data.GetUpperBound(1)
                Dim value = data(r, c)
                cells.Add(If(Double.IsNaN(value), SpreadsheetCellValue.BlankCell(), SpreadsheetCellValue.NumberCell(value)))
            Next
            source.Rows.Add(cells)
        Next
        Return source
    End Function

    Private Shared Function Table(output As OutputDocument, id As String) As Object(,)
        Return output.Artifacts.OfType(Of OutputTableArtifact)().Single(Function(artifact) artifact.Id = id).Model.Values
    End Function
End Class
