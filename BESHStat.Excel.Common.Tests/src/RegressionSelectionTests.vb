Option Strict On

Imports System
Imports System.Linq
Imports BESHStatNG.Core.regression
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class RegressionSelectionTests
    Private Shared Function Control(binary As Boolean, Optional missing As Boolean = False) As SpreadsheetRangeData
        Dim replicates = If(binary, 20, 1)
        Dim cells(16 * replicates, 4) As Object
        cells(0, 0) = "Y" : cells(0, 1) = "A" : cells(0, 2) = "B" : cells(0, 3) = "C" : cells(0, 4) = "D"
        For i As Integer = 0 To 15
            Dim a = If((i And 1) = 0, -1, 1), b = If((i And 2) = 0, -1, 1)
            Dim c = If((i And 4) = 0, -1, 1), d = If((i And 8) = 0, -1, 1)
            For j As Integer = 1 To replicates
                Dim row = i * replicates + j
                cells(row, 0) = If(binary, If(j <= 10 + 4 * a + b + 2 * a * b, 1, 0), 100 + 15 * a + 5 * b + 2 * c + 5 * a * b)
                cells(row, 1) = a : cells(row, 2) = b : cells(row, 3) = c : cells(row, 4) = d
            Next
        Next
        If missing Then cells(1, 4) = Nothing
        Return BlockedSubjectPreparationTests.Range(cells, 10, 4)
    End Function

    <DataTestMethod>
    <DataRow(StepwiseDirection.Forward, StepwiseCriterion.Aic, "V2,V3,V4", "+V2,+V3,+V4")>
    <DataRow(StepwiseDirection.Forward, StepwiseCriterion.Bic, "V2,V3", "+V2,+V3")>
    <DataRow(StepwiseDirection.Forward, StepwiseCriterion.Aicc, "V2,V3", "+V2,+V3")>
    <DataRow(StepwiseDirection.Backward, StepwiseCriterion.Aic, "V2,V3,V4", "-V5")>
    <DataRow(StepwiseDirection.Backward, StepwiseCriterion.Bic, "V2,V3", "-V5,-V4")>
    <DataRow(StepwiseDirection.Both, StepwiseCriterion.Bic, "V2,V3", "-V5,-V4")>
    Public Sub LinearControls(direction As StepwiseDirection, criterion As StepwiseCriterion, expected As String, moves As String)
        Dim parsed = LinearModelApplicationService.Prepare(Control(False), New SpreadsheetModelParseOptions With {.SelectionScope = True})
        Assert.IsTrue(parsed.Success)
        Dim options = New LinearModelAnalysisOptions().WithSelection(New StepwiseOptions(direction, criterion, fullTrace:=True))
        Dim fit = LinearModelApplicationService.Run(parsed.Data, DirectCast(options, LinearModelAnalysisOptions))
        Dim trace = fit.Input.Model.Selection.Result
        Assert.IsTrue(trace.Complete)
        Assert.AreEqual(expected, String.Join(",", trace.Path.Last().Terms))
        Assert.AreEqual(moves, String.Join(",", trace.Path.Skip(1).Select(Function(move) If(move.Adding, "+", "-") & move.Term)))
        If criterion = StepwiseCriterion.Aicc Then Assert.AreEqual(110.9191299787R, trace.Path.Last().Score, 1.0E-9R)
        If direction = StepwiseDirection.Forward AndAlso criterion = StepwiseCriterion.Aic Then
            Dim rss = {4464.0R, 864.0R, 464.0R, 400.0R}
            For i As Integer = 0 To rss.Length - 1
                Assert.AreEqual(rss(i), Math.Exp(trace.Path(i).Fit.LogResidualSum), 1.0E-8R)
            Next
        End If
        Assert.IsNull(fit.WriteBlockReason)
        Assert.AreEqual(16, fit.Input.Model.ObservationCount)
    End Sub

    <DataTestMethod>
    <DataRow(StepwiseCriterion.Aic, "V2,V3", 393.1301707691R)>
    <DataRow(StepwiseCriterion.Bic, "V2", 402.4897953067R)>
    Public Sub BinaryLogitControls(criterion As StepwiseCriterion, terms As String, score As Double)
        Dim input = BinomialGlmApplicationService.Prepare(Control(True), New SpreadsheetModelParseOptions With {.SelectionScope = True})
        Assert.IsTrue(input.Success)
        Dim options = New BinomialGlmAnalysisOptions().WithSelection(New StepwiseOptions(StepwiseDirection.Forward, criterion))
        Dim fit = BinomialGlmApplicationService.Run(input.Data, DirectCast(options, BinomialGlmAnalysisOptions))
        Dim move = fit.Input.Model.Selection.Result.Path.Last()
        Assert.AreEqual(terms, String.Join(",", move.Terms))
        Assert.AreEqual(score, move.Score, 1.0E-8R)
        Assert.AreEqual(320, fit.Fitted.Count)
        Assert.IsNull(fit.WriteBlockReason)
    End Sub

    <TestMethod>
    Public Sub NullWinnerRetainsUpperMissingnessAndOrdinaryFit()
        Dim input = LinearModelApplicationService.Prepare(Control(False, missing:=True), New SpreadsheetModelParseOptions With {
            .SelectionScope = True, .Missing = SpreadsheetIncompleteObservationPolicy.Skip})
        Assert.IsTrue(input.Success)
        Dim options = New LinearModelAnalysisOptions().WithSelection(New StepwiseOptions(StepwiseDirection.Forward,
            StepwiseCriterion.CustomPenalty, penalty:=10000.0R))
        Dim fit = LinearModelApplicationService.Run(input.Data, DirectCast(options, LinearModelAnalysisOptions))
        Assert.AreEqual("1", fit.Input.Model.NormalizedFormula)
        Assert.AreEqual(1, fit.Input.Model.DesignColumnCount)
        Assert.AreEqual(0, fit.Input.Model.RequiredPredictorNames.Count)
        Assert.AreEqual(15, fit.Input.Model.ObservationCount)
        Assert.AreEqual(12, fit.Input.Model.SourceRows(0).WorksheetRow)
        Assert.IsNull(fit.WriteBlockReason)
    End Sub
    <DataTestMethod>
    <DataRow(RegressionFamily.Gaussian, RegressionLink.Identity, -32.7251202792377R)>
    <DataRow(RegressionFamily.Gaussian, RegressionLink.Log, -32.7251202792377R)>
    <DataRow(RegressionFamily.Gaussian, RegressionLink.Inverse, -32.7251202792377R)>
    <DataRow(RegressionFamily.Gaussian, RegressionLink.Sqrt, -32.7251202792377R)>
    <DataRow(RegressionFamily.Gaussian, RegressionLink.Power, -32.7251202792377R)>
    <DataRow(RegressionFamily.Poisson, RegressionLink.Log, -30.1412740994494R)>
    <DataRow(RegressionFamily.Poisson, RegressionLink.Identity, -30.1412740994494R)>
    <DataRow(RegressionFamily.Poisson, RegressionLink.Sqrt, -30.1412740994494R)>
    <DataRow(RegressionFamily.Poisson, RegressionLink.Power, -30.1412740994494R)>
    <DataRow(RegressionFamily.Binomial, RegressionLink.Logit, -8.99736231390093R)>
    <DataRow(RegressionFamily.Binomial, RegressionLink.Probit, -8.99736231390093R)>
    <DataRow(RegressionFamily.Binomial, RegressionLink.Log, -8.99736231390093R)>
    <DataRow(RegressionFamily.Binomial, RegressionLink.Identity, -8.99736231390093R)>
    <DataRow(RegressionFamily.Gamma, RegressionLink.Identity, -27.485796226626R)>
    <DataRow(RegressionFamily.Gamma, RegressionLink.Log, -27.485796226626R)>
    <DataRow(RegressionFamily.Gamma, RegressionLink.Inverse, -27.485796226626R)>
    <DataRow(RegressionFamily.Gamma, RegressionLink.Sqrt, -27.485796226626R)>
    <DataRow(RegressionFamily.Gamma, RegressionLink.Power, -27.485796226626R)>
    <DataRow(RegressionFamily.NegativeBinomial, RegressionLink.Log, -41.2829779103914R)>
    <DataRow(RegressionFamily.NegativeBinomial, RegressionLink.Identity, -41.2829779103914R)>
    <DataRow(RegressionFamily.NegativeBinomial, RegressionLink.Power, -41.2829779103914R)>
    Public Sub QualifiedGlmLinksSelectTheBalancedGroupContrast(family As RegressionFamily, link As RegressionLink, expected As Double)
        Dim y = If(family = RegressionFamily.Binomial, {0, 0, 0, 1, 0, 1, 1, 1}, {1, 2, 2, 3, 6, 8, 9, 13})
        Dim fitControls As New RegressionOptions With {.Family = family, .Link = link, .Epsilon = 1.0E-9R, .MaximumIterations = 200}
        If link = RegressionLink.Power Then fitControls.Power = 2.0R
        If family = RegressionFamily.NegativeBinomial Then fitControls.Dispersion = 1.0R
        Dim spec As New StepwiseOptions(StepwiseDirection.Forward)
        Dim role = If(family = RegressionFamily.Binomial, GlmResponseRole.BinaryEvent, GlmResponseRole.FamilyResponse)
        Assert.IsNull(RegressionSelectionPolicy.Eligibility(RegressionSelectionHost.Windows, RegressionAnalysisKind.GeneralizedLinearModel,
            fitControls, role, True, spec, fixedPrecision:=False, nonunitWeights:=False))
        Dim path = StepwiseSearch.Run({New StepwiseTerm("A", {}), New StepwiseTerm("Z", {})}, True, spec,
            Function(terms)
                Dim data(15, terms.Count) As Double
                For row As Integer = 0 To 15
                    data(row, 0) = y(row \ 2)
                    For col As Integer = 0 To terms.Count - 1
                        data(row, col + 1) = If(terms(col) = "A", If(row < 8, -1.0R, 1.0R), If(row Mod 2 = 0, -1.0R, 1.0R))
                    Next
                Next
                Return RegressionSelectionPolicy.EvaluateGlm(data, {"Y"}.Concat(terms).ToArray(),
                    Enumerable.Range(100, 16).ToArray(), True, Nothing, Nothing, fitControls)
            End Function)
        Assert.IsTrue(path.Complete, String.Join(" ", path.Path.Concat(path.Trace).Select(Function(move) move.Reason)))
        CollectionAssert.AreEqual({"A"}, path.Path.Last().Terms.ToArray())
        Assert.AreEqual(expected, path.Path.Last().Fit.LogLikelihood, 1.0E-7R)
    End Sub

    <TestMethod>
    Public Sub ProtectedTermAndCustomStartAllowBothAddingAndDropping()
        Dim source = LinearModelApplicationService.Prepare(Control(False), New SpreadsheetModelParseOptions With {.SelectionScope = True})
        Dim spec As New StepwiseOptions(StepwiseDirection.Both, StepwiseCriterion.Aic,
            forced:={"V3"}, start:={"V3", "V5"}, fullTrace:=True)
        Dim fit = LinearModelApplicationService.Run(source.Data, DirectCast(New LinearModelAnalysisOptions().WithSelection(spec), LinearModelAnalysisOptions))
        Dim path = fit.Input.Model.Selection.Result.Path
        Assert.IsTrue(path.Any(Function(move) move.Term = "V2" AndAlso move.Adding))
        Assert.IsTrue(path.Any(Function(move) move.Term = "V5" AndAlso Not move.Adding))
        Assert.IsTrue(path.All(Function(move) move.Terms.Contains("V3")))
    End Sub

    <DataTestMethod>
    <DataRow(1.0R, -4.733233R, True)>
    <DataRow(10.0R, 1.188690R, False)>
    Public Sub SW4FixedNbDispersionChangesSelectionWithoutAddingAParameter(alpha As Double, difference As Double, add As Boolean)
        Dim settings As New RegressionOptions With {.Family = RegressionFamily.NegativeBinomial, .Link = RegressionLink.Log, .Dispersion = alpha}
        Dim options As New StepwiseOptions(StepwiseDirection.Forward, fullTrace:=True)
        Assert.IsNull(RegressionSelectionPolicy.Eligibility(RegressionSelectionHost.Windows,
            RegressionAnalysisKind.GeneralizedLinearModel, settings, GlmResponseRole.FamilyResponse, True, options, False, False))
        Dim rows = Enumerable.Range(2, 16).ToArray()
        Dim counts = {1, 2, 2, 3, 6, 8, 9, 13}
        Dim result = StepwiseSearch.Run({New StepwiseTerm("X", Array.Empty(Of String)())}, True, options, Function(ids)
            Dim data(15, ids.Count) As Double
            For i As Integer = 0 To 15
                data(i, 0) = counts(i \ 2)
                If ids.Count = 1 Then data(i, 1) = If(i < 8, -1.0R, 1.0R)
            Next
            Return RegressionSelectionPolicy.EvaluateGlm(data, If(ids.Count = 0, {"Y"}, {"Y", "X"}), rows, True, Nothing, Nothing, settings)
        End Function)
        Assert.IsTrue(result.Complete)
        Assert.AreEqual(add, result.Path.Last().Terms.Contains("X"))
        Dim contrast = result.Trace.First(Function(move) move.Term = "X" AndAlso move.Adding)
        Assert.AreEqual(1, result.Path(0).Fit.ParameterCount)
        Assert.AreEqual(2, contrast.Fit.ParameterCount)
        Assert.AreEqual(difference, contrast.Difference, 1.0E-6R)
        For Each invalid In {0.0R, -1.0R, Double.NaN, Double.PositiveInfinity}
            settings.Dispersion = invalid
            StringAssert.Contains(RegressionSelectionPolicy.Eligibility(RegressionSelectionHost.Windows,
                RegressionAnalysisKind.GeneralizedLinearModel, settings, GlmResponseRole.FamilyResponse, True, options, False, False), "dispersion")
        Next
    End Sub

    <TestMethod>
    Public Sub SW6ExtendedFamilyValidationRefusesInvalidEnabledOptions()
        Dim source = BlockedSubjectPreparationTests.Range(
            New Object(,) {{"Y", "X"}, {1, -1}, {2, -1}, {3, -1}, {4, 1}, {5, 1}, {6, 1}}, 5, 1)
        Dim config As New SpreadsheetModelParseOptions With {.SelectionScope = True}
        Dim gamma = GammaGlmApplicationService.Prepare(source, config)
        Assert.IsTrue(gamma.Success)
        Dim inappropriate = DirectCast(New GammaGlmAnalysisOptions().WithSelection(New StepwiseOptions(
            StepwiseDirection.Forward, StepwiseCriterion.Aicc)), GammaGlmAnalysisOptions)
        Dim invalid = GammaGlmApplicationService.Validate(gamma.Data, inappropriate)
        Assert.IsFalse(invalid.IsValid)
        StringAssert.Contains(invalid.Issues(0).Message, "AICc")
        Dim nb = NegativeBinomial2ApplicationService.Prepare(source, config)
        Assert.IsTrue(nb.Success)
        Dim invalidControls = DirectCast(New NegativeBinomial2AnalysisOptions(epsilon:=Double.NaN).
            WithSelection(New StepwiseOptions(StepwiseDirection.Forward)), NegativeBinomial2AnalysisOptions)
        invalid = NegativeBinomial2ApplicationService.Validate(nb.Data, invalidControls)
        Assert.IsFalse(invalid.IsValid)
        Assert.AreEqual("options.epsilon", invalid.Issues(0).FieldPath)
    End Sub

    <TestMethod>
    Public Sub SW6PoissonReducedStartCanExcludeABoundaryDirection()
        Dim values As Object(,) = {{"Y", "X", "Z"}, {0, 1, -1}, {0, 1, 1}, {0, 1, -1}, {0, 1, 1},
                                   {2, 0, -1}, {3, 0, 1}, {4, 0, -1}, {5, 0, 1}}
        Dim source = PoissonLogApplicationService.Prepare(BlockedSubjectPreparationTests.Range(values, 6, 1),
            New SpreadsheetModelParseOptions With {.SelectionScope = True})
        Assert.IsTrue(source.Success)
        Dim reduced = DirectCast(New PoissonLogAnalysisOptions().WithSelection(New StepwiseOptions(
            StepwiseDirection.Backward, start:={"V3"})), PoissonLogAnalysisOptions)
        Dim fit = PoissonLogApplicationService.Run(source.Data, reduced)
        Assert.IsTrue(fit.Input.Model.Selection.Result.Complete)
        Assert.IsFalse(fit.Input.Model.Selection.Result.Path.Last().Terms.Contains("V2"))
        Dim forward = DirectCast(reduced.WithSelection(New StepwiseOptions(StepwiseDirection.Forward)), PoissonLogAnalysisOptions)
        Dim errorResult = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() PoissonLogApplicationService.Run(source.Data, forward))
        StringAssert.Contains(errorResult.Report.Issues(0).Message, "IncompleteNeighborhood")
        StringAssert.Contains(errorResult.Report.Issues(0).Message, "finite maximum-likelihood estimate")
    End Sub

    <TestMethod>
    Public Sub SW5DeletionPrecedesAdditionsWithExactBudget()
        Dim source = LinearModelApplicationService.Prepare(Control(False), New SpreadsheetModelParseOptions With {.SelectionScope = True})
        Assert.IsTrue(source.Success)
        Dim spec As New StepwiseOptions(StepwiseDirection.Both, StepwiseCriterion.Threshold,
            forced:={"V2", "V3"}, start:={"V2", "V3", "V4"}, fitBudget:=3, fullTrace:=True)
        Dim options = DirectCast(New LinearModelAnalysisOptions().WithSelection(spec), LinearModelAnalysisOptions)
        Dim fit = LinearModelApplicationService.Run(source.Data, options)
        Dim result = fit.Input.Model.Selection.Result
        Assert.AreEqual(StepwiseStop.NoImprovement, result.StopReason)
        Assert.AreEqual(2, result.Path.Count)
        Assert.AreEqual("V4", result.Path(1).Term)
        Assert.IsFalse(result.Path(1).Adding)
        Assert.AreEqual(1.92R, result.Path(1).Statistic, 1.0E-12R)
        Assert.AreEqual(0.191069649230084R, result.Path(1).Probability, 1.0E-12R)
        Assert.IsFalse(result.Trace.Any(Function(move) move.Terms.Count = 4))
        Assert.AreEqual(3, result.FitAttempts)
        Assert.AreEqual(1, result.CacheHits)
        Dim shortBudget = New StepwiseOptions(StepwiseDirection.Both, StepwiseCriterion.Threshold,
            forced:={"V2", "V3"}, start:={"V2", "V3", "V4"}, fitBudget:=2)
        Dim fault = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub()
            LinearModelApplicationService.Run(source.Data, DirectCast(options.WithSelection(shortBudget), LinearModelAnalysisOptions))
        End Sub)
        StringAssert.Contains(fault.Report.Issues(0).Message, "FitBudget")
    End Sub

    <TestMethod>
    Public Sub ConfiguredBudgetAndUnresolvedNeighborBlockPublication()
        Dim source = LinearModelApplicationService.Prepare(Control(False), New SpreadsheetModelParseOptions With {.SelectionScope = True})
        Dim budget = DirectCast(New LinearModelAnalysisOptions().WithSelection(New StepwiseOptions(StepwiseDirection.Forward, fitBudget:=2)),
            LinearModelAnalysisOptions)
        Dim ex = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() LinearModelApplicationService.Run(source.Data, budget))
        StringAssert.Contains(ex.Report.Issues(0).Message, "FitBudget")
        Dim rows As Object(,) = {{"Y", "A", "B"}, {1, 0, 0}, {3, 1, -1}, {2, 2, -2}, {8, 3, -3}, {9, 4, -4}, {10, 5, -5}}
        Dim duplicate = LinearModelApplicationService.Prepare(BlockedSubjectPreparationTests.Range(rows, 5, 1),
            New SpreadsheetModelParseOptions With {.SelectionScope = True})
        Assert.IsTrue(duplicate.Success)
        Dim forward = DirectCast(New LinearModelAnalysisOptions().WithSelection(New StepwiseOptions(StepwiseDirection.Forward)), LinearModelAnalysisOptions)
        ex = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() LinearModelApplicationService.Run(duplicate.Data, forward))
        StringAssert.Contains(ex.Report.Issues(0).Message, "IncompleteNeighborhood")
    End Sub

    <TestMethod>
    Public Sub MultiDfFactorMovesTogetherAndMissingHierarchyIsRejected()
        Dim rows(12, 2) As Object
        rows(0, 0) = "Y" : rows(0, 1) = "Group" : rows(0, 2) = "Z"
        For i As Integer = 0 To 11
            rows(i + 1, 0) = 10.0R * (i \ 4) + {0, 1, 1, 0}(i Mod 4)
            rows(i + 1, 1) = If(i < 4, "A", If(i < 8, "B", "C"))
            rows(i + 1, 2) = If(i Mod 2 = 0, -1.0R, 1.0R)
        Next
        Dim data = BlockedSubjectPreparationTests.Range(rows, 5, 1)
        Dim source = LinearModelApplicationService.Prepare(data, New SpreadsheetModelParseOptions With {
            .SelectionScope = True, .FormulaText = "factor('Group') + 'Z'"})
        Assert.IsTrue(source.Success)
        Dim options = DirectCast(New LinearModelAnalysisOptions().WithSelection(New StepwiseOptions(StepwiseDirection.Forward,
            StepwiseCriterion.Threshold, fullTrace:=True)), LinearModelAnalysisOptions)
        Dim fit = LinearModelApplicationService.Run(source.Data, options)
        Dim move = fit.Input.Model.Selection.Result.Path.Last()
        Assert.AreEqual(2, move.Degrees)
        Assert.AreEqual(3, fit.Input.Model.DesignColumnCount)
        Dim malformed = LinearModelApplicationService.Prepare(data, New SpreadsheetModelParseOptions With {
            .SelectionScope = True, .FormulaText = "'Z'^2"})
        Assert.IsTrue(malformed.Success)
        Dim ex = Assert.ThrowsException(Of ArgumentException)(Sub() LinearModelApplicationService.Run(malformed.Data, options))
        StringAssert.Contains(ex.Message, "requires")
    End Sub

    <TestMethod>
    Public Sub NoInterceptRequiresProtectedEstimableLowerModel()
        Dim parsed = LinearModelApplicationService.Prepare(Control(False), New SpreadsheetModelParseOptions With {
            .SelectionScope = True, .IncludeIntercept = False})
        Assert.IsTrue(parsed.Success)
        Dim options = DirectCast(New LinearModelAnalysisOptions().WithSelection(New StepwiseOptions(StepwiseDirection.Forward)), LinearModelAnalysisOptions)
        Dim ex = Assert.ThrowsException(Of ArgumentException)(Sub() LinearModelApplicationService.Run(parsed.Data, options))
        StringAssert.Contains(ex.Message, "nonempty lower")
        Dim qualified = DirectCast(options.WithSelection(New StepwiseOptions(StepwiseDirection.Forward, forced:={"V2"})), LinearModelAnalysisOptions)
        Dim result = LinearModelApplicationService.Run(parsed.Data, qualified)
        Assert.IsFalse(result.Input.Model.IncludesIntercept)
        CollectionAssert.AreEqual({"V2"}, result.Input.Model.Selection.Result.Path(0).Terms.ToArray())
    End Sub
End Class
