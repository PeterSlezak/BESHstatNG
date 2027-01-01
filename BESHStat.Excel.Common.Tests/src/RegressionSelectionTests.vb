Option Strict On

Imports System
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.regression
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class RegressionSelectionTests
    <TestMethod>
    Public Sub AutomaticTermsTieKeepsFirstAuthoredPair()
        Dim cells(48, 3) As Object
        cells(0, 0) = "Y" : cells(0, 1) = "Z" : cells(0, 2) = "A" : cells(0, 3) = "B"
        For i = 0 To 7
            Dim a = If((i And 1) = 0, 1, -1), d = If((i And 2) = 0, 1, -1), z = If((i And 4) = 0, 1, -1)
            For j = 0 To 5
                Dim b = If(j = 5, -z, z)
                Dim row = 1 + 6 * i + j
                cells(row, 0) = 100 + 5 * a * z + 5 * a * b + 10 * d
                cells(row, 1) = z : cells(row, 2) = a : cells(row, 3) = b
            Next
        Next
        Dim options As New StepwiseOptions(StepwiseDirection.Forward, True, StepwiseCriterion.CustomPenalty, penalty:=5.0R)
        Dim config As New SpreadsheetModelParseOptions With {.FormulaText = "'Z' + 'A' + 'B'"}
        config.PrepareSelection(options, New RegressionGenerationOptions(True, False, False))
        Dim prepared = LinearModelApplicationService.Prepare(BlockedSubjectPreparationTests.Range(cells, 1, 1), config)
        Assert.IsTrue(prepared.Success)
        Dim profiles = BlockedSubjectPreparationTests.Range(New Object(,) {{"Z", "A"}, {1.0R, 1.0R}, {2.0R, 1.0R}}, 40, 2)
        profiles.WorksheetName = "Prediction"
        profiles.WorksheetId = "prediction-id"
        profiles.Address = "B40:C42"
        Dim diagnostic = New LinearModelAnalysisOptions().WithDiagnostics(New RegressionDiagnosticOptions(True, False)).
            WithSelection(options).WithPrediction(New RegressionPredictionRequest(profiles))
        Dim completed = SharedAnalysisApplicationService.RunDocument(AnalysisIds.LinearModel, prepared.Data, diagnostic)
        Assert.AreEqual(AnalysisDocumentStatus.Succeeded, completed.Status, String.Join(" | ", completed.Faults.Select(Function(fault) fault.Message)))
        Dim result As LinearModelAnalysisResult = Nothing
        Assert.IsTrue(completed.TryGetDetail(result))
        CollectionAssert.AreEqual({"Z", "A"}, result.Input.Model.RequiredPredictorNames.ToArray())
        Dim path = result.Input.Model.Selection.Result.Path
        Assert.AreEqual(2, path.Count)
        Assert.AreEqual(0, path(0).Terms.Count)
        Dim target = RegressionDesignCore.MakeInteractionEffectKey({"V2", "V3"})
        Assert.AreEqual(target, path(1).Term)
        CollectionAssert.AreEqual({"V2", "V3", target}, path(1).AddedTerms.ToArray())
        CollectionAssert.AreEqual({"V2", "V3", target}, path(1).Terms.ToArray())
        Assert.AreEqual(48, path(1).Fit.Observations)
        Assert.AreEqual(4, path(1).Fit.Rank)
        Assert.AreEqual(-7.8519684155R, path(1).Difference, 1.0E-9R)
        Assert.AreEqual(16400.0R / 3, Math.Exp(path(1).Fit.LogResidualSum), 1.0E-8R)
        Dim document = OutputDocument.FromPreparedAnalysis(completed)
        Dim tables = document.Artifacts.OfType(Of OutputTableArtifact)()
        Dim fitted = tables.Single(Function(table) table.Id = "table-regression-diagnostic-rows").Model.Values
        Dim fittedColumn = Enumerable.Range(0, fitted.GetLength(1)).Single(Function(column) Object.Equals(fitted(0, column), "Fitted response"))
        Assert.AreEqual(49, fitted.GetLength(0))
        Assert.AreEqual(325.0R / 3, CDbl(fitted(6, fittedColumn)), 1.0E-9R)

        Dim forecast = tables.Single(Function(table) table.Id = "table-regression-new-predictions").Model.Values
        Assert.AreEqual(3, forecast.GetLength(0))
        Assert.AreEqual(4, forecast.GetLength(1))
        CollectionAssert.AreEqual({"Prediction worksheet", "Worksheet row", "Selected row", "Predicted response"},
            Enumerable.Range(0, forecast.GetLength(1)).Select(Function(column) CStr(forecast(0, column))).ToArray())
        Dim expected = {325.0R / 3, 350.0R / 3}
        For row = 1 To 2
            Assert.AreEqual("Prediction", forecast(row, 0))
            Assert.AreEqual(40 + row, forecast(row, 1))
            Assert.AreEqual(1 + row, forecast(row, 2))
            Assert.IsInstanceOfType(forecast(row, 3), GetType(Double))
            Dim response = CDbl(forecast(row, 3))
            Console.WriteLine(FormattableString.Invariant($"Common worksheet row {forecast(row, 1)} | predicted response {response:R}"))
            Assert.AreEqual(expected(row - 1), response, 1.0E-9R)
        Next
    End Sub

    <TestMethod>
    Public Sub AutomaticTermOrderUsesAuthoredPositionsWithNarrowedPool()
        Dim catalog = RegressionVariableCatalog.Build({"A heading", "Z heading", "B heading", "Q heading"}, {"V2", "V10", "V20", "V3"})
        Dim parsed As RegressionFormulaDesignSpec = Nothing, errorMessage As String = Nothing
        Assert.IsTrue(RegressionFormulaParser.TryParseFormulaToDesignSpec(
            "'A heading' + 'Z heading' + 'B heading' + 'Q heading' + 'Z heading':'A heading'", catalog, parsed, errorMessage), errorMessage)
        Dim manual = RegressionEffectModel.FromProjection(parsed.EffectItems, parsed.TermSpecs)
        Dim all = RegressionCandidateScope.Create(manual, New RegressionGenerationOptions(False, True, True, 3))
        CollectionAssert.AreEqual(parsed.EffectItems.ToArray(), all.Model.Effects.Take(5).Select(Function(effect) effect.Key).ToArray())
        Dim interaction = Function(ParamArrayKeys As String()) RegressionDesignCore.MakeInteractionEffectKey(ParamArrayKeys.OrderBy(Function(key) key, StringComparer.Ordinal))
        CollectionAssert.AreEqual({interaction({"V2", "V20"}), interaction({"V2", "V3"}), interaction({"V10", "V20"}),
            interaction({"V10", "V3"}), interaction({"V20", "V3"}), interaction({"V2", "V10", "V20"}),
            interaction({"V2", "V10", "V3"}), interaction({"V2", "V20", "V3"}), interaction({"V10", "V20", "V3"})},
            all.Generated.Take(9).Select(Function(effect) effect.Key).ToArray())
        Dim narrowed = RegressionCandidateScope.Create(manual, New RegressionGenerationOptions(False, True, True, 3, {"V3", "V10", "V2"}))
        CollectionAssert.AreEqual({interaction({"V2", "V3"}), interaction({"V10", "V3"}), interaction({"V2", "V10", "V3"}),
            RegressionDesignCore.MakePolynomialEffectKey("V2", 2), RegressionDesignCore.MakePolynomialEffectKey("V10", 2),
            RegressionDesignCore.MakePolynomialEffectKey("V3", 2), RegressionDesignCore.MakePolynomialEffectKey("V2", 3),
            RegressionDesignCore.MakePolynomialEffectKey("V10", 3), RegressionDesignCore.MakePolynomialEffectKey("V3", 3)},
            narrowed.Generated.Select(Function(effect) effect.Key).ToArray())
    End Sub

    <TestMethod>
    Public Sub LongAutomaticScopeProjectsWorksheetSizedCells()
        Dim cells(16, 8) As Object
        cells(0, 0) = "Y"
        For j = 1 To 8
            cells(0, j) = "X" & j.ToString() & New String("a"c, 148)
        Next
        For i = 0 To 15
            cells(i + 1, 0) = 100 + HadamardSign(i, 15)
            For j = 1 To 8
                cells(i + 1, j) = HadamardSign(i, j)
            Next
        Next
        Dim options As New StepwiseOptions(StepwiseDirection.Forward)
        Dim config As New SpreadsheetModelParseOptions
        config.PrepareSelection(options, New RegressionGenerationOptions(False, True, False))
        Dim prepared = LinearModelApplicationService.Prepare(BlockedSubjectPreparationTests.Range(cells, 1, 1), config)
        Assert.IsTrue(prepared.Success)
        Dim fit = LinearModelApplicationService.Run(prepared.Data, DirectCast(New LinearModelAnalysisOptions().WithSelection(options), LinearModelAnalysisOptions))
        Dim selected = fit.Input.Model.Selection
        Assert.AreEqual(92, selected.Upper.Effects.Count)
        Assert.AreEqual(84, selected.CandidateScope.Generated.Count)
        Assert.AreEqual(9, selected.Result.FitAttempts)
        Assert.AreEqual(1, selected.Result.Path.Count)
        Dim tables = RegressionSelectionReport.Tables(selected, 0).Select(Function(table) table.ToOutputModel().Values).ToArray()
        Assert.IsTrue(tables.SelectMany(Function(table) table.Cast(Of Object)()).OfType(Of String)().All(Function(value) value.Length <= 32767))
        Assert.AreEqual(3, tables.Length)
        Dim recover = Function(label As String) As String
                          Dim summary = tables(0), detail = tables(2)
                          Dim r = Enumerable.Range(0, summary.GetLength(0)).Single(Function(i) Object.Equals(summary(i, 0), label))
                          Dim parts = Enumerable.Range(2, detail.GetLength(0) - 2).
                              Where(Function(i) CDbl(detail(i, 1)) = r + 1 AndAlso CDbl(detail(i, 2)) = 2).
                              OrderBy(Function(i) CInt(detail(i, 3))).Select(Function(i) CStr(detail(i, 4)))
                          Return CStr(summary(r, 1)) & String.Concat(parts)
                      End Function
        Dim generated = recover("Generated candidates"), upper = recover("Upper terms")
        Assert.AreEqual(33989, generated.Length)
        Assert.AreEqual(35213, upper.Length)
        Assert.AreEqual(String.Join(" + ", selected.CandidateScope.Generated.Select(Function(effect) effect.Spec.DisplayNameForCoef)), generated)
        Assert.AreEqual(String.Join(" + ", selected.Upper.Effects.Select(Function(effect) effect.Spec.DisplayNameForCoef)), upper)
    End Sub

    <TestMethod>
    Public Sub LongTextSplitsAtTermBoundariesAndPreservesSurrogatePairs()
        Dim exact = New String("a"c, 32767)
        CollectionAssert.AreEqual({exact}, RegressionSelectionReport.SplitText({exact}, " + ").ToArray())
        CollectionAssert.AreEqual({exact, "x"}, RegressionSelectionReport.SplitText({exact & "x"}, " + ").ToArray())
        Dim nonBmp = Char.ConvertFromUtf32(&H1F642)
        Dim longItem = New String("b"c, 32766) & nonBmp & " + original"
        Dim parts = RegressionSelectionReport.SplitText({"label | with: punctuation", longItem, "=literal"}, " + ")
        Assert.IsTrue(parts.All(Function(part) part.Length <= 32767 AndAlso Not Char.IsHighSurrogate(part.Last())))
        Assert.AreEqual("label | with: punctuation + " & longItem & " + =literal", String.Concat(parts))
        Dim crossing = RegressionSelectionReport.SplitText({longItem}, " + ")
        Assert.AreEqual(32766, crossing(0).Length)
        Assert.IsTrue(crossing(1).StartsWith(nonBmp, StringComparison.Ordinal))
    End Sub

    Private Shared Function HadamardSign(row As Integer, column As Integer) As Integer
        Dim bits = row And column
        Dim parity = (bits Xor (bits >> 1) Xor (bits >> 2) Xor (bits >> 3)) And 1
        Return 1 - 2 * parity
    End Function
    <TestMethod>
    Public Sub MixedGenerationUsesCanonicalIdsAndRetainsOnlyRequiredParents()
        Dim manual = ParseEffects("A + B + C + factor(D, ref=2) + B:A + A^2")
        Dim scope = RegressionCandidateScope.Create(manual, New RegressionGenerationOptions(False, True, True, 3))
        Assert.AreEqual(20, scope.Model.Effects.Count)
        Assert.AreEqual(14, scope.Generated.Count)
        CollectionAssert.AreEqual(manual.Effects.Select(Function(effect) effect.Key).ToArray(),
                                  scope.Model.Effects.Take(6).Select(Function(effect) effect.Key).ToArray())
        Dim d = scope.Model.Effects.Single(Function(effect) effect.Spec.Kind = "MainEffect" AndAlso effect.Spec.Scale = PredictorScale.Categorical)
        Assert.AreEqual(2.0R, d.Spec.ReferenceValue.Value)
        Assert.IsFalse(scope.Generated.Any(Function(effect) effect.Spec.Kind = "Polynomial" AndAlso effect.Spec.BaseVarKeys.Contains(d.Spec.BaseVarKeys(0))))
        Dim estimated As Boolean
        Dim levels = New Dictionary(Of String, Integer) From {{d.Spec.BaseVarKeys(0), 3}}
        Assert.AreEqual(27D, scope.CountColumns(levels, estimated))
        Assert.IsFalse(estimated)
        Dim noIntercept = RegressionCandidateScope.Create(New RegressionEffectModel(manual.Effects, False),
            New RegressionGenerationOptions(False, True, True, 3))
        Assert.AreEqual(34D, noIntercept.CountColumns(levels, estimated))

        Dim power = ParseEffects("A + A^3")
        Dim parents = scope.Model.Effects.Where(Function(effect) effect.Spec.Kind = "Polynomial" AndAlso effect.Spec.Degree = 2).
            Select(Function(effect) effect.Key)
        Dim retained = RegressionCandidateScope.Create(power, New RegressionGenerationOptions(False, False, False, retainedParents:=parents))
        Assert.AreEqual("A^2", retained.Generated.Single().Spec.DisplayNameForCoef)
        Dim shrunk = RegressionCandidateScope.Create(manual, New RegressionGenerationOptions(True, False, False, pool:={"V1", "V2"}))
        Assert.AreEqual(0, shrunk.Generated.Count)
        Dim degreeFault = Assert.ThrowsException(Of RegressionGenerationException)(Sub()
            Dim invalid As New RegressionGenerationOptions(False, False, True, 17)
        End Sub)
        Assert.AreEqual(RegressionGenerationIssue.InvalidDegree, degreeFault.Issue)
        CollectionAssert.AreEqual(New Object() {2, 16}, degreeFault.Arguments.ToArray())
        Assert.IsInstanceOfType(degreeFault.Arguments(0), GetType(Integer))
        Assert.IsInstanceOfType(degreeFault.Arguments(1), GetType(Integer))

        Dim names = Enumerable.Range(1, 100).Select(Function(index) "P" & index).ToArray()
        Dim effects = names.Select(Function(key) New RegressionAuthoredEffect(key, New TermSpec With {
            .Kind = "MainEffect", .BaseVarKeys = {key}.ToList(), .Degree = 1, .DisplayNameForCoef = key}))
        Dim ex = Assert.ThrowsException(Of RegressionGenerationException)(Sub() RegressionCandidateScope.Create(
            New RegressionEffectModel(effects), New RegressionGenerationOptions(False, True, False)))
        Assert.AreEqual(RegressionGenerationIssue.ProposalLimit, ex.Issue)
        CollectionAssert.AreEqual(New Object() {166650D, 10000}, ex.Arguments.ToArray())
        Assert.IsInstanceOfType(ex.Arguments(0), GetType(Decimal))
        Assert.IsInstanceOfType(ex.Arguments(1), GetType(Integer))
        StringAssert.Contains(ex.Message, "10,000 potential additions")

        Dim catalog = RegressionVariableCatalog.Build({"A", "B", "A:B", "A^2"}, {"V1", "V2", "V3", "V4"})
        Dim parsed As RegressionFormulaDesignSpec = Nothing, errorMessage As String = Nothing
        Assert.IsTrue(RegressionFormulaParser.TryParseFormulaToDesignSpec("'A' + 'B' + 'A:B' + 'A^2'", catalog, parsed, errorMessage), errorMessage)
        Dim literal = RegressionCandidateScope.Create(RegressionEffectModel.FromProjection(parsed.EffectItems, parsed.TermSpecs),
            New RegressionGenerationOptions(True, False, True, pool:={"V1", "V2"}))
        Assert.AreEqual(7, literal.Model.Effects.Count)
        Assert.AreEqual(7, literal.Model.Effects.Select(Function(effect) effect.Spec.DisplayNameForCoef).Distinct().Count())
    End Sub

    <TestMethod>
    Public Sub EquivalentFormulaAndGeneratedInteractionUseTheSameCohortAndOrdinaryForward()
        Dim start As New StepwiseOptions(StepwiseDirection.Forward)
        Dim config As New SpreadsheetModelParseOptions With {.FormulaText = "A + B + D", .MaximumExpandedColumns = 3,
            .Missing = SpreadsheetIncompleteObservationPolicy.Skip}
        config.PrepareSelection(start, New RegressionGenerationOptions(True, False, False, pool:={"V2", "V3"}))
        Dim limited = LinearModelApplicationService.Prepare(Control(False, missing:=True), config)
        Assert.IsTrue(limited.Success, If(limited.Validation.Issues.FirstOrDefault()?.Message, String.Empty))
        Assert.AreEqual(1, limited.Data.Model.DesignColumnCount)
        Assert.AreEqual(15, limited.Data.Model.ObservationCount)
        Assert.AreEqual(4, limited.Data.Model.SelectionEffects.Count)
        Dim limitedOptions = DirectCast(New LinearModelAnalysisOptions().WithSelection(start), LinearModelAnalysisOptions)
        Dim ex = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() LinearModelApplicationService.Run(limited.Data, limitedOptions))
        StringAssert.Contains(ex.Message, "IncompleteNeighborhood")
        config.MaximumExpandedColumns = 8
        Dim generated = LinearModelApplicationService.Prepare(Control(False, missing:=True), config)
        config.FormulaText = "A + B + D + B:A"
        config.PrepareSelection(start, Nothing)
        Dim manual = LinearModelApplicationService.Prepare(Control(False, missing:=True), config)
        Assert.IsTrue(manual.Success)
        Dim first = LinearModelApplicationService.Run(generated.Data, limitedOptions).Input.Model.Selection.Result
        Dim second = LinearModelApplicationService.Run(manual.Data, limitedOptions).Input.Model.Selection.Result
        CollectionAssert.AreEqual(second.Path.Select(Function(move) move.Term).ToArray(), first.Path.Select(Function(move) move.Term).ToArray())
        Assert.AreEqual(RegressionDesignCore.MakeInteractionEffectKey({"V2", "V3"}), first.Path(3).Term)
        Assert.AreEqual(15, first.Path.Last().Fit.Observations)
        Assert.AreEqual(second.Path.Last().Score, first.Path.Last().Score, 1.0E-10R)

        config.FormulaText = "'A' + 'B'"
        Dim pairs As New RegressionGenerationOptions(True, False, False)
        For Each direction In {StepwiseDirection.Backward, StepwiseDirection.Both}
            Dim upperStart As New StepwiseOptions(direction)
            config.PrepareSelection(upperStart, pairs)
            Dim parsed = LinearModelApplicationService.Prepare(Control(False), config)
            Assert.IsTrue(parsed.Success)
            Dim upperRun = LinearModelApplicationService.Run(parsed.Data,
                DirectCast(limitedOptions.WithSelection(upperStart), LinearModelAnalysisOptions)).Input.Model.Selection.Result
            Assert.AreEqual(3, upperRun.Path(0).Terms.Count)
            Assert.AreEqual(1, upperRun.Path.Count)
        Next
        config.IncludeIntercept = False
        config.PrepareSelection(New StepwiseOptions(StepwiseDirection.Forward, True), pairs)
        Assert.IsFalse(LinearModelApplicationService.Prepare(Control(False), config).Success)
        Dim noIntercept As New StepwiseOptions(StepwiseDirection.Forward, True, forced:={"V2"})
        config.PrepareSelection(noIntercept, pairs)
        Dim protectedInput = LinearModelApplicationService.Prepare(Control(False), config)
        Assert.IsTrue(protectedInput.Success)
        Dim protectedFit = LinearModelApplicationService.Run(protectedInput.Data,
            DirectCast(limitedOptions.WithSelection(noIntercept), LinearModelAnalysisOptions)).Input.Model
        Assert.IsFalse(protectedFit.IncludesIntercept)
        CollectionAssert.AreEqual({"V2"}, protectedFit.Selection.Result.Path(0).Terms.ToArray())
        CollectionAssert.Contains(protectedFit.Selection.Result.Path.Last().Terms.ToArray(), "V2")
    End Sub

    <TestMethod>
    Public Sub MultiColumnFactorInteractionUsesJointRank()
        Dim rows(24, 2) As Object
        rows(0, 0) = "Y" : rows(0, 1) = "F" : rows(0, 2) = "X"
        For i = 0 To 23
            Dim f = i \ 8 - 1
            Dim x = If(i Mod 2 = 0, -1, 1)
            rows(i + 1, 0) = 20 + 8 * f * x + If((i And 2) = 0, -1, 1)
            rows(i + 1, 1) = f
            rows(i + 1, 2) = x
        Next
        Dim spec As New StepwiseOptions(StepwiseDirection.Forward, True, StepwiseCriterion.Threshold)
        Dim config As New SpreadsheetModelParseOptions With {.FormulaText = "factor('F', ref=0) + 'X'"}
        config.PrepareSelection(spec, New RegressionGenerationOptions(True, False, False))
        Dim input = LinearModelApplicationService.Prepare(BlockedSubjectPreparationTests.Range(rows, 1, 1), config)
        Assert.IsTrue(input.Success, If(input.Validation.Issues.FirstOrDefault()?.Message, String.Empty))
        Dim fit = LinearModelApplicationService.Run(input.Data, DirectCast(New LinearModelAnalysisOptions().WithSelection(spec), LinearModelAnalysisOptions))
        Dim move = fit.Input.Model.Selection.Result.Path.Last()
        Assert.AreEqual(3, move.AddedTerms.Count)
        Assert.AreEqual(5, move.Degrees)
        Assert.AreEqual(6, move.Fit.Rank)
        Assert.AreEqual(8.0R * 8.0R * 16.0R / 5.0R / (24.0R / 18.0R), move.Statistic, 1.0E-9R)
    End Sub

    Private Shared Function ParseEffects(formula As String) As RegressionEffectModel
        Dim catalog = RegressionVariableCatalog.Build({"A", "B", "C", "D"}, {"V1", "V2", "V3", "V4"})
        Dim spec As RegressionFormulaDesignSpec = Nothing, errorMessage As String = Nothing
        Assert.IsTrue(RegressionFormulaParser.TryParseFormulaToDesignSpec(formula, catalog, spec, errorMessage), errorMessage)
        Return RegressionEffectModel.FromProjection(spec.EffectItems, spec.TermSpecs)
    End Function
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
