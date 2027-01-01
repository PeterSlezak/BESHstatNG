Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Core.regression
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class ZeroInflatedPoissonApplicationServiceTests
    Private Shared ReadOnly InterceptCounts As Double() = {0, 0, 0, 0, 0, 0, 1, 1, 2, 2, 3, 3}

    <TestMethod>
    Public Sub InterceptOnlyFitMatchesObservedMixtureOptimumAndVariance()
        Dim input = RequirePrepared(InterceptRange(InterceptCounts), Design("1"), Design("1"))
        Dim options = DirectCast(New ZeroInflatedPoissonAnalysisOptions(epsilon:=0.000000001R, covariance:=True,
            residuals:=True, iterationDetails:=True).WithDiagnostics(New RegressionDiagnosticOptions(True, True)),
            ZeroInflatedPoissonAnalysisOptions)
        Dim result = ZeroInflatedPoissonApplicationService.Run(input, options)
        Assert.AreEqual(RegressionConvergence.Converged, result.Status, result.WriteBlockReason)
        Assert.AreEqual(-15.894376956269784R, result.LogLikelihood.Value, 0.000000004R)
        Assert.AreEqual(0.466010831151022R, result.CountCoefficients.Single(), 0.0001R)
        Assert.AreEqual(-0.521508718624405R, result.ZeroCoefficients.Single(), 0.0001R)
        Dim rows = Table(result, "table-regression-diagnostic-rows")
        Dim lambda = CDbl(Value(rows, 1, "Count-state mean")), pi = CDbl(Value(rows, 1, "Structural-zero probability"))
        Dim mean = CDbl(Value(rows, 1, "Fitted response"))
        Assert.AreEqual((1.0R - pi) * lambda, mean, 0.00000000001R)
        Assert.AreEqual(pi + (1.0R - pi) * Math.Exp(-lambda), CDbl(Value(rows, 1, "Overall zero probability")), 0.00000000001R)
        Assert.AreEqual(pi / CDbl(Value(rows, 1, "Overall zero probability")),
            CDbl(Value(rows, 1, "Posterior structural-zero responsibility")), 0.00000000001R)
        Assert.AreEqual(0.0R, CDbl(Value(rows, 7, "Posterior structural-zero responsibility")))
        Assert.AreEqual(-mean / Math.Sqrt(mean * (1.0R + pi * lambda)), CDbl(Value(rows, 1, "ZIP Pearson residual")), 0.00000000001R)
        Assert.AreEqual(11, CInt(Value(rows, 1, "Source row")))
        Assert.AreEqual(2, CInt(Value(rows, 1, "Selected row")))
        Assert.AreEqual(1, CInt(Value(rows, 1, "Fit position")))
        Dim history = Table(result, "zip.iterations")
        Assert.AreEqual(result.EMIterations + 1, history.GetLength(0))
        Assert.AreEqual(result.LogLikelihood.Value, CDbl(Value(history, result.EMIterations, "Observed log likelihood")))
        Assert.AreEqual(result.ZeroCoefficients(0), CDbl(Value(history, result.EMIterations, "Structural zero: (Intercept)")))
        Assert.AreEqual(result.CountCoefficients(0), CDbl(Value(history, result.EMIterations, "Count: (Intercept)")))
        For i As Integer = 2 To result.EMIterations
            Dim previous = CDbl(Value(history, i - 1, "Observed log likelihood"))
            Dim current = CDbl(Value(history, i, "Observed log likelihood"))
            Assert.IsTrue(current >= previous - 0.00000000032R)
            Assert.AreEqual(Math.Abs(current - previous), CDbl(Value(history, i, "Absolute observed log-likelihood change")), 0.00000000002R)
        Next
        CollectionAssert.AreEqual({"zip.count.covariance", "zip.zero.covariance", "zip.covariance.cross"},
            result.Tables.Where(Function(item) item.Id.Contains("covariance")).Select(Function(item) item.Id).ToArray())
    End Sub

    <TestMethod>
    Public Sub SelectionChangesOnlyCountTermsAndRefitsBothBlocks()
        Dim input = RequirePrepared(Worked(), Design("A", 1), Design("A", 2), 3)
        Dim options = DirectCast(New ZeroInflatedPoissonAnalysisOptions(epsilon:=0.000000001R, emIterations:=300).
            WithSelection(New StepwiseOptions(StepwiseDirection.Forward, StepwiseCriterion.Aic)), ZeroInflatedPoissonAnalysisOptions)
        Dim fit = ZeroInflatedPoissonApplicationService.Run(input, options)
        Dim selection = fit.Input.CountModel.Selection.Result
        Assert.AreEqual(3, selection.Path(0).Fit.ParameterCount)
        Assert.AreEqual(165.4348437026R, selection.Path(0).Score, 2.0E-8R)
        Assert.AreEqual(157.3560410277R, selection.Path.Last().Score, 2.0E-8R)
        Assert.AreEqual(4, selection.Path.Last().Fit.ParameterCount)
        Assert.AreSame(input.ZeroModel, fit.Input.ZeroModel)
        Assert.AreEqual(-74.6780205138694R, fit.LogLikelihood.Value, 2.0E-8R)
    End Sub

    <DataTestMethod>
    <DataRow(True)>
    <DataRow(False)>
    Public Sub SW12OrderedInflationContrastQualifiesOrdinaryAndSelection(boundary As Boolean)
        Dim values = If(boundary, New Integer() {0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0},
            New Integer() {0, 0, 0, 2, 3, 4, 0, 0, 0, 0, 0, 0, 0, 1, 2, 2, 3, 3, 4, 5, 0})
        Dim cells(21, 2) As Object
        cells(0, 0) = "Y" : cells(0, 1) = "X" : cells(0, 2) = "Z"
        For row As Integer = 0 To 20
            cells(row + 1, 0) = values(row)
            cells(row + 1, 1) = If(row Mod 2 = 0, -1, 1)
            cells(row + 1, 2) = If(row < 6, -1, If(row < 20, 0, 1))
        Next
        Dim source = BlockedSubjectPreparationTests.Range(cells, 10, 2)
        Dim ordinaryInput = RequirePrepared(source, Design("1"), Design("A", 2))
        Dim controls As New ZeroInflatedPoissonAnalysisOptions(emIterations:=500)
        Dim ordinary = ZeroInflatedPoissonApplicationService.Run(ordinaryInput, controls)
        Dim scope = Design("A", 1)
        scope.SetSelectionScope(True)
        Dim candidates = RequirePrepared(source, scope, Design("A", 2))
        Dim attempted = 0
        Dim selection = DirectCast(controls.WithSelection(New StepwiseOptions(StepwiseDirection.Forward),
            Sub(attempts) attempted = attempts), ZeroInflatedPoissonAnalysisOptions)
        If boundary Then
            Assert.IsNotNull(ordinary.WriteBlockReason)
            StringAssert.Contains(ordinary.WriteBlockReason, "ordered inflation contrast")
            Assert.IsFalse(ordinary.LogLikelihood.HasValue)
            Dim refusal = Assert.ThrowsException(Of SpreadsheetInputValidationException)(
                Sub() ZeroInflatedPoissonApplicationService.Run(candidates, selection))
            Assert.AreEqual(1, attempted)
            Assert.AreEqual("regression.selection.incomplete", refusal.Report.Issues(0).Code)
            StringAssert.Contains(refusal.Message, "ordered inflation contrast")
        Else
            Assert.IsNull(ordinary.WriteBlockReason)
            Assert.AreEqual(-30.493328125913R, ordinary.LogLikelihood.Value, 1.0E-7R)
            Dim final = ZeroInflatedPoissonApplicationService.Run(candidates, selection)
            Assert.IsNull(final.WriteBlockReason)
            Assert.IsNotNull(final.Input.CountModel.Selection)
            Assert.AreEqual(3, final.Input.CountModel.Selection.Result.Path(0).Fit.ParameterCount)
            Assert.AreEqual(ordinary.LogLikelihood.Value, final.LogLikelihood.Value, 1.0E-9R)
        End If
    End Sub

    <TestMethod>
    Public Sub SW8BoundaryInflationStartCannotPublishAWinner()
        Dim cells(20, 2) As Object
        cells(0, 0) = "Y" : cells(0, 1) = "X" : cells(0, 2) = "Z"
        For row As Integer = 0 To 19
            cells(row + 1, 0) = If(row = 0 OrElse (row >= 10 AndAlso row < 18), 0, If(row < 10, 1, 2))
            cells(row + 1, 1) = If(row Mod 2 = 0, -1, 1)
            cells(row + 1, 2) = If(row < 10, -1, 1)
        Next
        Dim selectedDesign = Design("A", 1)
        selectedDesign.SelectionScope = True
        Dim input = RequirePrepared(BlockedSubjectPreparationTests.Range(cells, 10, 2), selectedDesign, Design("A", 2))
        Dim attempts = 0
        Dim options = DirectCast(New ZeroInflatedPoissonAnalysisOptions(emIterations:=500).
            WithSelection(New StepwiseOptions(StepwiseDirection.Forward), Sub(value) attempts = value), ZeroInflatedPoissonAnalysisOptions)
        Dim failure = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() ZeroInflatedPoissonApplicationService.Run(input, options))
        StringAssert.Contains(failure.Report.Issues.Single().Message, "InvalidStart")
        StringAssert.Contains(failure.Report.Issues.Single().Message, "ZIP inflation boundary")
        Assert.AreEqual(1, attempts)
    End Sub

    <TestMethod>
    Public Sub SW9CountTermIsSelectedAndRefittedOnTheSameRows()
        Dim cells(26, 1) As Object
        cells(0, 0) = "Y" : cells(0, 1) = "X"
        For row As Integer = 0 To 25
            cells(row + 1, 0) = If(row < 12, 0, If(row < 16, 2, If(row < 20, 4, 9)))
            cells(row + 1, 1) = If(row < 20, 0, 1)
        Next
        Dim selectedDesign = Design("A", 1)
        selectedDesign.SelectionScope = True
        Dim source = BlockedSubjectPreparationTests.Range(cells, 10, 2)
        Dim input = RequirePrepared(source, selectedDesign, Design("1"))
        Dim ordinaryOptions As New ZeroInflatedPoissonAnalysisOptions(emIterations:=500)
        Dim options = DirectCast(ordinaryOptions.WithSelection(New StepwiseOptions(StepwiseDirection.Forward)), ZeroInflatedPoissonAnalysisOptions)
        Dim selected = ZeroInflatedPoissonApplicationService.Run(input, options)
        Dim path = selected.Input.CountModel.Selection.Result.Path
        Assert.AreEqual(2, path(0).Fit.ParameterCount)
        Assert.AreEqual(3, path(1).Fit.ParameterCount)
        Assert.AreEqual(112.419655208571R, path(0).Score, 2.0E-6R)
        Assert.AreEqual(90.750457116629R, path(1).Score, 2.0E-6R)
        Dim ordinary = ZeroInflatedPoissonApplicationService.Run(RequirePrepared(source, Design("A", 1), Design("1")), ordinaryOptions)
        Assert.AreEqual(ordinary.LogLikelihood.Value, selected.LogLikelihood.Value, 1.0E-10R)
        CollectionAssert.AreEqual(ordinary.Fitted.ToArray(), selected.Fitted.ToArray())
        CollectionAssert.AreEqual(ordinary.Input.CountModel.PredictorNames.ToArray(), selected.Input.CountModel.PredictorNames.ToArray())
        CollectionAssert.AreEqual(Table(ordinary, "zip.count.coefficients").Cast(Of Object)().ToArray(),
                                  Table(selected, "zip.count.coefficients").Cast(Of Object)().ToArray())
    End Sub

    <DataTestMethod>
    <DataRow(1090, False, True)>
    <DataRow(1093, True, False)>
    <DataRow(1094, False, False)>
    Public Sub SW6ZipChecksActualCandidateWorkspace(rows As Integer, laterCandidate As Boolean, succeeds As Boolean)
        Dim values(rows, 1) As Object
        values(0, 0) = "Y" : values(0, 1) = "X"
        For row As Integer = 1 To rows
            values(row, 0) = If(row Mod 2 = 0, 0, 3 + row Mod 5)
            values(row, 1) = row Mod 3
        Next
        Dim count = If(laterCandidate, Design("A", 1), Design("1"))
        count.SelectionScope = True
        Dim source = BlockedSubjectPreparationTests.Range(values, 10, 2)
        Dim input = RequirePrepared(source, count, Design("1"))
        Dim attempts = 0
        Dim options = DirectCast(New ZeroInflatedPoissonAnalysisOptions(emIterations:=If(laterCandidate, 3500, 500)).
            WithSelection(New StepwiseOptions(StepwiseDirection.Forward), Sub(value) attempts = value),
            ZeroInflatedPoissonAnalysisOptions)
        Dim validation = ZeroInflatedPoissonApplicationService.Validate(input, options)
        If succeeds Then
            Assert.IsTrue(validation.IsValid)
            Assert.IsTrue(ZeroInflatedPoissonApplicationService.Run(input, options).Input.CountModel.Selection.Result.Complete)
        ElseIf laterCandidate Then
            Assert.IsTrue(validation.IsValid)
            Dim refusal = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub()
                ZeroInflatedPoissonApplicationService.Run(input, options)
            End Sub)
            StringAssert.Contains(refusal.Report.Issues(0).Message, "IncompleteNeighborhood")
            StringAssert.Contains(refusal.Report.Issues(0).Message, "64 MiB")
        Else
            Assert.IsFalse(validation.IsValid)
            Assert.AreEqual("zero-inflated-poisson.workspace", validation.Issues(0).Code)
            Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() ZeroInflatedPoissonApplicationService.Run(input, options))
            Assert.AreEqual(0, attempts)
        End If
    End Sub

    <TestMethod>
    Public Sub DistinctDesignsAndForecastOffsetsUseTheTwoFrozenPredictors()
        Dim source = Worked()
        Dim countModel = Design("A", 1), zeroModel = Design("A", 2)
        Dim input = RequirePrepared(source, countModel, zeroModel, 3)
        Dim forecasts = BlockedSubjectPreparationTests.Range(New Object(,) {
            {"x", "z", "logExposure"}, {1.0R, -1.0R, -0.15R}, {1.0R, -1.0R, 0.15R}}, 9, 4)
        Dim options = DirectCast(New ZeroInflatedPoissonAnalysisOptions(alpha:=0.1R, epsilon:=0.000000001R, covariance:=True,
            countInitialValues:={0.7R, 0.3R}, zeroInitialValues:={-0.8R, 0.5R}).
            WithPrediction(New RegressionPredictionRequest(forecasts)), ZeroInflatedPoissonAnalysisOptions)
        Assert.IsTrue(ZeroInflatedPoissonApplicationService.Validate(input, options).IsValid)
        Dim result = ZeroInflatedPoissonApplicationService.Run(input, options)
        Assert.AreEqual(RegressionConvergence.Converged, result.Status, result.WriteBlockReason)
        Assert.AreEqual(-74.6780205138694R, result.LogLikelihood.Value, 0.000000015R)
        Assert.AreEqual(0.79282345R, result.CountCoefficients(0), 0.0001R)
        Assert.AreEqual(0.41241824R, result.CountCoefficients(1), 0.0001R)
        Assert.AreEqual(-0.9875333R, result.ZeroCoefficients(0), 0.0001R)
        Assert.AreEqual(0.86500799R, result.ZeroCoefficients(1), 0.0001R)
        Dim projected = Table(result, "zip.predictions")
        Assert.AreEqual(0.3R, CDbl(Value(projected, 2, "Count linear predictor")) -
                        CDbl(Value(projected, 1, "Count linear predictor")), 0.000000000001R)
        Assert.AreEqual(Value(projected, 1, "Structural-zero linear predictor"), Value(projected, 2, "Structural-zero linear predictor"))
        Assert.AreEqual(Value(projected, 1, "Structural-zero probability"), Value(projected, 2, "Structural-zero probability"))
        Assert.AreEqual(10, CInt(Value(projected, 1, "Worksheet row")))
        Assert.AreEqual(11, CInt(Value(projected, 2, "Worksheet row")))
        Dim countTable = result.Tables.Single(Function(table) table.Id = "zip.count.coefficients").Model
        Assert.AreEqual(2, countTable.PvalueCells.Count)
        Assert.AreEqual(1.6448536269514722R,
            (CDbl(Value(countTable.Values, 2, "CI upper")) - result.CountCoefficients(1)) /
            CDbl(Value(countTable.Values, 2, "Joint SE")), 0.00000005R)
    End Sub

    <TestMethod>
    Public Sub JointMaskPrecedesFactorCodingAndPreservesPositions()
        Dim source = Worked()
        source.Rows(4)(1) = SpreadsheetCellValue.BlankCell()
        source.Rows(13)(2) = SpreadsheetCellValue.BlankCell()
        source.Rows(31)(3) = SpreadsheetCellValue.BlankCell()
        source.Rows(31)(2) = SpreadsheetCellValue.NumberCell(91.0R)
        Dim input = RequirePrepared(source, Design("A", 1), Design("factor(A, ref=1)", 2), 3)
        Assert.AreEqual(45, input.CountModel.ObservationCount)
        CollectionAssert.AreEqual({14, 23, 41}, input.Omissions.Select(Function(item) item.Row.WorksheetRow).ToArray())
        CollectionAssert.AreEqual(input.CountModel.SourceRows.Select(Function(row) row.WorksheetRow).ToArray(),
                                   input.ZeroModel.SourceRows.Select(Function(row) row.WorksheetRow).ToArray())
        CollectionAssert.AreEqual({-1.0R, 1.0R}, input.ZeroModel.CategoricalColumns.Single().Levels.Select(Function(level) level.Code).ToArray())
        Dim distinct = RequirePrepared(Worked(), Design("A", 1), Design("1"), 3)
        Dim inherited = RequirePrepared(Worked(), Design("A", 1), Nothing, 3)
        Assert.AreEqual(1, distinct.ZeroModel.DesignColumnCount)
        Assert.AreEqual(2, inherited.ZeroModel.DesignColumnCount)
        Assert.AreEqual("x", inherited.ZeroModel.RawPredictorNames.Single())
        Dim noIntercept = Design("A", 1)
        noIntercept.IncludeIntercept = False
        Dim prepared = RequirePrepared(Worked(), noIntercept, Design("A", 2), 3)
        Assert.AreEqual("x", prepared.CountModel.PredictorNames.Single())
        Assert.IsFalse(prepared.CountModel.IncludesIntercept)
    End Sub

    <TestMethod>
    Public Sub RefusesMalformedRolesCountsAndStartsBeforeCoreFit()
        Dim source = Worked()
        Dim count = Design("A", 1), zero = Design("A", 2)
        Dim prepared = RequirePrepared(source, count, zero, 3)
        Assert.IsFalse(ZeroInflatedPoissonApplicationService.Validate(prepared,
            New ZeroInflatedPoissonAnalysisOptions(countInitialValues:={1.0R})).IsValid)
        Assert.IsFalse(ZeroInflatedPoissonApplicationService.Validate(prepared,
            New ZeroInflatedPoissonAnalysisOptions(zeroInitialValues:={0.0R, Double.NaN})).IsValid)
        Assert.IsFalse(ZeroInflatedPoissonApplicationService.Validate(prepared,
            New ZeroInflatedPoissonAnalysisOptions(maximumIterations:=0)).IsValid)
        Assert.IsFalse(ZeroInflatedPoissonApplicationService.Validate(prepared,
            New ZeroInflatedPoissonAnalysisOptions(emIterations:=Integer.MaxValue)).IsValid)
        Assert.IsFalse(ZeroInflatedPoissonApplicationService.Prepare(source, count, Design("A", 3), 3).Success)
        zero.ResponseColumnIndex = 1
        Assert.IsFalse(ZeroInflatedPoissonApplicationService.Prepare(source, count, zero, 3).Success)
        zero.ResponseColumnIndex = 0
        source.Rows(7)(0) = SpreadsheetCellValue.NumberCell(1.5R)
        Assert.IsFalse(ZeroInflatedPoissonApplicationService.Prepare(source, count, zero, 3).Success)
        Assert.IsTrue(ZeroInflatedPoissonApplicationService.Validate(prepared, New ZeroInflatedPoissonAnalysisOptions()).IsValid)
        Assert.IsFalse(ZeroInflatedPoissonApplicationService.Prepare(InterceptRange({0.0R, 0.0R}), Design("1"), Design("1")).Success)
        Assert.IsFalse(ZeroInflatedPoissonApplicationService.Prepare(InterceptRange({1.0R, 2.0R}), Design("1"), Design("1")).Success)
        Dim shifted = Worked()
        shifted.StartRow = Integer.MaxValue
        Dim forged = ZeroInflatedPoissonApplicationService.Prepare(shifted, count, zero, 3)
        Assert.IsTrue(forged.Validation.Issues.Any(Function(issue) issue.Code = "transport.coordinates"))
        shifted.StartRow = 0
        shifted.StartColumn = 0
        Assert.AreEqual(0, RequirePrepared(shifted, count, zero, 3).CountModel.SourceRows(0).WorksheetRow)
        Dim wrongLevel = New RegressionPredictionRequest(BlockedSubjectPreparationTests.Range(New Object(,) {
            {"x", "z", "logExposure"}, {1.0R, 9.0R, 0.0R}}, 10, 2))
        Dim grouped = RequirePrepared(Worked(), Design("A", 1), Design("factor(A, ref=1)", 2), 3)
        Assert.IsFalse(grouped.ValidatePrediction(wrongLevel).IsValid)
    End Sub

    <TestMethod>
    Public Sub HoldsShortBudgetAndInterceptOnlyPoissonBoundary()
        Dim regular = RequirePrepared(InterceptRange(InterceptCounts), Design("1"), Design("1"))
        Dim shortFit = ZeroInflatedPoissonApplicationService.Run(regular, New ZeroInflatedPoissonAnalysisOptions(emIterations:=1))
        Assert.AreEqual("em-limit", shortFit.FitAvailability, shortFit.WriteBlockReason)
        Assert.AreEqual(1, shortFit.EMIterations)
        Assert.IsTrue(shortFit.LogLikelihood.HasValue)
        Assert.IsNotNull(shortFit.WriteBlockReason)
        Dim boundary = RequirePrepared(InterceptRange({0, 0, 1, 1, 1, 1, 1, 1, 1, 1, 2, 2}), Design("1"), Design("1"))
        Dim result = ZeroInflatedPoissonApplicationService.Run(boundary, New ZeroInflatedPoissonAnalysisOptions())
        Assert.AreEqual("poisson-boundary", result.FitAvailability, result.WriteBlockReason)
        Assert.IsFalse(result.LogLikelihood.HasValue)
        Assert.IsNotNull(result.WriteBlockReason)
        Assert.IsNull(Value(Table(result, "zip.zero.coefficients"), 1, "Joint SE"))
        Assert.AreEqual(result.WriteBlockReason, WarningMessage(result, ZeroInflatedPoissonResult.UnsafeWriteCode))

        Dim componentFit = ZeroInflatedPoissonApplicationService.Run(regular, New ZeroInflatedPoissonAnalysisOptions(maximumIterations:=1))
        Dim nativeWarning = componentFit.Warnings.First(Function(warning) warning.Code = "zero-inflated-poisson.native-warning")
        Assert.AreEqual(nativeWarning.Message, WarningMessage(componentFit, nativeWarning.Code))
        Assert.IsNotNull(componentFit.WriteBlockReason)
    End Sub

    Private Shared Function WarningMessage(result As ZeroInflatedPoissonResult, code As String) As Object
        Dim values = Table(result, "zip.warnings")
        For row As Integer = 1 To values.GetUpperBound(0)
            If Object.Equals(Value(values, row, "Warning code"), code) Then Return Value(values, row, "Message")
        Next
        Assert.Fail("Missing ZIP warning: " & code)
        Return Nothing
    End Function

    Private Shared Function RequirePrepared(source As SpreadsheetRangeData, count As SpreadsheetModelParseOptions,
                                            zero As SpreadsheetModelParseOptions, Optional offset As Integer = -1) As PreparedZeroInflatedPoissonInput
        Dim parsed = ZeroInflatedPoissonApplicationService.Prepare(source, count, zero, offset)
        Assert.IsTrue(parsed.Success, String.Join(Environment.NewLine, parsed.Validation.Issues.Select(Function(issue) issue.Message)))
        Return parsed.Data
    End Function

    Private Shared Function Design(formula As String, ParamArray columns() As Integer) As SpreadsheetModelParseOptions
        Return New SpreadsheetModelParseOptions With {.PredictorColumnIndices = columns, .FormulaText = formula,
            .Missing = SpreadsheetIncompleteObservationPolicy.Skip}
    End Function

    Private Shared Function InterceptRange(y As Double()) As SpreadsheetRangeData
        Dim values(y.Length, 0) As Object
        values(0, 0) = "counts"
        For i As Integer = 0 To y.Length - 1
            values(i + 1, 0) = y(i)
        Next
        Return BlockedSubjectPreparationTests.Range(values, 10, 2)
    End Function

    Private Shared Function Worked() As SpreadsheetRangeData
        Dim counts As Integer()() = {
            New Integer() {0, 0, 0, 0, 1, 1, 1, 2, 2, 2, 3, 4},
            New Integer() {0, 0, 0, 0, 0, 0, 0, 1, 1, 2, 2, 3},
            New Integer() {0, 0, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6},
            New Integer() {0, 0, 0, 0, 0, 0, 1, 2, 3, 4, 5, 6}}
        Dim rows(48, 3) As Object
        rows(0, 0) = "y" : rows(0, 1) = "x" : rows(0, 2) = "z" : rows(0, 3) = "logExposure"
        For group As Integer = 0 To counts.Length - 1
            For i As Integer = 0 To counts(group).Length - 1
                Dim row = 1 + 12 * group + i
                rows(row, 0) = counts(group)(i)
                rows(row, 1) = If(group < 2, -1.0R, 1.0R)
                rows(row, 2) = If(group Mod 2 = 0, -1.0R, 1.0R)
                rows(row, 3) = If(i Mod 2 = 0, -0.15R, 0.15R)
            Next
        Next
        Return BlockedSubjectPreparationTests.Range(rows, 10, 2)
    End Function

    Private Shared Function Table(result As ZeroInflatedPoissonResult, id As String) As Object(,)
        Return result.Tables.Single(Function(item) item.Id = id).Model.Values
    End Function

    Private Shared Function Value(values As Object(,), row As Integer, header As String) As Object
        Dim column = Enumerable.Range(0, values.GetLength(1)).Single(
            Function(i) String.Equals(TryCast(values(0, i), String), header, StringComparison.Ordinal))
        Return values(row, column)
    End Function
End Class
