Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Core.regression
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class NegativeBinomial2ApplicationServiceTests
    Private Const Prefix As String = "table-negative-binomial-2-"
    Private Shared ReadOnly Counts As Double() = {0, 0, 1, 3, 6, 0, 1, 2, 7, 10}

    <TestMethod>
    Public Sub InteriorLocalFitMatchesIndependentFullLikelihoodAndCovariance()
        Dim input = RequirePrepared(Anchor())
        Dim options = DirectCast(New NegativeBinomial2AnalysisOptions(alpha:=0.1R, covariance:=True,
            iterationDetails:=True).WithDiagnostics(New RegressionDiagnosticOptions(True, True)), NegativeBinomial2AnalysisOptions)
        Dim result = NegativeBinomial2ApplicationService.Run(input, options)
        Assert.AreEqual(RegressionConvergence.Converged, result.Status, result.WriteBlockReason)
        Assert.IsNull(result.WriteBlockReason)
        Assert.AreEqual(1.118094269878008R, result.EstimatedDispersion.Value, 0.00000005R)
        Assert.AreEqual(-22.0445708565024R, result.LogLikelihood.Value, 0.00000005R)
        Assert.AreEqual(8, result.ResidualDegreesOfFreedom)
        For i As Integer = 0 To 1
            Assert.AreEqual(Math.Log(2.0R), result.Coefficients(i), 0.00000005R)
        Next
        For i As Integer = 0 To 9
            Assert.AreEqual(If(i < 5, 2.0R, 4.0R), result.Fitted(i), 0.00000005R)
            Assert.AreEqual(result.Fitted(i), Math.Exp(result.LinearPredictor(i)), 0.00000005R)
        Next
        Assert.AreEqual(0.583108615869368R, CDbl(Table(result, Prefix & "covariance")(3, 3)), 0.00000005R)
        Assert.AreEqual(0.597237707951203R, CDbl(Table(result, Prefix & "conditional-covariance")(2, 2)), 0.00000005R)
        Dim summary = Table(result, Prefix & "fit")
        Assert.AreEqual(50.0891417130048R, CDbl(Field(summary, "AIC")), 0.00000005R)
        Assert.AreEqual(50.9968969919869R, CDbl(Field(summary, "BIC")), 0.00000005R)
        Assert.IsNull(Field(summary, "AICc"))
        Assert.IsNull(Field(summary, "Likelihood-ratio p-value"))
        Assert.IsTrue(result.Tables.Any(Function(table) table.Id = Prefix & "iterations"))
    End Sub

    <TestMethod>
    Public Sub SelectionRefitsDispersionAtEachCandidate()
        Dim input = RequirePrepared(Anchor())
        Dim options = DirectCast(New NegativeBinomial2AnalysisOptions().WithSelection(New StepwiseOptions(
            StepwiseDirection.Forward, StepwiseCriterion.CustomPenalty, penalty:=0.01R)), NegativeBinomial2AnalysisOptions)
        Dim fit = NegativeBinomial2ApplicationService.Run(input, options)
        Dim selection = fit.Input.Model.Selection.Result
        Assert.AreEqual(2, selection.Path(0).Fit.ParameterCount)
        Assert.AreEqual(3, selection.Path.Last().Fit.ParameterCount)
        Assert.AreEqual(1.118094269878008R, fit.EstimatedDispersion.Value, 5.0E-8R)
        Assert.AreEqual(-22.0445708565024R, selection.Path.Last().Fit.LogLikelihood, 5.0E-8R)
        Dim aic = DirectCast(options.WithSelection(New StepwiseOptions(StepwiseDirection.Forward)), NegativeBinomial2AnalysisOptions)
        Dim aicFit = NegativeBinomial2ApplicationService.Run(input, aic)
        Assert.AreEqual(0, aicFit.Input.Model.Selection.Result.Path.Last().Terms.Count)
        Assert.AreEqual(2, aicFit.Input.Model.Selection.Result.Path.Last().Fit.ParameterCount)
    End Sub

    <TestMethod>
    Public Sub SW10PreflightsTheActualNoInterceptStartAndFrozenFactorCoding()
        Dim source(4, 4) As Object
        Dim counts = {1, 2, 4, 8}
        source(0, 0) = "Y"
        For col As Integer = 1 To 4
            source(0, col) = "X" & col
            For row As Integer = 1 To 4
                source(row, 0) = counts(row - 1)
                source(row, col) = If(row = col, 2, 1)
            Next
        Next
        Dim config As New SpreadsheetModelParseOptions With {.IncludeIntercept = False, .SelectionScope = True}
        Dim prepared = NegativeBinomial2ApplicationService.Prepare(BlockedSubjectPreparationTests.Range(source, 10, 2), config)
        Assert.IsTrue(prepared.Success)
        Dim progress = 0
        Dim full = DirectCast(New NegativeBinomial2AnalysisOptions().WithSelection(New StepwiseOptions(StepwiseDirection.Backward,
            forced:={"V2"}), Sub(value) progress = value), NegativeBinomial2AnalysisOptions)
        Dim refusal = NegativeBinomial2ApplicationService.Validate(prepared.Data, full)
        Assert.AreEqual("regression.dimensions", refusal.Issues.Single().Code)
        Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() NegativeBinomial2ApplicationService.Run(prepared.Data, full))
        Assert.AreEqual(0, progress)
        Dim reduced = DirectCast(full.WithSelection(New StepwiseOptions(StepwiseDirection.Backward,
            forced:={"V2"}, start:={"V2"})), NegativeBinomial2AnalysisOptions)
        Assert.IsTrue(NegativeBinomial2ApplicationService.Validate(prepared.Data, reduced).IsValid)

        Dim factor As Object(,) = {{"Y", "Group", "Z"}, {1, "a", 0}, {2, "a", 1}, {4, "b", 0}, {8, "c", 1}}
        config.CategoricalColumnIndices = {1}
        config.FormulaText = "factor(A, ref=1) + B"
        Dim factors = NegativeBinomial2ApplicationService.Prepare(BlockedSubjectPreparationTests.Range(factor, 10, 2), config)
        Assert.IsTrue(factors.Success, String.Join("; ", factors.Validation.Issues.Select(Function(issue) issue.Message)))
        Dim factorId = BESHStatNG.Core.RegressionDesignCore.MakeCategoricalEffectKey("V2")
        Dim factorFull = DirectCast(full.WithSelection(New StepwiseOptions(StepwiseDirection.Backward,
            forced:={factorId})), NegativeBinomial2AnalysisOptions)
        Assert.AreEqual("regression.dimensions", NegativeBinomial2ApplicationService.Validate(factors.Data, factorFull).Issues.Single().Code)
        Dim factorStart = DirectCast(full.WithSelection(New StepwiseOptions(StepwiseDirection.Backward,
            forced:={factorId}, start:={factorId})), NegativeBinomial2AnalysisOptions)
        Assert.IsTrue(NegativeBinomial2ApplicationService.Validate(factors.Data, factorStart).IsValid)
    End Sub

    <TestMethod>
    Public Sub SW10FullWidthNeighborCannotPublishAReducedStartAsWinner()
        Dim source As Object(,) = {{"Y", "A", "B", "C", "D"}, {0, 1, 0, 0, 0},
                                   {100, 1, 0, 0, 1}, {1, 0, 1, 0, 0}, {2, 0, 0, 1, 0}}
        Dim config As New SpreadsheetModelParseOptions With {.IncludeIntercept = False, .SelectionScope = True}
        Dim prepared = NegativeBinomial2ApplicationService.Prepare(BlockedSubjectPreparationTests.Range(source, 10, 2), config)
        Assert.IsTrue(prepared.Success)
        Dim protectedStart = {"V2", "V3", "V4"}
        Dim ordinary = DirectCast(New NegativeBinomial2AnalysisOptions().WithSelection(New StepwiseOptions(
            StepwiseDirection.Backward, forced:=protectedStart)), NegativeBinomial2AnalysisOptions)
        Dim startOnly = DirectCast(ordinary.WithSelection(New StepwiseOptions(StepwiseDirection.Backward,
            forced:=protectedStart, start:=protectedStart)), NegativeBinomial2AnalysisOptions)
        Dim accepted = NegativeBinomial2ApplicationService.Run(prepared.Data, startOnly)
        Assert.IsTrue(accepted.Input.Model.Selection.Result.Complete)
        Assert.AreEqual(3, accepted.Input.Model.DesignColumnCount)
        Dim forward = DirectCast(ordinary.WithSelection(New StepwiseOptions(StepwiseDirection.Forward,
            forced:=protectedStart, start:=protectedStart)), NegativeBinomial2AnalysisOptions)
        Dim failure = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() NegativeBinomial2ApplicationService.Run(prepared.Data, forward))
        StringAssert.Contains(failure.Report.Issues.Single().Message, "IncompleteNeighborhood")
        StringAssert.Contains(failure.Report.Issues.Single().Message, "more rows than parameters")
    End Sub

    <TestMethod>
    Public Sub WeightedOffsetFitPreservesRolesAndWithholdsSamplingClaims()
        Dim offsets = {-0.2R, 0.05R, 0.14R, 0.2R, -0.08R, 0.25R, -0.15R, 0.1R, 0R, 0.07R}
        Dim weights = {0.5R, 1.75R, 0.8R, 1.2R, 1.5R, 1.1R, 0.6R, 1.35R, 0.9R, 1.7R}
        Dim source = Anchor(offsets, weights)
        Dim input = RequirePrepared(source, offsetColumn:=2, weightColumn:=3)
        CollectionAssert.AreEqual(offsets, input.Offsets)
        CollectionAssert.AreEqual(weights, input.Weights)
        Dim result = NegativeBinomial2ApplicationService.Run(input, New NegativeBinomial2AnalysisOptions(covariance:=True))
        Assert.AreEqual(RegressionConvergence.Converged, result.Status, result.WriteBlockReason)
        Assert.IsNull(result.WriteBlockReason)
        Assert.AreEqual(1.15166060672817R, result.EstimatedDispersion.Value, 0.00000005R)
        Assert.AreEqual(-26.9246368148748R, result.LogLikelihood.Value, 0.00000005R)
        Assert.AreEqual(0.833322932128111R, result.Coefficients(0), 0.00000005R)
        Assert.AreEqual(0.66162890266388R, result.Coefficients(1), 0.00000005R)
        For i As Integer = 0 To offsets.Length - 1
            Assert.AreEqual(result.Coefficients(0) + If(i < 5, 0.0R, result.Coefficients(1)) + offsets(i),
                            result.LinearPredictor(i), 0.00000005R)
        Next
        Assert.IsTrue(result.Warnings.Any(Function(w) w.Code = "negative-binomial-2.prior-weight-summary"))
        Assert.IsNull(Field(Table(result, Prefix & "fit"), "AIC"))
        Assert.IsNull(Table(result, Prefix & "coefficients")(1, 4))
        Assert.IsNull(Table(result, Prefix & "covariance")(3, 3))
    End Sub

    <TestMethod>
    Public Sub TrainingCodingAndPredictionRetainFactorAndOmissionIdentity()
        Dim source = Anchor(factor:=True)
        source.Rows.Insert(4, New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.BlankCell(), SpreadsheetCellValue.TextCell("B")})
        source.RowCount += 1
        Dim config = Configuration()
        config.CategoricalColumnIndices = {1}
        config.FormulaText = "factor('group')"
        Dim input = RequirePrepared(source, config)
        Assert.AreEqual(14, input.Omissions.Single().Row.WorksheetRow)
        Assert.AreEqual(5, input.Omissions.Single().Row.SelectedRow)
        Dim valid As New RegressionPredictionRequest(BlockedSubjectPreparationTests.Range(New Object(,) {{"group"}, {"B"}, {"A"}}, 47, 2))
        Dim invalid As New RegressionPredictionRequest(BlockedSubjectPreparationTests.Range(New Object(,) {{"group"}, {"unseen"}}, 47, 2))
        Dim options = New NegativeBinomial2AnalysisOptions(residuals:=True)
        Dim request = DirectCast(options.WithPrediction(valid), NegativeBinomial2AnalysisOptions)
        Dim result = NegativeBinomial2ApplicationService.Run(input, request)
        Assert.IsNull(result.WriteBlockReason)
        Dim predictions = Table(result, "table-regression-new-predictions")
        Assert.AreEqual(48, CInt(predictions(1, 1)))
        Assert.AreEqual(4.0R, CDbl(predictions(1, 3)), 0.00000005R)
        Assert.AreEqual(2.0R, CDbl(predictions(2, 3)), 0.00000005R)
        Dim rows = Table(result, "table-regression-diagnostic-rows")
        Assert.AreEqual(15, CInt(rows(4, 0)))
        Assert.AreEqual(6, CInt(rows(4, 1)))
        Assert.AreEqual(4, CInt(rows(4, 2)))
        Dim issue = Assert.ThrowsException(Of SpreadsheetInputValidationException)(
            Sub() NegativeBinomial2ApplicationService.Run(input, DirectCast(options.WithPrediction(invalid), NegativeBinomial2AnalysisOptions)))
        Assert.AreEqual("regression.prediction.level", issue.Report.Issues.First().Code)
    End Sub

    <TestMethod>
    Public Sub BoundsApplyToRetainedPhysicalRowsCountsAndExpandedParameters()
        AssertAdmitted(CountOnly(Enumerable.Repeat(1.0R, 1024).ToArray()))
        AssertRejected(CountOnly(Enumerable.Repeat(1.0R, 1025).ToArray()))
        AssertAdmitted(CountOnly({1.0R, 0.0R}))
        AssertRejected(CountOnly({1.0R}))
        AssertAdmitted(CountOnly(Enumerable.Repeat(4096.0R, 16).ToArray()))
        AssertRejected(CountOnly(Enumerable.Repeat(4096.0R, 16).Concat({1.0R}).ToArray()))
        AssertRejected(CountOnly({4097.0R, 2.0R}))
        AssertAdmitted(IndependentColumns(16, 17))
        AssertRejected(IndependentColumns(16, 16))
        AssertRejected(IndependentColumns(17, 18))
        Dim noIntercept = Configuration()
        noIntercept.IncludeIntercept = False
        Assert.IsTrue(NegativeBinomial2ApplicationService.Prepare(Anchor(), noIntercept).Success)
        Assert.IsFalse(NegativeBinomial2ApplicationService.Prepare(CountOnly({1.0R, 0.0R}), noIntercept).Success)
    End Sub

    <TestMethod>
    Public Sub PrefitRefusalRetainsFieldAndRowIdentities()
        For Each count In {-1.0R, 1.5R, Double.PositiveInfinity, Double.NaN, 4097.0R}
            Dim source = Anchor()
            source.Rows(3)(0) = SpreadsheetCellValue.NumberCell(count)
            Dim parsed = NegativeBinomial2ApplicationService.Prepare(source, Configuration())
            Assert.IsFalse(parsed.Success)
            Assert.IsTrue(parsed.Validation.Issues.Any(Function(issue) issue.FieldPath = "response" AndAlso issue.SelectedRow = 4 AndAlso issue.WorksheetRow = 13))
        Next
        AssertRejected(CountOnly({0.0R, 0.0R}))
        Dim invalidRole = NegativeBinomial2ApplicationService.Prepare(Anchor(), Configuration(), weightColumn:=7)
        Assert.IsFalse(invalidRole.Success)
        Dim zero = Enumerable.Repeat(0.0R, Counts.Length).ToArray()
        Assert.IsFalse(NegativeBinomial2ApplicationService.Prepare(Anchor(zero, zero), Configuration(), 3, 2).Success)
        Dim outOfBoundsZeroWeight = Anchor(zero, Enumerable.Repeat(1.0R, Counts.Length).ToArray())
        outOfBoundsZeroWeight.Rows(1)(0).NumberValue = 4097.0R
        outOfBoundsZeroWeight.Rows(1)(3).NumberValue = 0.0R
        Assert.IsFalse(NegativeBinomial2ApplicationService.Prepare(outOfBoundsZeroWeight, Configuration(), 3, 2).Success)
        Dim duplicate = Anchor()
        duplicate.Rows(0)(1).TextValue = "counts"
        AssertRejected(duplicate)
        Dim singular = Anchor()
        For i As Integer = 1 To Counts.Length
            singular.Rows(i)(1).NumberValue = 1.0R
        Next
        AssertRejected(singular)
    End Sub

    <TestMethod>
    Public Sub FitControlsAndStartsAreValidatedBeforeRun()
        Dim input = RequirePrepared(Anchor())
        Assert.IsTrue(NegativeBinomial2ApplicationService.Validate(input, New NegativeBinomial2AnalysisOptions(maximumIterations:=8)).IsValid)
        For Each options In {
            New NegativeBinomial2AnalysisOptions(maximumIterations:=7),
            New NegativeBinomial2AnalysisOptions(epsilon:=0.0R),
            New NegativeBinomial2AnalysisOptions(alpha:=Double.NaN),
            New NegativeBinomial2AnalysisOptions(initialValues:={0.0R}),
            New NegativeBinomial2AnalysisOptions(initialValues:={0.0R, Double.PositiveInfinity}),
            New NegativeBinomial2AnalysisOptions(family:=RegressionFamily.Poisson),
            New NegativeBinomial2AnalysisOptions(link:=RegressionLink.Identity),
            New NegativeBinomial2AnalysisOptions(link:=CType(Integer.MaxValue, RegressionLink))
        }
            Assert.IsFalse(NegativeBinomial2ApplicationService.Validate(input, options).IsValid)
            Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() NegativeBinomial2ApplicationService.Run(input, options))
        Next
        Using cancelled As New CancellationTokenSource
            cancelled.Cancel()
            Assert.ThrowsException(Of OperationCanceledException)(
                Sub() NegativeBinomial2ApplicationService.Run(input, New NegativeBinomial2AnalysisOptions(), cancelled.Token))
        End Using
    End Sub

    <TestMethod>
    Public Sub BoundaryAndZeroCountFaceStayDistinctFromAvailableDispersion()
        Dim boundary = NegativeBinomial2ApplicationService.Run(RequirePrepared(CountOnly({0.0R, 1.0R, 0.0R, 1.0R})),
                                                               New NegativeBinomial2AnalysisOptions())
        Assert.AreEqual(RegressionConvergence.NotConverged, boundary.Status)
        Assert.IsFalse(boundary.EstimatedDispersion.HasValue)
        Assert.IsNotNull(boundary.WriteBlockReason)
        Assert.IsTrue(boundary.Warnings.Any(Function(w) w.Code = "negative-binomial-2.poisson-boundary"))
        Dim separated = Anchor()
        For i As Integer = 6 To 10
            separated.Rows(i)(0).NumberValue = 0.0R
        Next
        separated.Rows(5)(0).NumberValue = 15.0R
        Dim failed = NegativeBinomial2ApplicationService.Prepare(separated, Configuration())
        Assert.IsFalse(failed.Success)
        Dim issue = failed.Validation.Issues.First(Function(fault) fault.Code = "negative-binomial-2.zero-count-direction")
        Assert.AreEqual(20, issue.WorksheetRow)
        For i As Integer = 1 To 10
            separated.Rows(i)(1).NumberValue = 1.0R - separated.Rows(i)(1).NumberValue
        Next
        Assert.IsTrue(NegativeBinomial2ApplicationService.Prepare(separated, Configuration()).Validation.Issues.
            Any(Function(fault) fault.Code = "negative-binomial-2.zero-count-direction"))
    End Sub

    <TestMethod>
    Public Sub ExactFitLeverageOneKeepsStandardizedDiagnosticsBlank()
        Dim source = Anchor()
        For i As Integer = 1 To 9
            source.Rows(i)(1).NumberValue = 0.0R
        Next
        Dim result = NegativeBinomial2ApplicationService.Run(RequirePrepared(source), New NegativeBinomial2AnalysisOptions(residuals:=True))
        Assert.AreEqual(RegressionConvergence.Converged, result.Status, result.WriteBlockReason)
        Dim rows = Table(result, "table-regression-diagnostic-rows")
        Dim leverage = Enumerable.Range(0, rows.GetLength(1)).First(Function(i) CStr(rows(0, i)).StartsWith("Leverage", StringComparison.Ordinal))
        Assert.AreEqual(1.0R, CDbl(rows(10, leverage)), 0.000000000001R)
        Assert.IsNull(rows(10, leverage + 1))
        Assert.IsNull(rows(10, leverage + 2))
        Assert.IsTrue(result.Warnings.Any(Function(w) w.Code = "negative-binomial-2.diagnostics-unavailable"))
    End Sub

    Private Shared Function Configuration() As SpreadsheetModelParseOptions
        Return New SpreadsheetModelParseOptions With {.Header = SpreadsheetHeaderMode.Required, .Missing = SpreadsheetIncompleteObservationPolicy.Skip}
    End Function

    Private Shared Function RequirePrepared(source As SpreadsheetRangeData, Optional config As SpreadsheetModelParseOptions = Nothing,
                                            Optional weightColumn As Integer = -1, Optional offsetColumn As Integer = -1) As PreparedNegativeBinomial2Input
        Dim parsed = NegativeBinomial2ApplicationService.Prepare(source, If(config, Configuration()), weightColumn, offsetColumn)
        Assert.IsTrue(parsed.Success, String.Join(Environment.NewLine, parsed.Validation.Issues.Select(Function(issue) issue.Message)))
        Return parsed.Data
    End Function

    Private Shared Sub AssertAdmitted(source As SpreadsheetRangeData)
        RequirePrepared(source)
    End Sub

    Private Shared Sub AssertRejected(source As SpreadsheetRangeData)
        Assert.IsFalse(NegativeBinomial2ApplicationService.Prepare(source, Configuration()).Success)
    End Sub

    Private Shared Function CountOnly(y As Double()) As SpreadsheetRangeData
        Dim values(y.Length, 0) As Object
        values(0, 0) = "counts"
        For i As Integer = 0 To y.Length - 1
            values(i + 1, 0) = y(i)
        Next
        Return BlockedSubjectPreparationTests.Range(values, 10, 2)
    End Function

    Private Shared Function Anchor(Optional offsets As Double() = Nothing, Optional weights As Double() = Nothing,
                                   Optional factor As Boolean = False) As SpreadsheetRangeData
        Dim values(Counts.Length, If(offsets Is Nothing, 1, 3)) As Object
        values(0, 0) = "counts" : values(0, 1) = "group"
        If offsets IsNot Nothing Then
            values(0, 2) = "log_offset" : values(0, 3) = "prior_weight"
        End If
        For i As Integer = 0 To Counts.Length - 1
            values(i + 1, 0) = Counts(i)
            values(i + 1, 1) = If(factor, CObj(If(i < 5, "A", "B")), If(i < 5, 0.0R, 1.0R))
            If offsets IsNot Nothing Then
                values(i + 1, 2) = offsets(i)
                values(i + 1, 3) = weights(i)
            End If
        Next
        Return BlockedSubjectPreparationTests.Range(values, 10, 2)
    End Function

    Private Shared Function IndependentColumns(parameters As Integer, rows As Integer) As SpreadsheetRangeData
        Dim values(rows, parameters - 1) As Object
        values(0, 0) = "counts"
        For col As Integer = 1 To parameters - 1
            values(0, col) = "x" & col.ToString(Globalization.CultureInfo.InvariantCulture)
        Next
        For row As Integer = 1 To rows
            values(row, 0) = CDbl(row)
            For col As Integer = 1 To parameters - 1
                values(row, col) = If(row = col, 1.0R, 0.0R)
            Next
        Next
        Return BlockedSubjectPreparationTests.Range(values, 10, 2)
    End Function

    Private Shared Function Table(result As NegativeBinomial2Result, id As String) As Object(,)
        Return result.Tables.Single(Function(item) item.Id = id).Model.Values
    End Function

    Private Shared Function Field(values As Object(,), label As String) As Object
        Dim row = Enumerable.Range(1, values.GetLength(0) - 1).Single(Function(i) CStr(values(i, 0)) = label)
        Return values(row, 1)
    End Function
End Class
