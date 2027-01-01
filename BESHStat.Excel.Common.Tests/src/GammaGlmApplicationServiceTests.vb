Option Strict On

Imports System
Imports System.Linq
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Core.regression
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class GammaGlmApplicationServiceTests
    Private Const Prefix As String = "table-gamma-glm-"

    <DataRow(RegressionLink.Inverse)>
    <DataRow(RegressionLink.Log)>
    <TestMethod>
    Public Sub HandLinksShareMeansButHaveTheirOwnCovarianceAndPredictions(link As RegressionLink)
        Dim input = Prepare(HandRange(), New SpreadsheetModelParseOptions With {.ResponseColumnIndex = 1})
        Dim newData = New RegressionPredictionRequest(Range(New Object(,) {{"X"}, {0.5R}, {3.0R}}, 50))
        Dim options = DirectCast(New GammaGlmAnalysisOptions(covariance:=True, residuals:=True, iterationDetails:=True,
            link:=link).WithPrediction(newData), GammaGlmAnalysisOptions)
        Assert.IsTrue(GammaGlmApplicationService.Validate(input, options).IsValid)
        Dim fit = Run(input, options)
        Dim inverse = link = RegressionLink.Inverse
        Assert.AreEqual(If(inverse, 0.5R, Math.Log(2.0R)), fit.Coefficients(0), 0.000001R)
        Assert.AreEqual(If(inverse, -0.25R, Math.Log(2.0R)), fit.Coefficients(1), 0.000001R)
        Assert.AreEqual(4, fit.ResidualDegreesOfFreedom)
        Assert.AreEqual(0.25R, fit.InferenceScale.Value, 0.000001R)
        Dim summary = Table(fit, "fit")
        Near(1.0R, Field(summary, "Pearson residual sum of squares (unweighted)"))
        Near(4.0R * Math.Log(4.0R / 3.0R), Field(summary, "Residual deviance (unweighted row sum)"))
        Near(Math.Log(4.0R / 3.0R), Field(summary, "Residual deviance / residual df (descriptive)"))
        Assert.IsTrue(CDbl(Field(summary, "Scaled deviance reduction (chi-square reference)")) > 0.0R)
        Dim covariance = Table(fit, "covariance")
        Near(If(inverse, 1.0R / 48, 1.0R / 12), covariance(1, 1))
        Near(If(inverse, -1.0R / 48, -1.0R / 12), covariance(1, 2))
        Near(If(inverse, 5.0R / 192, 1.0R / 6), covariance(2, 2))
        Dim diagnostics = Artifact(fit, "table-regression-diagnostic-rows")
        Dim expected = {-0.5R, 0.0R, 0.5R, -0.5R, 0.0R, 0.5R}
        For row As Integer = 0 To expected.Length - 1
            Assert.AreEqual(If(row < 3, 2.0R, 4.0R), fit.Fitted(row), 0.000001R)
            Near(expected(row), diagnostics(row + 1, Column(diagnostics, "Pearson residual (unweighted)")))
        Next
        Near(0.0R, diagnostics(2, Column(diagnostics, "Signed deviance residual (unweighted)")))
        Near(0.0R, diagnostics(5, Column(diagnostics, "Signed deviance residual (unweighted)")))
        Dim predictions = Artifact(fit, "table-regression-new-predictions")
        Near(If(inverse, 8.0R / 3.0R, Math.Sqrt(8.0R)), predictions(1, 3))
        Assert.AreEqual(52, CInt(predictions(2, 1)))
        If inverse Then
            Assert.IsNull(predictions(2, 3))
            Near(-0.25R, predictions(2, 4))
            Assert.IsTrue(fit.Warnings.Any(Function(w) w.Code = "regression.prediction.fields-unavailable"))
            Assert.IsFalse(fit.Tables.Any(Function(table) table.Id = Prefix & "mean-ratios"))
        Else
            Near(16.0R, predictions(2, 3), 0.000005R)
            Near(2.0R, Table(fit, "mean-ratios")(1, 1))
        End If
        Assert.IsTrue(Table(fit, "iterations").GetLength(0) > 1)
    End Sub

    <DataTestMethod>
    <DataRow(1.0R)>
    <DataRow(1.0E12R)>
    Public Sub SW7ScaledInverseForecastUsesTheNewRowsActualOffset(scale As Double)
        Dim offsets = {-0.04R, -0.01R, 0.01R, 0.04R}
        Dim differences = {-0.02R, 0.01R, 0.02R, -0.01R}
        Dim training(8, 2) As Object
        training(0, 0) = "Y" : training(0, 1) = "X" : training(0, 2) = "Offset"
        For row As Integer = 0 To 7
            Dim x = If(row < 4, -1.0R, 1.0R), offset = offsets(row Mod 4)
            training(row + 1, 0) = scale * (1.0R / (0.85R - 0.10R * x + offset) + differences(row Mod 4))
            training(row + 1, 1) = x
            training(row + 1, 2) = offset / scale
        Next
        Dim forecast = New RegressionPredictionRequest(Range(New Object(,) {{"X", "Offset"}, {0.5R, 0.03R / scale}}, 50))
        Dim input = Prepare(Range(training), New SpreadsheetModelParseOptions With {.SelectionScope = True}, offsetColumn:=2)
        Dim options = DirectCast(New GammaGlmAnalysisOptions(covariance:=True, residuals:=True, link:=RegressionLink.Inverse).
            WithPrediction(forecast).WithSelection(New StepwiseOptions(StepwiseDirection.Forward)), GammaGlmAnalysisOptions)
        Dim selected = Run(input, options)
        Assert.AreEqual("1 + X", selected.Input.Model.NormalizedFormula)
        Assert.AreEqual(0.85R, selected.Coefficients(0) * scale, 1.0E-8R)
        Assert.AreEqual(-0.10R, selected.Coefficients(1) * scale, 1.0E-8R)
        Dim predictions = Artifact(selected, "table-regression-new-predictions")
        Assert.AreEqual(1.0R / 0.83R, CDbl(predictions(1, 3)) / scale, 1.0E-8R)
        Assert.AreEqual(51, CInt(predictions(1, 1)))
        Dim ordinary = Run(Prepare(Range(training), New SpreadsheetModelParseOptions(), offsetColumn:=2),
            DirectCast(options.WithSelection(Nothing), GammaGlmAnalysisOptions))
        CollectionAssert.AreEqual(ordinary.Fitted.ToArray(), selected.Fitted.ToArray())
        Assert.AreEqual(CDbl(Artifact(ordinary, "table-regression-new-predictions")(1, 3)), CDbl(predictions(1, 3)))
    End Sub

    <TestMethod>
    Public Sub PriorWeightedHandFitKeepsBothDispersionConventions()
        Dim source = Range(New Object(,) {{"Y", "Prior"}, {1.0R, 2.0R}, {2.0R, 1.0R}, {4.0R, 1.0R}})
        Dim input = Prepare(source, New SpreadsheetModelParseOptions With {.PredictorColumnIndices = Array.Empty(Of Integer)()},
                            weightColumn:=1)
        Dim fit = Run(input, New GammaGlmAnalysisOptions(link:=RegressionLink.Log, covariance:=True, residuals:=True))
        Assert.AreEqual(2, fit.ResidualDegreesOfFreedom)
        Near(2.0R, fit.Fitted(0))
        Near(0.75R, fit.InferenceScale.Value)
        Near(0.625R, fit.ReportingScale.Value)
        Dim summary = Table(fit, "fit")
        Near(1.5R, Field(summary, "Pearson residual sum of squares (prior-weighted)"))
        Near(1.25R, Field(summary, "Pearson residual sum of squares (unweighted)"))
        Near(3.0R / 16.0R, Table(fit, "covariance")(1, 1))
        Assert.IsNull(Field(summary, "Native AIC (fixed dispersion 1)"))
        Assert.IsNull(Field(summary, "Scaled deviance reduction (chi-square reference)"))
        Assert.IsFalse(Enumerable.Range(0, Artifact(fit, "table-regression-diagnostic-rows").GetLength(1)).Any(
                       Function(col) Object.Equals(Artifact(fit, "table-regression-diagnostic-rows")(0, col), "Cook distance")))
    End Sub

    <TestMethod>
    Public Sub NoInterceptLogWithVaryingOffsetsHasAnEvaluableFixedNull()
        Dim twice = Math.Log(2.0R)
        Dim source = Range(New Object(,) {{"Y", "X", "Offset"}, {1, 1, 0.0R}, {4, 1, twice},
            {3, 1, 0.0R}, {8, 1, twice}})
        Dim input = Prepare(source, New SpreadsheetModelParseOptions With {.IncludeIntercept = False}, offsetColumn:=2)
        Dim fit = Run(input, New GammaGlmAnalysisOptions(link:=RegressionLink.Log, epsilon:=1.0E-10R))
        Dim summary = Table(fit, "fit")
        Near(Math.Log(2.5R), fit.Coefficients(0))
        Near(2.0R * (6.0R - Math.Log(24.0R)), Field(summary, "Null deviance (unweighted row sum)"))
        Near(2.0R * Math.Log(2.5R ^ 4 / 24.0R), Field(summary, "Residual deviance (unweighted row sum)"))
        Near((12.0R - 8.0R * Math.Log(2.5R)) / (4.0R / 15.0R),
             Field(summary, "Scaled deviance reduction (chi-square reference)"))
        Dim testRow = Enumerable.Range(0, summary.GetLength(0)).Single(
            Function(row) Object.Equals(summary(row, 0), "Scaled deviance reduction (chi-square reference)"))
        Assert.AreEqual(1, CInt(summary(testRow, 2)))
        Assert.IsTrue(TypeOf summary(testRow, 3) Is Double AndAlso CDbl(summary(testRow, 3)) > 0.0R AndAlso
            CDbl(summary(testRow, 3)) < 0.001R)
        Assert.IsFalse(fit.Warnings.Any(Function(warning) warning.Code = "gamma-glm.null-unavailable"))
    End Sub

    <TestMethod>
    Public Sub FactorReferencePriorOffsetsAndExcludedRowsCarryThroughPrediction()
        Dim twice = Math.Log(2.0R)
        Dim source = Range(New Object(,) {{"Y", "Group", "Prior", "Offset"},
                        {1, "A", 2, 0.0R}, {4, "A", 1, twice}, {6, "A", 1, twice},
                        {2, "B", 1, 0.0R}, {8, "B", 2, twice}, {6, "B", 1, twice},
                        {99, "A", 0, 0.0R}, {12, "B", 2, Nothing}})
        Dim input = Prepare(source, New SpreadsheetModelParseOptions With {
            .FormulaText = "factor('Group', ref=2)", .Missing = SpreadsheetIncompleteObservationPolicy.Skip
        }, weightColumn:=2, offsetColumn:=3)
        Assert.AreEqual("B", input.Factors.Single().Reference.Value.DisplayText)
        Assert.AreEqual(18, input.Omissions.Single().Row.WorksheetRow)
        Dim prediction = New RegressionPredictionRequest(Range(New Object(,) {{"Group", "Offset"}, {"A", twice}}, 70))
        Dim options = DirectCast(New GammaGlmAnalysisOptions(alpha:=0.1R, link:=RegressionLink.Log,
            epsilon:=1.0E-10R, residuals:=True).WithPrediction(prediction), GammaGlmAnalysisOptions)
        Dim fit = Run(input, options)
        Assert.AreEqual(5, fit.ResidualDegreesOfFreedom)
        Near(1.75R, fit.Fitted(0))
        Near(3.25R, fit.Fitted(3))
        Near(1.75R, fit.Fitted(6))
        Assert.AreEqual("90% CI lower", CStr(Table(fit, "coefficients")(0, 5)))
        Dim diagnostics = Artifact(fit, "table-regression-diagnostic-rows")
        Assert.AreEqual(17, CInt(diagnostics(7, 0)))
        Near(0.0R, diagnostics(7, Column(diagnostics, "Leverage")))
        Near(3.5R, Artifact(fit, "table-regression-new-predictions")(1, 3))
        Assert.AreEqual("regression.prediction.level", GammaGlmApplicationService.Validate(input,
            DirectCast(options.WithPrediction(New RegressionPredictionRequest(Range(
                New Object(,) {{"Group", "Offset"}, {"C", 0.0R}}))), GammaGlmAnalysisOptions)).Issues.Single().Code)
    End Sub

    <DataRow(0.0R)>
    <DataRow(-1.0R)>
    <TestMethod>
    Public Sub InvalidResponseStaysAWorksheetDomainFaultWithMissingOffset(response As Double)
        Dim source = Range(New Object(,) {{"Y", "X", "Offset"}, {1, 0, 0}, {2, 0, 0},
            {response, 1, Nothing}, {3, 1, 0}, {4, 1, 0}})
        Dim parsed = GammaGlmApplicationService.Prepare(source, New SpreadsheetModelParseOptions With {
            .Missing = SpreadsheetIncompleteObservationPolicy.Skip}, offsetColumn:=2)
        Assert.IsFalse(parsed.Success)
        Dim fault = parsed.Validation.Issues.Single(Function(issue) issue.Code = "regression.value.domain")
        Assert.AreEqual("primary.response", fault.FieldPath)
        Assert.AreEqual(13, fault.WorksheetRow)
        Assert.AreEqual(4, fault.WorksheetColumn)
    End Sub

    <TestMethod>
    Public Sub ForgedLinkInvalidStartsAndRankDeficiencyRefuseBeforeRun()
        Dim input = Prepare(HandRange(), New SpreadsheetModelParseOptions With {.ResponseColumnIndex = 1})
        Assert.AreEqual("options.link", GammaGlmApplicationService.Validate(input,
            New GammaGlmAnalysisOptions(link:=RegressionLink.Power)).Issues.Single().FieldPath)
        Dim fault = GammaGlmApplicationService.Validate(input, New GammaGlmAnalysisOptions(
            initialValues:={-1.0R, 0.0R})).Issues.Single()
        Assert.AreEqual("gamma-glm.start-domain", fault.Code)
        Assert.AreEqual(11, fault.WorksheetRow)
        Dim singular = GammaGlmApplicationService.Prepare(Range(New Object(,) {{"Y", "X", "Duplicate"},
            {1, 0, 0}, {2, 1, 2}, {3, 2, 4}, {4, 3, 6}, {5, 4, 8}}), New SpreadsheetModelParseOptions())
        Assert.AreEqual("model.rank-deficient", singular.Validation.Issues.Single().Code)
        Dim weights = GammaGlmApplicationService.Prepare(Range(New Object(,) {{"Y", "X", "Prior"},
            {1, 0, 1}, {2, 0, 1}, {3, 1, -1}, {4, 1, 1}}), New SpreadsheetModelParseOptions(), weightColumn:=2)
        Assert.IsTrue(weights.Validation.Issues.Any(Function(issue) issue.Code = "model.weight-nonnegative" AndAlso issue.WorksheetRow = 13))
    End Sub

    <TestMethod>
    Public Sub StableAdjacentRespondersAndConstantResponseKeepUsefulValues()
        Dim above = BitConverter.Int64BitsToDouble(BitConverter.DoubleToInt64Bits(3.0R) + 1)
        Dim below = BitConverter.Int64BitsToDouble(BitConverter.DoubleToInt64Bits(3.0R) - 1)
        For Each endpoints In {New Double() {above, below}, New Double() {3.0R, 3.0R}}
            Dim input = Prepare(Range(New Object(,) {{"Y"}, {3.0R}, {3.0R}, {endpoints(0)}, {endpoints(1)}, {3.0R}}),
                                New SpreadsheetModelParseOptions())
            Dim fit = Run(input, New GammaGlmAnalysisOptions(link:=RegressionLink.Log, residuals:=True))
            Near(3.0R, fit.Fitted(0))
            Assert.IsNull(Table(fit, "coefficients")(1, 2))
            Assert.IsTrue(fit.Warnings.Any(Function(warning) warning.Code = "gamma-glm.inference-unavailable"))
            Dim diagnostics = Artifact(fit, "table-regression-diagnostic-rows")
            Dim devColumn = Column(diagnostics, "Signed deviance residual (unweighted)")
            For i As Integer = 0 To fit.Fitted.Count - 1
                Dim relative = (input.Model.Response(i) - fit.Fitted(i)) / fit.Fitted(i)
                Near(relative, diagnostics(i + 1, devColumn), 1.0E-30R)
            Next
        Next
    End Sub

    <TestMethod>
    Public Sub ExhaustedIterationsDoNotOfferAWriteableFit()
        Dim input = Prepare(HandRange(), New SpreadsheetModelParseOptions With {.ResponseColumnIndex = 1})
        Dim fit = GammaGlmApplicationService.Run(input, New GammaGlmAnalysisOptions(maximumIterations:=1, epsilon:=1.0E-14R))
        Assert.AreEqual(RegressionConvergence.NotConverged, fit.Status)
        Assert.IsNotNull(fit.WriteBlockReason)
        Assert.AreEqual(0, fit.Fitted.Count)
    End Sub

    Private Shared Function HandRange() As SpreadsheetRangeData
        Return Range(New Object(,) {{"X", "Y"}, {0, 1}, {0, 2}, {0, 3}, {1, 2}, {1, 4}, {1, 6}})
    End Function

    Private Shared Function Range(values As Object(,), Optional startRow As Integer = 10) As SpreadsheetRangeData
        Return BlockedSubjectPreparationTests.Range(values, startRow, 4)
    End Function

    Private Shared Function Prepare(source As SpreadsheetRangeData, model As SpreadsheetModelParseOptions,
                                    Optional weightColumn As Integer = -1, Optional offsetColumn As Integer = -1) As PreparedGammaGlmInput
        Dim parsed = GammaGlmApplicationService.Prepare(source, model, weightColumn, offsetColumn)
        Assert.IsTrue(parsed.Success, String.Join(Environment.NewLine, parsed.Validation.Issues.Select(Function(issue) issue.Message)))
        Return parsed.Data
    End Function

    Private Shared Function Run(input As PreparedGammaGlmInput, options As GammaGlmAnalysisOptions) As GammaGlmResult
        Dim fit = GammaGlmApplicationService.Run(input, options)
        Assert.IsNull(fit.WriteBlockReason, fit.WriteBlockReason)
        Assert.AreEqual(RegressionConvergence.Converged, fit.Status)
        Return fit
    End Function

    Private Shared Function Table(result As GammaGlmResult, suffix As String) As Object(,)
        Return Artifact(result, Prefix & suffix)
    End Function

    Private Shared Function Artifact(result As GammaGlmResult, id As String) As Object(,)
        Return result.Tables.Single(Function(item) item.Id = id).Model.Values
    End Function

    Private Shared Function Column(values As Object(,), label As String) As Integer
        Return Enumerable.Range(0, values.GetLength(1)).Single(Function(i) Object.Equals(values(0, i), label))
    End Function

    Private Shared Function Field(values As Object(,), label As String) As Object
        Return values(Enumerable.Range(0, values.GetLength(0)).Single(Function(i) Object.Equals(values(i, 0), label)), 1)
    End Function

    Private Shared Sub Near(expected As Double, actual As Object, Optional tolerance As Double = 0.000001R)
        Assert.IsNotNull(actual)
        Assert.AreEqual(expected, CDbl(actual), tolerance)
    End Sub
End Class
