Option Strict On

Imports System
Imports System.Linq
Imports BESHStatNG.Core.regression
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class BinomialGlmApplicationServiceTests
    Private Const Prefix As String = "table-binomial-glm-"

    <TestMethod>
    Public Sub FiniteProbitTailPublishesTypedInferenceAndRetainsRows()
        Dim data(22, 1) As Object
        data(0, 0) = "Y" : data(0, 1) = "X"
        For row As Integer = 0 To 21
            data(row + 1, 0) = If((row >= 9 AndAlso row <= 10) OrElse row >= 13, 1, 0)
            data(row + 1, 1) = If(row = 0, -8, If(row < 11, -1, If(row < 21, 1, 8)))
        Next
        Dim input = BinomialGlmApplicationService.Prepare(BlockedSubjectPreparationTests.Range(data, 10, 4),
                                                          New SpreadsheetModelParseOptions With {.ResponseColumnIndex = 0})
        Assert.IsTrue(input.Success, String.Join(Environment.NewLine, input.Validation.Issues.Select(Function(issue) issue.Message)))
        Dim fit = Run(input.Data, New BinomialGlmAnalysisOptions(link:=RegressionLink.Probit,
                                                          covariance:=True, residuals:=True, classification:=True))
        Assert.AreEqual(22, fit.Fitted.Count)
        Assert.AreEqual(0.841621233666242R, fit.Coefficients(1), 1.0E-9R)
        Assert.AreEqual(8.311724861321232E-12R, fit.Fitted(0), 8.311724861321232E-18R)
        Dim coefficients = Table(fit, "coefficients")
        Assert.AreEqual(0.319481730739569R, CDbl(coefficients(2, 2)), 1.0E-9R)
        Assert.IsInstanceOfType(coefficients(2, 4), GetType(Double))
        Assert.AreEqual(11, fit.Input.Model.SourceRows.First().WorksheetRow)
        Assert.AreEqual(32, fit.Input.Model.SourceRows.Last().WorksheetRow)
    End Sub

    <TestMethod>
    Public Sub TreatmentCodingMatchesHandFitAndFullCovarianceRebasesContrast()
        Dim hand = Prepare(HandRange(), "factor('Group', ref=1)")
        Dim options As New BinomialGlmAnalysisOptions(covariance:=True, classification:=True, brier:=True,
                                                    hosmerLemeshow:=True)
        Dim fit = Run(hand, options)
        Dim reference = hand.Factors.Single().Reference
        Assert.AreEqual("A", reference.Value.DisplayText)
        Assert.AreEqual(-Math.Log(3), fit.Coefficients(0), 0.000001R)
        Assert.AreEqual(Math.Log(3), fit.Coefficients(1), 0.000001R)
        Assert.AreEqual(Math.Log(9), fit.Coefficients(2), 0.000001R)
        For i As Integer = 0 To 11
            Assert.AreEqual((i \ 4 + 1) / 4.0R, fit.Fitted(i), 0.000001R)
        Next
        Dim v = Table(fit, "covariance")
        Dim expected As Double(,) = {{4.0R, -4.0R, -4.0R}, {-4.0R, 7.0R, 4.0R}, {-4.0R, 4.0R, 8.0R}}
        For i As Integer = 0 To 2
            For j As Integer = 0 To 2
                Assert.AreEqual(expected(i, j) / 3.0R, CDbl(v(i + 1, j + 1)), 0.000001R)
            Next
        Next
        Dim variance = CDbl(v(2, 2)) + CDbl(v(3, 3)) - 2.0R * CDbl(v(2, 3))
        Assert.AreEqual(7.0R / 3.0R, variance, 0.000001R)
        Dim contrasts = Table(fit, "contrasts")
        Assert.AreEqual("Group = B versus A", CStr(contrasts(1, 0)))
        Assert.AreEqual(3.0R, CDbl(contrasts(1, 8)), 0.000001R)
        Assert.AreEqual(9.0R, CDbl(contrasts(2, 8)), 0.000001R)
        Assert.AreEqual(5.0R / 24.0R, CDbl(Field(Table(fit, "classification-brier"), "Brier score")), 0.000001R)
        Assert.IsTrue(fit.Warnings.Any(Function(w) w.Code = "binomial-glm.hosmer-lemeshow-sparse"))

        Dim rebased = Run(Prepare(HandRange(), "factor('Group', ref=2)"), options)
        Dim rebasedTable = Table(rebased, "contrasts")
        Assert.AreEqual("Group = C versus B", CStr(rebasedTable(2, 0)))
        Assert.AreEqual(Math.Sqrt(variance), CDbl(rebasedTable(2, 3)), 0.000001R)
        Assert.AreEqual(3.0R, CDbl(rebasedTable(2, 8)), 0.000001R)
        For i As Integer = 0 To fit.Fitted.Count - 1
            Assert.AreEqual(fit.Fitted(i), rebased.Fitted(i), 0.000001R)
        Next
        Dim reversed = Run(Prepare(HandRange(), "factor('Group', ref=3)"), options)
        Dim reverseTable = Table(reversed, "contrasts")
        Assert.AreEqual("Group = B versus C", CStr(reverseTable(2, 0)))
        Assert.AreEqual(1.0R / CDbl(rebasedTable(2, 8)), CDbl(reverseTable(2, 8)), 0.000001R)
        Assert.AreEqual(1.0R / CDbl(rebasedTable(2, 10)), CDbl(reverseTable(2, 9)), 0.000001R)
        Assert.AreEqual(1.0R / CDbl(rebasedTable(2, 9)), CDbl(reverseTable(2, 10)), 0.000001R)
    End Sub

    <TestMethod>
    Public Sub ReorderedTextLevelsAndNoInterceptExposeGroupOdds()
        Dim input = Prepare(HandRange({2, 0, 1}), "factor('Group')", intercept:=False)
        Assert.IsNull(input.Factors.Single().Reference)
        CollectionAssert.AreEqual({"C", "A", "B"}, input.Factors.Single().Levels.Select(Function(level) level.Value.DisplayText).ToArray())
        Dim fit = Run(input, New BinomialGlmAnalysisOptions(hosmerLemeshow:=True))
        Dim odds = Table(fit, "odds")
        Assert.AreEqual("Group = C", CStr(odds(1, 0)))
        Assert.AreEqual(3.0R, CDbl(odds(1, 5)), 0.000001R)
        Assert.AreEqual(1.0R / 3.0R, CDbl(odds(2, 5)), 0.000001R)
        Assert.AreEqual(1.0R, CDbl(odds(3, 5)), 0.000001R)
        Assert.IsFalse(fit.Tables.Any(Function(table) table.Id = Prefix & "contrasts"))
    End Sub

    <TestMethod>
    Public Sub ProbitUsesCapturedAlphaAndNewDataUsesTrainedFactorAndOffset()
        Dim source = HandRange(includeRoles:=True)
        Dim input = Prepare(source, "factor('Group', ref=1)", weightColumn:=3, offsetColumn:=2)
        Dim prediction = New RegressionPredictionRequest(BlockedSubjectPreparationTests.Range(
            New Object(,) {{"Offset", "Group"}, {0.0R, "C"}, {0.4R, "C"}, {1000.0R, "C"}}, 50, 3))
        Dim options = DirectCast(New BinomialGlmAnalysisOptions(alpha:=0.1R, link:=RegressionLink.Probit, residuals:=True,
                                                              covariance:=True, classification:=True, calibration:=True, brier:=True,
                                                              hosmerLemeshow:=True).WithPrediction(prediction), BinomialGlmAnalysisOptions)
        Assert.IsTrue(BinomialGlmApplicationService.Validate(input, options).IsValid)
        Dim fit = Run(input, options)
        Assert.IsFalse(fit.Tables.Any(Function(table) table.Id = Prefix & "odds"))
        Assert.AreEqual("90% CI lower", CStr(Table(fit, "coefficients")(0, 5)))
        Assert.AreEqual("90% link CI lower", CStr(Table(fit, "contrasts")(0, 6)))
        Assert.IsNull(Field(Table(fit, "fit"), "AIC"))
        Assert.IsNull(Field(Table(fit, "fit"), "Deviance reduction (likelihood ratio)"))
        Dim newData = fit.Tables.Single(Function(table) table.Id = "table-regression-new-predictions").Model.Values
        Assert.AreEqual("Predicted probability of event 1", CStr(newData(0, 3)))
        Assert.AreEqual(51, CInt(newData(1, 1)))
        Assert.AreEqual(fit.Coefficients(0) + fit.Coefficients(2), CDbl(newData(1, 4)), 0.000000000001R)
        Assert.AreEqual(0.4R, CDbl(newData(2, 4)) - CDbl(newData(1, 4)), 0.000000000001R)
        Assert.IsTrue(CDbl(newData(2, 3)) > CDbl(newData(1, 3)))
        Assert.IsNull(newData(3, 3))
        Assert.IsTrue(CDbl(newData(3, 4)) > 999.0R)
        Assert.IsTrue(fit.Warnings.Any(Function(w) w.Code = "binomial-glm.prediction-endpoint"))
        Dim unavailable = New RegressionPredictionRequest(BlockedSubjectPreparationTests.Range(
            New Object(,) {{"Group", "Offset"}, {"D", 0.0R}}, 70, 5))
        Dim invalid = DirectCast(options.WithPrediction(unavailable), BinomialGlmAnalysisOptions)
        Assert.AreEqual("regression.prediction.level", BinomialGlmApplicationService.Validate(input, invalid).Issues.Single().Code)
    End Sub

    <TestMethod>
    Public Sub SingleColumnSeparationAndResponseDomainStopBeforeFit()
        Dim source As Object(,) = {{"Y", "X"}, {0, 0}, {1, 0}, {0, 0}, {1, 0}, {1, 1}}
        Dim parsed = BinomialGlmApplicationService.Prepare(BlockedSubjectPreparationTests.Range(source, 10, 4),
                                                           New SpreadsheetModelParseOptions())
        Assert.AreEqual("binomial-glm.separation", parsed.Validation.Issues.Single().Code)
        source(5, 0) = 0.5R
        parsed = BinomialGlmApplicationService.Prepare(BlockedSubjectPreparationTests.Range(source, 10, 4),
                                                       New SpreadsheetModelParseOptions())
        Dim invalid = parsed.Validation.Issues.Single(Function(issue) issue.Code = "binomial-glm.response")
        Assert.AreEqual(15, invalid.WorksheetRow)
        Assert.AreEqual(4, invalid.WorksheetColumn)
        Dim hand = Prepare(HandRange(), "factor('Group')")
        Assert.IsFalse(BinomialGlmApplicationService.Validate(hand, New BinomialGlmAnalysisOptions(link:=RegressionLink.Log)).IsValid)
        Dim nonconvergence = BinomialGlmApplicationService.Run(hand, New BinomialGlmAnalysisOptions(maximumIterations:=1))
        Assert.IsNotNull(nonconvergence.WriteBlockReason)
        Assert.AreEqual(0, nonconvergence.Fitted.Count)
    End Sub

    <DataTestMethod>
    <DataRow(False)><DataRow(True)>
    Public Sub TranslatedTieAndRepresentedNarrowGapHaveDistinctDiagnostics(reverse As Boolean)
        Dim rows As Object(,) = {{"Y", "X"}, {0, 1.0R}, {0, 3.0R}, {1, 3.0R}, {1, 5.0R}}
        For Each kind In {"Quasi-complete", "Complete"}
            Dim source(4, 1) As Object
            source(0, 0) = "Y" : source(0, 1) = "X"
            For i As Integer = 1 To 4
                Dim row = If(reverse, 5 - i, i)
                source(i, 0) = rows(row, 0) : source(i, 1) = rows(row, 1)
            Next
            Dim parsed = BinomialGlmApplicationService.Prepare(BlockedSubjectPreparationTests.Range(source, 10, 4),
                                                             New SpreadsheetModelParseOptions())
            Assert.IsFalse(parsed.Success)
            Dim issue = parsed.Validation.Issues.Single()
            Assert.AreEqual("binomial-glm.separation", issue.Code)
            StringAssert.StartsWith(issue.Message, kind & " separation")
            rows(1, 1) = -1.0R : rows(2, 1) = 0.0R : rows(3, 1) = 1.0E-12R : rows(4, 1) = 1.0R
        Next
    End Sub

    <TestMethod>
    Public Sub ExactClassificationThresholdTieAndUndefinedPrecisionStayDeterministic()
        Dim outcomes = {0.0R, 0.0R, 0.0R, 1.0R, 0.0R, 0.0R, 1.0R, 1.0R, 0.0R, 1.0R, 1.0R, 1.0R}
        Dim fitted = Enumerable.Range(0, 12).Select(Function(i) (i \ 4 + 1) / 4.0R).ToArray()
        Dim summary = BinaryClassificationCore.ComputeBinarySummary(outcomes, fitted, 0.5R)
        Assert.AreEqual(5.0R, summary.TP)
        Assert.AreEqual(3.0R, summary.FP)
        Assert.AreEqual(3.0R, summary.TN)
        Assert.AreEqual(1.0R, summary.FN)
        Assert.IsTrue(Double.IsNaN(BinaryClassificationCore.ComputeBinarySummary(outcomes, fitted, 1.0R).Precision))
        Dim result = Run(Prepare(HandRange(), "factor('Group')"),
            New BinomialGlmAnalysisOptions(classification:=True, threshold:=1.0R, thresholdTable:=True))
        Assert.AreEqual("N/A", CStr(Field(Table(result, "classification-summary"), "Precision %")))
    End Sub

    <TestMethod>
    Public Sub RotatedSeparatingDirectionIsRefusedButReplicatedMixedSupportFits()
        Dim rotated As Object(,) = {{"Y", "X1", "X2"},
            {0, -2, 2}, {1, -1, 1}, {1, 1, -1}, {0, 2, -2}, {1, 0.5R, 0.5R}}
        Dim config As New SpreadsheetModelParseOptions()
        Dim parsed = BinomialGlmApplicationService.Prepare(BlockedSubjectPreparationTests.Range(rotated, 10, 4), config)
        Dim fault = parsed.Validation.Issues.Single()
        Assert.AreEqual("binomial-glm.separation", fault.Code)
        Assert.AreEqual(15, fault.WorksheetRow)
        Assert.AreEqual(4, fault.WorksheetColumn)

        Dim overlapping As Object(,) = {{"Y", "X1", "X2"},
            {0, -2, 2}, {1, -1, 1}, {1, 1, -1}, {0, 2, -2}, {1, 0.5R, 0.5R}, {0, 0.5R, 0.5R}}
        parsed = BinomialGlmApplicationService.Prepare(BlockedSubjectPreparationTests.Range(overlapping, 10, 4), config)
        Assert.IsTrue(parsed.Success)
        Dim fit = Run(parsed.Data, New BinomialGlmAnalysisOptions())
        For Each probability In fit.Fitted
            Assert.AreEqual(0.5R, probability, 0.000001R)
        Next
    End Sub

    <TestMethod>
    Public Sub MissingRolesKeepWorksheetAlignmentAndWeightedDiagnostics()
        Dim source = HandRange(includeRoles:=True)
        source.Rows(3)(2) = SpreadsheetCellValue.BlankCell()
        Dim parsed = BinomialGlmApplicationService.Prepare(source, New SpreadsheetModelParseOptions With {
            .ResponseColumnIndex = 1, .FormulaText = "factor('Group')", .Missing = SpreadsheetIncompleteObservationPolicy.Skip
        }, weightColumn:=3, offsetColumn:=2)
        Assert.IsTrue(parsed.Success)
        Assert.AreEqual(13, parsed.Data.Omissions.Single().Row.WorksheetRow)
        Assert.AreEqual("Missing: Offset", parsed.Data.Omissions.Single().Reason)
        Dim result = Run(parsed.Data, New BinomialGlmAnalysisOptions(residuals:=True))
        Dim rows = result.Tables.Single(Function(table) table.Id = "table-regression-diagnostic-rows").Model.Values
        Assert.AreEqual(14, CInt(rows(3, 0)))
        Assert.AreEqual(3, CInt(rows(3, 2)))
        Dim headers = Enumerable.Range(0, rows.GetLength(1)).Select(Function(i) CStr(rows(0, i))).ToArray()
        Assert.IsFalse(headers.Contains("Cook distance"))
        Dim p = CDbl(rows(3, Array.IndexOf(headers, "Fitted response")))
        Dim y = CDbl(rows(3, Array.IndexOf(headers, "Observed response")))
        Assert.AreEqual(y - p, CDbl(rows(3, Array.IndexOf(headers, "Response residual"))), 0.000000000001R)
        Assert.AreEqual((y - p) / Math.Sqrt(p * (1.0R - p)),
            CDbl(rows(3, Array.IndexOf(headers, "Pearson residual (unweighted)"))), 0.000000000001R)
        Assert.AreEqual(Math.Sign(y - p) * Math.Sqrt(-2.0R * Math.Log(If(y = 1.0R, p, 1.0R - p))),
            CDbl(rows(3, Array.IndexOf(headers, "Signed deviance residual (unweighted)"))), 0.000000000001R)
    End Sub

    <TestMethod>
    Public Sub SupportedHosmerLemeshowTestProjectsNumericNativeResult()
        Dim source As Object(,) = Nothing
        ReDim source(72, 1)
        source(0, 0) = "Group" : source(0, 1) = "Y"
        For i As Integer = 0 To 71
            Dim group = i \ 24
            source(i + 1, 0) = group + 1
            source(i + 1, 1) = If(i Mod 24 < 6 * (group + 1), 1, 0)
        Next
        Dim input = Prepare(BlockedSubjectPreparationTests.Range(source, 10, 4), "factor('Group')")
        Dim result = Run(input, New BinomialGlmAnalysisOptions(hosmerLemeshow:=True))
        Dim test = Table(result, "hosmer-lemeshow-test")
        Assert.AreEqual("Available", CStr(test(1, 0)))
        Assert.AreEqual(0.0R, CDbl(test(1, 1)), 0.000000000001R)
        Assert.AreEqual(1, CInt(test(1, 2)))
        Assert.AreEqual(1.0R, CDbl(test(1, 3)), 0.000001R)
    End Sub

    Private Shared Function HandRange(Optional groupOrder As Integer() = Nothing,
                                      Optional includeRoles As Boolean = False) As SpreadsheetRangeData
        Dim values(12, If(includeRoles, 3, 1)) As Object
        values(0, 0) = "Group" : values(0, 1) = "Y"
        If includeRoles Then
            values(0, 2) = "Offset"
            values(0, 3) = "Weight"
        End If
        Dim order = If(groupOrder, {0, 1, 2})
        Dim labels = {"A", "B", "C"}
        For i As Integer = 0 To 11
            Dim group = order(i \ 4)
            values(i + 1, 0) = labels(group)
            values(i + 1, 1) = If(i Mod 4 >= 3 - group, 1, 0)
            If includeRoles Then
                values(i + 1, 2) = (i Mod 4 - 1) * 0.1R
                values(i + 1, 3) = 1.0R + 0.15R * (i Mod 3)
            End If
        Next
        Return BlockedSubjectPreparationTests.Range(values, 10, 4)
    End Function

    Private Shared Function Prepare(source As SpreadsheetRangeData, formula As String, Optional intercept As Boolean = True,
                                    Optional weightColumn As Integer = -1, Optional offsetColumn As Integer = -1) As PreparedBinomialGlmInput
        Dim parsed = BinomialGlmApplicationService.Prepare(source, New SpreadsheetModelParseOptions With {
            .ResponseColumnIndex = 1, .FormulaText = formula, .IncludeIntercept = intercept
        }, weightColumn, offsetColumn)
        Assert.IsTrue(parsed.Success, String.Join(Environment.NewLine, parsed.Validation.Issues.Select(Function(issue) issue.Message)))
        Return parsed.Data
    End Function

    Private Shared Function Run(input As PreparedBinomialGlmInput, options As BinomialGlmAnalysisOptions) As BinomialGlmResult
        Dim fit = BinomialGlmApplicationService.Run(input, options)
        Assert.IsNull(fit.WriteBlockReason, fit.WriteBlockReason)
        Return fit
    End Function

    Private Shared Function Table(result As BinomialGlmResult, suffix As String) As Object(,)
        Return result.Tables.Single(Function(item) item.Id = Prefix & suffix).Model.Values
    End Function

    Private Shared Function Field(values As Object(,), label As String) As Object
        Dim row = Enumerable.Range(0, values.GetLength(0)).Single(Function(i) Object.Equals(values(i, 0), label))
        Return values(row, 1)
    End Function
End Class
