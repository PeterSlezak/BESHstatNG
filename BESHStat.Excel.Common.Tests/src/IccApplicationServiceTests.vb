Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
<DoNotParallelize>
Public Class IccApplicationServiceTests
    Private Shared Function Balanced() As SpreadsheetRangeData
        Return ContingencyInputPolicy.NumericSnapshot({{2R, 5R, 4R}, {7R, 10R, 5R}, {4R, 3R, 7R}, {5R, 9R, 10R}, {2R, 7R, 9R}, {6R, 6R, 8R}})
    End Function

    ' Independent centered ANOVA and base R F, chi-square and normal quantiles.
    <DataTestMethod>
    <DataRow(0, "ICC(1,1)", 0.11965811965812R, -0.270223887281927R, 0.731784718291727R, 6.63048731686103R, 4.75462953220912R, 10.9451784029849R, 2.39211668240122R)>
    <DataRow(1, "ICC(1,k)", 0.289655172413793R, -1.76404686339273R, 0.891127370828142R, 3.82811363724811R, 2.74508664031788R, 6.3192016972918R, 1.38108921051734R)>
    <DataRow(2, "ICC(2,1)", 0.186413902053712R, -0.1485720132924R, 0.741331113684162R, 6.63048731686103R, 4.43371275088984R, 13.0631163298561R, 2.39211668240122R)>
    <DataRow(3, "ICC(2,3)", 0.407364787111623R, -0.63414989234772R, 0.895809875598731R, 3.82811363724811R, 2.55980525023573R, 7.54199372949782R, 1.38108921051734R)>
    <DataRow(4, "ICC(3,1)", 0.241308793456033R, -0.218859710087584R, 0.799129629960172R, 5.62767215043963R, 3.932150450476R, 9.87619065065036R, 2.03032564437881R)>
    <DataRow(5, "ICC(3,3)", 0.488275862068966R, -1.16770728675584R, 0.922690405403968R, 3.24913803096728R, 2.27022812107643R, 5.70202133072105R, 1.17220905732471R)>
    Public Sub AllFormsProjectIndependentNumericResults(choice As Integer, label As String, estimate As Double, lower As Double,
                                                         upper As Double, rc As Double, rcLower As Double, rcUpper As Double, sem As Double)
        Dim requested As New IccAnalysisOptions(CType(choice, IccEstimatorChoice), 0.05R, True)
        Dim answer = SharedAnalysisApplicationService.Run(AnalysisIds.Icc, Balanced(), requested)
        Assert.AreEqual(SpreadsheetAnalysisKind.Icc, answer.AnalysisKind)
        Dim detail = DirectCast(answer.Detail, IccAnalysisResult)
        Assert.AreEqual(label, detail.Label)
        Assert.AreEqual(6, detail.Input.AdmittedSubjects.Count)
        Assert.AreEqual(3, detail.Input.Raters.Count)
        AssertNear(estimate, detail.Coefficient.Estimate.Value)
        AssertNear(lower, detail.Coefficient.Lower.Value)
        AssertNear(upper, detail.Coefficient.Upper.Value)
        AssertNear(rc, detail.Repeatability.Estimate.Value)
        AssertNear(rcLower, detail.Repeatability.Lower.Value)
        AssertNear(rcUpper, detail.Repeatability.Upper.Value)
        AssertNear(sem, detail.StandardErrorOfMeasurement.Value)
        Assert.AreEqual(0, detail.Warnings.Count)

        Dim table = detail.Tables.Single().Model
        Assert.AreEqual(label, table.Values(1, 0))
        Assert.AreEqual("Lower 95% CI", table.Values(0, 2))
        AssertNear(estimate, DirectCast(table.Values(1, 1), Double))
        AssertNear(lower, DirectCast(table.Values(1, 2), Double))
        AssertNear(upper, DirectCast(table.Values(1, 3), Double))
        AssertNear(rc, DirectCast(table.Values(2, 1), Double))
        AssertNear(sem, DirectCast(table.Values(3, 1), Double))
        Assert.AreEqual(0, table.PvalueCells.Count)
        Assert.AreEqual(0, table.PvalueColumns.Count)
    End Sub

    <TestMethod>
    Public Sub DefaultsAndOptionalResultsArePerRequest()
        Dim result = IccApplicationService.RunRange(Balanced(), Nothing, CancellationToken.None)
        Assert.AreEqual(IccEstimatorChoice.OneOne, result.Options.Choice)
        Assert.AreEqual(0.05R, result.Options.Alpha, 0.0R)
        Assert.IsTrue(result.Options.Repeatability)

        Dim changed = IccApplicationService.RunRange(Balanced(), New IccAnalysisOptions(IccEstimatorChoice.OneOne, 0.01R, False), CancellationToken.None)
        AssertNear(result.Coefficient.Estimate.Value, changed.Coefficient.Estimate.Value)
        AssertNear(-0.344158985329511R, changed.Coefficient.Lower.Value)
        AssertNear(0.856061372440168R, changed.Coefficient.Upper.Value)
        Assert.IsNull(changed.Repeatability)
        Assert.IsFalse(changed.StandardErrorOfMeasurement.HasValue)
        Assert.AreEqual(2, changed.Tables.Single().RowCount)
        Assert.AreEqual(4, result.Tables.Single().RowCount)
        Assert.AreEqual("Upper 99% CI", changed.Tables.Single().Model.Values(0, 3))
    End Sub

    <TestMethod>
    Public Sub RaggedAndCompleteCasesPreservePhysicalSubjectAndRaterIdentities()
        Dim raw As New SpreadsheetRangeData With {
            .Rows = New List(Of List(Of SpreadsheetCellValue)) From {
                New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.TextCell("M"), SpreadsheetCellValue.TextCell("A"), SpreadsheetCellValue.TextCell("K")},
                Row(1R, 4R, 3R), Row(5R, 8R, Nothing), Row(2R, Nothing, Nothing), Row(9R, 6R, 5R)},
            .RowCount = 5, .ColumnCount = 3, .StartRow = 14, .StartColumn = 7,
            .WorkbookName = "Measurements.xlsx", .WorkbookId = "workbook-icc", .WorksheetName = "Ratings", .WorksheetId = "ratings"}
        Dim frame = SpreadsheetSelectionTransport.Capture(raw).Data
        Dim oneWay = AgreementIccPreparation.PrepareWorksheet(frame, {0, 1, 2}, True,
            SpreadsheetHeaderMode.Required, UnexpectedNumericCellPolicy.Warn).Data
        Dim twoWay = AgreementIccPreparation.PrepareWorksheet(frame, {0, 1, 2}, False,
            SpreadsheetHeaderMode.Required, UnexpectedNumericCellPolicy.Warn).Data

        CollectionAssert.AreEqual({"M", "A", "K"}, oneWay.Raters.ToArray())
        CollectionAssert.AreEqual({15, 16, 17, 18}, oneWay.AdmittedSubjects.Select(Function(s) s.Measurements(0).Origin.WorksheetRow).ToArray())
        CollectionAssert.AreEqual({15, 18}, twoWay.AdmittedSubjects.Select(Function(s) s.Measurements(0).Origin.WorksheetRow).ToArray())
        CollectionAssert.AreEqual({7, 8, 9}, twoWay.AdmittedSubjects(0).Measurements.Select(Function(c) c.Origin.WorksheetColumn).ToArray())
        AssertNear(0.540364390460673R, IccApplicationService.Run(oneWay, Nothing, CancellationToken.None).Coefficient.Estimate.Value)

        Dim qualified = IccApplicationService.Run(twoWay, New IccAnalysisOptions(IccEstimatorChoice.TwoAverage), CancellationToken.None)
        AssertNear(0.84375R, qualified.Coefficient.Estimate.Value)
        Assert.IsFalse(qualified.Coefficient.Lower.HasValue)
        Assert.IsTrue(qualified.Warnings.Any(Function(w) w.Code = "icc.subject-skipped"))
        Assert.ThrowsException(Of ArgumentException)(Sub() IccApplicationService.Run(twoWay, Nothing, CancellationToken.None))
    End Sub

    <TestMethod>
    Public Sub PoleAndInvalidPointDenominatorProduceExplicitAvailability()
        Dim requested As New IccAnalysisOptions(IccEstimatorChoice.TwoAverage)
        Dim pole = IccApplicationService.RunRange(ContingencyInputPolicy.NumericSnapshot({{0R, 0R}, {1R, -1R}, {0R, 2R}, {0R, 0R}}),
                                                 requested, CancellationToken.None)
        AssertNear(-5.0R, pole.Coefficient.Estimate.Value)
        Assert.IsFalse(pole.Coefficient.Lower.HasValue)
        Assert.IsFalse(pole.Coefficient.Upper.HasValue)
        StringAssert.Contains(pole.Coefficient.Reason, "confidence interval")
        AssertNear(2.26317146815234R, pole.Repeatability.Estimate.Value)
        Assert.IsNull(pole.Tables.Single().Model.Values(1, 2))
        Assert.IsNull(pole.Tables.Single().Model.Values(1, 3))

        Dim invalid = IccApplicationService.RunRange(ContingencyInputPolicy.NumericSnapshot({{0R, 1R}, {1R, 0R}}),
                                                    requested, CancellationToken.None)
        Assert.IsFalse(invalid.Coefficient.Estimate.HasValue)
        Assert.IsFalse(invalid.Coefficient.Lower.HasValue)
        Assert.IsFalse(invalid.Coefficient.Upper.HasValue)
        Assert.IsTrue(invalid.Repeatability.Estimate.HasValue)
        StringAssert.Contains(invalid.Coefficient.Reason, "positive model denominator")
    End Sub

    <TestMethod>
    Public Sub CenteredResidualPreservesTinyPositiveAndExactZeroSupplement()
        Dim translated = ContingencyInputPolicy.NumericSnapshot({
            {100000000R, 100000004R, 100000009R}, {100000001R, 100000005R, 100000010R},
            {100000002R, 100000006R, 100000011R}, {100000003R, 100000007R, 100000012.00000003R}
        })
        Dim oneWay = IccApplicationService.RunRange(translated, Nothing, CancellationToken.None)
        Assert.AreEqual(-0.335766422736022R, oneWay.Coefficient.Estimate.Value, 1.0E-12)
        Dim consistency As New IccAnalysisOptions(IccEstimatorChoice.ThreeOne)
        Dim small = IccApplicationService.RunRange(translated, consistency, CancellationToken.None)
        Assert.IsTrue(small.Repeatability.Estimate.Value > 0R)
        Assert.AreEqual(2.3846386E-8R, small.Repeatability.Estimate.Value, 1.0E-15)

        Dim additive = ContingencyInputPolicy.NumericSnapshot({{1R, 2R, 5R}, {2R, 3R, 6R}, {4R, 5R, 8R}, {8R, 9R, 12R}})
        Dim exact = IccApplicationService.RunRange(additive, consistency, CancellationToken.None)
        Assert.AreEqual(1R, exact.Coefficient.Estimate.Value, 0R)
        Assert.IsFalse(exact.Coefficient.Lower.HasValue)
        Assert.IsFalse(exact.Coefficient.Upper.HasValue)
        Assert.AreEqual(0R, exact.Repeatability.Estimate.Value, 0R)
        Assert.AreEqual(0R, exact.Repeatability.Lower.Value, 0R)
        Assert.AreEqual(0R, exact.Repeatability.Upper.Value, 0R)
        Assert.AreEqual(0R, exact.StandardErrorOfMeasurement.Value, 0R)
    End Sub

    <TestMethod>
    Public Sub InvalidOptionsTooFewSubjectsAndCancellationAreRejected()
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Function() New IccAnalysisOptions(IccEstimatorChoice.None))
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Function() New IccAnalysisOptions(alpha:=Double.NaN))
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Function() New IccAnalysisOptions(alpha:=0.0009R))
        Dim oneSubject = ContingencyInputPolicy.NumericSnapshot({{1R, 2R}})
        Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() IccApplicationService.RunRange(oneSubject, Nothing, CancellationToken.None))
        Assert.ThrowsException(Of OperationCanceledException)(Sub() IccApplicationService.RunRange(Balanced(), Nothing, New CancellationToken(True)))
    End Sub

    Private Shared Function Row(ParamArray values As Double?()) As List(Of SpreadsheetCellValue)
        Return values.Select(Function(value) If(value.HasValue, SpreadsheetCellValue.NumberCell(value.Value), SpreadsheetCellValue.BlankCell())).ToList()
    End Function

    Private Shared Sub AssertNear(expected As Double, actual As Double)
        Assert.AreEqual(expected, actual, 2.0E-8R)
    End Sub
End Class
