Option Explicit On
Option Strict On

Imports System
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.Multivariate
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class DiscriminantRunTests
    'Raw scores use the fitted score convention without normalization. Tolerance
    'covers roundoff in the low-dimensional analytic controls.
    Private Const Tolerance As Double = 0.000000000001

    <DataTestMethod, DataRow(False, 0.4), DataRow(True, 0.25)>
    Public Sub FittedReportMapsOrderedDuplicateHeadingsAndRetainedPriors(custom As Boolean, prior As Double)
        Dim selected = DuplicateOptions()
        If custom Then
            selected.Model.Priors = DiscriminantPriorMode.UserSpecified
            selected.UserPriors = MultivariateUserPriorIntent.FromEntries({"Ž", "001"}, {9.0, 3.0})
        End If
        selected.RequestedRows = 10
        selected.RequestedColumns = 4
        Dim result = DiscriminantApplicationService.Run(DuplicateExample(), selected)
        CollectionAssert.AreEqual({"001", "Ž"}, result.Projection.Classes.ToArray())
        CollectionAssert.AreEqual({2, 3}, result.Projection.GroupStatistics.Select(Function(item) item.Count).ToArray())
        Assert.AreEqual(prior, result.Projection.GroupStatistics(0).Prior, Tolerance)
        Assert.AreEqual(1 - prior, result.Projection.GroupStatistics(1).Prior, Tolerance)
        CollectionAssert.AreEqual({13, 14, 16, 17, 18}, result.Input.RetainedRows.ToArray())
        CollectionAssert.AreEqual({15}, result.Input.ExcludedRows.ToArray())
        CollectionAssert.AreEqual({"Reading", "Reading"}, result.Projection.Variables.Select(Function(item) item.Name).ToArray())
        Assert.AreNotEqual(result.Projection.Variables(0).SourceKey, result.Projection.Variables(1).SourceKey)

        Dim report = Table(result, "discriminant-source")
        Assert.AreEqual("Fixture.xlsx", report(2, 1))
        Assert.AreEqual("Fixture", report(3, 1))
        Assert.AreEqual("B12:E18", report(4, 1))
        Assert.AreEqual(10, report(5, 1))
        Assert.AreEqual(7, report(7, 1))
        Dim roles = Table(result, DiscriminantReport.RolesTableId)
        Assert.AreEqual(4, roles(3, 4))
        Assert.AreEqual(3, roles(4, 4))
        Dim data = Table(result, DiscriminantReport.DataTableId)
        Assert.AreEqual("=1+1", data(2, 0))
        Assert.AreEqual("001", data(2, 1))
        Assert.AreEqual(0.0, data(2, 2))
        Assert.AreEqual(2.0, data(2, 3))
        Dim rows = Table(result, DiscriminantReport.RowsTableId)
        Assert.AreEqual(15, rows(4, 1))
        Assert.IsNull(rows(4, 2))
        Assert.AreEqual(1, rows(4, 3))
        Assert.AreEqual(4, rows(5, 0))
        Assert.AreEqual(16, rows(5, 1))
        Assert.AreEqual(3, rows(5, 2))
        Assert.AreEqual(4, result.Projection.Training.Cases(2).CoreInputOrdinal)
        Assert.AreEqual(16, result.Projection.Training.Cases(2).SourceRowId.Value)
        Assert.IsTrue(result.Output.Artifacts.OfType(Of OutputDiagnosticArtifact)().Any(Function(item) item.Code = "discriminant.input-truncated"))
    End Sub

    <TestMethod>
    Public Sub FittingRefusesRetainedTypedCollisionAndFitsFreshCorrectedCapture()
        Dim input = DuplicateExample()
        input.Rows(1)(0) = SpreadsheetCellValue.NumberCell(1)
        input.Rows(5)(0) = SpreadsheetCellValue.NumberCell(1)
        input.Rows(3)(0) = SpreadsheetCellValue.TextCell("1")
        input.Rows(3)(1) = SpreadsheetCellValue.NumberCell(2.5)
        Dim options = DuplicateOptions()
        Dim errorResult = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() DiscriminantApplicationService.Run(input, options))
        Dim issue = errorResult.Report.Issues.Single()
        Assert.AreEqual("discriminant.class-collision", issue.Code)
        Assert.AreEqual(15, issue.WorksheetRow)
        Assert.AreEqual(2, issue.WorksheetColumn)
        input.Rows(3)(1) = SpreadsheetCellValue.BlankCell()
        Dim result = DiscriminantApplicationService.Run(input, options)
        CollectionAssert.AreEqual({"1", "Ž"}, result.Projection.Classes.ToArray())
        Assert.AreEqual(1.0, Table(result, DiscriminantReport.DataTableId)(2, 1))
        Assert.AreEqual(15, result.Input.ExcludedRows.Single())
    End Sub

    <DataTestMethod, DataRow(0.0), DataRow(1.0E9)>
    Public Sub LinearReportKeepsTrainingAndValidationOutcomesDistinct(origin As Double)
        Dim input = Source({"Class", "Measure"}, New Object(,) {{"A", origin - 2.0}, {"B", origin}, {"A", origin - 1.0},
            {"B", origin + 1.0}, {"A", origin}, {"B", origin + 2.0}})
        Dim options As New DiscriminantInputAnalysisOptions With {
            .Model = New MultivariateDiscriminantOptions With {.Priors = DiscriminantPriorMode.Equal, .Regularization = 0,
                .Validation = DiscriminantValidationMode.LeaveOneOut}}
        Dim result = DiscriminantApplicationService.Run(input, options)
        Dim training = Table(result, DiscriminantReport.TrainingCasesTableId)
        Dim held = Table(result, DiscriminantReport.ValidationCasesTableId)
        Dim scores = Table(result, DiscriminantReport.ValidationScoresTableId)
        Assert.AreEqual(9, training.GetLength(1))
        Assert.AreEqual("A", training(2, 3))
        Assert.AreEqual(1.0 / (1.0 + Math.Exp(-4.0)), CDbl(training(2, 4)), Tolerance)
        Assert.AreEqual("A", training(3, 3))
        Assert.AreEqual(0.5, CDbl(training(3, 4)), Tolerance)
        Assert.AreEqual("A", held(2, 3))
        Assert.AreEqual(0.9828759666842724, CDbl(held(2, 4)), Tolerance)
        Assert.AreEqual(CDbl(held(2, 4)), CDbl(held(2, 5)), Tolerance)
        Assert.AreEqual(2.7, CDbl(held(2, 7)), Tolerance)
        Assert.AreEqual(10.8, CDbl(held(2, 8)), Tolerance)
        Assert.AreEqual("Score[A]", scores(1, 3))
        Assert.AreEqual(13, scores(2, 1))
        If origin = 0.0 Then
            Assert.AreEqual(4.05, CDbl(scores(2, 3)) - CDbl(scores(2, 4)), Tolerance)
        Else
            'The first LOO fit uses pooled variance 5/6. Both expanded scores
            'have leading term origin^2 / (2 * variance) at this origin.
            Dim leadingTerm As Double = 1.0 / (2.0 * (5.0 / 6.0))
            Assert.AreEqual(leadingTerm, CDbl(scores(2, 3)) / (origin * origin), 1.0E-8)
            Assert.AreEqual(leadingTerm, CDbl(scores(2, 4)) / (origin * origin), 1.0E-8)
        End If

        Dim summary = Table(result, DiscriminantReport.PerformanceTableId)
        Assert.AreEqual(6.0, CDbl(summary(2, 1)), Tolerance)
        Assert.AreEqual(5.0, CDbl(summary(2, 2)), Tolerance)
        Assert.AreEqual(1.0 / 6, CDbl(summary(2, 5)), Tolerance)
        Assert.AreEqual(6.0, CDbl(summary(3, 1)), Tolerance)
        Dim fittedCovariance = Table(result, "discriminant-pooled-covariance")
        Assert.AreEqual(1.0, CDbl(fittedCovariance(2, 1)), Tolerance)
        'The one-predictor fixture has E = 4 and H = 6.
        Dim functions = Table(result, "discriminant-canonical-summary")
        Assert.AreEqual(3, functions.GetLength(0))
        Assert.AreEqual(5, functions.GetLength(1))
        Assert.AreEqual(1.5, CDbl(functions(2, 1)), Tolerance)
        Assert.AreEqual(Math.Sqrt(3.0 / 5.0), CDbl(functions(2, 2)), Tolerance)
        Assert.AreEqual(1.0, CDbl(functions(2, 3)), Tolerance)
        Assert.AreEqual(2.0 / 5.0, CDbl(functions(2, 4)), Tolerance)
        Dim canonical = Table(result, DiscriminantReport.CanonicalScoresTableId)
        Assert.AreEqual(Math.Abs(origin - 2.0), Math.Abs(CDbl(canonical(2, 3))), Tolerance)
        Assert.AreEqual(origin, Math.Abs(CDbl(canonical(3, 3))), Tolerance)
        Dim status = Table(result, DiscriminantReport.StatusTableId)
        Assert.AreEqual("Pooled", status(2, 1))
        Assert.AreEqual(0.0, CDbl(status(4, 1)), Tolerance)
        Assert.IsNull(status(6, 1))
        Assert.IsFalse(result.Output.Artifacts.OfType(Of OutputDiagnosticArtifact)().
            Any(Function(item) item.Code = "discriminant.canonical-regularized"))
    End Sub

    <TestMethod>
    Public Sub QuadraticReportExposesDeterminantEffectWithoutLinearOrCanonicalTables()
        Dim input = Source({"Class", "Measure"}, New Object(,) {{"A", -2.0}, {"B", 0.0}, {"A", -1.0},
            {"B", 2.0}, {"A", 0.0}, {"B", 4.0}})
        Dim options As New DiscriminantInputAnalysisOptions With {
            .Model = New MultivariateDiscriminantOptions With {.Method = DiscriminantAnalysisMethod.Quadratic,
                .Priors = DiscriminantPriorMode.Equal, .Regularization = 0}}
        Dim result = DiscriminantApplicationService.Run(input, options)
        Assert.AreEqual(1.0, CDbl(Table(result, "discriminant-class-covariance-1")(2, 1)), Tolerance)
        Assert.AreEqual(4.0, CDbl(Table(result, "discriminant-class-covariance-2")(2, 1)), Tolerance)
        Dim cases = Table(result, DiscriminantReport.TrainingCasesTableId)
        Assert.AreEqual("A", cases(3, 3))
        Assert.AreEqual(2.0 / 3, CDbl(cases(3, 4)), Tolerance)
        Assert.AreEqual(1.0 / 3, CDbl(cases(3, 6)), Tolerance)
        Assert.AreEqual(1.0, CDbl(cases(3, 7)), Tolerance)
        Assert.AreEqual(1.0, CDbl(cases(3, 8)), Tolerance)
        Assert.IsFalse(result.Output.Artifacts.Any(Function(item) item.Id = "discriminant-linear-functions" OrElse
            item.Id.StartsWith("discriminant-canonical-", StringComparison.Ordinal)))
    End Sub

    <TestMethod>
    Public Sub OneCaseHoldoutKeepsUndefinedRatesBlankAndReportsConfiguredZero()
        Dim input = Source({"Class", "Measure"}, New Object(,) {{"A", -3.0}, {"B", 0.0}, {"A", -2.0},
            {"B", 1.0}, {"A", -1.0}, {"B", 2.0}, {"B", 3.0}, {"B", 4.0}})
        input.WorkbookName = ""
        Dim options As New DiscriminantInputAnalysisOptions With {.ConfiguredSeed = 0,
            .Model = New MultivariateDiscriminantOptions With {.Validation = DiscriminantValidationMode.Holdout,
                .HoldoutFraction = 0.125, .Stratified = False, .Regularization = 0}}
        Dim result = DiscriminantApplicationService.Run(input, options)
        Assert.AreEqual(0, result.Projection.EffectiveValidationSeed.Value)
        Assert.AreEqual("Unavailable", Table(result, "discriminant-source")(2, 1))
        Dim status = Table(result, DiscriminantReport.StatusTableId)
        Assert.AreEqual(0, status(6, 1))
        Assert.AreEqual("Configured", status(7, 1))
        Dim held = Table(result, DiscriminantReport.ValidationCasesTableId)
        Assert.AreEqual(3, held.GetLength(0))
        Dim absentIndex = If(CStr(held(2, 2)) = "A", 1, 0)
        Assert.IsTrue(Double.IsNaN(result.Projection.Validation.Confusion.RecallPercent(absentIndex)))
        Dim confusion = Table(result, "discriminant-validation-confusion")
        Assert.AreEqual(0.0, CDbl(confusion(absentIndex + 2, 3)), Tolerance)
        Assert.IsNull(confusion(absentIndex + 2, 4))
        Dim performance = Table(result, DiscriminantReport.PerformanceTableId)
        Assert.AreEqual(8.0, CDbl(performance(2, 1)), Tolerance)
        Assert.AreEqual(1.0, CDbl(performance(3, 1)), Tolerance)
        Assert.AreEqual(1.0, CDbl(performance(3, 2)) + CDbl(performance(3, 3)), Tolerance)
    End Sub

    <TestMethod>
    Public Sub ReadOnlyFeasibilityAllowsRunToReportExactFailedSplitAndRetry()
        Dim input = Source({"Class", "Measure"}, New Object(,) {{"A", -20.0}, {"B", 0.0}, {"A", -3.0},
            {"B", 2.0}, {"A", -2.0}, {"B", 3.0}, {"A", -1.0}, {"B", 4.0}})
        Dim selected As New DiscriminantInputAnalysisOptions With {.ConfiguredSeed = 7,
            .Model = New MultivariateDiscriminantOptions With {.Validation = DiscriminantValidationMode.KFold,
                .Folds = 2, .Stratified = False, .Seed = 0, .Regularization = 0}}
        Dim review = DiscriminantInputApplicationService.Prepare(input, selected)
        Assert.IsTrue(review.Validation.IsValid)
        Assert.IsNull(review.ValidationRequest.EffectiveSeed)
        'The first fold holds out B,B,A,B, leaving class ordinal 2 with one member.
        Dim refusal = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() DiscriminantApplicationService.Run(input, selected))
        Dim issue = refusal.Report.Issues.Single()
        Assert.AreEqual("discriminant.fit-split", issue.Code)
        Assert.AreEqual("options.validation", issue.FieldPath)
        StringAssert.EndsWith(issue.Message, vbLf & "1,2,0")
        selected.Model.Stratified = True
        Dim retry = DiscriminantApplicationService.Run(input, selected)
        Assert.AreEqual(0, retry.Projection.EffectiveValidationSeed.Value)
        Assert.AreEqual(8, retry.Projection.Validation.Cases.Count)
    End Sub

    <TestMethod>
    Public Sub FitStatusReportsRidgeEscalationAndRefusesNonfiniteCovariance()
        Dim singular = Source({"Class", "Measure"}, New Object(,) {{"A", -1.0}, {"B", 1.0}, {"A", -1.0},
            {"B", 1.0}, {"A", -1.0}, {"B", 1.0}})
        Dim selected As New DiscriminantInputAnalysisOptions With {
            .Model = New MultivariateDiscriminantOptions With {.Regularization = 0}}
        Dim result = DiscriminantApplicationService.Run(singular, selected)
        Dim status = Table(result, DiscriminantReport.StatusTableId)
        Dim ridge = CDbl(status(4, 1))
        Assert.AreEqual(0.0, status(3, 1))
        Assert.IsTrue(ridge > 0.0 AndAlso Double.IsFinite(ridge))
        Assert.AreEqual("Pooled", status(2, 1))
        Assert.AreEqual(ridge, CDbl(Table(result, "discriminant-pooled-covariance")(2, 1)), 1.0E-23)
        'For the singular control, E is zero, H is six, and the effective
        'within scatter is four times the fitted ridge.
        Dim canonical = Table(result, "discriminant-canonical-summary")
        Assert.AreEqual(1.5, ridge * CDbl(canonical(2, 1)), Tolerance)
        Assert.AreEqual(1.0 / (ridge + 1.5), CDbl(canonical(2, 4)) / ridge, Tolerance)
        Assert.IsTrue(result.Output.Artifacts.OfType(Of OutputDiagnosticArtifact)().
            Any(Function(item) item.Code = "discriminant.regularization-adjusted"))
        Dim canonicalQualification = result.Output.Artifacts.OfType(Of OutputDiagnosticArtifact)().
            Single(Function(item) item.Code = "discriminant.canonical-regularized")
        Assert.AreEqual(OutputDiagnosticSeverity.Warning, canonicalQualification.Severity)
        Assert.AreEqual(0.0, CDbl(Table(result, DiscriminantReport.PerformanceTableId)(2, 5)), Tolerance)

        singular.Rows(1)(1) = SpreadsheetCellValue.NumberCell(-1.0E200)
        singular.Rows(3)(1) = SpreadsheetCellValue.NumberCell(1.0E200)
        Dim refusal = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() DiscriminantApplicationService.Run(singular, selected))
        Assert.AreEqual("discriminant.fit", refusal.Report.Issues.Single().Code)
    End Sub

    <TestMethod>
    Public Sub RunRefusesMismatchedSourceAndCostlyResamplingBeforeFitting()
        Dim input = DuplicateExample()
        Dim selected = DuplicateOptions()
        selected.RequestedColumns = 5
        Dim refusal = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() DiscriminantApplicationService.Run(input, selected))
        Assert.AreEqual("discriminant.source", refusal.Report.Issues.Single().Code)
        Assert.ThrowsException(Of OperationCanceledException)(
            Sub() DiscriminantApplicationService.Run(input, selected, New CancellationToken(True)))

        '1200 small cases are inexpensive to capture. With eight predictors,
        'the unfit leave-one-out request reserves over 250 million work units.
        Dim large(1199, 8) As Object
        For i = 0 To large.GetUpperBound(0)
            large(i, 0) = If(i Mod 2 = 0, "A", "B")
            For j = 1 To large.GetUpperBound(1)
                large(i, j) = CDbl((i + j) Mod 17)
            Next
        Next
        Dim options As New DiscriminantInputAnalysisOptions With {
            .Model = New MultivariateDiscriminantOptions With {.Validation = DiscriminantValidationMode.LeaveOneOut}}
        Dim headings = {"Class", "A", "B", "C", "D", "E", "F", "G", "H"}
        Dim work = Source(headings, large)
        refusal = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() DiscriminantApplicationService.Run(work, options))
        Assert.AreEqual("discriminant.capacity-work", refusal.Report.Issues.Single().Code)

        'Only 700 measurements, while class-by-case report sections alone exceed
        'the complete document capacity. The refusal precedes covariance fitting.
        Dim manyClasses(699, 1) As Object
        For i = 0 To manyClasses.GetUpperBound(0)
            manyClasses(i, 0) = "Class " & (i \ 2).ToString(CultureInfo.InvariantCulture)
            manyClasses(i, 1) = CDbl(i)
        Next
        Dim report = Source({"Class", "Measure"}, manyClasses)
        options.Model.Validation = DiscriminantValidationMode.None
        refusal = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() DiscriminantApplicationService.Run(report, options))
        Assert.AreEqual("discriminant.capacity-report", refusal.Report.Issues.Single().Code)
    End Sub

    Private Shared Function DuplicateOptions() As DiscriminantInputAnalysisOptions
        Return New DiscriminantInputAnalysisOptions With {.GroupingColumnIndex = 0, .PredictorColumnIndices = {2, 1},
            .LabelColumnIndex = 3, .Model = New MultivariateDiscriminantOptions With {.Missing = ClusterMissingValuePolicy.ListwiseDeletion}}
    End Function

    Private Shared Function DuplicateExample() As SpreadsheetRangeData
        Return Source({"Class", "Reading", "Reading", "Label"}, New Object(,) {
            {"001", 2.0, 0.0, "=1+1"}, {"Ž", 8.0, 8.0, "=1+1"}, {"001", Nothing, 1.0, "Repeated"},
            {"Ž", 10.0, 8.0, "Repeated"}, {"001", 3.0, 2.0, "Repeated"}, {"Ž", 9.0, 10.0, "Repeated"}})
    End Function

    Private Shared Function Source(headings() As String, values(,) As Object) As SpreadsheetRangeData
        Dim capture As New SpreadsheetRangeData With {.WorkbookName = "Fixture.xlsx", .WorkbookId = "book", .WorksheetId = "sheet",
            .WorksheetName = "Fixture", .StartRow = 12, .StartColumn = 2,
            .RowCount = values.GetLength(0) + 1, .ColumnCount = headings.Length}
        capture.Address = "B12:" & SpreadsheetRangeAddress.ColumnLetters(1 + headings.Length) &
            (12 + values.GetLength(0)).ToString(CultureInfo.InvariantCulture)
        capture.Rows.Add(headings.Select(Function(heading) SpreadsheetCellValue.TextCell(heading)).ToList())
        For i = 0 To values.GetUpperBound(0)
            Dim row As New System.Collections.Generic.List(Of SpreadsheetCellValue)
            For j = 0 To values.GetUpperBound(1)
                Dim value = values(i, j)
                If value Is Nothing Then
                    row.Add(SpreadsheetCellValue.BlankCell())
                ElseIf TypeOf value Is String Then
                    row.Add(SpreadsheetCellValue.TextCell(CStr(value)))
                Else
                    row.Add(SpreadsheetCellValue.NumberCell(CDbl(value)))
                End If
            Next
            capture.Rows.Add(row)
        Next
        Return capture
    End Function

    Private Shared Function Table(result As DiscriminantAnalysisResult, id As String) As Object(,)
        Return result.Output.Artifacts.OfType(Of OutputTableArtifact)().Single(Function(item) item.Id = id).Model.Values
    End Function
End Class
