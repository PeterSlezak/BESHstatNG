Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Reflection
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.regression
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class MmrmApplicationServiceTests
    <TestMethod>
    Public Sub IdentityMlMatchesIndependentLmControlAndPhysicalRows()
        Dim source = Range({Row(2.9R, "S3", 1), Row(1.1R, "S1", 0), Row(Nothing, "S2", 2),
                            Row(0.8R, "S2", 0), Row(2.9R, "S1", 1), Row(3.2R, "S2", 1), Row(1.1R, "S3", 0)})
        Dim options = Settings("Identity", "ML", "Large-sample normal")
        Dim fit = Run(source, options)
        Assert.AreEqual("Converged", fit.FitStatus)
        Assert.IsNull(fit.WriteBlockReason)
        Assert.AreEqual(1.0R, Value(fit, "fixed-effects", 2, 1), 0.000001R)
        Assert.AreEqual(2.0R, Value(fit, "fixed-effects", 3, 1), 0.000001R)
        Assert.AreEqual(0.08164965809277265R, Value(fit, "fixed-effects", 2, 2), 0.000002R)
        Assert.AreEqual(0.11547005383792522R, Value(fit, "fixed-effects", 3, 2), 0.000002R)
        Assert.AreEqual(0.02R, Value(fit, "residual-covariance", 2, 1), 0.000002R)
        Dim observations = Table(fit, "observations").Values
        CollectionAssert.AreEqual({36, 37, 39, 40, 41, 42}, Enumerable.Range(1, 6).Select(Function(i) CInt(observations(i, 0))).ToArray())
        Assert.AreEqual("S3", observations(1, 4))
        Assert.AreEqual(3.0R, CDbl(observations(1, 6)), 0.000001R)
        Assert.AreEqual(-0.1R, CDbl(observations(1, 7)), 0.000001R)
        Assert.AreEqual(38, CInt(Table(fit, "exclusions").Values(1, 0)))
    End Sub

    <TestMethod>
    Public Sub IdentityKenwardRogerCapturesRequestedMlAndEffectiveReml()
        Dim source = Range({Row(1.1R, "S1", 0), Row(2.9R, "S1", 1), Row(0.8R, "S2", 0),
                            Row(3.2R, "S2", 1), Row(1.1R, "S3", 0), Row(2.9R, "S3", 1),
                            Row(1.0R, "S4", 0), Row(3.0R, "S4", 1)})
        Dim fit = Run(source, Settings("Identity", "ML", "Kenward-Roger", alpha:=0.1R))
        Assert.AreEqual("Converged", fit.FitStatus, fit.WriteBlockReason)
        Assert.AreEqual("ML", Table(fit, "fit").Values(8, 1))
        Assert.AreEqual("REML", Table(fit, "fit").Values(9, 1))
        Assert.AreEqual(6.0R, Value(fit, "fixed-effects", 2, 3), 0.000001R)
        Assert.AreEqual(Math.Sqrt(0.12R / 24.0R), Value(fit, "fixed-effects", 2, 2), 0.000001R)
        Assert.AreEqual(0.9R, Value(fit, "fit", 12, 1), 0.000000000001R)
        Assert.IsTrue(fit.Document.Artifacts.OfType(Of OutputDiagnosticArtifact)().Any(Function(warning) warning.Code = "mmrm.fit.reml"))
        Assert.IsTrue(MmrmApplicationService.ValidateArtifactReceipt(fit.Input, fit.Document))
        Dim contrast = Comparison(fit, "Visit=1 minus Visit=0")
        Assert.AreEqual("Available", contrast("Status"))
        Assert.AreEqual(2.0R, CDbl(contrast("Estimate")), 0.000001R)
        Assert.AreEqual(6.0R, CDbl(contrast("Denominator df")), 0.000001R)
        Assert.AreEqual(1.0R, CDbl(contrast("KR t scaling")), 0.000000000001R)
        Assert.AreEqual(0.1R, CDbl(contrast("Alpha")), 0.000000000001R)
    End Sub

    <TestMethod>
    Public Sub RejectsDuplicateVisitsAndInvalidSelectedCellsBeforeFit()
        Dim duplicates = Range({Row(1, "S1", 0), Row(2, "S2", 1), Row(3, "S1", 0), Row(4, "S2", 2)})
        Dim options = Settings("Identity", "ML", "Residual DF")
        Dim prepared = MmrmApplicationService.Prepare(duplicates, options)
        Assert.IsFalse(prepared.Success)
        Assert.IsTrue(prepared.Validation.Issues.Any(Function(issue) issue.Code = "mmrm.duplicate-visit"))
        Dim invalid = Range({Row(Nothing, "S1", SpreadsheetCellValue.ErrorCell("#N/A", "native")),
                             Row(2, Nothing, "invalid"), Row(3, "S1", 0), Row(4, "S2", 2)})
        prepared = MmrmApplicationService.Prepare(invalid, options)
        Assert.IsFalse(prepared.Success)
        Assert.AreEqual(36, prepared.Validation.Issues.Single(Function(issue) issue.Code = "model.cell-error").WorksheetRow)
        Assert.AreEqual(10, prepared.Validation.Issues.Single(Function(issue) issue.Code = "model.not-numeric").WorksheetColumn)
    End Sub

    <TestMethod>
    Public Sub JointRowsKeepGappedVisitAxisAndRefuseUnidentifiedUnstructuredCells()
        Dim incomplete = Range({Row(1, "A", 0), Row(2, "A", 2), Row(3, "A", 5),
                                Row(1.2R, "B", 0), Row(Nothing, "B", 2), Row(3.1R, "B", 5),
                                Row(1.3R, "C", 0), Row(2.2R, "C", 2)})
        Dim options = Settings("AR(1)", "REML", "Residual DF")
        Dim prepared = MmrmApplicationService.Prepare(incomplete, options)
        Assert.IsTrue(prepared.Success, String.Join(" | ", prepared.Validation.Issues.Select(Function(issue) issue.Message)))
        CollectionAssert.AreEqual({0.0R, 2.0R, 5.0R}, prepared.Data.VisitLevels.ToArray())
        CollectionAssert.AreEqual({40}, prepared.Data.ExcludedRowIds.ToArray())
        CollectionAssert.AreEqual({36, 37, 38, 39, 41, 42, 43}, prepared.Data.Model.SourceRows.Select(Function(row) row.WorksheetRow).ToArray())
        Dim disconnected = Range({Row(1, "A", 0), Row(2, "A", 2), Row(2.1R, "B", 2), Row(3.1R, "B", 5),
                                  Row(1.2R, "C", 0), Row(2.3R, "C", 2)})
        prepared = MmrmApplicationService.Prepare(disconnected, Settings("Unstructured", "REML", "Residual DF"))
        Assert.IsFalse(prepared.Success)
        Assert.IsTrue(prepared.Validation.Issues.Any(Function(issue) issue.Code = "mmrm.covariance-support"))
    End Sub

    <DataTestMethod>
    <DataRow(MixedModelMeansMode.ObservedDesign, "means-by-group")>
    <DataRow(MixedModelMeansMode.ReferenceGrid, "reference-means")>
    Public Sub SupportedMeansUseActualVisitAndGroupFixedDesign(mode As MixedModelMeansMode, tableId As String)
        Dim source = Range({Row(1.1R, "S1", 0, 0), Row(2.9R, "S1", 1, 0), Row(0.9R, "S2", 0, 0), Row(3.1R, "S2", 1, 0),
                            Row(2.2R, "S3", 0, 1), Row(5.1R, "S3", 1, 1), Row(1.8R, "S4", 0, 1), Row(4.9R, "S4", 1, 1)})
        Dim base = Settings("Identity", "ML", "Residual DF")
        Dim model = base.Model
        model.PredictorColumnIndices = {2, 3}
        model.CategoricalColumnIndices = {2, 3}
        model.FormulaText = "factor(A) + factor(B) + factor(A):factor(B)"
        Dim report = base.Report
        report.MeansMode = mode
        Dim fit = Run(source, New MmrmAnalysisOptions(model, 1, 2, base.Options, report))
        Assert.AreEqual("Converged", fit.FitStatus)
        Assert.IsTrue(fit.Tables.Any(Function(table) table.Id = "table-mmrm-" & tableId),
            String.Join(" | ", fit.Document.Artifacts.OfType(Of OutputDiagnosticArtifact)().Select(Function(artifact) artifact.Message)))
        Assert.AreEqual(0.0R, fit.Input.ReferenceCodes(3))
        Assert.AreEqual(0.0R, fit.Input.ReferenceCodes(4))
        Dim active = Comparison(fit, "Visit=1, Group=1 minus Visit=1, Group=0")
        Assert.AreEqual(2.0R, CDbl(active("Estimate")), 0.000002R)
        Assert.AreEqual("Available", active("Status"))
        Assert.AreEqual(2, active.Where(Function(entry) entry.Key.StartsWith("L: ", StringComparison.Ordinal) AndAlso
            CDbl(entry.Value) = 1.0R).Count())
        Assert.AreEqual(mode.ToString(), active("Grid"))
    End Sub

    <TestMethod>
    Public Sub StrongNormalContrastDoesNotPublishAnUnverifiedTail()
        Dim source = Range({Row(1.1R, "S1", 0), Row(2.9R, "S1", 1), Row(0.9R, "S2", 0), Row(3.1R, "S2", 1),
                            Row(1.2R, "S3", 0), Row(2.9R, "S3", 1), Row(0.8R, "S4", 0), Row(3.1R, "S4", 1)})
        Dim fit = Run(source, Settings("Identity", "ML", "Large-sample normal"))
        Assert.AreEqual("Converged", fit.FitStatus, fit.WriteBlockReason)
        Dim contrast = Comparison(fit, "Visit=1 minus Visit=0")
        Assert.AreEqual("InferenceUnavailable", contrast("Status"))
        Assert.AreEqual(2.0R, CDbl(contrast("Estimate")), 0.000002R)
        Assert.IsNotNull(contrast("Standard error"))
        Assert.IsNull(contrast("Two-sided p"))
    End Sub

    <TestMethod>
    Public Sub AbsentReferenceGridCellIsExcludedFromChoiceCatalog()
        Dim source = Range({Row(1.0R, "S1", 0, 0), Row(3.0R, "S1", 1, 0), Row(3.5R, "S1", 2, 0),
                            Row(1.2R, "S2", 0, 0), Row(2.7R, "S2", 1, 0), Row(4.0R, "S2", 2, 0),
                            Row(1.8R, "S3", 0, 1), Row(3.2R, "S3", 1, 1),
                            Row(2.5R, "S4", 0, 1), Row(4.0R, "S4", 1, 1)})
        Dim base = Settings("Identity", "ML", "Residual DF")
        Dim model = base.Model
        model.PredictorColumnIndices = {2, 3}
        model.CategoricalColumnIndices = {2, 3}
        model.FormulaText = "factor(A) + factor(B)"
        Dim report = base.Report
        report.MeansMode = MixedModelMeansMode.ReferenceGrid
        Dim fit = Run(source, New MmrmAnalysisOptions(model, 1, 2, base.Options, report))
        Assert.AreEqual("Converged", fit.FitStatus, fit.WriteBlockReason)
        Assert.AreEqual("Available", Comparison(fit, "Visit=1, Group=1 minus Visit=1, Group=0")("Status"))
        Dim catalog = Table(fit, "post-fit-choices").Values
        Assert.IsFalse(Enumerable.Range(1, catalog.GetLength(0) - 1).Any(Function(i) CStr(catalog(i, 1)).Contains("Visit=2, Group=1")))
        Assert.IsTrue(fit.Document.Artifacts.OfType(Of OutputDiagnosticArtifact)().
            Any(Function(warning) warning.Code = "mmrm.post-fit.absent-profile"))
    End Sub

    <TestMethod>
    Public Sub DirectedVisitContrastUsesFullUnstructuredCovarianceAndReverses()
        Dim source = Range({Row(1, "S1", 0), Row(2, "S1", 1), Row(2, "S2", 0), Row(5, "S2", 1),
                            Row(4, "S3", 0), Row(5, "S3", 1), Row(5, "S4", 0), Row(8, "S4", 1)})
        Dim base = Settings("Unstructured", "REML", "Residual DF")
        Dim model = base.Model
        model.CategoricalColumnIndices = {2}
        model.FormulaText = "factor('Visit')"
        Dim fit = Run(source, New MmrmAnalysisOptions(model, 1, 2, base.Options, base.Report))
        Assert.AreEqual("Converged", fit.FitStatus, fit.WriteBlockReason)
        Assert.IsTrue(MmrmApplicationService.ValidateArtifactReceipt(fit.Input, fit.Document))
        Dim forward = Comparison(fit, "Visit=1 minus Visit=0")
        Dim reverse = Comparison(fit, "Visit=0 minus Visit=1")
        Assert.AreEqual("Available", forward("Status"))
        Assert.AreEqual("ResidualDF", forward("Inference"))
        Assert.AreEqual(2.0R, CDbl(forward("Estimate")), 0.000002R)
        Assert.AreEqual(1.0R / 3.0R, CDbl(forward("Inference variance")), 0.00002R)
        Assert.AreEqual(6.0R, CDbl(forward("Denominator df")), 0.000001R)
        Assert.AreEqual(-CDbl(forward("Estimate")), CDbl(reverse("Estimate")), 0.000000000001R)
        Assert.AreEqual(CDbl(forward("Standard error")), CDbl(reverse("Standard error")), 0.000000000001R)
        Assert.AreEqual(CDbl(forward("Two-sided p")), CDbl(reverse("Two-sided p")), 0.000000000001R)
        Assert.AreEqual(-CDbl(forward("Lower confidence limit")), CDbl(reverse("Upper confidence limit")), 0.000000000001R)
        Assert.AreEqual(-CDbl(forward("Upper confidence limit")), CDbl(reverse("Lower confidence limit")), 0.000000000001R)
        Dim replacement = fit.Tables.Single(Function(tableOutput) tableOutput.Id = "table-mmrm-comparison-0")
        Dim forged = replacement.Model
        Dim estimateRow = Enumerable.Range(1, forged.RowCount - 1).Single(Function(i) CStr(forged.Values(i, 0)) = "Estimate")
        forged.Values(estimateRow, 1) = 9000.0R
        Dim document As New OutputDocument(fit.Document.Artifacts.Select(Function(artifact) If(artifact.Id = replacement.Id,
            New OutputTableArtifact(replacement.Id, forged, replacement.Caption), artifact)))
        Assert.IsFalse(MmrmApplicationService.ValidateArtifactReceipt(fit.Input, document))
    End Sub

    Private Shared Function Comparison(fit As MmrmAnalysisResult, label As String) As Dictionary(Of String, Object)
        Dim catalog = Table(fit, "post-fit-choices").Values
        Dim choice = Enumerable.Range(1, catalog.GetLength(0) - 1).Single(Function(rowIndex) CStr(catalog(rowIndex, 1)) = label)
        Dim id = CStr(catalog(choice, 0))
        Dim cells = fit.Tables.Single(Function(tableOutput) tableOutput.Id = id).Model.Values
        Return Enumerable.Range(1, cells.GetLength(0) - 1).ToDictionary(Function(rowIndex) CStr(cells(rowIndex, 0)),
            Function(rowIndex) cells(rowIndex, 1), StringComparer.Ordinal)
    End Function

    <TestMethod>
    Public Sub RankDeficiencyAndChangedPreparedRolesCannotRun()
        Dim source = Range({Row(1.1R, "S1", 0, 1), Row(2.9R, "S1", 1, 1), Row(0.8R, "S2", 0, 1),
                            Row(3.2R, "S2", 1, 1), Row(1.1R, "S3", 0, 1), Row(2.9R, "S3", 1, 1)})
        Dim normal = Settings("Identity", "ML", "Residual DF")
        Dim valid = MmrmApplicationService.Prepare(source, normal)
        Assert.IsTrue(valid.Success)
        Dim model = normal.Model
        model.PredictorColumnIndices = {2, 3}
        Dim rankDeficient = New MmrmAnalysisOptions(model, 1, 2, normal.Options)
        Dim rejected = MmrmApplicationService.Prepare(source, rankDeficient)
        Assert.IsFalse(rejected.Success)
        Assert.IsTrue(rejected.Validation.Issues.Any(Function(issue) issue.Code = "model.rank-deficient"))
        Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() MmrmApplicationService.Run(valid.Data, rankDeficient))
        Assert.ThrowsException(Of OperationCanceledException)(Sub() MmrmApplicationService.Run(valid.Data, normal, New CancellationToken(True)))
    End Sub

    <DataTestMethod>
    <DataRow(False, False)>
    <DataRow(True, False)>
    <DataRow(False, True)>
    Public Sub AdvancedCompleteInteractionsUseContrastCovarianceAndBindFamilies(reverse As Boolean, ml As Boolean)
        Dim rows = {
            Row(1, "C1", 0, "Control"), Row(2, "C1", 1, "Control"),
            Row(2, "C2", 0, "Control"), Row(5, "C2", 1, "Control"),
            Row(4, "C3", 0, "Control"), Row(5, "C3", 1, "Control"),
            Row(5, "C4", 0, "Control"), Row(8, "C4", 1, "Control"),
            Row(2, "A1", 0, "Active"), Row(5, "A1", 1, "Active"),
            Row(3, "A2", 0, "Active"), Row(8, "A2", 1, "Active"),
            Row(5, "A3", 0, "Active"), Row(8, "A3", 1, "Active"),
            Row(6, "A4", 0, "Active"), Row(11, "A4", 1, "Active")}
        Dim source = Range(If(reverse, rows.Reverse().ToArray(), rows))
        Dim base = Settings("Unstructured", If(ml, "ML", "REML"), "Residual DF")
        Dim model = base.Model
        model.PredictorColumnIndices = {2, 3}
        model.CategoricalColumnIndices = {2, 3}
        model.FormulaText = "factor('Visit') + factor('Group') + factor('Visit'):factor('Group')"
        Dim report = base.Report
        report.Contrast = MixedModelContrastSelection.SelectedComparison
        report.Direction = If(reverse, MixedModelContrastDirection.ControlMinusTreatment, MixedModelContrastDirection.TreatmentMinusControl)
        report.ChangeFromBaseline = True
        report.DifferenceInChange = True
        report.Multiplicity = MixedModelMultiplicityAdjustment.Holm
        Dim postHoc As New MmrmPostHocOptions With {.GroupColumn = 3, .BaselineVisit = 0,
            .ControlLevelKey = "T:7:Control", .ComparisonLevelKey = "T:6:Active"}
        Dim options As New MmrmAnalysisOptions(model, 1, 2, base.Options, report, postHoc)
        Dim fit = Run(source, options)
        Assert.AreEqual("Converged", fit.FitStatus, fit.WriteBlockReason)
        Assert.IsTrue(MmrmApplicationService.ValidateArtifactReceipt(fit.Input, fit.Document))
        Dim sign = If(reverse, -1.0R, 1.0R)
        Dim groupDifferences = Table(fit, "advanced-group-difference")
        Assert.AreEqual(3, groupDifferences.RowCount)
        Assert.AreEqual(sign, CDbl(groupDifferences.Values(1, 7)), 0.000002R)
        Assert.AreEqual(3 * sign, CDbl(groupDifferences.Values(2, 7)), 0.000002R)
        Assert.AreEqual(2, CInt(groupDifferences.Values(2, 20)))
        Assert.AreEqual("Pointwise, unadjusted", groupDifferences.Values(2, 22))
        CollectionAssert.AreEqual({14, 15}, groupDifferences.PvalueColumns.ToArray())
        Dim did = Table(fit, "advanced-difference-in-change")
        Assert.AreEqual("Available", did.Values(1, 5))
        Assert.AreEqual(2 * sign, CDbl(did.Values(1, 7)), 0.000002R)
        Assert.AreEqual(If(ml, 0.5R, 2.0R / 3), CDbl(did.Values(1, 9)), 0.00003R)
        Assert.AreEqual(12.0R, CDbl(did.Values(1, 12)), 0.000001R)
        Assert.AreEqual(did.Values(1, 13), did.Values(1, 14))
        Assert.AreEqual(0, CInt(Table(fit, "advanced-mean-visit").Values(1, 20)))
        Assert.IsNull(Table(fit, "advanced-mean-visit").Values(1, 14))

        Dim preparedFit = MmrmApplicationService.Run(fit.Input, options)
        Assert.AreEqual(did.Values(1, 7), Table(preparedFit, "advanced-difference-in-change").Values(1, 7))
        Assert.IsTrue(MmrmApplicationService.ValidateArtifactReceipt(preparedFit.Input, preparedFit.Document))
        Dim changed = options.PostHoc
        changed.BaselineVisit = 1
        Dim stale = MmrmApplicationService.Prepare(source, New MmrmAnalysisOptions(model, 1, 2, base.Options, report, changed))
        Assert.IsTrue(stale.Success)
        Assert.IsFalse(MmrmApplicationService.ValidateArtifactReceipt(stale.Data, fit.Document))

        Dim artifactId = "table-mmrm-advanced-group-difference"
        groupDifferences.Values(1, 14) = 0.0R
        Dim forged As New OutputDocument(fit.Document.Artifacts.Select(Function(artifact) If(artifact.Id = artifactId,
            New OutputTableArtifact(artifactId, groupDifferences, artifact.Caption), artifact)))
        Assert.IsFalse(MmrmApplicationService.ValidateArtifactReceipt(fit.Input, forged))
    End Sub

    <DataTestMethod>
    <DataRow(MixedModelMeansMode.ObservedDesign, "AbsentObservedProfile", 2)>
    <DataRow(MixedModelMeansMode.ReferenceGrid, "Available", 3)>
    Public Sub AdvancedReferencePredictionDistinguishesAbsentObservedCell(mode As MixedModelMeansMode, status As String, members As Integer)
        Dim source = Range({Row(1.0R, "S1", 0, 0), Row(3.0R, "S1", 1, 0), Row(3.5R, "S1", 2, 0),
                            Row(1.2R, "S2", 0, 0), Row(2.7R, "S2", 1, 0), Row(4.0R, "S2", 2, 0),
                            Row(1.8R, "S3", 0, 1), Row(3.2R, "S3", 1, 1),
                            Row(2.5R, "S4", 0, 1), Row(4.0R, "S4", 1, 1)})
        Dim base = Settings("Identity", "ML", "Residual DF")
        Dim model = base.Model
        model.PredictorColumnIndices = {2, 3}
        model.CategoricalColumnIndices = {2, 3}
        model.FormulaText = "factor('Visit') + factor('Group')"
        Dim report = base.Report
        report.MeansMode = mode
        report.Contrast = MixedModelContrastSelection.Pairwise
        report.Multiplicity = MixedModelMultiplicityAdjustment.Bonferroni
        Dim postHoc As New MmrmPostHocOptions With {.GroupColumn = 3, .OverallMeans = False, .GroupedMeans = False}
        Dim fit = Run(source, New MmrmAnalysisOptions(model, 1, 2, base.Options, report, postHoc))
        Assert.AreEqual("Converged", fit.FitStatus, fit.WriteBlockReason)
        Assert.IsTrue(MmrmApplicationService.ValidateArtifactReceipt(fit.Input, fit.Document))
        Assert.IsFalse(fit.Tables.Any(Function(tableOutput) tableOutput.Id.StartsWith("table-mmrm-advanced-mean-", StringComparison.Ordinal)))
        Dim family = Table(fit, "advanced-group-difference").Values
        Assert.AreEqual(status, family(3, 5))
        Assert.AreEqual(members, CInt(family(3, 20)))
        If mode = MixedModelMeansMode.ObservedDesign Then
            Assert.IsNull(family(3, 7))
            Assert.IsNull(family(3, 14))
        Else
            Assert.AreEqual("ReferencePrediction", family(3, 6))
            Assert.AreEqual(family(1, 7), family(3, 7))
        End If
    End Sub

    <DataTestMethod>
    <DataRow(16, 96)>
    <DataRow(17, 0)>
    Public Sub AdvancedPostFitLimitPreservesCompleteFamiliesAndFit(visitCount As Integer, expectedRows As Integer)
        Dim rows As New List(Of Object())
        For g = 1 To 4
            For subjectIndex = 1 To 3
                For visitIndex = 0 To visitCount - 1
                    Dim y = 2 * g + visitIndex + ((g * subjectIndex + visitIndex * visitIndex) Mod 11) / 5.0R
                    rows.Add(Row(y, g.ToString() & "/" & subjectIndex.ToString(), visitIndex, 10 * g))
                Next
            Next
        Next
        Dim base = Settings("Identity", "ML", "Residual DF")
        Dim model = base.Model
        model.PredictorColumnIndices = {2, 3}
        model.CategoricalColumnIndices = {3}
        model.FormulaText = "'Visit' + factor('Group')"
        Dim report = base.Report
        report.Contrast = MixedModelContrastSelection.Pairwise
        Dim postHoc As New MmrmPostHocOptions With {.GroupColumn = 3, .OverallMeans = False, .GroupedMeans = False}
        Dim fit = Run(Range(rows.ToArray()), New MmrmAnalysisOptions(model, 1, 2, base.Options, report, postHoc))
        Assert.AreEqual("Converged", fit.FitStatus, fit.WriteBlockReason)
        Assert.IsTrue(MmrmApplicationService.ValidateArtifactReceipt(fit.Input, fit.Document))
        If expectedRows = 0 Then
            Assert.IsFalse(fit.Tables.Any(Function(tableOutput) tableOutput.Id.StartsWith("table-mmrm-advanced-", StringComparison.Ordinal)))
            Assert.IsTrue(fit.Document.Artifacts.OfType(Of OutputDiagnosticArtifact)().Any(Function(issue) issue.Code = "mmrm.post-fit.choice-limit"))
        Else
            Assert.AreEqual(expectedRows, Table(fit, "advanced-group-difference").RowCount - 1)
        End If
    End Sub

    <DataTestMethod>
    <DataRow("Unstructured", "Kenward-Roger", "KenwardRoger", True, "REML", False, False)>
    <DataRow("Unstructured", "Satterthwaite", "Satterthwaite", True, "REML", False, False)>
    <DataRow("AR(1)", "Satterthwaite", "Satterthwaite", True, "REML", False, False)>
    <DataRow("AR(1)", "Kenward-Roger", "KenwardRoger", True, "REML", False, False)>
    <DataRow("Heterogeneous AR(1)", "Satterthwaite", "Satterthwaite", True, "REML", False, False)>
    <DataRow("AR(1)", "Satterthwaite", "Satterthwaite", False, "REML", False, False)>
    <DataRow("Unstructured", "Satterthwaite", "Satterthwaite", False, "REML", False, False)>
    <DataRow("Unstructured", "Kenward-Roger", "KenwardRoger", True, "ML", True, False)>
    <DataRow("Unstructured", "Satterthwaite", "Satterthwaite", True, "REML", True, False)>
    <DataRow("AR(1)", "Satterthwaite", "Satterthwaite", True, "REML", True, False)>
    <DataRow("Unstructured", "Satterthwaite", "Satterthwaite", True, "ML", False, True)>
    <DataRow("Unstructured", "Satterthwaite", "Satterthwaite", True, "ML", True, True)>
    <DataRow("AR(1)", "Satterthwaite", "Satterthwaite", True, "ML", False, True)>
    <DataRow("AR(1)", "Satterthwaite", "Satterthwaite", True, "ML", True, True)>
    <DataRow("Unstructured", "Satterthwaite", "Satterthwaite", False, "ML", False, False)>
    <DataRow("AR(1)", "Satterthwaite", "Satterthwaite", False, "ML", True, False)>
    <DataRow("Heterogeneous AR(1)", "Satterthwaite", "Satterthwaite", True, "ML", True, False)>
    <DataRow("AR(1)", "Residual DF", "ResidualDF", True, "ML", False, False)>
    Public Sub AdvancedInferenceUsesRequestedMethodWithCompleteOrIncompleteVisits(
        covariance As String, method As String, reportedMethod As String, incomplete As Boolean,
        likelihood As String, referenceGrid As Boolean, held As Boolean)
        Dim rows As New List(Of Object())
        For subject = 1 To 48
            Dim group = subject Mod 2
            For visit = 0 To 1
                If incomplete AndAlso subject = 48 AndAlso visit = 1 Then Continue For
                Dim y = 5.0R + 2.0R * visit + (subject Mod 2) * (1.0R + 0.6R * visit) +
                    Math.Sin(subject * 1.17R) + Math.Cos(subject * (0.32R + 1.53R * visit))
                rows.Add(Row(y, "S" & subject.ToString(), visit, group))
            Next
        Next
        Dim base = Settings(covariance, likelihood, method)
        Dim model = base.Model
        model.PredictorColumnIndices = {2, 3}
        model.CategoricalColumnIndices = {2, 3}
        model.FormulaText = "factor(A, ref=0) + factor(B, ref=0) + factor(A, ref=0):factor(B, ref=0)"
        Dim report = base.Report
        report.Contrast = MixedModelContrastSelection.Pairwise
        report.DifferenceInChange = True
        report.Multiplicity = MixedModelMultiplicityAdjustment.Sidak
        report.MeansMode = If(referenceGrid, MixedModelMeansMode.ReferenceGrid, MixedModelMeansMode.ObservedDesign)
        Dim postHoc As New MmrmPostHocOptions With {.GroupColumn = 3, .BaselineVisit = 0,
            .GroupDifferences = False, .OverallMeans = False, .GroupedMeans = False}
        Dim fit = Run(Range(rows.ToArray()), New MmrmAnalysisOptions(model, 1, 2, base.Options, report, postHoc))
        Assert.AreEqual("Converged", fit.FitStatus, fit.WriteBlockReason)
        Assert.IsNull(fit.WriteBlockReason)
        Assert.IsTrue(MmrmApplicationService.ValidateArtifactReceipt(fit.Input, fit.Document))
        Dim warnings = fit.Document.Artifacts.OfType(Of OutputDiagnosticArtifact)().Where(
            Function(issue) issue.Code.StartsWith("mmrm.post-fit.incomplete-", StringComparison.Ordinal)).ToArray()
        Dim family = Table(fit, "advanced-difference-in-change")
        Assert.IsNotNull(family.Values(1, 7), CStr(family.Values(1, 17)))
        Assert.IsTrue(CDbl(family.Values(1, 8)) > 0)
        Assert.AreEqual(reportedMethod, family.Values(1, 30))
        Dim catalog = Table(fit, "post-fit-choices")
        If likelihood = "ML" AndAlso method = "Kenward-Roger" Then
            Assert.IsTrue(fit.Document.Artifacts.OfType(Of OutputDiagnosticArtifact)().Any(Function(issue) issue.Code = "mmrm.fit.reml"))
        End If
        If held Then
            Assert.AreEqual(If(covariance = "Unstructured", "mmrm.post-fit.incomplete-un-df", "mmrm.post-fit.incomplete-ar1-satterthwaite-df"),
                            warnings.Single().Code)
            Assert.AreEqual("InferenceUnavailable", family.Values(1, 5))
            Assert.AreEqual("InferenceUnavailable", catalog.Values(1, 3))
            StringAssert.Contains(CStr(family.Values(1, 17)), "Select REML")
            Assert.AreEqual(0, CInt(family.Values(1, 20)))
            For j = 9 To 16
                Assert.IsNull(family.Values(1, j))
            Next

            ' Inject a coherent t test at the actual estimate and ordinary variance.
            Dim estimate = CDbl(family.Values(1, 7)), variance = CDbl(family.Values(1, 8))
            Dim se = Math.Sqrt(variance), df = 20.0R, statistic = estimate / se
            Dim p = BESHStatNG.Core.distributions.Distributions.T_2T(Math.Abs(statistic), df)
            Dim halfWidth = BESHStatNG.Core.distributions.Distributions.T_Inv_2T(report.Alpha, df) * se
            Dim cells As Object() = {variance, se, statistic, df, p, p, estimate - halfWidth, estimate + halfWidth}
            family.Values(1, 5) = "Available"
            For j = 0 To cells.Length - 1
                family.Values(1, 9 + j) = cells(j)
            Next
            family.Values(1, 20) = 1
            catalog.Values(1, 3) = "Available"
        Else
            Assert.AreEqual(0, warnings.Length)
            Assert.AreEqual("Available", family.Values(1, 5))
            Assert.IsTrue(CDbl(family.Values(1, 12)) > 0)
            Assert.IsTrue(CDbl(family.Values(1, 13)) > 0)
            Assert.AreEqual(1, CInt(family.Values(1, 20)))
            family.Values(1, 13) = 0.99R
        End If
        Dim id = "table-mmrm-advanced-difference-in-change"
        Dim forged As New OutputDocument(fit.Document.Artifacts.Select(Function(artifact)
            If artifact.Id = id Then Return New OutputTableArtifact(id, family, artifact.Caption)
            If artifact.Id = "table-mmrm-post-fit-choices" Then Return New OutputTableArtifact(artifact.Id, catalog, artifact.Caption)
            Return artifact
        End Function))
        Assert.IsFalse(MmrmApplicationService.ValidateArtifactReceipt(fit.Input, forged))
    End Sub

    <TestMethod>
    Public Sub AdvancedMultiplicityPreservesOrderTiesEndpointsAndSmallPositiveSidakTails()
        Dim implementation = GetType(MmrmApplicationService).Assembly.GetType("BESHStatNG.Excel.Common.MmrmAdvancedReport", throwOnError:=True)
        Dim method = implementation.GetMethod("Adjust", BindingFlags.Static Or BindingFlags.NonPublic)
        Dim adjust As Func(Of Double(), MixedModelMultiplicityAdjustment, Double()) =
            Function(values, procedure) DirectCast(method.Invoke(Nothing, {values, procedure}), Double())
        Dim raw = {0.040R, 0.010R, 0.030R, 0.002R}
        CollectionAssert.AreEqual({0.160R, 0.040R, 0.120R, 0.008R}, adjust(raw, MixedModelMultiplicityAdjustment.Bonferroni))
        CollectionAssert.AreEqual({0.060R, 0.030R, 0.060R, 0.008R}, adjust(raw, MixedModelMultiplicityAdjustment.Holm))
        CollectionAssert.AreEqual({0.06R, 0.008R, 0.03R, 0.06R}, adjust({0.03R, 0.002R, 0.01R, 0.03R}, MixedModelMultiplicityAdjustment.Holm))
        Dim nearOne = 0.9999999999R
        Dim sidak = adjust({1.0E-30R, 0.01R, 0.0R, nearOne}, MixedModelMultiplicityAdjustment.Sidak)
        Assert.AreEqual(4.0E-30R, sidak(0), 1.0E-45R)
        Assert.AreEqual(0.03940399R, sidak(1), 1.0E-15R)
        Assert.AreEqual(0.0R, sidak(2))
        Assert.AreEqual(1.0R, sidak(3))
        Assert.AreEqual(nearOne, adjust({nearOne}, MixedModelMultiplicityAdjustment.Sidak)(0))
        Dim failure = Assert.ThrowsException(Of TargetInvocationException)(
            Sub() adjust({0.4R, Double.NaN, 1.01R}, MixedModelMultiplicityAdjustment.Holm))
        Assert.IsInstanceOfType(failure.InnerException, GetType(ArgumentException))
    End Sub

    Private Shared Function Settings(covariance As String, method As String, inference As String, Optional alpha As Double = 0.05R) As MmrmAnalysisOptions
        Dim model As New SpreadsheetModelParseOptions With {.ResponseColumnIndex = 0, .PredictorColumnIndices = {2},
            .Header = SpreadsheetHeaderMode.Required, .Missing = SpreadsheetIncompleteObservationPolicy.Skip}
        Dim options As New MixedModelWorkflowOptions With {.ResidualStructure = covariance, .FitMethod = method, .Inference = inference}
        Dim report = MmrmAnalysisOptions.Defaults().Report
        report.Alpha = alpha
        report.Residuals = True
        Return New MmrmAnalysisOptions(model, 1, 2, options, report)
    End Function

    Private Shared Function Run(source As SpreadsheetRangeData, options As MmrmAnalysisOptions) As MmrmAnalysisResult
        Return MmrmApplicationService.RunRangeSet(New SpreadsheetRangeSetData With {.Ranges = New List(Of SpreadsheetRangeData) From {source}}, options)
    End Function

    Private Shared Function Table(fit As MmrmAnalysisResult, id As String) As ResultTableOutputModel
        Return fit.Tables.Single(Function(tableOutput) tableOutput.Id = "table-mmrm-" & id).Model
    End Function

    Private Shared Function Value(fit As MmrmAnalysisResult, id As String, row As Integer, column As Integer) As Double
        Dim cell = Table(fit, id).Values(row, column)
        Assert.IsNotNull(cell)
        Return CDbl(cell)
    End Function

    Private Shared Function Row(ParamArray values As Object()) As Object()
        Return values
    End Function

    Private Shared Function Range(rows As Object()()) As SpreadsheetRangeData
        Dim source As New SpreadsheetRangeData With {.StartRow = 35, .StartColumn = 8, .RowCount = rows.Length + 1,
            .ColumnCount = rows(0).Length, .WorkbookId = "workbook", .WorksheetId = "worksheet"}
        source.Rows.Add({"Outcome", "Subject", "Visit", "Group"}.Take(source.ColumnCount).
            Select(Function(name) SpreadsheetCellValue.TextCell(name)).ToList())
        For Each raw In rows
            Dim cells As New List(Of SpreadsheetCellValue)
            For Each rawValue In raw
                If rawValue Is Nothing Then
                    cells.Add(SpreadsheetCellValue.BlankCell())
                ElseIf TypeOf rawValue Is SpreadsheetCellValue Then
                    cells.Add(DirectCast(rawValue, SpreadsheetCellValue))
                ElseIf TypeOf rawValue Is String Then
                    cells.Add(SpreadsheetCellValue.TextCell(CStr(rawValue)))
                Else
                    cells.Add(SpreadsheetCellValue.NumberCell(CDbl(rawValue)))
                End If
            Next
            source.Rows.Add(cells)
        Next
        Return source
    End Function
End Class
