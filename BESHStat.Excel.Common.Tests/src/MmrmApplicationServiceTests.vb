Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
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
        Dim base = Settings("Identity", "ML", "Large-sample normal")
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
    End Sub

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
