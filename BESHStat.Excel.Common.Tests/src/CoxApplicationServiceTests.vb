Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class CoxApplicationServiceTests
    <DataTestMethod>
    <DataRow(TieMethod.Breslow)>
    <DataRow(TieMethod.Efron)>
    <DataRow(TieMethod.Exact)>
    Public Sub StratifiedHandControlRetainsRiskSetsAndEventFreeStratum(ties As TieMethod)
        Dim data = Range({
            Row(1, 1, 1, "A"), Row(2, 0, 0, "A"),
            Row(3, 1, 1, "B"), Row(4, 0, 0, "B"),
            Row(5, 1, 0, "C"), Row(6, 0, 1, "C"), Row(0, 0, 2, "D")})
        Dim fit = Run(data, Settings(ties, stratum:=3))
        Assert.AreEqual(CoxFitStatus.Converged, fit.FitStatus)
        Assert.IsNull(fit.WriteBlockReason)
        Assert.AreEqual(Math.Log(2), Number(fit, "coefficients", 1, 1), 0.000002R)
        Assert.AreEqual(2.0R, Number(fit, "coefficients", 1, 5), 0.000004R)
        Assert.AreEqual(1.5R, Number(fit, "covariance", 1, 1), 0.000003R)
        Assert.AreEqual(-3 * Math.Log(2), Number(fit, "fit", 12, 1), 0.000000000001R)
        Assert.AreEqual(2 * Math.Log(2) - 3 * Math.Log(3), Number(fit, "fit", 13, 1), 0.000000000001R)
        Assert.AreEqual("D", Cell(fit, "strata", 4, 0))
        Assert.AreEqual(1, Cell(fit, "strata", 4, 1))
        Assert.AreEqual(0, Cell(fit, "strata", 4, 2))
    End Sub

    <DataTestMethod>
    <DataRow(TieMethod.Breslow, 2.0R)>
    <DataRow(TieMethod.Efron, 2.0R)>
    <DataRow(TieMethod.Exact, 3.0R)>
    Public Sub BalancedTiesKeepTheTieSpecificInformationAndZeroStatistics(ties As TieMethod, variance As Double)
        Dim data = Range({Row(1, 1, 0), Row(1, 1, 1), Row(2, 0, 0), Row(2, 0, 1)})
        Dim fit = Run(data, Settings(ties))
        Assert.AreEqual(CoxFitStatus.Converged, fit.FitStatus)
        Assert.AreEqual(0.0R, Number(fit, "coefficients", 1, 1), 0.000000000001R)
        Assert.AreEqual(1.0R, Number(fit, "coefficients", 1, 5), 0.000000000001R)
        Assert.AreEqual(variance, Number(fit, "covariance", 1, 1), 0.000000000001R)
        Assert.AreEqual(0.0R, Number(fit, "tests", 2, 1), 0.000000000001R)
        Assert.AreEqual(1.0R, Number(fit, "tests", 2, 3), 0.000000000001R)
    End Sub

    <TestMethod>
    Public Sub JointOmissionsAndTiedEventKeysUsePhysicalWorksheetRows()
        Dim data = Range({
            Row(1, 1, 1, "A"), Row(2, 0, 0, "A"),
            Row(1, 1, 1, "B"), Row(2, 0, 0, "B"),
            Row(1, 1, 0, "C"), Row(2, 0, 1, "C"),
            Row(4, 0, Nothing, "A"), Row(5, 0, 1, Nothing),
            Row(6, 0, 8, "D")})
        Dim options = Settings(TieMethod.Efron, stratum:=3, residuals:=True)
        Dim prepared = CoxApplicationService.Prepare(data, options)
        Assert.IsTrue(prepared.Success)
        CollectionAssert.AreEqual({42, 43}, prepared.Data.ExcludedRowIds.ToArray())
        Dim fit = CoxApplicationService.Run(prepared.Data, options)
        Assert.AreEqual(CoxFitStatus.Converged, fit.FitStatus)
        Dim score = fit.Tables.Single(Function(table) table.Id = "table-cox-score").Model.Values
        CollectionAssert.AreEqual({36, 37, 38, 39, 40, 41, 44}, Enumerable.Range(1, 7).
            Select(Function(row) CInt(score(row, 0))).ToArray())
        Dim schoenfeld = fit.Tables.Single(Function(table) table.Id = "table-cox-schoenfeld").Model.Values
        CollectionAssert.AreEqual({36, 38, 40}, Enumerable.Range(1, 3).Select(Function(row) CInt(schoenfeld(row, 0))).ToArray())
        Assert.AreEqual("X", schoenfeld(0, 4))
        Assert.AreEqual(0.0R, Number(fit, "cox-snell", 7, 4), 0.000000000001R)
    End Sub

    <TestMethod>
    Public Sub InvalidCellsAndExactOptionsFailBeforeFit()
        Dim data = Range({Row(Nothing, 1.5R, 1), Row(-1, 1, 0), Row(0, SpreadsheetCellValue.ErrorCell("#N/A", "native"), 0)})
        Dim parsed = CoxApplicationService.Prepare(data, Settings(TieMethod.Breslow))
        Assert.IsFalse(parsed.Success)
        For Each expected In {"cox.status", "cox.time", "model.cell-error"}
            Assert.IsTrue(parsed.Validation.Issues.Any(Function(issue) issue.Code = expected))
        Next
        Assert.AreEqual(36, parsed.Validation.Issues.Single(Function(issue) issue.Code = "cox.status").WorksheetRow)
        Assert.AreEqual(9, parsed.Validation.Issues.Single(Function(issue) issue.Code = "cox.status").WorksheetColumn)
        Dim balanced = Range({Row(1, 1, 0), Row(1, 1, 1), Row(2, 0, 0), Row(2, 0, 1)})
        parsed = CoxApplicationService.Prepare(balanced, Settings(TieMethod.Exact, residuals:=True))
        Assert.IsFalse(parsed.Success)
        Assert.IsTrue(parsed.Validation.Issues.Any(Function(issue) issue.Code = "cox.exact-diagnostics"))
        parsed = CoxApplicationService.Prepare(balanced, Settings(TieMethod.Breslow, starts:={0.0R, 1.0R}))
        Assert.IsFalse(parsed.Success)
        Assert.IsTrue(parsed.Validation.Issues.Any(Function(issue) issue.Code = "survival.cox.starts.count"))
    End Sub

    <TestMethod>
    Public Sub FailedFitsKeepSampleAndBlockWriting()
        Dim data = Range({Row(1, 0, 0), Row(2, 0, 1)})
        Dim fit = Run(data, Settings(TieMethod.Breslow))
        AssertFailure(fit, CoxFitStatus.NoEvents)
        data = Range({Row(1, 1, 1), Row(2, 0, 0), Row(3, 0, 0)})
        fit = Run(data, Settings(TieMethod.Efron))
        AssertFailure(fit, CoxFitStatus.MonotoneLikelihood)
        data = Range({Row(1, 1, 1, "A"), Row(2, 0, 1, "A"), Row(3, 1, 0, "B"), Row(4, 0, 0, "B")})
        fit = Run(data, Settings(TieMethod.Breslow, stratum:=3))
        AssertFailure(fit, CoxFitStatus.NoInformation)
        data = Range({Row(1, 1, 1, "A"), Row(2, 0, 0, "A"), Row(3, 1, 1, "B"), Row(4, 0, 0, "B"), Row(5, 1, 0, "C"), Row(6, 0, 1, "C")})
        fit = Run(data, Settings(TieMethod.Breslow, stratum:=3, iterations:=1))
        AssertFailure(fit, CoxFitStatus.IterationLimit)
        Assert.AreEqual(1.0R, Number(fit, "fit", 10, 1))
    End Sub

    <TestMethod>
    Public Sub CapturedOptionsAndPreparedDesignCannotDrift()
        Dim source = Range({Row(1, 1, 0), Row(1, 1, 1), Row(2, 0, 0), Row(2, 0, 1)})
        Dim options = Settings(TieMethod.Breslow, starts:={0.2R})
        options.Starts(0) = Double.NaN
        options.Options.Ties = TieMethod.Exact
        options.Model.PredictorColumnIndices(0) = 0
        Dim parsed = CoxApplicationService.Prepare(source, options)
        Assert.IsTrue(parsed.Success)
        Dim changed = New CoxAnalysisOptions(New SpreadsheetModelParseOptions With {
            .Header = SpreadsheetHeaderMode.None, .IncludeIntercept = False, .PredictorColumnIndices = {2}}, 1, -1, New CoxOptions())
        Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() CoxApplicationService.Run(parsed.Data, changed))
        Dim token As New CancellationToken(True)
        Assert.ThrowsException(Of OperationCanceledException)(Sub() CoxApplicationService.Run(parsed.Data, options, token))
    End Sub

    <TestMethod>
    Public Sub TextFactorReferencesRemainStableAcrossJointOmissions()
        Dim data = Range({Row(1, Nothing, "Dropped"), Row(1, 1, "Reference"), Row(1, 1, "Active"),
                          Row(2, 0, "Reference"), Row(2, 0, "Active")})
        Dim config As New SpreadsheetModelParseOptions With {
            .Header = SpreadsheetHeaderMode.Required, .Missing = SpreadsheetIncompleteObservationPolicy.Skip,
            .IncludeIntercept = False, .PredictorColumnIndices = {2}, .CategoricalColumnIndices = {2},
            .FormulaText = "factor(A, ref=2)", .MaximumExpandedColumns = 1}
        Dim options = New CoxAnalysisOptions(config, 1, -1, New CoxOptions())
        Dim fit = Run(data, options)
        Assert.AreEqual(CoxFitStatus.Converged, fit.FitStatus)
        Assert.AreEqual("X[3]", Cell(fit, "coefficients", 1, 0))
        Assert.AreEqual("Reference", Cell(fit, "coding", 1, 2))
        Assert.AreEqual(True, Cell(fit, "coding", 1, 3))
        Assert.AreEqual("Active", Cell(fit, "coding", 2, 2))

        config.FormulaText = "factor(A, ref=1)"
        Dim absent = CoxApplicationService.Prepare(data, New CoxAnalysisOptions(config, 1, -1, New CoxOptions()))
        Assert.IsFalse(absent.Success)
        Assert.IsTrue(absent.Validation.Issues.Any(Function(issue) issue.Code = "cox.reference-unavailable"))

        config.FormulaText = "factor(A) + factor(A)"
        Dim duplicate = CoxApplicationService.Prepare(data, New CoxAnalysisOptions(config, 1, -1, New CoxOptions()))
        Assert.IsFalse(duplicate.Success)
        StringAssert.Contains(duplicate.Validation.Issues.Single().Message, "redundant effect")
    End Sub

    <TestMethod>
    Public Sub Binary64NeighborIsNotTiedForExactCovariance()
        Dim adjacent = BitConverter.Int64BitsToDouble(BitConverter.DoubleToInt64Bits(1.0R) + 1L)
        Dim data = Range({Row(1, 1, 0), Row(adjacent, 1, 1), Row(2, 0, 0), Row(2, 0, 1)})
        Dim fit = Run(data, Settings(TieMethod.Exact))
        Assert.AreEqual(CoxFitStatus.Converged, fit.FitStatus)
        ' Two event risk sets have denominators 2 + 2h and 1 + 2h.
        Dim h = 1 / Math.Sqrt(2)
        Dim first = h / (1 + h)
        Dim second = 2 * h / (1 + 2 * h)
        Dim variance = 1 / (first * (1 - first) + second * (1 - second))
        Assert.AreEqual(Math.Log(h), Number(fit, "coefficients", 1, 1), 0.000002R)
        Assert.AreEqual(variance, Number(fit, "covariance", 1, 1), 0.000000000001R)
    End Sub

    <TestMethod>
    Public Sub StratifiedSandwichAndNinetyPercentBoundsUseOneCapturedAlpha()
        Dim data = Range({Row(1, 1, 1, "A"), Row(2, 0, 0, "A"), Row(3, 1, 1, "B"),
            Row(4, 0, 0, "B"), Row(5, 1, 0, "C"), Row(6, 0, 1, "C")})
        Dim native = Settings(TieMethod.Efron, stratum:=3)
        Dim robust = native.Options
        robust.Alpha = 0.10R
        robust.RobustVariance = True
        robust.IterationDetails = True
        Dim fit = Run(data, New CoxAnalysisOptions(native.Model, 1, 3, robust, {0.4R}))
        Assert.AreEqual(CoxFitStatus.Converged, fit.FitStatus)
        Assert.AreEqual(5 / 6.0R, Number(fit, "covariance", 1, 1), 0.000003R)
        Dim expectedUpper = Math.Exp(Math.Log(2) + 1.6448536269514722R * Math.Sqrt(5 / 6.0R))
        Assert.AreEqual(expectedUpper, Number(fit, "coefficients", 1, 7), 0.00001R)
        Assert.AreEqual(0.9R, Number(fit, "fit", 9, 1), 0.000000000001R)
        Assert.AreEqual(-3 * Math.Log(2), Number(fit, "fit", 12, 1), 0.000000000001R)
        Assert.AreEqual(CInt(Number(fit, "fit", 10, 1)) + 1, fit.Tables.Single(Function(table) table.Id = "table-cox-iterations").RowCount)
    End Sub

    <DataTestMethod>
    <DataRow(TieMethod.Breslow)>
    <DataRow(TieMethod.Efron)>
    Public Sub MonotoneLikelihoodInFittedDirectionBlocksRobustReport(ties As TieMethod)
        Dim data = Range({Row(1, 1, 2, -1, "A"), Row(2, 0, 0, 0, "A"),
                          Row(1, 1, -1, 2, "B"), Row(2, 0, 0, 0, "B"),
                          Row(1, 1, 3, -1, "C"), Row(2, 0, 0, 0, "C"),
                          Row(1, 1, -1, 3, "D"), Row(2, 0, 0, 0, "D")})
        data.Rows(0).Add(SpreadsheetCellValue.TextCell("Site"))
        Dim config As New SpreadsheetModelParseOptions With {.Header = SpreadsheetHeaderMode.Required,
            .ResponseColumnIndex = 0, .PredictorColumnIndices = {2, 3}, .IncludeIntercept = False, .MinimumCompleteRows = 1}
        Dim options = New CoxAnalysisOptions(config, 1, 4, New CoxOptions With {.Ties = ties, .RobustVariance = True})
        AssertFailure(Run(data, options), CoxFitStatus.MonotoneLikelihood)
    End Sub

    Private Shared Sub AssertFailure(fit As CoxAnalysisResult, expected As CoxFitStatus)
        Assert.AreEqual(expected, fit.FitStatus)
        Assert.IsNotNull(fit.WriteBlockReason)
        Assert.IsFalse(fit.Tables.Any(Function(table) table.Id = "table-cox-coefficients"))
        Assert.IsTrue(fit.Document.Artifacts.OfType(Of OutputDiagnosticArtifact)().Any(
            Function(artifact) artifact.Code = CoxAnalysisResult.UnsafeWriteCode AndAlso artifact.Severity = OutputDiagnosticSeverity.Fault))
    End Sub

    Private Shared Function Settings(ties As TieMethod, Optional stratum As Integer = -1,
                                     Optional residuals As Boolean = False, Optional iterations As Integer = 50,
                                     Optional starts As Double() = Nothing) As CoxAnalysisOptions
        Return New CoxAnalysisOptions(New SpreadsheetModelParseOptions With {
            .Header = SpreadsheetHeaderMode.Required, .Missing = SpreadsheetIncompleteObservationPolicy.Skip,
            .ResponseColumnIndex = 0, .PredictorColumnIndices = {2}, .IncludeIntercept = False, .MinimumCompleteRows = 1},
            1, stratum, New CoxOptions With {.Ties = ties, .ReturnCovariance = True, .AllResiduals = residuals,
            .MaximumIterations = iterations}, starts)
    End Function

    Private Shared Function Run(data As SpreadsheetRangeData, options As CoxAnalysisOptions) As CoxAnalysisResult
        Return CoxApplicationService.RunRangeSet(New SpreadsheetRangeSetData With {.Ranges = New List(Of SpreadsheetRangeData) From {data}}, options)
    End Function

    Private Shared Function Cell(fit As CoxAnalysisResult, id As String, row As Integer, column As Integer) As Object
        Return fit.Tables.Single(Function(table) table.Id = "table-cox-" & id).Model.Values(row, column)
    End Function

    Private Shared Function Number(fit As CoxAnalysisResult, id As String, row As Integer, column As Integer) As Double
        Dim value = Cell(fit, id, row, column)
        Assert.IsNotNull(value)
        Return CDbl(value)
    End Function

    Private Shared Function Row(ParamArray values As Object()) As Object()
        Return values
    End Function

    Private Shared Function Range(rows As Object()()) As SpreadsheetRangeData
        Dim data As New SpreadsheetRangeData With {.StartRow = 35, .StartColumn = 8, .RowCount = rows.Length + 1,
            .ColumnCount = rows(0).Length, .WorkbookId = "workbook", .WorksheetId = "worksheet"}
        data.Rows.Add({"Time", "Status", "X", "Stratum"}.Take(data.ColumnCount).Select(Function(name) SpreadsheetCellValue.TextCell(name)).ToList())
        For Each values In rows
            Dim cells As New List(Of SpreadsheetCellValue)
            For Each value In values
                If value Is Nothing Then
                    cells.Add(SpreadsheetCellValue.BlankCell())
                ElseIf TypeOf value Is SpreadsheetCellValue Then
                    cells.Add(DirectCast(value, SpreadsheetCellValue))
                ElseIf TypeOf value Is String Then
                    cells.Add(SpreadsheetCellValue.TextCell(CStr(value)))
                Else
                    cells.Add(SpreadsheetCellValue.NumberCell(CDbl(value)))
                End If
            Next
            data.Rows.Add(cells)
        Next
        Return data
    End Function
End Class
