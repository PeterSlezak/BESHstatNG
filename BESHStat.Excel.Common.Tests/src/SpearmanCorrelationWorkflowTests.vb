Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.nonparametric
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class SpearmanCorrelationWorkflowTests
    <TestMethod>
    Public Sub OffsetRangesRetainSourceRowsAndBothMethodsWithoutAPlot()
        Dim selected As New SpreadsheetPairedRangeInput(Column(20, 1, 999, 888, 9, 13, 15, 20),
                                                        Column(22, 11, 8, 14, 12, 17, 777, 666))
        Dim options As New SpearmanCorrelationAnalysisOptions(0.1R, header:=SpreadsheetHeaderMode.None)
        Dim result = SpearmanCorrelationApplicationService.Run(selected, options)
        Dim typed = SpearmanCorrelationApplicationService.Run(result.Input, options)
        CollectionAssert.AreEqual({22, 23, 24, 25}, result.Input.Pairs.Select(Function(pair) pair.First.WorksheetRow).ToArray())
        CollectionAssert.AreEqual({3, 4, 5, 6}, result.Input.Pairs.Select(Function(pair) pair.First.SelectedRow).ToArray())
        CollectionAssert.AreEqual({1, 2, 3, 4}, result.Input.Pairs.Select(Function(pair) pair.Second.SelectedRow).ToArray())
        Assert.AreEqual(0.8R, result.Inference.Rho, 0.000000000001R)
        Assert.AreEqual(0.2R, result.Inference.P, 0.000000000001R)
        Assert.AreEqual(1.0R / 3.0R, result.Inference.ExactP, 0.000000000001R)
        Assert.AreEqual(result.Inference.Rho, typed.Inference.Rho)
        Assert.AreEqual(result.Inference.ExactLower, typed.Inference.ExactLower)
        Assert.AreEqual(result.Inference.ExactUpper, typed.Inference.ExactUpper)
        Assert.AreEqual(0.1R, result.Inference.Alpha)
        Assert.IsTrue(result.Inference.HasConfidenceInterval)
        Assert.AreEqual(2, result.Tables.Count)
        Dim primary = result.Tables(0).Model
        Assert.AreEqual(10, primary.RowCount)
        CollectionAssert.AreEqual({4, 5, 6, 7, 8, 9}, primary.PvalueCells.Select(Function(cell) cell.BodyRow).ToArray())
        Assert.IsTrue(primary.PvalueCells.All(Function(cell) cell.BodyColumn = 2))
        Dim description = result.Tables(1).Model
        Assert.AreEqual(3, description.ColumnCount)
        Assert.AreEqual("Series 1", description.Values(1, 1))
        Assert.AreEqual("Series 2", description.Values(1, 2))
        CollectionAssert.AreEqual({2, 3}, description.PvalueCells.Select(Function(cell) cell.BodyColumn).ToArray())
        Assert.IsFalse(description.Values.Cast(Of Object)().OfType(Of String)().Any(Function(value) value.Contains("Difference:")))
    End Sub

    <TestMethod>
    Public Sub MissingPairsStayExcludedAndEqualRoleLabelsSurvive()
        Dim source As New SpreadsheetPairedRangeInput(Column(20, 1, "Measurement", 10, 20, Nothing, 40, 50, 60),
                                                      Column(20, 11, "Measurement", 7, Nothing, 32, 42, 45, 58))
        Dim options As New SpearmanCorrelationAnalysisOptions()
        Dim result = SpearmanCorrelationApplicationService.Run(source, options)
        CollectionAssert.AreEqual({21, 24, 25, 26}, result.Input.Pairs.Select(Function(pair) pair.First.WorksheetRow).ToArray())
        Assert.AreEqual(2, result.Input.Provenance.ExcludedPairCount)
        Assert.AreEqual(1.0R, result.Inference.Rho, 0.0R)
        Assert.AreEqual(0.0R, result.Inference.P, 0.0R)
        Assert.AreEqual(2.0R / 24.0R, result.Inference.ExactP, 0.000000000001R)
        Assert.IsFalse(result.Inference.HasConfidenceInterval)
        Assert.IsNull(result.Tables(0).Model.Values(3, 1))
        Assert.AreEqual("Measurement", result.Tables(1).Model.Values(1, 1))
        Assert.AreEqual("Measurement", result.Tables(1).Model.Values(1, 2))
    End Sub

    <TestMethod>
    Public Sub UnavailableFieldsAreBlankAndCountsAndAdmittedValuesStayDistinct()
        Dim options As New SpearmanCorrelationAnalysisOptions(includeDescriptive:=False, header:=SpreadsheetHeaderMode.None)
        Dim constant = SpearmanCorrelationApplicationService.Run(
            New SpreadsheetPairedRangeInput(Column(1, 1, 8, 8, 8), Column(1, 2, 1, 2, 3)), options)
        Assert.AreEqual(SpearmanUnavailableReason.ConstantRanks, constant.Inference.UnavailableReason)
        Assert.IsFalse(constant.Inference.RhoAvailable)
        Assert.IsFalse(constant.Inference.TAvailable)
        Assert.IsFalse(constant.Inference.ExactAvailable)
        Dim unavailable = constant.Tables.Single().Model
        Assert.AreEqual(8, unavailable.RowCount)
        Assert.AreEqual(3, unavailable.Values(1, 1))
        Assert.IsTrue(Enumerable.Range(2, 6).All(Function(row) unavailable.Values(row, 1) Is Nothing))
        Assert.AreEqual(0, unavailable.PvalueCells.Count)
        Assert.IsTrue(constant.Warnings.Any(Function(warning) warning.Code = "SPEARMAN_RHO_UNAVAILABLE"))

        Dim two = SpearmanCorrelationApplicationService.Run(
            New SpreadsheetPairedRangeInput(Column(1, 1, 1, 2), Column(1, 2, 2, 1)), options)
        Assert.AreEqual(-1.0R, two.Inference.Rho, 0.0R)
        Assert.IsFalse(two.Inference.TAvailable)
        Assert.AreEqual(1.0R, two.Inference.ExactP, 0.0R)
        Assert.AreEqual(3, two.Tables.Single().Model.PvalueCells.Count)
        Assert.IsNull(two.Tables.Single().Model.Values(4, 1))
        Assert.AreEqual(1.0R, two.Tables.Single().Model.Values(7, 1))

        Dim empty = SpearmanCorrelationApplicationService.Run(
            New SpreadsheetPairedNumericInput("X", "Y", Array.Empty(Of SpreadsheetNumericPair)()), options)
        Assert.AreEqual(0, empty.Inference.SampleSize)
        Assert.AreEqual(SpearmanUnavailableReason.InsufficientPairs, empty.Inference.UnavailableReason)
        Assert.IsNull(empty.Tables.Single().Model.Values(2, 1))
    End Sub

    <TestMethod>
    Public Sub OptionsAndPairedWarningsRetainOriginalRolesAndSupportCancellation()
        Assert.AreEqual(0.001R, New SpearmanCorrelationAnalysisOptions(0.001R).Alpha)
        Assert.AreEqual(0.999R, New SpearmanCorrelationAnalysisOptions(0.999R).Alpha)
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Function() New SpearmanCorrelationAnalysisOptions(0.0001R))
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Function() New SpearmanCorrelationAnalysisOptions(Double.NaN))
        Dim source As New SpreadsheetPairedRangeInput(
            Column(8, 3, 1, "ignored", 3, 4), Column(8, 9, 2, 90, 4, 6))
        Dim skipped As IReadOnlyList(Of SpreadsheetValidationIssue) = Nothing
        Dim parsed = SpearmanCorrelationApplicationService.AdmitWithDiagnostics(source, SpreadsheetHeaderMode.None, UnexpectedNumericCellPolicy.Warn, skipped)
        Assert.IsTrue(parsed.Success)
        Assert.AreEqual(1, skipped.Count)
        Assert.AreEqual(9, skipped(0).WorksheetRow)
        Assert.AreEqual(3, skipped(0).WorksheetColumn)
        Assert.IsFalse(SpearmanCorrelationApplicationService.AdmitWithDiagnostics(source, SpreadsheetHeaderMode.None,
            UnexpectedNumericCellPolicy.Error, skipped).Success)
        Using canceled As New CancellationTokenSource()
            canceled.Cancel()
            Assert.ThrowsException(Of OperationCanceledException)(
                Sub() SpearmanCorrelationApplicationService.Run(parsed.Data, Nothing, canceled.Token))
        End Using
    End Sub

    <TestMethod>
    Public Sub DetachedNumericalPairsCannotClaimUnverifiedWorksheetPositions()
        Dim admitted As New SpreadsheetPairedNumericInput("X", "Y",
            {New SpreadsheetNumericPair(New SpreadsheetNumericObservation(10.0R, 1, 1, 0, 0),
                                        New SpreadsheetNumericObservation(11.0R, 1, 2, 0, 0)),
             New SpreadsheetNumericPair(New SpreadsheetNumericObservation(20.0R, 2, 1, 0, 0),
                                        New SpreadsheetNumericObservation(21.0R, 2, 2, 0, 0))})
        Dim result = SpearmanCorrelationApplicationService.Run(admitted, New SpearmanCorrelationAnalysisOptions(includeDescriptive:=False))
        Assert.AreEqual(1.0R, result.Inference.Rho, 0.0R)
        Assert.IsNull(result.Input.Provenance)
        Dim forged As New SpreadsheetPairedNumericInput("X", "Y",
            {New SpreadsheetNumericPair(New SpreadsheetNumericObservation(10.0R, 1, 1, 20, 1),
                                        New SpreadsheetNumericObservation(11.0R, 1, 2, 20, 2))})
        Assert.ThrowsException(Of ArgumentException)(Function() SpearmanCorrelationApplicationService.Run(forged, Nothing))
    End Sub

    Private Shared Function Column(start As Integer, index As Integer, ParamArray values As Object()) As SpreadsheetRangeData
        Dim letter = SpreadsheetRangeAddress.ColumnLetters(index)
        Dim rows As New SpreadsheetRangeData With {.WorkbookId = "id", .WorkbookName = "Book", .WorksheetId = "worksheet",
            .WorksheetName = "Input", .SelectionRevision = "capture", .StartColumn = index, .StartRow = start,
            .ColumnCount = 1, .RowCount = values.Length,
            .Address = letter & start.ToString(CultureInfo.InvariantCulture) & ":" & letter & (start + values.Length - 1).ToString(CultureInfo.InvariantCulture)}
        For Each raw In values
            Dim cell As SpreadsheetCellValue
            If raw Is Nothing Then
                cell = SpreadsheetCellValue.BlankCell()
            ElseIf TypeOf raw Is String Then
                cell = SpreadsheetCellValue.TextCell(CStr(raw))
            Else
                cell = SpreadsheetCellValue.NumberCell(Convert.ToDouble(raw, CultureInfo.InvariantCulture))
            End If
            rows.Rows.Add(New List(Of SpreadsheetCellValue) From {cell})
        Next
        Return rows
    End Function
End Class
