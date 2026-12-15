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
Public Class WilcoxonSignedRankWorkflowTests
    <DataTestMethod>
    <DataRow(False, False)>
    <DataRow(False, True)>
    <DataRow(True, False)>
    <DataRow(True, True)>
    Public Sub MissingPairsUseOneImmutablePrimaryAndSupplementSequence(includeSign As Boolean, includeDescription As Boolean)
        Dim selected As New SpreadsheetPairedRangeInput(Column(20, 1, "Before", 10, 20, Nothing, 40, 50, 60),
                                                        Column(20, 11, "After", 7, Nothing, 32, 42, 45, 58))
        Dim options As New WilcoxonSignedRankAnalysisOptions(0.1R, includeSign, includeDescription)
        Dim result = WilcoxonSignedRankApplicationService.Run(selected, options)
        Dim input = result.Input
        Dim inference = result.Inference
        CollectionAssert.AreEqual(New Integer() {21, 24, 25, 26}, input.Pairs.Select(Function(pair) pair.First.WorksheetRow).ToArray())
        CollectionAssert.AreEqual(New Double() {3, -2, 5, 2}, inference.Differences.ToArray())
        CollectionAssert.AreEqual(New Double() {3, 1.5, 4, 1.5}, inference.SignedRanks.ToArray())
        Assert.AreEqual(6, input.Provenance.CandidateRowCount)
        Assert.AreEqual(2, input.Provenance.ExcludedPairCount)
        Assert.AreEqual(4, inference.SampleSize)
        Assert.AreEqual(4, inference.NonzeroDifferenceCount)
        Assert.AreEqual(3, inference.PositiveDifferenceCount)
        Assert.AreEqual(1, inference.NegativeDifferenceCount)
        Assert.AreEqual(8.5R, inference.PositiveRankSum, 0.0R)
        Assert.AreEqual(0.269294136719737R, inference.ApproximateP.Value, 0.000000000001R)
        Assert.AreEqual(6L, inference.ExactCounts.TwoSided)
        Assert.AreEqual(15L, inference.ExactCounts.Lower)
        Assert.AreEqual(3L, inference.ExactCounts.Upper)
        Assert.AreEqual(16L, inference.ExactCounts.Total)
        Assert.AreEqual(2.25R, inference.ShiftEstimate.Value, 0.0R)
        Assert.AreEqual(WilcoxonShiftUnavailableReason.TiesOrZeros, inference.ShiftUnavailableReason)
        Assert.AreEqual(2 + If(includeSign, 1, 0) + If(includeDescription, 1, 0), result.Tables.Count)
        Dim primary = result.Tables(0).Model
        Assert.AreEqual(4, primary.PvalueCells.Count)
        Assert.AreEqual(0.375R, CDbl(primary.Values(6, 1)), 0.0R)
        Dim shift = result.Tables(1).Model
        Assert.AreEqual(0.9R, CDbl(shift.Values(2, 1)), 0.0R)
        Assert.IsNull(shift.Values(3, 1))
        Assert.AreEqual(0, shift.PvalueCells.Count)
        If includeSign Then
            Assert.AreEqual("Sign Test", result.Tables(2).Model.Values(0, 0))
            Assert.AreEqual(0.625R, inference.SignP.Value, 0.000000000000001R)
        Else
            Assert.IsFalse(inference.SignP.HasValue)
        End If
        If includeDescription Then
            Dim summary = result.Tables.Last().Model
            Assert.AreEqual("Descriptive Statistics", summary.Values(0, 0))
            Assert.AreEqual("Before", summary.Values(1, 1))
            Assert.AreEqual("After", summary.Values(1, 2))
            Assert.AreEqual("Difference: Before - After", summary.Values(1, 3))
            Assert.AreEqual(4, summary.Values(2, 3))
        End If
        Dim replay = WilcoxonSignedRankApplicationService.Run(input, options)
        Assert.AreEqual(inference.ApproximateP, replay.Inference.ApproximateP)
        CollectionAssert.AreEqual(inference.Differences.ToArray(), replay.Inference.Differences.ToArray())
    End Sub

    <TestMethod>
    Public Sub ReversedRolesReflectTheShiftAndExchangeExactTails()
        Dim first = Column(20, 11, "First", 11, 12, 13, 14, 15, 16)
        Dim second = Column(20, 1, "Second", 10, 10, 10, 10, 10, 10)
        Dim forward = WilcoxonSignedRankApplicationService.Run(New SpreadsheetPairedRangeInput(first, second), Nothing).Inference
        Dim reverse = WilcoxonSignedRankApplicationService.Run(New SpreadsheetPairedRangeInput(second, first), Nothing).Inference
        Assert.AreEqual(21.0R, forward.PositiveRankSum, 0.0R)
        Assert.AreEqual(0.0R, reverse.PositiveRankSum, 0.0R)
        Assert.AreEqual(0.036031686218234R, forward.ApproximateP.Value, 0.000000000001R)
        Assert.AreEqual(forward.ApproximateP, reverse.ApproximateP)
        Assert.AreEqual(-forward.Z.Value, reverse.Z.Value, 0.0R)
        Assert.AreEqual(forward.ExactCounts.Lower, reverse.ExactCounts.Upper)
        Assert.AreEqual(forward.ExactCounts.Upper, reverse.ExactCounts.Lower)
        Assert.AreEqual(3.5R, forward.ShiftEstimate.Value, 0.0R)
        Assert.AreEqual(WilcoxonIntervalMethod.Exact, forward.ShiftIntervalMethod)
        Assert.AreEqual(1.0R, forward.ShiftLower.Value, 0.0R)
        Assert.AreEqual(6.0R, forward.ShiftUpper.Value, 0.0R)
        Assert.AreEqual(0.96875R, forward.AttainedConfidenceLevel.Value, 0.0R)
        Assert.AreEqual(-6.0R, reverse.ShiftLower.Value, 0.0R)
        Assert.AreEqual(-1.0R, reverse.ShiftUpper.Value, 0.0R)
    End Sub

    <TestMethod>
    Public Sub ZeroPairsRetainTheConventionAndDoNotPublishUnavailablePValueRoles()
        Dim negativeZero = BitConverter.Int64BitsToDouble(Long.MinValue)
        Dim selected As New SpreadsheetPairedRangeInput(Column(10, 1, "X", negativeZero, 1, 2, 3), Column(10, 9, "Y", 0, 1, 2, 3))
        Dim result = WilcoxonSignedRankApplicationService.Run(selected, Nothing)
        Assert.AreEqual(Long.MinValue, BitConverter.DoubleToInt64Bits(result.Input.Pairs(0).First.Value))
        Assert.AreEqual(Long.MinValue, BitConverter.DoubleToInt64Bits(result.Inference.Differences(0)))
        Assert.AreEqual(WilcoxonInferenceStatus.NoNonzeroDifferences, result.Inference.Status)
        Assert.IsFalse(result.Inference.Z.HasValue)
        Assert.AreEqual(1.0R, result.Inference.ApproximateP.Value, 0.0R)
        Assert.IsNull(result.Inference.ExactCounts)
        Assert.AreEqual(0.0R, result.Inference.ShiftEstimate.Value, 0.0R)
        Assert.AreEqual(1.0R, result.Inference.SignP.Value, 0.0R)
        Dim primary = result.Tables(0).Model
        Assert.IsNull(primary.Values(4, 1))
        Assert.IsNull(primary.Values(6, 1))
        Assert.AreEqual(5, primary.PvalueCells.Single().BodyRow)
        Assert.IsFalse(result.Tables.Last().Model.PvalueCells.Any(Function(address) address.BodyColumn = 4))
        Assert.IsTrue(result.Warnings.Any(Function(warning) warning.Code = "WILCOXON_NO_NONZERO_DIFFERENCES"))
    End Sub

    <TestMethod>
    Public Sub OverflowReturnsAValidationIssueAtTheOriginallyAdmittedRow()
        Dim selected As New SpreadsheetPairedRangeInput(Column(20, 1, "X", 2.0R, 1.0E308), Column(20, 9, "Y", 1.0R, -1.0E308))
        Dim skipped As IReadOnlyList(Of SpreadsheetValidationIssue) = Nothing
        Dim rejected = WilcoxonSignedRankApplicationService.AdmitWithDiagnostics(selected, SpreadsheetHeaderMode.Auto, UnexpectedNumericCellPolicy.Error, skipped)
        Assert.IsFalse(rejected.Success)
        Assert.IsNull(rejected.Data)
        Dim issue = rejected.Validation.Issues.Single(Function(item) item.Severity = SpreadsheetValidationSeverity.[Error])
        Assert.AreEqual("wilcoxon.difference-nonfinite", issue.Code)
        Assert.AreEqual(22, issue.WorksheetRow)
        Assert.AreEqual(1, issue.WorksheetColumn)
        Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() WilcoxonSignedRankApplicationService.Run(selected, Nothing))
    End Sub

    <TestMethod>
    Public Sub OffsetRolesRetainRowsAndPreviouslyCapturedNumericBits()
        Dim first = Column(20, 1, 999, 888, 9, 13, 15, 20)
        Dim second = Column(22, 11, 8, 14, 12, 17, 777, 666)
        Dim source As New SpreadsheetPairedRangeInput(first, second)
        first.Rows(2)(0).NumberValue = 400
        Dim options As New WilcoxonSignedRankAnalysisOptions(header:=SpreadsheetHeaderMode.None)
        Dim result = WilcoxonSignedRankApplicationService.Run(source, options)
        CollectionAssert.AreEqual(New Integer() {22, 23, 24, 25}, result.Input.Pairs.Select(Function(pair) pair.First.WorksheetRow).ToArray())
        CollectionAssert.AreEqual(New Double() {1, -1, 3, 3}, result.Inference.Differences.ToArray())
        Assert.AreEqual(0.26520539259150755R, result.Inference.ApproximateP.Value, 0.000000000001R)
        Using canceled As New CancellationTokenSource()
            canceled.Cancel()
            Assert.ThrowsException(Of OperationCanceledException)(Sub() WilcoxonSignedRankApplicationService.Run(result.Input, options, canceled.Token))
        End Using
    End Sub

    Private Shared Function Column(start As Integer, columnIndex As Integer, ParamArray values As Object()) As SpreadsheetRangeData
        Dim letter = SpreadsheetRangeAddress.ColumnLetters(columnIndex)
        Dim source As New SpreadsheetRangeData With {
            .WorkbookId = "workbook", .WorkbookName = "Book", .WorksheetId = "sheet", .WorksheetName = "Input", .SelectionRevision = "lease",
            .StartColumn = columnIndex, .StartRow = start, .ColumnCount = 1, .RowCount = values.Length,
            .Address = letter & start.ToString(CultureInfo.InvariantCulture) & ":" & letter & (start + values.Length - 1).ToString(CultureInfo.InvariantCulture)
        }
        For Each raw In values
            Dim cell As SpreadsheetCellValue
            If raw Is Nothing Then
                cell = SpreadsheetCellValue.BlankCell()
            ElseIf TypeOf raw Is String Then
                cell = SpreadsheetCellValue.TextCell(CStr(raw))
            Else
                cell = SpreadsheetCellValue.NumberCell(Convert.ToDouble(raw, CultureInfo.InvariantCulture))
            End If
            source.Rows.Add(New List(Of SpreadsheetCellValue) From {cell})
        Next
        Return source
    End Function
End Class
