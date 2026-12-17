Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class KendallCorrelationWorkflowTests
    Private Shared ReadOnly NoDescription As New KendallCorrelationAnalysisOptions(includeDescriptive:=False, header:=SpreadsheetHeaderMode.None)

    <TestMethod>
    Public Sub UntiedSelectionUsesTheConcreteKendallCoefficientTailsAndConfidenceInterval()
        Dim x As Double() = {1, 2, 3, 4, 5, 6}, y As Double() = {1, 3, 2, 6, 5, 4}
        Dim result = Fit(x, y, New KendallCorrelationAnalysisOptions(0.1R, includeDescriptive:=False))
        Dim table = result.Tables.Single().Model
        Assert.AreEqual(7.0R / 15.0R, result.Inference.Tau.Value, 1.0E-15R)
        Assert.AreEqual(196.0R / 720.0R, result.Inference.ExactP.Value, 1.0E-15R)
        Assert.AreEqual(0.1R, result.Inference.Alpha)
        Assert.AreEqual(-0.052324548723503006R, CDbl(table.Values(3, 1)), 4.0E-15R)
        Assert.AreEqual(0.9856578820568364R, CDbl(table.Values(3, 2)), 4.0E-15R)
        Assert.AreEqual("Kendall's tau-b correlation coefficient", table.Values(0, 0))
        Assert.AreEqual("Tau-b", table.Values(2, 0))
        Assert.IsTrue(CStr(table.Values(3, 0)).Contains("90% Confidence Interval"))
        CollectionAssert.AreEqual({4, 5, 6, 7, 8, 9}, table.PvalueCells.Select(Function(cell) cell.BodyRow).ToArray())
        Assert.IsTrue(table.PvalueCells.All(Function(cell) cell.BodyColumn = 2))
    End Sub

    <TestMethod>
    Public Sub TiedExactInferenceUsesAbsoluteScoresAndLeavesNormalRowsBlank()
        Dim x As Double() = {1, 1, 2, 3, 3, 4}, y As Double() = {1, 2, 2, 4, 4, 3}
        Dim result = Fit(x, y)
        Dim reverse = Fit(x, y.Select(Function(value) -value).ToArray())
        Dim swapped = Fit(y, x)
        Assert.AreEqual(8.0R / 13.0R, result.Inference.Tau.Value, 1.0E-15R)
        Assert.AreEqual(84.0R / 720.0R, result.Inference.ExactP.Value, 1.0E-15R)
        Assert.AreEqual(result.Inference.Tau.Value, swapped.Inference.Tau.Value)
        Assert.AreEqual(result.Inference.ExactP.Value, swapped.Inference.ExactP.Value)
        Assert.AreEqual(result.Inference.ExactP.Value, reverse.Inference.ExactP.Value)
        Assert.AreEqual(result.Inference.ExactUpper.Value, reverse.Inference.ExactLower.Value)
        Assert.AreEqual(result.Inference.ExactLower.Value, reverse.Inference.ExactUpper.Value)
        Assert.AreEqual(0.10675413758032229R, result.Inference.NormalP.Value, 3.0E-15R)
        Assert.AreEqual(688.0R / 720.0R, result.Inference.ExactLower.Value)
        Assert.AreEqual(48.0R / 720.0R, result.Inference.ExactUpper.Value)
        Dim table = result.Tables.Single().Model
        For row = 4 To 6
            Assert.IsInstanceOfType(table.Values(row, 1), GetType(Double))
        Next
        CollectionAssert.AreEqual({4, 5, 6, 7, 8, 9}, table.PvalueCells.Select(Function(cell) cell.BodyRow).ToArray())
    End Sub

    <TestMethod>
    Public Sub SecondaryApproximationHasNoNumericExactCellAndTheDirectTailSurvives()
        Dim n11 = Enumerable.Range(1, 11).Select(Function(value) CDbl(value)).ToArray()
        Dim secondary = Fit(n11, n11.Reverse().ToArray())
        Assert.AreEqual(-1.0R, secondary.Inference.Tau.Value)
        Assert.AreEqual(2.0R / 39916800.0R, secondary.Inference.ExactP.Value)
        Assert.AreEqual(10, secondary.Tables.Single().Model.RowCount)
        Dim tied = n11.ToArray()
        tied(0) = tied(1)
        Assert.IsFalse(Fit(n11, tied).Inference.ExactP.HasValue)
        Assert.IsFalse(Fit(tied, n11).Inference.ExactP.HasValue)

        Dim n304 = Enumerable.Range(1, 304).Select(Function(value) CDbl(value)).ToArray()
        Dim strong = Fit(n304, n304.Reverse().ToArray())
        Assert.AreEqual(-1.0R, strong.Inference.Tau.Value)
        Assert.AreEqual(1.0R, strong.Inference.NormalP.Value / 4.50442808738E-149R, 2.0E-12R)
        Assert.IsTrue(strong.Inference.NormalLower.Value > 0.0R)
        Assert.AreEqual(-1.0R, strong.Inference.ConfidenceLower.Value)
        Assert.AreEqual(-1.0R, strong.Inference.ConfidenceUpper.Value)
        CollectionAssert.AreEqual({4, 5, 6}, strong.Tables.Single().Model.PvalueCells.Select(Function(cell) cell.BodyRow).ToArray())
    End Sub

    <TestMethod>
    Public Sub UndefinedAndUnsafeCoefficientCasesStayBlank()
        Assert.AreEqual(KendallUnavailableReason.InsufficientPairs, Fit({1.0R}, {2.0R}).Inference.UnavailableReason)
        Assert.AreEqual(KendallUnavailableReason.ConstantMeasurement, Fit({1.0R, 1.0R}, {2.0R, 3.0R}).Inference.UnavailableReason)
        Dim n305 = Enumerable.Range(1, 305).Select(Function(value) CDbl(value)).ToArray()
        Dim large = Fit(n305, n305)
        Assert.AreEqual(1.0R, large.Inference.Tau.Value)
        Dim cap = Enumerable.Range(1, 5001).Select(Function(value) CDbl(value)).ToArray()
        Dim refused = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() Fit(cap, cap))
        StringAssert.Contains(refused.Message, "requested 10002; allowed 10000")
        Dim small = Fit({1.0E-200R, 2.0E-200R}, {1.0E-200R, 2.0E-200R})
        Assert.AreEqual(1.0R, small.Inference.Tau.Value)
        Dim overflowWithTie = Fit({1.0R, 1.0R, 2.0R}, {-1.7E+308R, 1.7E+308R, 0.0R})
        Assert.AreEqual(0.0R, overflowWithTie.Inference.Tau.Value)
        Dim two = Fit({1.0R, 2.0R}, {2.0R, 1.0R})
        Assert.AreEqual(-1.0R, two.Inference.Tau.Value)
        Assert.AreEqual(1.0R, two.Inference.ExactP.Value)
    End Sub

    <TestMethod>
    Public Sub OffsetAndIncompletePairsRetainTheOriginalWorksheetRows()
        Dim missing As New SpreadsheetPairedRangeInput(Column(20, 1, "Measure", 10, 20, Nothing, 40, 50, 60),
                                                        Column(20, 11, "Measure", 7, Nothing, 32, 42, 45, 58))
        Dim result = KendallCorrelationApplicationService.Run(missing, New KendallCorrelationAnalysisOptions())
        CollectionAssert.AreEqual({21, 24, 25, 26}, result.Input.Pairs.Select(Function(pair) pair.First.WorksheetRow).ToArray())
        CollectionAssert.AreEqual({22, 23}, result.Input.Provenance.ExcludedPairs.Select(Function(pair) pair.FirstSource.WorksheetRow).ToArray())
        Assert.AreEqual(4, result.Tables(1).Model.Values(2, 1))
        Assert.AreEqual("Measure", result.Tables(1).Model.Values(1, 2))

        Dim offset As New SpreadsheetPairedRangeInput(Column(20, 1, 999, 888, 9, 13, 15, 20), Column(22, 11, 8, 14, 12, 17, 777, 666))
        Dim aligned = KendallCorrelationApplicationService.Run(offset, NoDescription)
        CollectionAssert.AreEqual({22, 23, 24, 25}, aligned.Input.Pairs.Select(Function(pair) pair.Second.WorksheetRow).ToArray())
        Assert.AreEqual(2.0R / 3.0R, aligned.Inference.Tau.Value, 1.0E-15R)
        Using canceled As New CancellationTokenSource()
            canceled.Cancel()
            Assert.ThrowsException(Of OperationCanceledException)(Sub() KendallCorrelationApplicationService.Run(aligned.Input, NoDescription, canceled.Token))
        End Using
    End Sub

    Private Shared Function Fit(x As Double(), y As Double(), Optional options As KendallCorrelationAnalysisOptions = Nothing) As KendallCorrelationAnalysisResult
        Dim pairs = x.Select(Function(value, row) New SpreadsheetNumericPair(New SpreadsheetNumericObservation(value, row + 1, 1, 0, 0),
                                                                             New SpreadsheetNumericObservation(y(row), row + 1, 2, 0, 0)))
        Return KendallCorrelationApplicationService.Run(New SpreadsheetPairedNumericInput("X", "Y", pairs), If(options, NoDescription))
    End Function

    Private Shared Function Column(start As Integer, index As Integer, ParamArray values As Object()) As SpreadsheetRangeData
        Dim letter = SpreadsheetRangeAddress.ColumnLetters(index)
        Dim range As New SpreadsheetRangeData With {.WorkbookId = "id", .WorkbookName = "Book", .WorksheetId = "worksheet",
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
            range.Rows.Add(New List(Of SpreadsheetCellValue) From {cell})
        Next
        Return range
    End Function
End Class
