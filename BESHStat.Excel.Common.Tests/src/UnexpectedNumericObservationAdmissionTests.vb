Option Explicit On
Option Strict On

Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class UnexpectedNumericObservationAdmissionTests
    Private Shared Function Vector(start As Integer, column As Integer, ParamArray cells As SpreadsheetCellValue()) As SpreadsheetRangeData
        Return New SpreadsheetRangeData With {.StartRow = start, .StartColumn = column, .ColumnCount = 1, .RowCount = cells.Length,
            .Rows = cells.Select(Function(cell) New List(Of SpreadsheetCellValue) From {cell}).ToList()}
    End Function

    <DataTestMethod>
    <DataRow(UnexpectedNumericCellPolicy.Ignore, SpreadsheetValidationSeverity.Information)>
    <DataRow(UnexpectedNumericCellPolicy.Warn, SpreadsheetValidationSeverity.Warning)>
    Public Sub IndependentVectorsKeepRawBitsAndLocations(policy As UnexpectedNumericCellPolicy, severity As SpreadsheetValidationSeverity)
        Dim serial = SpreadsheetCellValue.NumberCell(2)
        serial.NumberFormat = "m/d/yyyy"
        Dim first = Vector(8, 2, SpreadsheetCellValue.TextCell("A"), SpreadsheetCellValue.NumberCell(-0.0R),
                           SpreadsheetCellValue.ErrorCell("#DIV/0!"), SpreadsheetCellValue.BlankCell(), serial)
        Dim second = Vector(24, 7, SpreadsheetCellValue.TextCell("B"), SpreadsheetCellValue.NumberCell(-3),
                            SpreadsheetCellValue.BooleanCell(True), SpreadsheetCellValue.TextCell("4"), SpreadsheetCellValue.NumberCell(0),
                            SpreadsheetCellValue.NumberCell(5))
        Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() IndependentSampleAdmission.Parse(first, second, SpreadsheetHeaderMode.Required))
        Dim skipped As IReadOnlyList(Of SpreadsheetValidationIssue) = Nothing
        Dim parsed = IndependentSampleAdmission.ParseWithDiagnostics(first, second, SpreadsheetHeaderMode.Required, 2, policy, skipped)
        Assert.IsTrue(parsed.Success)
        Assert.AreEqual(0, parsed.Validation.Issues.Count)
        CollectionAssert.AreEqual({2, 3}, parsed.Data.GroupCounts)
        Assert.AreEqual(Long.MinValue, BitConverter.DoubleToInt64Bits(parsed.Data.Groups(0)(0)))
        Assert.AreEqual(0L, BitConverter.DoubleToInt64Bits(parsed.Data.Groups(1)(1)))
        Assert.AreEqual(2.0R, parsed.Data.Groups(0)(1))
        CollectionAssert.AreEqual({10, 26, 27}, skipped.Select(Function(i) i.WorksheetRow).ToArray())
        CollectionAssert.AreEqual({2, 7, 7}, skipped.Select(Function(i) i.WorksheetColumn).ToArray())
        Assert.IsTrue(skipped.All(Function(i) i.Severity = severity))
        Assert.AreEqual(SpreadsheetCellKind.CellError, first.Rows(2)(0).Kind)
    End Sub

    <DataTestMethod>
    <DataRow(False)> <DataRow(True)>
    Public Sub NonfiniteAndMalformedManagedNumbersRemainFatal(malformedKind As Boolean)
        Dim invalid = New SpreadsheetCellValue With {
            .Kind = If(malformedKind, CType(99, SpreadsheetCellKind), SpreadsheetCellKind.Number), .NumberValue = Double.PositiveInfinity}
        Dim input = Vector(0, 0, SpreadsheetCellValue.NumberCell(1), invalid, SpreadsheetCellValue.NumberCell(2))
        Dim admission As New UnexpectedNumericObservationAdmission(UnexpectedNumericCellPolicy.Warn)
        Dim vectorResult = TypedNumericRangeParsers.ParseVector(input, New SpreadsheetVectorParseOptions(), admission)
        Dim groupResult = ConfigurableGroupedNumericParser.Parse(input,
            New SpreadsheetGroupedParseOptions With {.Header = SpreadsheetHeaderMode.None, .MinimumGroups = 1}, admission)
        Assert.IsFalse(vectorResult.Success OrElse groupResult.Success)
        Assert.AreEqual(0, admission.SkippedObservations.Count)
        For Each issue In {vectorResult.Validation.Issues.Single(), groupResult.Validation.Issues.Single()}
            Assert.AreEqual("cell.invalid-value", issue.Code)
            Assert.AreEqual(2, issue.SelectedRow)
            Assert.AreEqual(0, issue.WorksheetRow)
            Assert.AreEqual(0, issue.WorksheetColumn)
        Next
    End Sub
End Class
