Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG.Core.parametric
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class HotellingApplicationServiceTests
    Private Shared ReadOnly Sample As Double(,) = {{1.0R, 9.0R}, {3.0R, 8.0R}, {5.0R, 10.0R}, {7.0R, 12.0R}, {9.0R, 11.0R}}
    Private Shared ReadOnly Partner As Double(,) = {{4.0R, 8.0R}, {5.0R, 10.0R}, {4.0R, 10.0R}, {3.0R, 9.0R}, {4.0R, 13.0R}}
    Private Shared ReadOnly Other As Double(,) = {{3.0R, 9.0R}, {3.0R, 11.0R}, {5.0R, 9.0R}, {5.0R, 11.0R}}
    Private Const Tolerance As Double = 1.0E-10R

    <TestMethod>
    Public Sub OneSampleRetainsSourceCoordinatesLiteralDuplicateCaptionsAndNumericIntervals()
        Const literal As String = "  =Žltý  "
        Dim first = Area(Sample, 22, 7, literal, literal)
        Dim nullVector = Area(New Double(,) {{4.0R, 10.0R}}, 2, 20)
        Dim options As New HotellingAnalysisOptions(HotellingMeanTestMode.OneSample)
        Dim result = HotellingApplicationService.Run(Selection(first, nullVector), options)
        Assert.AreEqual(0.639500875304872R, result.Fit.Primary.UpperTailProbability, Tolerance)
        Assert.AreEqual(first.Address, result.FirstSource.SourceAddress)
        Assert.AreEqual(first.WorkbookId, result.FirstSource.WorkbookId)
        Assert.AreEqual(first.WorksheetId, result.FirstSource.WorksheetId)
        Assert.AreEqual(first.SelectionId, result.FirstSource.SelectionId)
        CollectionAssert.AreEqual({23, 24, 25, 26, 27}, PhysicalRows(result.FirstRows))
        Assert.AreEqual(2, result.SecondRows(0).WorksheetRow)
        Assert.AreEqual(20, result.SecondRows(0).Values(0).WorksheetColumn)
        Assert.AreEqual(literal, result.FirstSource.Columns(0).Name)
        Assert.AreEqual(literal, result.FirstSource.Columns(1).Name)
        Dim table = result.Output.Artifacts.OfType(Of OutputTableArtifact)().
            Single(Function(item) item.Id = "table-hotelling-coordinates").Model
        Dim row = table.TitleRows + table.HeaderTopRows
        Assert.AreEqual(literal, CStr(table.Values(row, 0)))
        Assert.AreEqual(literal, CStr(table.Values(row + 1, 0)))
        Assert.AreEqual(7, CInt(table.Values(row, 1)))
        Assert.AreEqual(8, CInt(table.Values(row + 1, 1)))
        Assert.AreEqual(4.0R, CDbl(table.Values(row, 4)), Tolerance)
        Assert.AreEqual(5.0R, CDbl(table.Values(row, 5)), Tolerance)
        Assert.AreEqual(-2.1375418722586943R, CDbl(table.Values(row, 8)), Tolerance)
        Assert.AreEqual(12.137541872258694R, CDbl(table.Values(row, 9)), Tolerance)
        CollectionAssert.AreEqual({"23–27 | 2–6"}, SourceLines(result, "first"))
        CollectionAssert.AreEqual({"2 | 1"}, SourceLines(result, "second"))
        first.Rows(1)(0).NumberValue = 999.0R
        Assert.AreEqual(1.0R, result.FirstSource.Cell(0, 0).NumberValue)
    End Sub

    <TestMethod>
    Public Sub PairedDropsTheUnionOfIncompletePhysicalRows()
        Dim first = Area(Sample, 21, 7, "X", "Y")
        Dim second = Area(Partner, 21, 11, "X (post)", "Y (post)")
        first.Rows(2)(0) = SpreadsheetCellValue.BlankCell()
        second.Rows(3)(1) = SpreadsheetCellValue.BlankCell()
        Dim options As New HotellingAnalysisOptions(HotellingMeanTestMode.Paired)
        Dim result = HotellingApplicationService.Run(Selection(first, second), options)
        CollectionAssert.AreEqual({22, 25, 26}, PhysicalRows(result.FirstRows))
        CollectionAssert.AreEqual({22, 25, 26}, PhysicalRows(result.SecondRows))
        Assert.AreEqual(3, result.Fit.FirstCount)
        Assert.AreEqual(3, result.Fit.SecondCount)
        Assert.AreEqual(2.0R, result.Fit.Coordinates(0).Estimate, Tolerance)
        Assert.AreEqual(2.0R / 3.0R, result.Fit.Coordinates(1).Estimate, Tolerance)
        CollectionAssert.AreEquivalent({23, 24}, result.Validation.Issues.
            Where(Function(issue) issue.Code = "hotelling.incomplete-pair").Select(Function(issue) issue.WorksheetRow).ToArray())
        CollectionAssert.AreEqual({"22 | 2", "25–26 | 5–6"}, SourceLines(result, "first"))
        CollectionAssert.AreEqual({"22 | 2", "25–26 | 5–6"}, SourceLines(result, "second"))
    End Sub

    <TestMethod>
    Public Sub PairedIntersectsOriginalOffsetRangesAndDoesNotZipByOrdinal()
        Dim first = Area(Sample, 21, 7, "X", "Y")
        Dim second = Area(Partner, 22, 11, "X", "Y")
        Dim options As New HotellingAnalysisOptions(HotellingMeanTestMode.Paired)
        Dim result = HotellingApplicationService.Run(Selection(first, second), options)
        CollectionAssert.AreEqual({23, 24, 25, 26}, PhysicalRows(result.FirstRows))
        CollectionAssert.AreEqual({23, 24, 25, 26}, PhysicalRows(result.SecondRows))
        CollectionAssert.AreEqual({2, 3, 4, 5}, result.SecondRows.Select(Function(row) row.SelectedRow).ToArray())
        Assert.AreEqual(3.6R, result.Fit.Primary.TSquared, Tolerance)
        CollectionAssert.AreEquivalent({22, 27}, result.Validation.Issues.
            Where(Function(issue) issue.Code = "hotelling.unmatched-row").Select(Function(issue) issue.WorksheetRow).ToArray())
        Dim shortSample = Area(Other, 21, 11, "X", "Y")
        Dim shorter = HotellingApplicationService.Run(Selection(first, shortSample), options)
        CollectionAssert.AreEqual({22, 23, 24, 25}, PhysicalRows(shorter.FirstRows))
        CollectionAssert.AreEqual({22, 23, 24, 25}, PhysicalRows(shorter.SecondRows))
        Assert.IsTrue(HotellingApplicationService.Validate(Selection(first, Area(Other, 45, 11, "X", "Y")), options).
            Issues.Any(Function(issue) issue.Code = "hotelling.no-common-rows"))
        second.WorksheetId = "other.sheet"
        Assert.IsTrue(HotellingApplicationService.Validate(Selection(first, second), options).
            Issues.Any(Function(issue) issue.Code = "hotelling.alignment"))
    End Sub

    <TestMethod>
    Public Sub IndependentAcceptsSeparateMasksAndRetainsNativeCellErrorEvidence()
        Dim first = Area(Sample, 21, 7, "X", "Y")
        Dim second = Area(Other, 22, 11, "X", "Y")
        first.Rows(2)(0) = SpreadsheetCellValue.BlankCell()
        first.Rows(4)(1) = New SpreadsheetCellValue With {.Kind = SpreadsheetCellKind.CellError, .TextValue = "#VALUE!", .NativeErrorCode = "value"}
        second.Rows(1)(0) = SpreadsheetCellValue.BlankCell()
        Dim result = HotellingApplicationService.Run(Selection(first, second), Nothing)
        CollectionAssert.AreEqual({22, 24, 26}, PhysicalRows(result.FirstRows))
        CollectionAssert.AreEqual({24, 25, 26}, PhysicalRows(result.SecondRows))
        Assert.AreEqual("value", result.FirstSource.Cell(3, 1).NativeErrorCode)
        Assert.AreEqual(25, result.FirstSource.Cell(3, 1).WorksheetRow)
        Assert.AreEqual(0.4545454545454559R, result.Fit.Primary.TSquared, Tolerance)
        Assert.AreEqual(0.8509124826567785R, result.Fit.Primary.UpperTailProbability, Tolerance)
        Assert.IsFalse(result.Fit.BoxMProbability.HasValue)
        Assert.IsTrue(result.Warnings.Any(Function(warning) warning.Code = "cell.excel-error"))
        Assert.IsTrue(result.Warnings.Any(Function(warning) warning.Code = "hotelling.box-m-unavailable"))
    End Sub

    <TestMethod>
    Public Sub NullMustBeOneNumericRowAndInvalidOptionsDoNotFallBack()
        Dim first = Area(Sample, 22, 7, "X", "Y")
        Dim nullVector = Area(New Double(,) {{4.0R, 10.0R}}, 2, 20)
        nullVector.Rows(0)(1) = SpreadsheetCellValue.TextCell("10")
        Dim options As New HotellingAnalysisOptions(HotellingMeanTestMode.OneSample)
        Dim report = HotellingApplicationService.Validate(Selection(first, nullVector), options)
        Assert.IsTrue(report.HasErrors)
        Assert.IsTrue(report.Issues.Any(Function(issue) issue.WorksheetColumn = 21 AndAlso issue.Code = "blocks.numeric"))
        Assert.IsTrue(HotellingApplicationService.Validate(Selection(first, Area(Other, 2, 20)), options).
            Issues.Any(Function(issue) issue.Code = "hotelling.null-shape"))
        Assert.IsTrue(HotellingApplicationService.Validate(Selection(first, Area(New Double(,) {{4.0R, 10.0R}}, 2, 20)),
            New HotellingAnalysisOptions(HotellingMeanTestMode.OneSample, alpha:=1.0R)).
            Issues.Any(Function(issue) issue.Code = "hotelling.alpha"))
        first.Rows(0)(1) = SpreadsheetCellValue.NumberCell(10.0R)
        Assert.IsTrue(HotellingApplicationService.Validate(Selection(first, Area(Other, 2, 20, "X", "Y")), Nothing).
            Issues.Any(Function(issue) issue.Code = "header.invalid"))
    End Sub

    <TestMethod>
    Public Sub RejectsSingularFitWithSpecificDiagnosticAndNoPartialReport()
        Dim singular As Double(,) = {{1.0R, 1.0R}, {3.0R, 3.0R}, {5.0R, 5.0R}, {7.0R, 7.0R}}
        Dim input = Selection(Area(singular, 9, 2), Area(New Double(,) {{0.0R, 0.0R}}, 2, 20))
        Dim options As New HotellingAnalysisOptions(HotellingMeanTestMode.OneSample, header:=SpreadsheetHeaderMode.None)
        Dim errorResult = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() HotellingApplicationService.Run(input, options))
        Assert.AreEqual("hotelling.inference", errorResult.Report.Issues(0).Code)
        StringAssert.Contains(errorResult.Report.Issues(0).Message, "singular")
    End Sub

    <TestMethod>
    Public Sub RaisedAllowanceCanDeliverMoreThanTheOfficeDefaultWithoutRenumbering()
        Const count As Integer = 26001
        Dim first(count - 1, 1) As Double
        Dim second(count - 1, 1) As Double
        For row = 0 To count - 1
            first(row, 0) = row Mod 11
            first(row, 1) = row Mod 17
            second(row, 0) = (row Mod 11) + 1.0R
            second(row, 1) = (row Mod 17) + 2.0R
        Next
        Dim result = HotellingApplicationService.Run(
            Selection(Area(first, 9, 2), Area(second, 9, 8)), New HotellingAnalysisOptions(header:=SpreadsheetHeaderMode.None))
        Assert.AreEqual(count, result.Fit.FirstCount)
        Assert.AreEqual(count, result.Fit.SecondCount)
        Assert.AreEqual(9 + count - 1, result.FirstRows(count - 1).WorksheetRow)
        Assert.AreEqual(-1.0R, result.Fit.Coordinates(0).Estimate, Tolerance)
        Assert.AreEqual(-2.0R, result.Fit.Coordinates(1).Estimate, Tolerance)
        CollectionAssert.AreEqual({"9–26009 | 1–26001"}, SourceLines(result, "first"))
        CollectionAssert.AreEqual({"9–26009 | 1–26001"}, SourceLines(result, "second"))
    End Sub

    Private Shared Function SourceLines(result As HotellingAnalysisResult, role As String) As String()
        Dim model = result.Output.Artifacts.OfType(Of OutputTableArtifact)().
            Single(Function(table) table.Id = "table-hotelling-" & role & "-source").Model
        Dim start = model.TitleRows + model.HeaderTopRows
        Assert.AreEqual("Worksheet rows | Selection rows", CStr(model.Values(start - 1, 0)))
        Return Enumerable.Range(start, model.RowCount - start).Select(Function(row) CStr(model.Values(row, 0))).ToArray()
    End Function

    Private Shared Function PhysicalRows(rows As IReadOnlyList(Of SpreadsheetAdvancedRow)) As Integer()
        Return rows.Select(Function(row) row.WorksheetRow).ToArray()
    End Function

    Private Shared Function Selection(first As SpreadsheetRangeData, second As SpreadsheetRangeData) As SpreadsheetRangeSetData
        Return New SpreadsheetRangeSetData With {.Ranges = New List(Of SpreadsheetRangeData) From {first, second}}
    End Function

    Private Shared Function Area(values As Double(,), row As Integer, column As Integer, ParamArray headers As String()) As SpreadsheetRangeData
        Dim result As New SpreadsheetRangeData With {.StartRow = row, .StartColumn = column, .ColumnCount = values.GetLength(1),
            .WorkbookName = "Sample.xlsx", .WorkbookId = "verified.book", .WorksheetName = "Samples", .WorksheetId = "verified.sheet",
            .SelectionId = "selected.range", .Address = "Samples!R" & row.ToString() & "C" & column.ToString()}
        If headers.Length > 0 Then result.Rows.Add(headers.Select(Function(header) SpreadsheetCellValue.TextCell(header)).ToList())
        For r = 0 To values.GetUpperBound(0)
            Dim cells As New List(Of SpreadsheetCellValue)
            For c = 0 To values.GetUpperBound(1)
                cells.Add(SpreadsheetCellValue.NumberCell(values(r, c)))
            Next
            result.Rows.Add(cells)
        Next
        result.RowCount = result.Rows.Count
        Return result
    End Function
End Class
