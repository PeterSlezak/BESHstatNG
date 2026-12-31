Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG.Core.CausalInference
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class PsmCorrectedOptimalApplicationTests
    <TestMethod>
    Public Sub OptimalCaliperRetainsTheUniqueZeroCostPairAtMaximumCardinality()
        Dim rows As String() = {"T1", "T2", "C1", "C2"}
        Dim treatment As Double() = {1, 1, 0, 0}
        Dim scores As Double() = {0.25, 0.375, 0.375, 0.875}
        CheckPairs(rows, treatment, scores, {"T2:C1"}, {1}, {2})

        Dim reordered = {1, 0, 2, 3}
        CheckPairs(reordered.Select(Function(i) rows(i)).ToArray(), reordered.Select(Function(i) treatment(i)).ToArray(),
            reordered.Select(Function(i) scores(i)).ToArray(), {"T2:C1"}, {0}, {2})

        CheckPairs({"T1", "T2", "T3", "C1", "C2", "C3"}, {1, 1, 1, 0, 0, 0},
            {0.25, 0.375, 0.875, 0.375, 0.875, 0.75}, {"T2:C1", "T3:C2"}, {1, 2}, {3, 4})
    End Sub

    Private Shared Sub CheckPairs(ids As String(), treatment As Double(), scores As Double(), expected As String(),
                                  treated As Integer(), control As Integer())
        Dim source = New SpreadsheetRangeData With {
            .WorksheetName = "Input", .WorksheetId = "input", .WorkbookId = "book",
            .StartRow = 12, .StartColumn = 1, .RowCount = ids.Length, .ColumnCount = 5,
            .Address = "A12:E" & (11 + ids.Length).ToString(Globalization.CultureInfo.InvariantCulture),
            .Rows = New List(Of List(Of SpreadsheetCellValue))()
        }
        For i As Integer = 0 To ids.Length - 1
            source.Rows.Add(New List(Of SpreadsheetCellValue) From {
                SpreadsheetCellValue.NumberCell(treatment(i)), SpreadsheetCellValue.NumberCell(i),
                SpreadsheetCellValue.NumberCell(scores(i)), SpreadsheetCellValue.TextCell(ids(i)), SpreadsheetCellValue.TextCell("A")})
        Next
        Dim options = New PsmAnalysisOptions With {
            .Header = SpreadsheetHeaderMode.None, .TreatmentColumn = 0, .Covariates = {1}, .ScoreColumn = 2,
            .IdColumn = 3, .ExactColumns = {4}, .ScoreMethod = PsmScoreMethod.Supplied,
            .Method = PsmBackendRunMethod.OptimalPairMatching, .Estimand = PsmEstimand.ATT, .Ratio = 1,
            .Distance = PsmDistanceMetric.PropensityScore, .CaliperScale = PsmCaliperScale.RawPropensityScore, .Caliper = 0.25
        }
        Dim table = PsmApplicationService.Run(source, options).Artifacts.OfType(Of OutputTableArtifact)().Single(Function(a) a.Id = "psm-pairs").Model.Values
        Assert.AreEqual(expected.Length + 2, table.GetLength(0))
        For i As Integer = 0 To expected.Length - 1
            Dim treatedRow = CInt(table(i + 2, 1))
            Dim controlRow = CInt(table(i + 2, 2))
            Assert.AreEqual(expected(i), ids(treatedRow - 12) & ":" & ids(controlRow - 12), $"Rows {treatedRow} -> {controlRow}; distance {table(i + 2, 5)}")
            Assert.AreEqual(12 + treated(i), treatedRow)
            Assert.AreEqual(12 + control(i), controlRow)
            Assert.AreEqual(0.0R, CDbl(table(i + 2, 5)))
        Next
    End Sub
End Class
