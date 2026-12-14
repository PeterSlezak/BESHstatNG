Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Text
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class PortablePairedTTestTests
    Private Shared Function Range(label As String, column As Integer, observations As Double?()) As SpreadsheetRangeData
        Dim letters = SpreadsheetRangeAddress.ColumnLetters(column)
        Dim area As New SpreadsheetRangeData With {
            .WorkbookId = "selected-book", .WorkbookName = "Book.xlsx", .WorksheetId = "selected-sheet",
            .WorksheetName = "Paired data", .StartRow = 20, .StartColumn = column, .ColumnCount = 1,
            .RowCount = observations.Length + 1, .Address = letters & "20:" & letters & (20 + observations.Length).ToString(CultureInfo.InvariantCulture),
            .SelectionRevision = "same acquisition"
        }
        area.Rows.Add(New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.TextCell(label)})
        For Each number In observations
            area.Rows.Add(New List(Of SpreadsheetCellValue) From {
                If(number.HasValue, SpreadsheetCellValue.NumberCell(number.GetValueOrDefault()), SpreadsheetCellValue.BlankCell())
            })
        Next
        Return area
    End Function

    <DataTestMethod, DataRow(False), DataRow(True)>
    Public Sub PreparedDocumentKeepsBothWorksheetRolesEvenWithoutAPlot(wantPlot As Boolean)
        Dim source As New SpreadsheetPairedRangeInput(
            Range("Before", 1, New Double?() {10, 20, Nothing, 40, 50, 60}),
            Range("After", 11, New Double?() {7, Nothing, 32, 42, 45, 58}))
        Dim result = SharedAnalysisApplicationService.Run(AnalysisIds.PairedTTest, source,
            New PairedTTestAnalysisOptions(includeDescriptive:=False, includeDifferenceBoxPlot:=wantPlot))
        Dim document = OutputDocument.FromPreparedAnalysis(result.Document)
        Dim wire = PortableOutputCodec.WriteDocument(document)
        Dim restored = PortableOutputCodec.ReadDocument(wire)
        Assert.AreEqual(wire, PortableOutputCodec.WriteDocument(restored))
        Dim table = restored.Artifacts.OfType(Of OutputTableArtifact)().Single()
        Assert.AreEqual("table-paired-t-test", table.Id)
        Assert.AreEqual(4, table.Model.Values(1, 1))
        Assert.AreEqual(0.2673671682073266R, CDbl(table.Model.Values(7, 1)), 0.000000000001R)
        Assert.AreEqual(7, table.Model.PvalueCells.Single().BodyRow)
        Assert.AreEqual(2, table.Model.PvalueCells.Single().BodyColumn)
        Assert.AreEqual(If(wantPlot, 1, 0), restored.Artifacts.OfType(Of OutputPlotArtifact)().Count())
        If wantPlot Then
            Dim plot = restored.Artifacts.OfType(Of OutputPlotArtifact)().Single().Data.PairedDifferences
            CollectionAssert.AreEqual(New Double() {3, -2, 5, 2}, plot.Differences)
            CollectionAssert.AreEqual(New Integer() {21, 24, 25, 26}, plot.SourceRows)
            Dim badPlot = plot.SourceRows.Select(Function(row) row + 1).ToArray()
            Dim original = restored.Artifacts.OfType(Of OutputPlotArtifact)().Single().Data.Payload
            Dim changed = original.Replace("""sourceRows"":[21,24,25,26]", """sourceRows"":[" & String.Join(",", badPlot) & "]")
            Reject(wire, "plot-rows", B64(original), B64(changed))
        End If
        Capture(If(wantPlot, "paired-t-result-with-plot", "paired-t-result-without-plot"), wire)
        Reject(wire, "missing-witness", """pairedTTest"":", """missingPairedTTest"":")
        Reject(wire, "forged-candidate-count", """candidateCount"":6", """candidateCount"":8")
        Reject(wire, "duplicate-ordinal", """ordinal"":2", """ordinal"":1")
        Reject(wire, "wrong-original-ordinal", """originalOrdinal"":4", """originalOrdinal"":3")
        Reject(wire, "wrong-relative-row", """selectedRow"":2", """selectedRow"":3")
        Reject(wire, "wrong-role-column", """worksheetColumn"":11", """worksheetColumn"":1")
        Reject(wire, "wrong-sheet", B64("selected-sheet"), B64("unselected-sheet"))
        Reject(wire, "missing-selection-address", B64("A20:A26"), "")
        Reject(wire, "invalid-selection-dialect", """dialect"":1", """dialect"":0")
        Reject(wire, "wrong-sign", """difference"":""4008000000000000""", """difference"":""C008000000000000""")
        Reject(wire, "forged-p-value", DoubleToken(CDbl(table.Model.Values(7, 1))), DoubleToken(0.5R))
        Reject(wire, "misplaced-p-value-role", """pvalueCells"":[{""row"":7,""column"":2}]", """pvalueCells"":[{""row"":6,""column"":2}]")
    End Sub

    <TestMethod>
    Public Sub DetachedSourceRowsStayUnknownAndUndefinedInferenceStaysBlank()
        Dim minusZero = BitConverter.Int64BitsToDouble(Long.MinValue)
        Dim pairs = Enumerable.Range(1, 2).Select(Function(i) New SpreadsheetNumericPair(
            New SpreadsheetNumericObservation(minusZero, i, 1, 0, 0),
            New SpreadsheetNumericObservation(0, i, 2, 0, 0)))
        Dim result = SharedAnalysisApplicationService.Run(AnalysisIds.PairedTTest,
            New SpreadsheetPairedNumericInput("Same", "Same", pairs),
            New PairedTTestAnalysisOptions(includeDescriptive:=False, includeDifferenceBoxPlot:=True))
        Dim wire = PortableOutputCodec.WriteDocument(OutputDocument.FromPreparedAnalysis(result.Document))
        Dim output = PortableOutputCodec.ReadDocument(wire)
        Assert.AreEqual(wire, PortableOutputCodec.WriteDocument(output))
        Dim table = output.Artifacts.OfType(Of OutputTableArtifact)().Single().Model
        Assert.IsNull(table.Values(6, 1))
        Assert.IsNull(table.Values(7, 1))
        Assert.IsTrue(output.Artifacts.OfType(Of OutputDiagnosticArtifact)().Any(Function(item) item.Code = "PAIRED_INFERENCE_UNAVAILABLE"))
        Dim plot = output.Artifacts.OfType(Of OutputPlotArtifact)().Single().Data.PairedDifferences
        Assert.IsNull(plot.SourceRows)
        Assert.AreEqual("Difference: Same [first] - Same [second]", plot.Label)
        Assert.AreEqual(Long.MinValue, BitConverter.DoubleToInt64Bits(plot.Differences(0)))
        Capture("paired-t-detached-undefined", wire)
    End Sub

    Private Shared Function B64(value As String) As String
        Return Convert.ToBase64String(Encoding.Unicode.GetBytes(value)).Replace("/", "\/")
    End Function

    Private Shared Function DoubleToken(value As Double) As String
        Return """" & BitConverter.DoubleToInt64Bits(value).ToString("X16", CultureInfo.InvariantCulture) & """"
    End Function

    Private Shared Sub Reject(json As String, name As String, before As String, after As String)
        Dim at = json.IndexOf(before, StringComparison.Ordinal)
        Assert.IsTrue(at >= 0, name & ": expected exact mutation target")
        Dim changed = json.Substring(0, at) & after & json.Substring(at + before.Length)
        Assert.AreNotEqual(json, changed, name)
        Assert.ThrowsException(Of FormatException)(Sub() PortableOutputCodec.ReadDocument(changed), name)
        Capture("rejected-paired-" & name, changed)
    End Sub

    Private Shared Sub Capture(name As String, json As String)
        Dim target = Environment.GetEnvironmentVariable("BESH_PAIRED_CAPTURE")
        If String.IsNullOrEmpty(target) Then Return
        Directory.CreateDirectory(target)
        File.WriteAllText(Path.Combine(target, name & ".json"), json, New UTF8Encoding(False, True))
    End Sub
End Class
