Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Text
Imports System.Text.Json.Nodes
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class PortableSpearmanTests
    Private Const Analysis As String = "nonparametric.spearman-rank-correlation"

    <TestMethod>
    Public Sub TiedPhysicalRolesSurviveTheTableOnlyRoundTrip()
        Dim wire = Prepare("tied-overlap", Tied(), New SpearmanCorrelationAnalysisOptions(0.1R))
        Dim root = JsonNode.Parse(wire)
        Dim witness = root("spearman")
        Assert.AreEqual(1, root("version").GetValue(Of Integer)())
        Assert.AreEqual(9, witness("candidateCount").GetValue(Of Integer)())
        CollectionAssert.AreEqual(New Integer() {21, 22, 24, 25, 26, 27, 28, 29},
            witness("pairs").AsArray().Select(Function(node) node("first")("worksheetRow").GetValue(Of Integer)()).ToArray())
        CollectionAssert.AreEqual(New Integer() {1, 2, 4, 5, 6, 7, 8, 9},
            witness("pairs").AsArray().Select(Function(node) node("originalOrdinal").GetValue(Of Integer)()).ToArray())
        Assert.AreEqual(23, witness("excluded")(0)("row").GetValue(Of Integer)())
        Dim output = PortableOutputCodec.ReadDocument(wire)
        Dim tables = output.Artifacts.OfType(Of OutputTableArtifact)().ToArray()
        Assert.AreEqual(2, tables.Length)
        Assert.AreEqual("table-spearman-rank-correlation", tables(0).Id)
        Assert.AreEqual(0.851851851851852R, CDbl(tables(0).Model.Values(2, 1)), 1.0E-14R)
        Assert.AreEqual(0.012301587301587301R, CDbl(tables(0).Model.Values(7, 1)), 1.0E-15R)
        CollectionAssert.AreEqual(Enumerable.Range(4, 6).ToArray(),
            tables(0).Model.PvalueCells.Select(Function(v) v.BodyRow).ToArray())
        Assert.AreEqual("Measurement", tables(1).Model.Values(1, 1))
        Assert.AreEqual("Measurement", tables(1).Model.Values(1, 2))
        Assert.IsFalse(output.Artifacts.OfType(Of OutputPlotArtifact)().Any())
    End Sub

    <TestMethod>
    Public Sub NonconstantModerateAndSmallPairsHaveDifferentInferenceAvailability()
        Dim moderate = Detached(Enumerable.Range(1, 11).Select(Function(i) CDbl(i)).ToArray(),
            {1.0R, 3.0R, 2.0R, 6.0R, 4.0R, 5.0R, 7.0R, 9.0R, 8.0R, 11.0R, 10.0R})
        Dim wire = Prepare("moderate-untied", moderate, New SpearmanCorrelationAnalysisOptions(includeDescriptive:=False))
        Dim document = PortableOutputCodec.ReadDocument(wire)
        Dim primary = document.Artifacts.OfType(Of OutputTableArtifact)().Single().Model
        Assert.AreEqual(8, primary.RowCount)
        Assert.AreEqual(0.000011183037701493202R, CDbl(primary.Values(4, 1)), 1.0E-16R)
        Assert.IsNull(primary.Values(7, 1))
        CollectionAssert.AreEqual(New Integer() {4, 5, 6}, primary.PvalueCells.Select(Function(v) v.BodyRow).ToArray())
        Dim small = Prepare("two-pairs", Detached({3.0R, 6.0R}, {9.0R, 5.0R}), New SpearmanCorrelationAnalysisOptions(includeDescriptive:=False))
        primary = PortableOutputCodec.ReadDocument(small).Artifacts.OfType(Of OutputTableArtifact)().Single().Model
        Assert.AreEqual(-1.0R, primary.Values(2, 1))
        Assert.IsNull(primary.Values(3, 1))
        Assert.IsNull(primary.Values(4, 1))
        Assert.AreEqual(1.0R, primary.Values(7, 1))
        Assert.AreEqual(0.5R, primary.Values(8, 1))
        Assert.AreEqual(1.0R, primary.Values(9, 1))
        CollectionAssert.AreEqual(New Integer() {7, 8, 9}, primary.PvalueCells.Select(Function(v) v.BodyRow).ToArray())
    End Sub

    <TestMethod>
    Public Sub DetachedSignedZeroRetainsBitsAndUndefinedInferenceStaysBlank()
        Dim negativeZero = BitConverter.Int64BitsToDouble(Long.MinValue)
        Dim wire = Prepare("detached-constant", Detached({negativeZero, 0.0R, negativeZero}, {1.0R, 2.0R, 3.0R}),
                           New SpearmanCorrelationAnalysisOptions(includeDescriptive:=False))
        Dim witness = JsonNode.Parse(wire)("spearman")
        Assert.AreEqual("8000000000000000", witness("pairs")(0)("first")("value").GetValue(Of String)())
        Assert.AreEqual("0000000000000000", witness("pairs")(1)("first")("value").GetValue(Of String)())
        Assert.IsNull(witness("firstSource"))
        Assert.IsNull(witness("pairs")(0)("originalOrdinal"))
        Assert.AreEqual(0, witness("pairs")(0)("first")("worksheetRow").GetValue(Of Integer)())
        Dim output = PortableOutputCodec.ReadDocument(wire)
        Dim table = output.Artifacts.OfType(Of OutputTableArtifact)().Single().Model
        Assert.IsNull(table.Values(2, 1))
        Assert.IsNull(table.Values(3, 1))
        Assert.IsNull(table.Values(4, 1))
        Assert.IsNull(table.Values(7, 1))
        Assert.AreEqual(0, table.PvalueCells.Count)
        Assert.IsTrue(output.Artifacts.OfType(Of OutputDiagnosticArtifact)().Any(Function(item) item.Code = "SPEARMAN_RHO_UNAVAILABLE"))
        Dim empty = Prepare("detached-empty", Detached(Array.Empty(Of Double)(), Array.Empty(Of Double)()), New SpearmanCorrelationAnalysisOptions())
        Dim noPairs = PortableOutputCodec.ReadDocument(empty)
        Assert.AreEqual(0, noPairs.Artifacts.OfType(Of OutputTableArtifact)().Single().Model.Values(1, 1))
        Assert.IsTrue(noPairs.Artifacts.OfType(Of OutputDiagnosticArtifact)().Any(Function(item) item.Code = "SPEARMAN_DESCRIPTIVE_UNAVAILABLE"))
    End Sub

    <TestMethod>
    Public Sub ProductionReaderRejectsContradictoryMethodInferenceCellsAndPairBindings()
        Dim wire = Prepare(Nothing, Tied(), New SpearmanCorrelationAnalysisOptions(0.1R))
        Dim changes As New Dictionary(Of String, Action(Of JsonObject)) From {
            {"missing-witness", Sub(root) root.Remove("spearman")},
            {"unknown-method", Sub(root) root("spearman")("method") = JsonValue.Create("spearman-other")},
            {"wrong-alpha", Sub(root) root("spearman")("alpha") = JsonValue.Create(Bits(0.05R))},
            {"wrong-df", Sub(root) root("spearman")("df") = JsonValue.Create(9)},
            {"wrong-count", Sub(root) root("spearman")("candidateCount") = JsonValue.Create(8)},
            {"nonfinite-source", Sub(root) root("spearman")("pairs")(0)("first")("value") = JsonValue.Create("7FF8000000000000")},
            {"out-of-range-rho", Sub(root) root("spearman")("rho") = JsonValue.Create(Bits(1.1R))},
            {"incorrect-rank-source", Sub(root) root("spearman")("pairs")(0)("first")("value") = JsonValue.Create(Bits(100.0R))},
            {"wrong-pair-ordinal", Sub(root) root("spearman")("pairs")(0)("ordinal") = JsonValue.Create(2)},
            {"wrong-source-role", Sub(root) root("spearman")("pairs")(0)("first")("worksheetColumn") = JsonValue.Create(11)},
            {"wrong-selected-position", Sub(root) root("spearman")("pairs")(0)("second")("selectedRow") = JsonValue.Create(3)},
            {"wrong-worksheet", Sub(root) root("spearman")("secondSource")("worksheetId") = JsonValue.Create(TextBits("other sheet"))},
            {"overlapping-exclusion", Sub(root) root("spearman")("excluded")(0)("ordinal") = JsonValue.Create(1)},
            {"reversed-interval", Sub(root) root("spearman")("limits")(0) = JsonValue.Create(Bits(0.99R))},
            {"wrong-interval-display", Sub(root) root("artifacts")(0)("table")("values")(7)("data") = JsonValue.Create(TextBits("0 to 1"))},
            {"wrong-report-p", Sub(root) root("artifacts")(0)("table")("values")(9)("data") = JsonValue.Create(Bits(0.5R))},
            {"wrong-report-exact", Sub(root) root("artifacts")(0)("table")("values")(15)("data") = JsonValue.Create(Bits(0.5R))},
            {"wrong-p-role", Sub(root) root("artifacts")(0)("table")("pvalueCells")(0)("row") = JsonValue.Create(3)},
            {"wrong-description", Sub(root) root("artifacts")(1)("table")("values")(10)("data") = JsonValue.Create(Bits(123.0R))}
        }
        For Each edit In changes
            Dim root = JsonNode.Parse(wire).AsObject()
            edit.Value.Invoke(root)
            Dim changed = root.ToJsonString()
            Assert.AreNotEqual(wire, changed, edit.Key)
            Assert.ThrowsException(Of FormatException)(Sub() PortableOutputCodec.ReadDocument(changed), edit.Key)
            Capture("rejected-spearman-" & edit.Key, changed)
        Next
        Dim folder = Environment.GetEnvironmentVariable("BESH_SPEARMAN_JS_CAPTURE")
        If String.IsNullOrEmpty(folder) Then Return
        Dim candidates = Directory.GetFiles(folder, "rejected-*.json")
        Assert.IsTrue(candidates.Length > 0, "Expected JavaScript mutation captures.")
        For Each filePath In candidates
            Assert.ThrowsException(Of FormatException)(Sub() PortableOutputCodec.ReadDocument(File.ReadAllText(filePath)), Path.GetFileName(filePath))
        Next
    End Sub

    Private Shared Function Tied() As SpreadsheetPairedRangeInput
        Return New SpreadsheetPairedRangeInput(
            Column(1, New Double?() {1, 1, Nothing, 2, 3, 3, 4, 5, 5}),
            Column(11, New Double?() {2, 1, 900, 1, 4, 3, 3, 5, 4}))
    End Function

    Private Shared Function Column(columnIndex As Integer, observations As Double?()) As SpreadsheetRangeData
        Dim letters = SpreadsheetRangeAddress.ColumnLetters(columnIndex)
        Dim area As New SpreadsheetRangeData With {
            .WorkbookId = "selected-book", .WorkbookName = "Book.xlsx", .WorksheetId = "selected-sheet",
            .WorksheetName = "Paired data", .StartRow = 20, .StartColumn = columnIndex, .ColumnCount = 1,
            .RowCount = observations.Length + 1, .Address = letters & "20:" & letters & (20 + observations.Length).ToString(CultureInfo.InvariantCulture),
            .SelectionRevision = "same acquisition"
        }
        area.Rows.Add(New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.TextCell("Measurement")})
        For Each number In observations
            area.Rows.Add(New List(Of SpreadsheetCellValue) From {
                If(number.HasValue, SpreadsheetCellValue.NumberCell(number.GetValueOrDefault()), SpreadsheetCellValue.BlankCell())
            })
        Next
        Return area
    End Function

    Private Shared Function Detached(first As Double(), second As Double()) As SpreadsheetPairedNumericInput
        Dim pairs = Enumerable.Range(0, first.Length).Select(Function(i) New SpreadsheetNumericPair(
            New SpreadsheetNumericObservation(first(i), i + 1, 1, 0, 0),
            New SpreadsheetNumericObservation(second(i), i + 1, 2, 0, 0)))
        Return New SpreadsheetPairedNumericInput("X", "Y", pairs)
    End Function

    Private Shared Function Prepare(name As String, source As SpreadsheetAnalysisInput, options As SpearmanCorrelationAnalysisOptions) As String
        Dim result = SharedAnalysisApplicationService.Run(Analysis, source, options)
        Dim document = OutputDocument.FromPreparedAnalysis(result.Document)
        Dim wire = PortableOutputCodec.WriteDocument(document)
        Assert.AreEqual(wire, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(wire)))
        If name IsNot Nothing Then Capture("spearman-" & name, wire)
        Return wire
    End Function

    Private Shared Function Bits(number As Double) As String
        Return BitConverter.DoubleToInt64Bits(number).ToString("X16", CultureInfo.InvariantCulture)
    End Function

    Private Shared Function TextBits(text As String) As String
        Return Convert.ToBase64String(Encoding.Unicode.GetBytes(text))
    End Function

    Private Shared Sub Capture(name As String, json As String)
        Dim target = Environment.GetEnvironmentVariable("BESH_SPEARMAN_CAPTURE")
        If String.IsNullOrEmpty(target) Then Return
        Directory.CreateDirectory(target)
        File.WriteAllText(Path.Combine(target, name & ".json"), json, New UTF8Encoding(False, True))
    End Sub
End Class
