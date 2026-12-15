Option Explicit On
Option Strict On
Imports BESHStatNG.Core

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.WorksheetFunctions
Imports BESHStatNG.TestSupport
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class FriedmanSumRankReportAdapterTests
    Private NotInheritable Class FriedmanSumRankRecordingWriter
        Inherits ExcelDnaResultWriter
        Public ReadOnly Blocks As New List(Of ResultTableOutputBlock)
        Public ReadOnly Styles As New List(Of ResultTablePresentationIntent)
        Public Sub New()
            MyBase.New(6, 3)
        End Sub
        Friend Overrides Sub EnsureOutputWorksheet()
            ' Managed recording seam; no Excel application or worksheet is created.
        End Sub
        Friend Overrides Sub WriteNativeOutputBlock(block As ResultTableOutputBlock, presentation As ResultTablePresentationIntent,
                                                    numberFormat As String, alpha As Double?, autoFit As Boolean,
                                                    Optional bounds As OutputRectangle = Nothing)
            Blocks.Add(block)
            Styles.Add(presentation)
        End Sub
    End Class

    <DataTestMethod> <DataRow("")> <DataRow("sk-SK")>
    Public Sub ActualProducerCommonReportAndWindowsWriterKeepGeometryOnRepeatedRuns(culture As String)
        Dim saved = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            For run = 0 To 1
                Dim imported As New DataObj
                imported.DataImportRawMatrix(New Object(,) {{"A", "B", "C"}, {1, 2, 3}, {4, Nothing, 1}, {9, 2, 2}, {5, 5, 5}}, {"A", "B", "C"}, firstSourceRow:=20)
                Dim errorText = ""
                Dim admitted = WindowsPairedInputAdapter.SelectBlocks(imported, errorText)
                Assert.AreEqual("", errorText)
                Assert.IsNotNull(admitted)
                CollectionAssert.AreEqual(New Integer() {21, 23, 24}, WindowsPairedInputAdapter.GetBlockEvidence(admitted).Blocks.Select(Function(b) b(0).WorksheetRow).ToArray())
                Dim tables = FriedmanReportPolicy.Create(admitted.X, admitted.varNames, 0.05)
                Dim following As New ResultTable
                following.SetBody(New Object(,) {{"following descriptive section", 99.0}})
                tables.Add(following)
                Dim sequence As New ProcessListofResultTables(tables)
                Assert.AreEqual(4, sequence.TotCols)
                Assert.AreEqual(20, sequence.TotRows)
                Dim writer As New FriedmanSumRankRecordingWriter
                sequence.writeToSheet(writer, True)
                Assert.AreEqual(5, writer.Blocks.Count)
                CollectionAssert.AreEqual(New Integer() {6, 14, 19, 24, 29}, writer.Blocks.Select(Function(b) b.StartRow).ToArray())
                CollectionAssert.AreEqual(New Integer() {4, 5, 6, 6, 4}, writer.Blocks.Select(Function(b) b.EndColumn).ToArray())
                Assert.IsTrue(writer.Blocks.All(Function(b) b.StartColumn = 3))
                Assert.AreEqual(30, writer.RowID)
                Dim rankBlock = writer.Blocks(1)
                Assert.AreEqual("Sum Rank", rankBlock.Model.Values(0, 2))
                CollectionAssert.AreEqual(New Double() {6, 5.5, 6.5}, Enumerable.Range(1, 3).Select(Function(r) CDbl(rankBlock.Model.Values(r, 2))).ToArray())
                Assert.AreEqual(1, writer.Styles(1).HeaderTopRows)
                Assert.AreEqual(0, writer.Styles(1).PvalueColumns.Count)
                Assert.AreEqual("following descriptive section", writer.Blocks(4).Model.Values(0, 0))
            Next
        Finally
            CultureInfo.CurrentCulture = saved
        End Try
    End Sub

    <TestMethod>
    Public Sub ExistingScalarAndPostHocUdfExportsKeepFrozenContracts()
        Dim raw As Object(,) = {{1, 2, 3}, {4, 4, 1}, {9, 2, 2}, {5, 5, 5}}
        Dim expected = Baseline()
        Assert.AreEqual(expected("worked.statistics")(0), Token(NonparametricUDFs.FRIEDMAN_STAT(raw, "T1")))
        Assert.AreEqual(expected("worked.statistics")(1), Token(NonparametricUDFs.FRIEDMAN_STAT(raw, "T2")))
        Assert.AreEqual(expected("worked.statistics")(2), Token(NonparametricUDFs.FRIEDMAN_P(raw, "T1")))
        Assert.AreEqual(expected("worked.statistics")(3), Token(NonparametricUDFs.FRIEDMAN_P(raw, "T2")))
        For Each method In New String() {"conover", "dunn"}
            Dim index = If(method = "conover", 2, 3)
            Dim values = DirectCast(NonparametricUDFs.FRIEDMAN_MCP(raw, "A,B,C", method), Object(,))
            Assert.AreEqual(4, values.GetLength(0))
            Assert.AreEqual(4, values.GetLength(1))
            Dim frozen = expected("worked.t" & index.ToString(CultureInfo.InvariantCulture) & ".cells")
            ' Existing UDF spills render marked p-values as text. Apply that same
            ' unchanged host projection to the frozen pre-change numerical table.
            Dim oldTable As New ResultTable, oldBody(2, 3) As Object
            oldTable.AddHeaderTopRow(frozen.Take(4).Select(Function(v) CStr(ValueFromToken(v))).ToArray())
            For row = 0 To 2
                For col = 0 To 3
                    oldBody(row, col) = ValueFromToken(frozen((row + 1) * 4 + col))
                Next
            Next
            oldTable.SetBody(oldBody)
            oldTable.AddPvalueToFormat(4)
            frozen = Tokens(UdfOutputTables.PrepareResultTableForUdf(oldTable))
            For cell = 0 To frozen.Length - 1
                Assert.AreEqual(frozen(cell), Tokens(values)(cell), "UDF " & method & " cell " & cell.ToString(CultureInfo.InvariantCulture))
            Next
        Next
        Dim both = DirectCast(NonparametricUDFs.FRIEDMAN_MCP(raw, "A,B,C", "all"), Object(,))
        Assert.AreEqual(9, both.GetLength(0))
        Assert.AreEqual(4, both.GetLength(1))
        Dim invalid As Object(,) = {{1, Nothing, 3}, {2, Nothing, 4}}
        ' The existing UDF drops incomplete rows, then rejects fewer than two blocks.
        Assert.AreEqual(ExcelDna.Integration.ExcelError.ExcelErrorNum, NonparametricUDFs.FRIEDMAN_STAT(invalid))
        Assert.AreEqual(ExcelDna.Integration.ExcelError.ExcelErrorNum, NonparametricUDFs.FRIEDMAN_STAT(New Object(,) {{1, 2, 3}}))
    End Sub

    <TestMethod>
    Public Sub MissingRowsUseTheFApproximationInTheNativeReportAndPositionalUdf()
        Dim raw As Object(,) = {{2, 2, 2}, {Nothing, 4, 6}, {1, 1, 2}, {7, Nothing, 8}, {1, 2, 2}}
        Dim imported As New DataObj
        imported.DataImportRawMatrix(raw, {"A", "B", "C"}, firstSourceRow:=59)
        Dim errorText = ""
        Dim admitted = WindowsPairedInputAdapter.SelectBlocks(imported, errorText)
        Assert.AreEqual("", errorText)
        CollectionAssert.AreEqual(New Integer() {59, 61, 63},
            WindowsPairedInputAdapter.GetBlockEvidence(admitted).Blocks.Select(Function(b) b(0).WorksheetRow).ToArray())
        Dim preparation = Ui0OneRefeditMulticol.CreateFriedmanPreparation(admitted, 0.1, New FriedmanPlotOptions())
        Dim writer As New FriedmanSumRankRecordingWriter
        Dim sequence As New ProcessListofResultTables(preparation.Tables.ToList())
        sequence.writeToSheet(writer, True)
        Assert.AreEqual(2.0, CDbl(writer.Blocks(0).Model.Values(5, 1)))
        Assert.AreEqual(0.25, CDbl(writer.Blocks(0).Model.Values(6, 1)), 1.0E-15)
        For Each selector In New String() {"T2", "F"}
            Assert.AreEqual(2.0, CDbl(NonparametricUDFs.FRIEDMAN_STAT(raw, selector)))
            Assert.AreEqual(0.25, CDbl(NonparametricUDFs.FRIEDMAN_P(raw, selector)), 1.0E-15)
        Next
    End Sub

    <TestMethod>
    Public Sub FStatisticUdfNeverEmitsInfinityOrNaN()
        Dim limit As Object(,) = {{1, 2}, {3, 4}}
        Dim unavailable As Object(,) = {{1, 1}, {3, 3}}
        For Each selector In New String() {"T2", "F"}
            Assert.AreEqual(ExcelDna.Integration.ExcelError.ExcelErrorNum, NonparametricUDFs.FRIEDMAN_STAT(limit, selector))
            Assert.AreEqual(0.0, CDbl(NonparametricUDFs.FRIEDMAN_P(limit, selector)))
            Assert.AreEqual(ExcelDna.Integration.ExcelError.ExcelErrorNum, NonparametricUDFs.FRIEDMAN_STAT(unavailable, selector))
            Assert.AreEqual(ExcelDna.Integration.ExcelError.ExcelErrorNum, NonparametricUDFs.FRIEDMAN_P(unavailable, selector))
        Next
    End Sub

    <TestMethod>
    Public Sub AllTiedReportKeepsUnavailableInferenceAndDefinedNumericRankSums()
        Dim tables = FriedmanReportPolicy.Create(MatrixFor("identical"), {"A", "B", "C"}, 0.05)
        Dim writer As New FriedmanSumRankRecordingWriter
        Dim sequence As New ProcessListofResultTables(tables)
        sequence.writeToSheet(writer, True)
        Assert.AreEqual("Unavailable", writer.Blocks(0).Model.Values(3, 1))
        Assert.AreEqual("Unavailable", writer.Blocks(0).Model.Values(4, 1))
        Assert.AreEqual("Unavailable", writer.Blocks(0).Model.Values(5, 1))
        Assert.AreEqual("Unavailable", writer.Blocks(0).Model.Values(6, 1))
        Assert.AreEqual(0, writer.Blocks(0).Model.PvalueCells.Count)
        For row = 1 To 3
            Assert.AreEqual(2.0, CDbl(writer.Blocks(1).Model.Values(row, 1)))
            Assert.AreEqual(6.0, CDbl(writer.Blocks(1).Model.Values(row, 2)))
        Next
    End Sub

    <TestMethod>
    Public Sub AllTiedWorksheetRetainsScalarErrorsAndLegacyMcpDisplay()
        Dim data As Object(,) = {{1.0R, 1.0R, 1.0R}, {2.0R, 2.0R, 2.0R}, {3.0R, 3.0R, 3.0R}}
        For Each selector In New String() {"T1", "CHI", "F"}
            Assert.AreEqual(ExcelDna.Integration.ExcelError.ExcelErrorNum, NonparametricUDFs.FRIEDMAN_STAT(data, selector))
            Assert.AreEqual(ExcelDna.Integration.ExcelError.ExcelErrorNum, NonparametricUDFs.FRIEDMAN_P(data, selector))
        Next
        Dim conover = DirectCast(NonparametricUDFs.FRIEDMAN_MCP(data, "A,B,C", "Conover"), Object(,))
        Dim both = DirectCast(NonparametricUDFs.FRIEDMAN_MCP(data, "A,B,C", "Both"), Object(,))
        For row As Integer = 1 To 3
            Assert.AreEqual(Double.NaN.ToString(CultureInfo.CurrentCulture), conover(row, 3))
            Assert.AreEqual(conover(row, 3), both(row, 3))
        Next
    End Sub

    <TestMethod>
    Public Sub NativeAdmissionAndWorksheetRecoverTheSamePositiveTail()
        Dim source(39, 2) As Object
        For row = 0 To 39
            source(row, 0) = 1.0R
            source(row, 1) = 2.0R
            source(row, 2) = 3.0R
        Next
        Dim imported As New DataObj
        imported.DataImportRawMatrix(source, {"A", "B", "C"}, firstSourceRow:=70)
        Dim errorText = ""
        Dim admitted = WindowsPairedInputAdapter.SelectBlocks(imported, errorText)
        Assert.IsNotNull(admitted, errorText)
        Dim prepared = Ui0OneRefeditMulticol.CreateFriedmanPreparation(admitted, 0.02R, New FriedmanPlotOptions())
        Dim worksheetP = CDbl(NonparametricUDFs.FRIEDMAN_P(source, "T1"))
        Assert.AreEqual(1.0R, worksheetP / 4.24835425529159E-18, 5.0E-10)
        Assert.AreEqual(worksheetP, prepared.ChiSquareUpperTailProbability.Value)
        Dim dunn = prepared.Tables(3).returnSelf()
        Assert.AreEqual("A vs C", CStr(dunn(2, 0)))
        Assert.AreEqual(-80.0R, CDbl(dunn(2, 1)))
        Assert.AreEqual(1.0R, CDbl(dunn(2, 3)) / 1.12322921526086E-18, 5.0E-10)
        Assert.AreEqual(0.0R, CDbl(NonparametricUDFs.FRIEDMAN_P(source, "F")))
        Assert.AreEqual(ExcelDna.Integration.ExcelError.ExcelErrorNum, NonparametricUDFs.FRIEDMAN_STAT(source, "F"))
    End Sub
End Class
