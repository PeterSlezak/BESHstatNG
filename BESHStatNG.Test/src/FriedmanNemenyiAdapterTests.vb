Option Explicit On
Option Strict On
Imports BESHStatNG.Core
Imports BESHStatNG.Core.nonparametric
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.TestSupport
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class FriedmanNemenyiAdapterTests
    Private Class FriedmanNemenyiWriter
        Inherits ExcelDnaResultWriter
        Public ReadOnly Blocks As New List(Of ResultTableOutputBlock)
        Public ReadOnly Styles As New List(Of ResultTablePresentationIntent)
        Public Sub New()
            MyBase.New(6, 3)
        End Sub
        Friend Overrides Sub EnsureOutputWorksheet()
        End Sub
        Friend Overrides Sub WriteNativeOutputBlock(block As ResultTableOutputBlock, presentation As ResultTablePresentationIntent,
                                                    numberFormat As String, alpha As Double?, autoFit As Boolean,
                                                    Optional bounds As OutputRectangle = Nothing)
            Blocks.Add(block) : Styles.Add(presentation)
        End Sub
    End Class

    Private Shared Function Admitted(key As String) As MultiGroupsPairedData
        Dim x = FriedmanInputMatrix(key), names = CreateTreatmentNames(x.GetLength(1))
        Dim raw(x.GetLength(0), x.GetLength(1) - 1) As Object
        For c = 0 To x.GetLength(1) - 1
            raw(0, c) = names(c)
            For r = 0 To x.GetLength(0) - 1
                raw(r + 1, c) = x(r, c)
            Next
        Next
        Dim imported As New DataObj, errorText = ""
        imported.DataImportRawMatrix(raw, names, firstSourceRow:=20)
        Dim result = WindowsPairedInputAdapter.SelectBlocks(imported, errorText)
        Assert.AreEqual("", errorText)
        Assert.IsNotNull(result)
        Return result
    End Function

    <DataTestMethod> <DataRow("")> <DataRow("sk-SK")>
    Public Sub ActualGuiReportSeamAppendsNemenyiAndWriterPreservesFollowingPlacement(culture As String)
        Dim saved = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            For run = 0 To 1
                Dim data = Admitted("four")
                Dim legacy = FriedmanReportPolicy.Create(data.X, data.varNames, 0.05)
                ' This is the actual Friend Shared seam invoked by RunFriedman;
                ' no form, COM object or Excel application is constructed.
                Dim report = Ui0OneRefeditMulticol.CreateFriedmanReports(data, 0.05)
                Assert.AreEqual(6, report.Count)
                For index = 0 To 3
                    CollectionAssert.AreEqual(Tokens(legacy(index).returnSelf()), Tokens(report(index).returnSelf()))
                Next
                Dim following As New ResultTable
                following.SetBody(New Object(,) {{"following optional section", 99.0}})
                report.Add(following)
                Dim sequence As New ProcessListofResultTables(report)
                Assert.AreEqual(7, sequence.TotCols)
                Assert.AreEqual(51, sequence.TotRows)
                Dim writer As New FriedmanNemenyiWriter
                sequence.writeToSheet(writer, True)
                CollectionAssert.AreEqual(New Integer() {6, 14, 20, 28, 36, 54, 62}, writer.Blocks.Select(Function(b) b.StartRow).ToArray())
                Assert.AreEqual(63, writer.RowID)
                Assert.AreEqual(9, writer.Blocks(5).EndColumn)
                Assert.AreEqual(6, writer.Styles(5).PvalueColumns.Single())
                Assert.AreEqual(1, writer.Styles(5).HeaderTopRows)
                Assert.AreEqual("following optional section", writer.Blocks(6).Model.Values(0, 0))
                Assert.IsInstanceOfType(writer.Blocks(5).Model.Values(1, 5), GetType(Double))
                Dim tighter = Ui0OneRefeditMulticol.CreateFriedmanReports(data, 0.01)
                Assert.IsTrue(CDbl(tighter(4).returnSelf()(11, 1)) > CDbl(report(4).returnSelf()(11, 1)))
            Next
        Finally
            CultureInfo.CurrentCulture = saved
        End Try
    End Sub

    <TestMethod>
    Public Sub UnavailableNewInferenceStillWritesLegacyTablesAndOneDiagnosticSection()
        Dim data = Admitted("one")
        Dim report = Ui0OneRefeditMulticol.CreateFriedmanReports(data, 0.05)
        Assert.AreEqual(5, report.Count)
        Assert.AreEqual("InsufficientBlocks", report(4).returnSelf()(3, 1))
        Assert.IsNull(report(4).returnSelf()(11, 1))
        Dim writer As New FriedmanNemenyiWriter, sequence As New ProcessListofResultTables(report)
        sequence.writeToSheet(writer, True)
        Assert.AreEqual(5, writer.Blocks.Count)
        Assert.AreEqual("Friedman Test", writer.Blocks(0).Model.Values(0, 0))
        Assert.AreEqual("Unavailable", writer.Blocks(0).Model.Values(3, 1))
        Assert.AreEqual("Unavailable", writer.Blocks(0).Model.Values(4, 1))
        Assert.AreEqual("Unavailable", writer.Blocks(0).Model.Values(5, 1))
        Assert.AreEqual("Unavailable", writer.Blocks(0).Model.Values(6, 1))
        Assert.AreEqual(0, writer.Styles(0).PvalueCells.Count)
        Assert.AreEqual(3.0, CDbl(writer.Blocks(1).Model.Values(3, 2)))
        Assert.AreEqual(2, writer.Blocks(4).Model.ColumnCount)
    End Sub

    <DataTestMethod>
    <DataRow("worked", 0.05)> <DataRow("worked", 0.01)> <DataRow("missing", 0.05)> <DataRow("missing", 0.01)>
    <DataRow("identical", 0.05)> <DataRow("identical", 0.01)> <DataRow("equal", 0.05)> <DataRow("equal", 0.01)>
    <DataRow("four", 0.05)> <DataRow("four", 0.01)> <DataRow("mixed", 0.05)> <DataRow("mixed", 0.01)>
    Public Sub Net48InferenceMatchesEveryIndependentWorkedContrast(key As String, alpha As Double)
        Dim x = FriedmanInputMatrix(key), model As New Global.BESHStatNG.Core.nonparametric.Friedman(x, CreateTreatmentNames(x.GetLength(1)))
        model.compute()
        Dim result = model.Nemenyi(alpha)
        Assert.IsTrue(result.IsAvailable, result.Diagnostic)
        Dim expected = ReadNemenyiReferenceRows("pairs").Where(Function(row) row(0) = key AndAlso ParseNemenyiReferenceNumber(row(3)) = alpha).ToArray()
        Assert.AreEqual(expected.Length, result.Comparisons.Count)
        For index = 0 To expected.Length - 1
            Dim row = expected(index), pair = result.Comparisons(index)
            Assert.AreEqual(ParseNemenyiReferenceNumber(row(6)), pair.MeanRankDifference, 0.000000000001)
            Assert.AreEqual(ParseNemenyiReferenceNumber(row(7)), pair.Q, 0.000000000001)
            Assert.AreEqual(ParseNemenyiReferenceNumber(row(8)), pair.AdjustedPValue, 0.00000001 + 0.000001 * ParseNemenyiReferenceNumber(row(8)))
            Assert.AreEqual(ParseNemenyiReferenceNumber(row(9)), result.CriticalDifference.Value, 0.0000001 + 0.000001 * ParseNemenyiReferenceNumber(row(9)))
            Assert.AreEqual(Boolean.Parse(row(11)), pair.Reject)
            If ParseNemenyiReferenceNumber(row(8)) <= 0.000001 Then Assert.IsTrue(Math.Abs(pair.AdjustedPValue / ParseNemenyiReferenceNumber(row(8)) - 1) < 0.01)
        Next
    End Sub

    <TestMethod>
    Public Sub Net48TinyPositiveTailAndSmallAlphaUseDirectRangeConvention()
        Dim x(99, 2) As Double
        For r = 0 To 99
            For c = 0 To 2
                x(r, c) = r + c
            Next
        Next
        Dim model As New Global.BESHStatNG.Core.nonparametric.Friedman(x, CreateTreatmentNames(3))
        model.compute()
        Dim result = model.Nemenyi(0.0000000001)
        Assert.IsTrue(result.IsAvailable, result.Diagnostic)
        Dim tail = ReadNemenyiReferenceRows("range").Single(Function(row) row(0) = "tail" AndAlso row(1) = "3" AndAlso ParseNemenyiReferenceNumber(row(2)) = 10)
        Dim quantile = ReadNemenyiReferenceRows("range").Single(Function(row) row(0) = "critical" AndAlso row(1) = "3" AndAlso ParseNemenyiReferenceNumber(row(2)) = 0.0000000001)
        Assert.AreEqual(10.0, result.Comparisons(0).Q, 0.000000000001)
        Assert.IsTrue(result.Comparisons(0).AdjustedPValue > 0)
        Assert.IsTrue(Math.Abs(result.Comparisons(0).AdjustedPValue / ParseNemenyiReferenceNumber(tail(3)) - 1) < 0.01)
        Assert.AreEqual(ParseNemenyiReferenceNumber(quantile(3)) * 0.1, result.CriticalDifference.Value, 0.0000001)
        Assert.IsTrue(result.Comparisons(0).Reject)
    End Sub
End Class
