Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.IO
Imports System.Linq
Imports System.Security.Cryptography
Imports System.Text
Imports System.Text.RegularExpressions
Imports BESHStatNG.Core
Imports BESHStatNG.AppInfrastructure
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class NormalityNativeAdapterTests
    <TestMethod>
    Public Sub FormKeepsNormalityOutputOnTheNoKsRoute()
        Dim form = File.ReadAllText(TestRepositoryFiles.RequiredFile("BESHstatNG/src/UI/UibyID.vb"))
        Dim normality = FormMethod(form, "RunNormality")
        Dim lines = normality.Split(ChrW(10)).Select(Function(line) line.Trim()).ToArray()
        CollectionAssert.AreEqual(
            {"If Me.ckKolmogorovSmirnov.Checked Then",
             "RunNormalityKolmogorovSmirnovNormality(data) : Return",
             "End If",
             "Dim prepared = WindowsAssumptionReportAdapter.Prepare(data,",
             "New AssumptionReportOptions(AssumptionReportKind.Normality,",
             "descriptive:=Me.ckDescriptiveStatistics.Checked, boxSummary:=Me.ckBoxPlot.Checked))",
             "WindowsNormalityOutput.Execute(prepared, AddressOf GetResultWriter,"},
            lines.Skip(1).Take(7).ToArray(), "The no-KS route must call the tested output helper after preparation.")
        StringAssert.Contains(normality,
            "Not AreaCheck(writer.RowID, writer.ColID, rows, columns, writer.ws) OrElse")
        StringAssert.Contains(normality, "prepared.Box.SetWs = writer.ws")
        StringAssert.Contains(normality, "prepared.Box.AddBoxPlot()")
        Assert.IsFalse(normality.Contains("GetResultWriter()"))
        Assert.IsFalse(normality.Contains("ProcessListofResultTables"))
        Assert.IsFalse(normality.Contains("writeToSheet"))

        Dim outliers = FormMethod(form, "RunOutliers")
        Assert.IsFalse(outliers.Contains("WindowsNormalityOutput"))
        ' Pin the complete pre-correction method, with line endings normalized for Git checkouts.
        Using digest = SHA256.Create()
            Dim actual = BitConverter.ToString(digest.ComputeHash(Encoding.UTF8.GetBytes(outliers))).Replace("-", "").ToLowerInvariant()
            Assert.AreEqual("e59406dd264ae1349f36acd606e39ef30f15d1dfc89532937f1509ca341037e0", actual)
        End Using

        Dim ksForm = File.ReadAllText(TestRepositoryFiles.RequiredFile("BESHstatNG/src/UI/UibyID.KolmogorovSmirnovNormality.vb"))
        Dim ks = FormMethod(ksForm, "RunNormalityKolmogorovSmirnovNormality")
        StringAssert.Contains(ks, "KolmogorovSmirnovChartOutput.Execute(optionalChartRun, Function() PrepareNormalityKolmogorovSmirnovNormality(data),")
        StringAssert.Contains(ks, "AddressOf BindOptionalOutput")
        Assert.IsFalse(ks.Contains("WindowsNormalityOutput"))
    End Sub

    Private Shared Function FormMethod(source As String, name As String) As String
        Dim pattern = "^    Private Sub " & Regex.Escape(name) & "\([^\n]*\n[\s\S]*?^    End Sub$"
        Dim matches = Regex.Matches(source.Replace(vbCrLf, vbLf), pattern, RegexOptions.Multiline)
        Assert.AreEqual(1, matches.Count, name)
        Return matches(0).Value
    End Function

    <TestMethod>
    Public Sub DefaultNativeReportKeepsRetainedOriginAndTableBeforeBox()
        Dim values = {3.0R, 1.0R, 2.0R, 2.0R}
        Dim data As New MultiGroupsUnpairedData With {.X = {values}, .varNames = {"A"}}
        Dim source As New UnivariateObservationSource(0, 0, 2, 1, 12, 4, "book", "sheet", "Data", "D11:D16")
        Dim captured As New AssumptionReportInput(data.X, data.varNames, {source})
        WindowsUnivariateInputAdapter.AttachOriginalSelection(data, captured)
        Dim nativeReport = WindowsAssumptionReportAdapter.Prepare(data,
            New AssumptionReportOptions(AssumptionReportKind.Normality, descriptive:=True, boxSummary:=True))
        Assert.AreSame(captured, nativeReport.Input)
        Assert.AreEqual(12, nativeReport.Input.Sources(0).WorksheetRow)
        Assert.AreEqual(3.0R, nativeReport.Input.Groups(0)(0))
        Assert.AreEqual(3, nativeReport.Tables.Count)
        Assert.IsNotNull(nativeReport.Box)
        CheckReportFirstOutput(nativeReport, approved:=True)
        Dim comparison = NormalityApplicationService.Run(New GroupedNumericData(captured.Names, captured.Groups))
        Dim nativeModel = nativeReport.Tables(0).ToOutputModel()
        Dim portable = comparison.Tables(0).Model
        For r = 0 To nativeModel.RowCount - 1
            Assert.AreEqual(nativeModel.Values(r, 1), portable.Values(r, 1))
        Next
    End Sub

    <DataTestMethod>
    <DataRow(False, False, True)> <DataRow(True, False, True)> <DataRow(False, True, True)>
    <DataRow(True, True, False)>
    Public Sub ReportFirstOutputUsesPreparedTablesAndHonorsConsent(descriptive As Boolean, box As Boolean, approved As Boolean)
        Dim data As New MultiGroupsUnpairedData With {.X = {New Double() {3.0R, 1.0R, 2.0R, 2.0R}}, .varNames = {"A"}}
        Dim prepared = WindowsAssumptionReportAdapter.Prepare(data, New AssumptionReportOptions(
            AssumptionReportKind.Normality, descriptive:=descriptive, boxSummary:=box))
        Assert.AreEqual(1 + If(descriptive, 1, 0) + If(box, 1, 0), prepared.Tables.Count)
        CheckReportFirstOutput(prepared, approved)
    End Sub

    <DataTestMethod>
    <DataRow(True)> <DataRow(False)>
    Public Sub ReportFirstPreflightOrWriteFailureNeverAttemptsBox(preflight As Boolean)
        Dim data As New MultiGroupsUnpairedData With {.X = {New Double() {3.0R, 1.0R, 2.0R, 2.0R}}, .varNames = {"A"}}
        Dim prepared = WindowsAssumptionReportAdapter.Prepare(data, New AssumptionReportOptions(
            AssumptionReportKind.Normality, descriptive:=True, boxSummary:=True))
        Dim writer As New NormalityRecordingWriter With {.FailWrite = Not preflight}
        Dim fault = Assert.ThrowsException(Of InvalidOperationException)(
            Sub() WindowsNormalityOutput.Execute(prepared,
                Function()
                    writer.Trace.Add("acquire|explicit|workbook-test|worksheet-test|J2")
                    Return writer
                End Function,
                Function(actual, rows, columns)
                    writer.Trace.Add("preflight")
                    If preflight Then Throw New InvalidOperationException("destination preflight failed")
                    writer.Trace.Add("consent|True")
                    Return True
                End Function,
                Sub(actual) Assert.Fail("Box cannot precede a successful report write.")))
        Assert.AreEqual(If(preflight, "destination preflight failed", "controlled native table failure"), fault.Message)
        Assert.AreEqual(0, writer.Blocks.Count)
        Console.WriteLine("NORMALITY_NATIVE_ORDER=" & String.Join(";", writer.Trace) & ";failure|" & fault.Message)
    End Sub

    Private Shared Sub CheckReportFirstOutput(prepared As WindowsPreparedAssumptionReport, approved As Boolean)
        Dim writer As New NormalityRecordingWriter()
        WindowsNormalityOutput.Execute(prepared,
            Function()
                writer.Trace.Add("acquire|explicit|workbook-test|worksheet-test|J2")
                Return writer
            End Function,
            Function(actual, rows, columns)
                Assert.AreSame(writer, actual)
                Assert.AreEqual(2, actual.RowID)
                Assert.AreEqual(10, actual.ColID)
                Assert.IsTrue(rows > 0 AndAlso columns > 0)
                writer.Trace.Add($"consent|{approved}|{rows}|{columns}")
                Return approved
            End Function,
            Sub(actual)
                Assert.AreSame(writer, actual)
                Assert.AreEqual(prepared.Tables.Count, writer.Blocks.Count)
                writer.Trace.Add($"box|J{actual.RowID}")
            End Sub)
        Assert.AreEqual(If(approved, prepared.Tables.Count, 0), writer.Blocks.Count)
        Assert.AreEqual(If(approved AndAlso prepared.Box IsNot Nothing, 1, 0), writer.Trace.Where(Function(e) e.StartsWith("box|", StringComparison.Ordinal)).Count())
        For i = 0 To writer.Blocks.Count - 1
            Dim block = writer.Blocks(i)
            Dim expected = prepared.Tables(i).ToOutputModel()
            Assert.AreEqual(expected.RowCount, block.Model.RowCount)
            Assert.AreEqual(expected.ColumnCount, block.Model.ColumnCount)
            Assert.AreEqual(10, block.StartColumn)
            For r = 0 To expected.RowCount - 1
                For c = 0 To expected.ColumnCount - 1
                    Assert.AreEqual(expected.Values(r, c), block.Model.Values(r, c))
                Next
            Next
        Next
        Console.WriteLine("NORMALITY_NATIVE_ORDER=" & String.Join(";", writer.Trace))
    End Sub

    Private NotInheritable Class NormalityRecordingWriter
        Inherits ExcelDnaResultWriter
        Friend ReadOnly Trace As New List(Of String)
        Friend ReadOnly Blocks As New List(Of ResultTableOutputBlock)
        Friend FailWrite As Boolean
        Friend Sub New()
            MyBase.New(2, 10)
        End Sub
        Friend Overrides Sub EnsureOutputWorksheet()
            Assert.IsNull(AppGlobals.app)
        End Sub
        Friend Overrides Sub WriteNativeOutputBlock(block As ResultTableOutputBlock, presentation As ResultTablePresentationIntent,
                                                    numberFormat As String, alpha As Double?, autoFit As Boolean,
                                                    Optional bounds As OutputRectangle = Nothing)
            Trace.Add($"table|{block.Model.Values(0, 0)}|{block.StartRow}|{block.StartColumn}|{block.EndRow}")
            If FailWrite Then Throw New InvalidOperationException("controlled native table failure")
            Blocks.Add(block)
        End Sub
    End Class

    <TestMethod>
    Public Sub NormalityRejectsContradictorySignedZeroCapture()
        Dim negativeZero = BitConverter.Int64BitsToDouble(Long.MinValue)
        Dim data As New MultiGroupsUnpairedData With {.X = {New Double() {negativeZero, 1, 2, 3}}, .varNames = {"A"}}
        WindowsUnivariateInputAdapter.AttachOriginalSelection(data, New AssumptionReportInput(data.X, data.varNames))
        data.X(0)(0) = 0.0R
        Assert.ThrowsException(Of ArgumentException)(Sub() WindowsAssumptionReportAdapter.Prepare(data, New AssumptionReportOptions(AssumptionReportKind.Normality)))
    End Sub
End Class
