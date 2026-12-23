Option Explicit On
Option Strict On
Imports BESHStatNG.Core
Imports System.Globalization
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Core.AppInfrastructure, BESHStatNG.AppInfrastructure

<TestClass>
Public Class OutputPresentationAdapterTests
    Private Class NativeRecorder
        Inherits ExcelDnaResultWriter
        Public ReadOnly Blocks As New List(Of ResultTableOutputBlock)
        Public ReadOnly Presentations As New List(Of ResultTablePresentationIntent)
        Public ReadOnly Formats As New List(Of String)
        Public ReadOnly Alphas As New List(Of Double?)
        Public ReadOnly Fits As New List(Of Boolean)
        Public ReadOnly Previews As New List(Of String)
        Public ReadOnly Disclosures As New List(Of String)
        Public Sub New()
            MyBase.New(3, 4)
        End Sub
        Friend Overrides Sub EnsureOutputWorksheet()
        End Sub
        Friend Overrides Function InspectReportExtract(positions As IReadOnlyList(Of OutputRectangle)) As Long
            Return 0
        End Function
        Friend Overrides Function ConfirmReportExtract(preview As String) As Boolean
            Previews.Add(preview)
            Return True
        End Function
        Friend Overrides Sub ReportExtractCompleted(anchor As OutputRectangle, notice As String)
            Disclosures.Add(notice)
        End Sub
        Friend Overrides Sub WriteNativeOutputBlock(block As ResultTableOutputBlock, presentation As ResultTablePresentationIntent,
            numberFormat As String, alpha As Double?, autoFit As Boolean, Optional bounds As OutputRectangle = Nothing)
            Blocks.Add(block) : Presentations.Add(presentation)
            Formats.Add(numberFormat) : Alphas.Add(alpha) : Fits.Add(autoFit)
            Assert.AreEqual(block.StartRow, presentation.StartRow)
            Assert.AreEqual(block.StartColumn, presentation.StartColumn)
            Assert.AreEqual(block.Model.RowCount, presentation.RowCount)
        End Sub
    End Class

    <TestMethod, DoNotParallelize>
    Public Sub OrdinaryNativeImportAndWriteUseAppliedLimitsWithoutCallerArguments()
        Dim saved = AppGlobals.gSettings
        Try
            AppGlobals.gSettings = New BeshStatNgSettings With {.WorksheetInputCells = 3, .WorksheetOutputCells = 3}
            Dim reads As New List(Of String)
            Dim extract As WorksheetCellPrefix = Nothing
            Dim result = ExcelDnaDataImporter.ImportLegacySelection("Input!A1:B3", {"A1:A3", "B1:B3"}, "Input",
                Function(column, row)
                    reads.Add(ChrW(65 + column) & row)
                    Return 10 * row + column
                End Function, extract:=extract)
            CollectionAssert.AreEqual({"A1", "B1", "A2"}, reads.ToArray())
            Assert.AreEqual(1, result.RowCount)
            Assert.AreEqual(3L, extract.Retained)
            Assert.AreEqual(1, extract.PartialColumns)
            Dim writer As New NativeRecorder
            writer.write(New Object(,) {{1, 2}, {3, 4}, {5, 6}})
            Assert.AreEqual(2, writer.Blocks.Count)
            Assert.AreEqual(2, writer.Blocks(0).Model.ColumnCount)
            Assert.AreEqual(1, writer.Blocks(1).Model.ColumnCount)
            Assert.AreEqual(4, writer.Blocks(1).StartRow)
            Assert.AreEqual(4, writer.Blocks(1).StartColumn)
            Assert.AreEqual(3, writer.Blocks(1).Model.Values(0, 0))
            writer.write(New Object(,) {{7, 8}})
            Assert.AreEqual(2, writer.Blocks.Count)
            StringAssert.Contains(writer.Previews(0), "3 of 6")
            StringAssert.Contains(writer.Disclosures(0), "Wrote 3 of 6")
        Finally
            AppGlobals.gSettings = saved
        End Try
    End Sub

    <TestMethod, DoNotParallelize>
    Public Sub OrdinaryNativeImportsReusePhysicalPositionsAcrossSelections()
        Dim saved = AppGlobals.gSettings
        Try
            AppGlobals.gSettings = New BeshStatNgSettings With {.WorksheetInputCells = 7}
            Using WindowsWorksheetIo.Begin()
                Dim physicalReads As New List(Of String)
                Dim extract As WorksheetCellPrefix = Nothing
                Dim training = ExcelDnaDataImporter.ImportLegacySelection("Input!B1:C2", {"B1:B2", "C1:C2"}, "Input",
                    Function(column, row)
                        physicalReads.Add(ChrW(66 + column) & row)
                        Return CObj(row * 10 + column)
                    End Function, extract:=extract, workbookId:="book", sheetId:="sheet")
                Assert.AreEqual(2, training.RowCount)
                CollectionAssert.AreEqual({"B1", "B2", "C1", "C2"}, physicalReads.ToArray())
                physicalReads.Clear()

                Dim comparison = ExcelDnaDataImporter.ImportLegacySelection("Input!A1:C2", {"A1:A2", "B1:B2", "C1:C2"}, "Input",
                    Function(column, row)
                        physicalReads.Add(ChrW(65 + column) & row)
                        Return CObj(row * 10 + column)
                    End Function, extract:=extract, workbookId:="book", sheetId:="sheet")
                Assert.AreEqual(2, comparison.RowCount)
                Assert.IsFalse(extract.WasTruncated)
                Assert.AreEqual(1L, WindowsWorksheetIo.Capture().Input.Remaining.Value)
                CollectionAssert.AreEqual({"A1", "A2", "B1", "B2", "C1", "C2"}, physicalReads.ToArray())

                Dim sheetReads As New List(Of Integer)
                Assert.ThrowsException(Of ArgumentException)(Sub() ExcelDnaDataImporter.ImportLegacySelection(
                    "Other!B1:C2", {"B1:B2", "C1:C2"}, "Other",
                    Function(column, row)
                        sheetReads.Add(column)
                        Return CObj(row * 10 + column)
                    End Function, workbookId:="book", sheetId:="other"))
                CollectionAssert.AreEqual({0}, sheetReads.ToArray())
            End Using
        Finally
            AppGlobals.gSettings = saved
        End Try
    End Sub

    <TestMethod, DoNotParallelize>
    Public Sub SharedExtractDeclineLeavesProposedSheetUncreated()
        Dim saved = AppGlobals.gSettings
        Try
            AppGlobals.gSettings = New BeshStatNgSettings With {.WorksheetOutputCells = 1}
            Dim target As New SpreadsheetOutputTarget With {.Destination = SpreadsheetOutputDestination.NewWorksheet,
                .WorksheetName = "Proposed", .StartRow = 3, .StartColumn = 4}
            Dim report As New SpreadsheetAnalysisResult(SpreadsheetAnalysisKind.OneWayAnova,
                New List(Of ResultTableOutputModel) From {OutputPresentationPresentationTests.Model(1, 1, 1, 1)},
                New Dictionary(Of String, Double), Nothing)
            Dim approved = False, acquisitions = 0
            Dim host As New ExcelDnaSharedOutputHost With {
                .Describe = Function(run) New NativeRecorder(),
                .Acquire = Function(run)
                               acquisitions += 1
                               Return run.Writer
                           End Function,
                .Target = Function(writer) target,
                .Identities = Function(writer) Tuple.Create(Of String, String)("book", Nothing),
                .Inspect = Function(writer, intent) New WriteInspection(intent, OutputOccupancy.Empty, "proposed", Nothing),
                .ConfirmExtract = Function(preview)
                                      StringAssert.Contains(preview, "Write 1 of")
                                      Assert.AreEqual(0, acquisitions)
                                      Return approved
                                  End Function,
                .Confirm = Function(observed) False}
            Dim denied As New ExcelDnaSharedOutputRun()
            Dim declined = denied.Execute(report, New List(Of ResultTable), Nothing, 0.05, host)
            Assert.AreEqual(OutputWriteState.CancelledByUser, declined.State, declined.Message)
            Assert.AreEqual(0, acquisitions)
            Assert.AreEqual(0, DirectCast(denied.Writer, NativeRecorder).Blocks.Count)

            approved = True
            Dim accepted As New ExcelDnaSharedOutputRun()
            Dim completed = accepted.Execute(report, New List(Of ResultTable), Nothing, 0.05, host)
            Assert.AreEqual(OutputWriteState.Completed, completed.State, completed.Message)
            Assert.AreEqual(1, acquisitions)
            Dim block = DirectCast(accepted.Writer, NativeRecorder).Blocks.Single()
            Assert.AreEqual(3, block.StartRow)
            Assert.AreEqual(4, block.StartColumn)
            Assert.AreEqual(1, block.Model.ColumnCount)
            Assert.AreEqual(1, block.Model.RowCount)
        Finally
            AppGlobals.gSettings = saved
        End Try
    End Sub

    <TestMethod, DoNotParallelize>
    Public Sub SeparateNativeWritersShareOnePublicationAllowance()
        Dim saved = AppGlobals.gSettings
        Try
            AppGlobals.gSettings = New BeshStatNgSettings With {.WorksheetOutputCells = 3}
            Using WindowsWorksheetIo.Begin()
                Dim first As New NativeRecorder
                first.write(New Object(,) {{1, 2}})
                Assert.AreEqual(2, first.Blocks.Single().Model.ColumnCount)
                Using WindowsWorksheetIo.Begin()
                    Dim second As New NativeRecorder
                    second.write(New Object(,) {{3, 4}})
                    Assert.AreEqual(1, second.Blocks.Single().Model.ColumnCount)
                    Assert.AreEqual(3, second.Blocks.Single().Model.Values(0, 0))
                End Using
            End Using
            Using WindowsWorksheetIo.Begin()
                Dim nextRun As New NativeRecorder
                nextRun.write(New Object(,) {{5, 6}})
                Assert.AreEqual(2, nextRun.Blocks.Single().Model.ColumnCount)
            End Using
        Finally
            AppGlobals.gSettings = saved
        End Try
    End Sub

    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub RealCoreWriterConvertsNonzeroBoundArraysAndPreservesPointers(tall As Boolean)
        Dim writer As New NativeRecorder
        Dim vector = Array.CreateInstance(GetType(Object), {3}, {5})
        vector.SetValue(2.0, 5) : vector.SetValue(True, 6) : vector.SetValue(Double.NaN, 7)
        writer.write(vector, tall)
        Dim model = writer.Blocks(0).Model
        Assert.AreEqual(If(tall, 3, 1), model.RowCount)
        Assert.AreEqual(If(tall, 1, 3), model.ColumnCount)
        Assert.AreEqual(If(tall, 6, 4), writer.RowID) : Assert.AreEqual(4, writer.ColID)
        Assert.AreEqual(2.0, model.Values(0, 0))
        Assert.AreEqual(True, model.Values(If(tall, 1, 0), If(tall, 0, 1)))
        Assert.AreEqual("#N/A", model.Values(If(tall, 2, 0), If(tall, 0, 2)))
        Dim matrix = Array.CreateInstance(GetType(Object), {2, 2}, {2, -1})
        matrix.SetValue("a", 2, -1) : matrix.SetValue("b", 2, 0) : matrix.SetValue(7, 3, -1) : matrix.SetValue(False, 3, 0)
        writer.write(matrix)
        CollectionAssert.AreEqual(New Object() {"a", "b", 7, False}, writer.Blocks(1).Model.Values.Cast(Of Object)().ToArray())
        writer.write(Nothing) : writer.write("scalar")
        Assert.AreEqual(4, writer.Blocks.Count)
        Assert.AreEqual("scalar", writer.Blocks(3).Model.Values(0, 0))
    End Sub

    <TestMethod>
    Public Sub SingleSharedRequestSnapshotsPresentationSettingsAndAdvancesOnlyOnce()
        Dim model = OutputPresentationPresentationTests.Model(1, 1, 1, 1)
        Dim settings As New PValuePresentationSettings With {.DecimalPlaces = 3}
        Dim request = ResultTableWriteRequestFactory.Create(model, settings, 0.01, New SpreadsheetOutputTarget())
        request.AutoFit = False
        Dim expected = request.PvalueNumberFormat
        settings.DecimalPlaces = 9
        Dim writer As New NativeRecorder : writer.WriteSharedRequest(request)
        Assert.AreEqual(expected, writer.Formats(0)) : Assert.AreEqual(0.01, writer.Alphas(0).Value)
        Assert.IsFalse(writer.Fits(0))
        Assert.AreEqual(3 + model.RowCount, writer.RowID)
        Assert.AreEqual(1, writer.Presentations(0).HeaderLeftColumns)
        Assert.AreEqual(4, writer.Presentations(0).PvalueCells.Count)
    End Sub

    <DataTestMethod> <DataRow(0)> <DataRow(1)> <DataRow(2)>
    Public Sub ShippingSharedRunConsumesCommonCommandsSupplementAndChart(destination As Integer)
        Dim target As New SpreadsheetOutputTarget With {.Destination = CType(destination, SpreadsheetOutputDestination), .WorksheetName = "Resolved", .StartRow = 3, .StartColumn = 4}
        Dim model = OutputPresentationPresentationTests.Model(2, 2, 2, 2)
        Dim result As New SpreadsheetAnalysisResult(SpreadsheetAnalysisKind.OneWayAnova, New List(Of ResultTableOutputModel) From {model, OutputPresentationPresentationTests.Model(0, 0, 0, 0)}, New Dictionary(Of String, Double), Nothing)
        Dim writer As New NativeRecorder
        Dim chartWrites As Integer = 0, reads As Integer = 0
        Dim host As New ExcelDnaSharedOutputHost With {
            .Acquire = Function(run) writer, .Target = Function(w) target,
            .Identities = Function(w) Tuple.Create("book", "sheet"),
            .Charts = Function(w, width) New List(Of Action) From {Sub() chartWrites += 1},
            .InspectCharts = Function(w, intent) New ExcelDnaChartSafetySnapshot(0, "shapes"),
            .ConfirmCharts = Function(observation) False,
            .Inspect = Function(w, intent)
                           reads += 1
                           Return New WriteInspection(intent, OutputOccupancy.Empty, "same", Nothing)
                       End Function,
            .Confirm = Function(observation) False}
        Dim extra As New ResultTable : extra.SetBody(New Object(,) {{"supplement", 0.05}})
        Dim session As New ExcelDnaSharedOutputRun
        Dim outcome = session.Execute(result, New List(Of ResultTable) From {extra}, New PValuePresentationSettings, 0.05, host)
        Assert.AreEqual(OutputWriteState.Completed, outcome.State, outcome.Message)
        Assert.AreEqual(3, writer.Blocks.Count) : Assert.AreEqual(1, chartWrites)
        Assert.AreEqual("table-0", writer.Presentations(0).ArtifactId)
        Assert.AreEqual(2, writer.Presentations(0).TitleRows)
        Assert.AreEqual(4, writer.Presentations(0).PvalueCells.Count)
        Assert.AreEqual(writer.Blocks.Last().EndRow + 1, writer.RowID)
        Assert.AreEqual(2, reads)
        Assert.IsFalse(outcome.RollbackAttempted)
    End Sub

    <DataTestMethod> <DataRow("", "0.05")> <DataRow("sk-SK", "0,05")>
    Public Sub LegacyTextCoercionRemainsDifferentFromTypedProbability(cultureName As String, text As String)
        Dim culture = If(cultureName = "", CultureInfo.InvariantCulture, CultureInfo.GetCultureInfo(cultureName))
        Assert.IsTrue(ExcelDnaResultWriter.LegacyPValueIsHighlighted(text, 0.05, culture))
        Dim probability As Double
        Assert.IsFalse(OutputCell.TextCell(text).TryGetProbability(probability))
        Assert.IsTrue(ExcelDnaResultWriter.LegacyPValueIsHighlighted(0.05, 0.05, culture))
        Assert.IsFalse(ExcelDnaResultWriter.LegacyPValueIsHighlighted(0.05 + 0.00000001, 0.05, culture))
        For Each value In New Object() {Nothing, True, Double.NaN, Double.PositiveInfinity, Double.NegativeInfinity, "#N/A"}
            Assert.IsFalse(ExcelDnaResultWriter.LegacyPValueIsHighlighted(value, 0.05, culture))
        Next
    End Sub

    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub LegacyMultiTableInsertionKeepsTitlesFootersAndNullSeparators(custom As Boolean)
        Dim first As New ResultTable : first.SetBody(New Object(,) {{0.05, "text"}, {0.01, True}})
        first.AddTitle("Title one") : first.AddTitle("Title two") : first.AddHeaderTopRow({"P", "Value"})
        first.AddHeaderLeftRow({"a", "b"}) : first.AddFootnote("Footnote") : first.AddPvalueCellToFormat(1, 1)
        Dim last As New ResultTable : last.SetBody(New Object(,) {{7}})
        Dim processor As New ProcessListofResultTables(New List(Of ResultTable) From {first, Nothing, last})
        Assert.AreEqual(first.TotalRows + 1, processor.TotRows("below"))
        Assert.AreEqual(first.TotalRows, processor.TotRows("beside"))
        Assert.AreEqual(first.TotalCols, processor.TotCols("below"))
        Assert.AreEqual(first.TotalCols + 1, processor.TotCols("beside"))
        If custom Then processor.SetSeparators(New List(Of Object(,)) From {New Object(,) {{"separator"}}, New Object(,) {{"separator2"}}})
        Dim writer As New NativeRecorder : processor.writeToSheet(writer, True)
        Assert.AreEqual(If(custom, 5, 3), writer.Blocks.Count)
        Assert.AreEqual(2, writer.Presentations(0).TitleRows)
        Assert.AreEqual(1, writer.Presentations(0).FooterRows)
        Assert.AreEqual(6, writer.Presentations(0).SheetRow(writer.Presentations(0).PvalueRow(1)))
        Assert.AreEqual(3 + first.TotalRows + 4, writer.RowID)
        Assert.AreEqual("Footnote", writer.Blocks(0).Model.Values(first.TotalRows - 1, 0))
    End Sub

    <TestMethod>
    Public Sub EmptyHomogeneityIsAnEmptyReportWithUnchangedLegacyMeasurement()
        Dim data As New MultiGroupsUnpairedData With {.X = {New Double() {1, 2, 4}, New Double() {2, 3, 5}}, .varNames = {"first", "second"}}
        Dim report = WindowsAssumptionReportAdapter.Prepare(data, New AssumptionReportOptions(AssumptionReportKind.Homogeneity, homogeneity:=HomogeneityMethods.None))
        Assert.AreEqual(0, report.Tables.Count)
        Dim processor As New ProcessListofResultTables(report.Tables)
        Assert.AreEqual(0, processor.TotRows) : Assert.AreEqual(-1, processor.TotRows + report.Tables.Count - 1)
        Dim writer As New NativeRecorder : processor.writeToSheet(writer, True)
        Assert.AreEqual(0, writer.Blocks.Count) : Assert.AreEqual(3, writer.RowID)
    End Sub

    <TestMethod>
    Public Sub CovarianceHeaderCorrectionStaysQuarantinedIncludingDuplicateAndMissingNames()
        Dim fixture = RegressionWorkflowFixture.Load("glm_gaussian_full.csv")
        Dim request = LinearBinomialRegressionPolicyTests.Request(fixture, False, False, False)
        For Each names In New String()() {New String() {"y", "x", "x"}, New String() {Nothing, "x"}, New String() {}}
            Dim before = DirectCast(names.Clone(), String())
            Dim actual = WindowsRegressionRequestAdapter.DeferredCovarianceDataHeaders(request, names)
            CollectionAssert.AreEqual(before, names)
            If actual.Length > 0 Then
                Assert.AreEqual("Intercept", actual(0))
                CollectionAssert.AreEqual(before.Skip(1).ToArray(), actual.Skip(1).ToArray())
            End If
        Next
        Assert.IsNull(WindowsRegressionRequestAdapter.DeferredCovarianceDataHeaders(request, Nothing))
    End Sub
End Class
