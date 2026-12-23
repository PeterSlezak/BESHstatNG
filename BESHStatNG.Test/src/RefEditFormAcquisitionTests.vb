Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG
Imports BESHStatNG.AppInfrastructure
Imports BESHStatNG.Core
Imports BESHStatNG.Core.Agreement
Imports BESHStatNG.Core.DataManagement
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class RefEditFormAcquisitionTests
    'Only worksheet metadata/values are synthetic. Address parsing, operation planning,
    'transport, real form acquisition, DataObj admission and consumers remain shipping code.
    Friend NotInheritable Class WorksheetValues
        Friend ReadOnly Cells As New Dictionary(Of String, Object)(StringComparer.Ordinal)
        Friend ReadOnly Reads As New List(Of String)
        Friend ReadOnly Finds As New List(Of String)
        Friend ReadOnly Tables As New Dictionary(Of Integer, CoreDataTable)
        Friend ExpectedRoleCount As Integer = 1
        Friend Checkpoint As System.Action
        Private metadataComplete As Boolean

        Friend Sub Put(row As Integer, column As Integer, value As Object)
            Cells(column.ToString() & ":" & row.ToString()) = value
        End Sub

        Friend Function Prepare(references As String(), physical As Boolean(), aligned As Boolean) As WindowsImportOperation
            Assert.AreEqual(ExpectedRoleCount, references.Length, "The form must submit every active role before its first read.")
            Dim selections = references.Select(Function(reference) WindowsInputRanges.Columns(reference).
                Select(Function(area)
                    Dim letter = SpreadsheetRangeAddress.ColumnLetters(area.StartColumn)
                    Return letter & area.StartRow & ":" & letter & area.EndRow
                End Function).ToArray()).ToArray()
            metadataComplete = False
            Dim plan = ExcelDnaDataImporter.PlanImportSelections(selections, physical,
                Function(role, address)
                    Finds.Add(role.ToString() & ":" & address)
                    Dim column = WindowsInputRanges.Areas(address, "S")(0).StartColumn
                    Return Cells.Where(Function(pair) pair.Key.StartsWith(column.ToString() & ":", StringComparison.Ordinal) AndAlso pair.Value IsNot Nothing).
                        Select(Function(pair) Integer.Parse(pair.Key.Split(":"c)(1), Globalization.CultureInfo.InvariantCulture)).DefaultIfEmpty(1).Max()
                End Function, aligned)
            metadataComplete = True
            Return New WindowsImportOperation(plan.Length,
                Function(index)
                    Assert.IsTrue(metadataComplete, "Payload cannot discover a later role's bounds or quota.")
                    Dim table = ExcelDnaDataImporter.ImportPhysicalSelection(references(index), plan(index),
                        Function(addresses)
                            Dim selected As New SpreadsheetRangeSelection With {.SelectionId = "actual-form-managed-input"}
                            For Each address In addresses
                                selected.Ranges.Add(SpreadsheetRangeReference.FromAddress(address, "S", "Book.xlsx"))
                            Next
                            Return ExcelDnaSharedApplicationAdapter.SnapshotSelection(selected,
                                Function(area)
                                    Reads.Add(area.QualifiedAddress)
                                    Dim values(area.RowCount - 1, area.ColumnCount - 1) As Object
                                    For row = 0 To area.RowCount - 1
                                        For column = 0 To area.ColumnCount - 1
                                            Dim value As Object = Nothing
                                            Cells.TryGetValue((area.StartColumn + column).ToString() & ":" & (area.StartRow + row).ToString(), value)
                                            values(row, column) = value
                                        Next
                                    Next
                                    Return ExcelDnaSharedApplicationAdapter.SnapshotValues(area, values, Function(row, column) "General", Nothing, SpreadsheetDateSystem.Excel1900)
                                End Function)
                        End Function)
                    Tables.Add(index, table)
                    Return table
                End Function, Checkpoint, plan)
        End Function
    End Class

    Private Shared Sub OnSta(body As System.Action)
        Dim failure As Exception = Nothing
        Dim worker As New Thread(Sub()
                                     Try
                                         Assert.IsNull(AppGlobals.app, "Managed input tests must not attach an Excel application.")
                                         body()
                                     Catch ex As Exception
                                         failure = ex
                                     End Try
                                 End Sub)
        worker.IsBackground = True
        worker.SetApartmentState(ApartmentState.STA)
        worker.Start()
        Assert.IsTrue(worker.Join(30000), "Managed RefEdit test exceeded its deadline.")
        If failure IsNot Nothing Then Throw failure
    End Sub

    Private Shared Function PairValues() As WorksheetValues
        Dim values As New WorksheetValues()
        values.Put(1, 1, "x") : values.Put(1, 2, "y")
        values.Put(2, 1, 10.0) : values.Put(2, 2, 100.0)
        values.Put(3, 2, 200.0) : values.Put(4, 1, 30.0)
        values.Put(5, 1, 50.0) : values.Put(5, 2, 500.0)
        values.Put(6, 2, 600.0)
        Return values
    End Function

    <DataTestMethod><DataRow(HelpTopic.SpearmanRankCorrelation)><DataRow(HelpTopic.KendallSRankCorrelation)>
    <DataRow(HelpTopic.TheilSenSimpleRegression)><DataRow(HelpTopic.DemingRegression)><DataRow(HelpTopic.LinsCCC)>
    Public Sub ActualPairedFormTagsAcquireSamePhysicalRowsForWholeAndBounded(method As HelpTopic)
        OnSta(Sub()
                  Dim boundedReport As Object() = Nothing
                  For Each whole In {False, True}
                      Dim fixture = PairValues(), message As String = String.Empty
                      Using form As New UiTwoInputRefedits("Synthetic paired acquisition", CInt(method))
                          form.InputOperationFactory = AddressOf fixture.Prepare
                          form.RefEdit1.txtAddress.Text = "'[Book.xlsx]S'!" & If(whole, "$A:$A", "A1:A6")
                          form.RefEdit2.txtAddress.Text = "'[Book.xlsx]S'!" & If(whole, "$B$1:$B$1048576", "B1:B6")
                          form.optWorkbook.Checked = True
                          form.RefEditOutput.Enabled = False
                          form.RefEditOutput.txtAddress.Text = "A:A" 'Disabled and unused in this operation.
                          Dim operation As WindowsImportOperation = Nothing
                          Dim data = form.getData(message, acquisition:=operation)
                          Assert.AreEqual(String.Empty, message)
                          CollectionAssert.AreEqual({10.0, 100.0, 50.0, 500.0}, data.X.Cast(Of Double)().ToArray())
                          Assert.AreEqual("x", data.name1) : Assert.AreEqual("y", data.name2)
                          Assert.AreEqual(2, fixture.Reads.Count)
                          Assert.AreEqual(If(whole, 2, 0), fixture.Finds.Count)
                          Dim provenance = ExcelDnaDataImporter.GetPhysicalImportEvidence(fixture.Tables(0)).Data
                          Assert.AreEqual(2, provenance.SourceAt(1, 0).WorksheetRow)
                          Assert.AreEqual(5, provenance.SourceAt(4, 1).WorksheetRow)
                          Assert.AreEqual(1, provenance.SourceAt(1, 0).WorksheetColumn)
                          Assert.AreEqual(2, provenance.SourceAt(4, 1).WorksheetColumn)
                          Assert.AreEqual("Book.xlsx", provenance.SourceAt(1, 0).WorkbookName)
                          Dim report = form.ComputeDescriptiveStatistics(data).returnSelf().Cast(Of Object)().ToArray()
                          If whole Then
                              CollectionAssert.AreEqual(boundedReport, report)
                          Else
                              boundedReport = report
                          End If
                          operation.Verify()
                      End Using
                  Next
              End Sub)
    End Sub

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub ActualDemingFormPreplansBothSdRolesAndMapsByPhysicalRows(whole As Boolean)
        OnSta(Sub()
                  Dim fixture = PairValues(), message As String = String.Empty
                  fixture.ExpectedRoleCount = 3
                  fixture.Put(1, 3, "SDx") : fixture.Put(1, 4, "SDy")
                  For row = 2 To 6
                      fixture.Put(row, 3, CDbl(row) / 10) : fixture.Put(row, 4, CDbl(row))
                  Next
                  Using form As New UiTwoInputRefedits("Synthetic Deming", CInt(HelpTopic.DemingRegression))
                      form.InputOperationFactory = AddressOf fixture.Prepare
                      form.cmbDemingVarianceModel.SelectedIndex = 2
                      form.RefEdit1.txtAddress.Text = "'[Book.xlsx]S'!" & If(whole, "A:A", "A1:A6")
                      form.RefEdit2.txtAddress.Text = "'[Book.xlsx]S'!" & If(whole, "B:B", "B1:B6")
                      form.RefEditDemingSDx.txtAddress.Text = "'[Book.xlsx]S'!" & If(whole, "C:C", "C1:C6")
                      form.RefEditDemingSDy.txtAddress.Text = "'[Book.xlsx]S'!" & If(whole, "D:D", "D1:D6")
                      Dim operation As WindowsImportOperation = Nothing
                      Dim data = form.getData(message, acquisition:=operation)
                      CollectionAssert.AreEqual({10.0, 100.0, 50.0, 500.0}, data.X.Cast(Of Double)().ToArray())
                      Assert.AreEqual(If(whole, 4, 0), fixture.Finds.Count)
                      Dim sdx As New DataObj(), sdy As New DataObj()
                      operation.ImportInto(1, sdx) : operation.ImportInto(2, sdy)
                      CollectionAssert.AreEqual({0.2, 0.5}, UiTwoInputRefedits.SelectStandardDeviationRows(sdx, {2, 5}, "SDx"))
                      CollectionAssert.AreEqual({2.0, 5.0}, UiTwoInputRefedits.SelectStandardDeviationRows(sdy, {2, 5}, "SDy"))
                      Assert.AreEqual(4, fixture.Reads.Count)
                  End Using
              End Sub)
    End Sub

    <TestMethod>
    Public Sub EqualLengthSdOnDifferentRowsCannotBeZippedOntoPairs()
        Dim wrong As New DataObj()
        wrong.DataImportRawMatrix(New Object(,) {{0.2}, {0.5}}, {"SDx"}, firstSourceRow:=3)
        CollectionAssert.AreEqual({3, 4}, wrong.RowIds)
        Assert.ThrowsException(Of ArgumentException)(Function() UiTwoInputRefedits.SelectStandardDeviationRows(wrong, {2, 5}, "SDx"))
    End Sub

    <TestMethod>
    Public Sub ActualDemingLastRoleOverBudgetReadsNoEarlierPair()
        OnSta(Sub()
                  Dim fixture = PairValues(), message As String = String.Empty
                  fixture.ExpectedRoleCount = 3
                  fixture.Put(1, 3, "SDx") : fixture.Put(2, 3, 0.2)
                  fixture.Put(1, 4, "SDy") : fixture.Put(10001, 4, 1.0)
                  Using form As New UiTwoInputRefedits("Synthetic Deming", CInt(HelpTopic.DemingRegression))
                      form.InputOperationFactory = AddressOf fixture.Prepare
                      form.cmbDemingVarianceModel.SelectedIndex = 2
                      form.RefEdit1.txtAddress.Text = "'[Book.xlsx]S'!A:A"
                      form.RefEdit2.txtAddress.Text = "'[Book.xlsx]S'!B:B"
                      form.RefEditDemingSDx.txtAddress.Text = "'[Book.xlsx]S'!C:C"
                      form.RefEditDemingSDy.txtAddress.Text = "'[Book.xlsx]S'!D:D"
                      Assert.ThrowsException(Of SpreadsheetInputValidationException)(Function() form.getData(message))
                      Assert.AreEqual(0, fixture.Reads.Count)
                  End Using
              End Sub)
    End Sub

    <TestMethod>
    Public Sub ActualPairedFormRejectsOtherWorkbookBeforeOperationFactory()
        OnSta(Sub()
                  Dim calls As Integer, message As String = String.Empty
                  Using form As New UiTwoInputRefedits("Synthetic correlation", CInt(HelpTopic.SpearmanRankCorrelation))
                      form.InputOperationFactory = Function(references, physical, aligned)
                                                       calls += 1
                                                       Throw New AssertFailedException("Mismatched owner reached acquisition.")
                                                   End Function
                      form.RefEdit1.txtAddress.Text = "'[Book.xlsx]S'!A:A"
                      form.RefEdit2.txtAddress.Text = "'[Other.xlsx]S'!B:B"
                      Assert.ThrowsException(Of ArgumentException)(Function() form.getData(message))
                      Assert.AreEqual(0, calls)
                  End Using
              End Sub)
    End Sub

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub ActualWideViolinKeepsNumericTextHeadersIndependentLengthsAndConsumerMeans(whole As Boolean)
        OnSta(Sub()
                  Dim fixture As New WorksheetValues With {.ExpectedRoleCount = 2}
                  fixture.Put(1, 1, "0") : fixture.Put(2, 1, 10.0) : fixture.Put(4, 1, 20.0)
                  fixture.Put(1, 2, "0") : fixture.Put(2, 2, 100.0) : fixture.Put(3, 2, 200.0)
                  fixture.Put(5, 2, 300.0) : fixture.Put(7, 2, 700.0)
                  Using form As New UibyID(CInt(HelpTopic.ViolinPlot))
                      form.optByColumn.Checked = True : form.optByID.Checked = False
                      form.GroupedColumnOperationFactory = Function(references) fixture.Prepare(references, references.Select(Function(reference) True).ToArray(), False)
                      form.RefEdit1.txtAddress.Text = "unused malformed reference"
                      form.RefEdit2.txtAddress.Text = "'[Book.xlsx]S'!" & If(whole, "A:B", "A1:A4,B1:B7")
                      Dim message As String = String.Empty, data = form.getGroupedContinuousData(message)
                      Assert.AreEqual(String.Empty, message)
                      CollectionAssert.AreEqual({10.0, 20.0, 100.0, 200.0, 300.0, 700.0}, data.Values)
                      CollectionAssert.AreEqual(New Object() {"0", "0", "0 (2)", "0 (2)", "0 (2)", "0 (2)"}, data.Groups)
                      Dim result = ViolinPlotCore.Compute(data.Values, data.Groups)
                      CollectionAssert.AreEqual({2, 4}, result.Series.Select(Function(series) series.SampleSize).ToArray())
                      CollectionAssert.AreEqual({15.0, 325.0}, result.Series.Select(Function(series) series.Mean).ToArray())
                      Assert.AreEqual(2, fixture.Reads.Count)
                      Assert.AreEqual(If(whole, 2, 0), fixture.Finds.Count)
                  End Using
              End Sub)
    End Sub

    <TestMethod>
    Public Sub ActualWideViolinCollectiveQuotaRejectsBeforeFirstColumnPayload()
        OnSta(Sub()
                  Dim fixture As New WorksheetValues With {.ExpectedRoleCount = 2}
                  fixture.Put(1, 1, "a") : fixture.Put(2, 1, 1.0)
                  fixture.Put(1, 2, "b") : fixture.Put(10000, 2, 2.0)
                  Using form As New UibyID(CInt(HelpTopic.ViolinPlot))
                      form.optByColumn.Checked = True : form.optByID.Checked = False
                      form.GroupedColumnOperationFactory = Function(references) fixture.Prepare(references, references.Select(Function(reference) True).ToArray(), False)
                      form.RefEdit2.txtAddress.Text = "'[Book.xlsx]S'!A:B"
                      Dim message As String = String.Empty
                      Assert.ThrowsException(Of SpreadsheetInputValidationException)(Function() form.getGroupedContinuousData(message))
                      Assert.AreEqual(0, fixture.Reads.Count)
                  End Using
              End Sub)
    End Sub

    <DataTestMethod><DataRow(HelpTopic.UnpairedTTest)><DataRow(HelpTopic.ROCCurve)>
    Public Sub ActualGenericIndependentRoutesRetainUnequalSampleLengths(method As HelpTopic)
        OnSta(Sub()
                  For Each whole In {False, True}
                      Dim reader As New MannWhitneyChartAdapterTests.BoundedReader()
                      reader.Put(1, 1, "patients") : reader.Put(2, 1, 1.0) : reader.Put(4, 1, 5.0)
                      reader.Put(1, 2, "controls") : reader.Put(2, 2, 10.0) : reader.Put(3, 2, 20.0) : reader.Put(6, 2, 60.0)
                      reader.OnBounds = Sub() Assert.AreEqual(0, reader.Reads.Count, "Both independent bounds precede either read.")
                      Using form As New UibyID(CInt(method))
                          form.optByColumn.Checked = True : form.optByID.Checked = False
                          form.GroupedRangeReader = reader
                          form.RefEdit1.txtAddress.Text = "'[Book.xlsx]Sheet7'!" & If(whole, "A:A", "A1:A4")
                          form.RefEdit2.txtAddress.Text = "'[Book.xlsx]Sheet7'!" & If(whole, "B:B", "B1:B6")
                          Dim message As String = String.Empty, data = form.AcquireMannWhitneyInput(message)
                          Assert.AreEqual(String.Empty, message)
                          CollectionAssert.AreEqual({1.0, 5.0}, data.X1)
                          CollectionAssert.AreEqual({10.0, 20.0, 60.0}, data.X2)
                          Assert.AreEqual(2, reader.Reads.Count)
                      End Using
                  Next
              End Sub)
    End Sub

    <DataTestMethod><DataRow("A:A")><DataRow("$A:$A")><DataRow("A:B")><DataRow("A1:A1048576")>
    Public Sub ActualOutputControlRejectsWholeColumnsWithDestinationDiagnostic(address As String)
        OnSta(Sub()
                  Using control As New Excel2007RefEdit()
                      control.InputWorksheetName = Function() "O'Brien, Output!Data"
                      control.txtAddress.Text = address
                      Dim errorValue = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Function() control.OutputAddress())
                      Assert.AreEqual("output.range", errorValue.Report.Issues(0).Code)
                      StringAssert.Contains(errorValue.Message, "whole column")
                  End Using
              End Sub)
    End Sub

    <DataTestMethod><DataRow("$H$2")><DataRow("H2:J4")>
    Public Sub ActualOutputControlPreservesCapturedBoundedAnchorGeometry(address As String)
        OnSta(Sub()
                  Using control As New Excel2007RefEdit()
                      control.InputWorksheetName = Function() "O'Brien, Output!Data"
                      control.txtAddress.Text = address
                      Dim parsed = SpreadsheetRangeAddress.Parse(control.OutputAddress())
                      Assert.AreEqual("O'Brien, Output!Data", parsed.WorksheetName)
                      Assert.AreEqual(2, parsed.StartRow) : Assert.AreEqual(8, parsed.StartColumn)
                      Assert.AreEqual(If(address = "$H$2", 2, 4), parsed.EndRow)
                      Assert.AreEqual(If(address = "$H$2", 8, 10), parsed.EndColumn)
                  End Using
              End Sub)
    End Sub

    <DataTestMethod><DataRow("text")><DataRow("captured sheet")><DataRow("connector generation")><DataRow("dispose")>
    Public Sub ActualCapturedInputContextRejectsChangesWithoutHostEvents(change As String)
        OnSta(Sub()
                  Dim sheet = "Captured", control As New Excel2007RefEdit()
                  Try
                      control.InputWorksheetName = Function() sheet
                      control.txtAddress.Text = "A:A"
                      Dim check = WindowsInputRanges.CaptureInputContext({control})
                      check()
                      Select Case change
                          Case "text" : control.txtAddress.Text = "B:B"
                          Case "captured sheet" : sheet = "Changed"
                          Case "connector generation"
                              Dim generation = control.InputGeneration, workbookGeneration = control.WorkbookGeneration
                              control.ExcelConnector = Nothing
                              Assert.AreNotEqual(generation, control.InputGeneration)
                              Assert.AreNotEqual(workbookGeneration, control.WorkbookGeneration)
                          Case "dispose" : control.Dispose()
                      End Select
                      Assert.ThrowsException(Of ArgumentException)(check)
                  Finally
                      control.Dispose()
                  End Try
              End Sub)
    End Sub

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub ActualTwoByTwoWorksheetFormPreservesCountOrientationReportAndRatioSpecs(whole As Boolean)
        OnSta(Sub()
                  Dim fixture As New WorksheetValues()
                  fixture.Put(1, 1, 12.0) : fixture.Put(1, 2, 8.0)
                  fixture.Put(2, 1, 6.0) : fixture.Put(2, 2, 14.0)
                  Using form As New Ui82x2(CInt(HelpTopic.T2x2Table))
                      form.optWorksheetData.Checked = True
                      form.InputOperationFactory = Function(reference, verify)
                                                       fixture.Checkpoint = verify
                                                       Return fixture.Prepare({reference}, {True}, False)
                                                   End Function
                      form.RefEdit1_WorksheetData.txtAddress.Text = "'[Book.xlsx]S'!" & If(whole, "$A:$B", "A1:B2")
                      Dim imported = form.getDataMultipleGroups()
                      CollectionAssert.AreEqual({1, 2}, imported.RowIds)
                      CollectionAssert.AreEqual({12.0, 8.0, 6.0, 14.0}, imported.DataDbl.Cast(Of Double)().ToArray())
                      Dim options As New TwoByTwoReportOptions With {.OddsRatio = True, .RiskRatio = True, .Alpha = 0.05}
                      Dim report = Ui82x2.PrepareRatioReport(imported, 999, 999, 999, 999, options, True)
                      Dim boundedReference = WindowsContingencyInputAdapter.AnalyzeDialog(12, 8, 6, 14, options)
                      Assert.IsTrue(report.Success)
                      CollectionAssert.AreEqual({12, 8, 6, 14}, report.Input.CoreCounts.Cast(Of Integer)().ToArray())
                      CollectionAssert.AreEqual({1, 1, 2, 2}, report.Input.Sources.Select(Function(cell) cell.WorksheetRow).ToArray())
                      'Known physical transport is now retained. The historical unknown-column
                      'assertion remains executable below for an actual transportless older input.
                      CollectionAssert.AreEqual({1, 2, 1, 2}, report.Input.Sources.Select(Function(cell) cell.WorksheetColumn).ToArray())
                      CollectionAssert.AreEqual({1, 1, 2, 2}, report.Input.Sources.Select(Function(cell) cell.SelectedRow).ToArray())
                      CollectionAssert.AreEqual({1, 1, 1, 1}, report.Input.Sources.Select(Function(cell) cell.SelectedColumn).ToArray())
                      Dim older As New DataObj
                      older.LoadCoreDataTable(imported.CoreTable.Clone(), CharCols:=0, SkipRow:=0, cloneTable:=False)
                      Assert.IsNull(ExcelDnaDataImporter.GetPhysicalImportEvidence(older.CoreTable))
                      Dim olderReport = Ui82x2.PrepareRatioReport(older, 999, 999, 999, 999, options, True)
                      Assert.IsTrue(olderReport.Success)
                      Assert.IsTrue(olderReport.Input.Sources.All(Function(cell) cell.WorksheetColumn = 0), "The current count adapter's recorded column provenance remains unspecified; do not fabricate it.")
                      CollectionAssert.AreEqual({1, 1, 2, 2}, olderReport.Input.Sources.Select(Function(cell) cell.WorksheetRow).ToArray())
                      Dim physical = ExcelDnaDataImporter.GetPhysicalImportEvidence(imported.CoreTable).Data
                      Assert.AreEqual(1, physical.SourceAt(0, 0).WorksheetColumn)
                      Assert.AreEqual(2, physical.SourceAt(1, 1).WorksheetColumn)
                      Assert.AreEqual(2, physical.SourceAt(1, 1).WorksheetRow)
                      For index = 0 To report.Tables.Count - 1
                          CollectionAssert.AreEqual(boundedReference.Tables(index).Body.Cast(Of Object)().ToArray(), report.Tables(index).Body.Cast(Of Object)().ToArray())
                          CollectionAssert.AreEqual(report.Tables(index).Body.Cast(Of Object)().ToArray(), olderReport.Tables(index).Body.Cast(Of Object)().ToArray())
                      Next
                      Assert.IsTrue(report.Intervals.Where(Function(interval) interval.Id.StartsWith("or.", StringComparison.Ordinal)).All(Function(interval) interval.Estimate = 3.5))
                      Assert.AreEqual(11.0 / 6.0, report.Intervals.Single(Function(interval) interval.Id = "rr").Estimate, "Preserve the accepted risk-ratio orientation and convention.")
                      Dim plots = Ui82x2.PrepareRatioPlots(report, options)
                      CollectionAssert.AreEqual({"odds-ratio", "risk-ratio"}, plots.Select(Function(plot) plot.Key).ToArray())
                      For Each plot In plots
                          Assert.IsTrue(plot.Available, plot.Diagnostic)
                          Assert.IsTrue(plot.Logarithmic)
                          Assert.IsTrue(plot.Series.Any(Function(series) series.Name = "Null ratio = 1"))
                          For Each interval In report.Intervals.Where(Function(candidate) If(plot.Key = "odds-ratio", candidate.Id.StartsWith("or.", StringComparison.Ordinal), candidate.Id = "rr"))
                              Dim marker = plot.Series.Single(Function(series) series.Markers AndAlso series.Labels.Any(Function(label) label.Contains(interval.Label)))
                              Assert.AreEqual(BitConverter.DoubleToInt64Bits(interval.Estimate), BitConverter.DoubleToInt64Bits(marker.XValues(0)))
                          Next
                      Next
                      Assert.AreEqual(2, fixture.Reads.Count)
                  End Using
              End Sub)
    End Sub

    <TestMethod>
    Public Sub ActualTwoByTwoScalarPreparationIgnoresDisabledWorksheetSelector()
        OnSta(Sub()
                  Using form As New Ui82x2(CInt(HelpTopic.T2x2Table))
                      form.optScreenData.Checked = True : form.optWorksheetData.Checked = False
                      form.RefEdit1_WorksheetData.Enabled = False
                      form.RefEdit1_WorksheetData.txtAddress.Text = "unused malformed reference"
                      form.spinBtnA.Value = 12 : form.spinBtnB.Value = 8 : form.spinBtnC.Value = 6 : form.spinBtnD.Value = 14
                      Dim calls As Integer
                      form.InputOperationFactory = Function(reference, verify)
                                                       calls += 1
                                                       Throw New AssertFailedException("Disabled worksheet input was acquired.")
                                                   End Function
                      Dim report = Ui82x2.PrepareRatioReport(Nothing, CDbl(form.spinBtnA.Value), CDbl(form.spinBtnB.Value),
                          CDbl(form.spinBtnC.Value), CDbl(form.spinBtnD.Value), New TwoByTwoReportOptions With {.OddsRatio = True}, form.optWorksheetData.Checked)
                      Assert.IsTrue(report.Success)
                      CollectionAssert.AreEqual({12, 8, 6, 14}, report.Input.CoreCounts.Cast(Of Integer)().ToArray())
                      Assert.AreEqual(0, calls)
                  End Using
              End Sub)
    End Sub

    <TestMethod>
    Public Sub ActualTwoByTwoPreparedOperationRejectsControlChangeBeforeCountRead()
        OnSta(Sub()
                  Dim fixture As New WorksheetValues()
                  fixture.Put(1, 1, 12.0) : fixture.Put(1, 2, 8.0)
                  fixture.Put(2, 1, 6.0) : fixture.Put(2, 2, 14.0)
                  Using form As New Ui82x2(CInt(HelpTopic.T2x2Table))
                      form.RefEdit1_WorksheetData.txtAddress.Text = "'[Book.xlsx]S'!A:B"
                      form.InputOperationFactory = Function(reference, verify)
                                                       fixture.Checkpoint = verify
                                                       Return fixture.Prepare({reference}, {True}, False)
                                                   End Function
                      Dim operation = form.PrepareWorksheetInput()
                      form.RefEdit1_WorksheetData.txtAddress.Text = "'[Book.xlsx]S'!C:D"
                      Assert.ThrowsException(Of ArgumentException)(Function() operation.Acquire(0))
                      Assert.AreEqual(0, fixture.Reads.Count)
                  End Using
              End Sub)
    End Sub

    <DataTestMethod><DataRow("A:A", 65536, 256, "A")><DataRow("A1:A65536", 65536, 256, "A")>
    <DataRow("IV:IV", 65536, 256, "IV")><DataRow("$IV$1:$IV$65536", 65536, 256, "IV")>
    <DataRow("A:A", 1048576, 16384, "A")><DataRow("A1:A1048576", 1048576, 16384, "A")>
    <DataRow("XFD:XFD", 1048576, 16384, "XFD")><DataRow("$XFD$1:$XFD$1048576", 1048576, 16384, "XFD")>
    Public Sub ActualWorksheetDimensionsConvertOnlyFullHeightColumnsBeforeMetadata(address As String, rows As Integer, columns As Integer, letter As String)
        Dim column = WindowsInputRanges.Areas(address, "S")(0)
        Dim local = WindowsInputRanges.LocalColumnSelection(column, rows, columns, WindowsInputRanges.IsWholeColumnSyntax(address))
        Assert.AreEqual(letter & ":" & letter, local)
        Dim finds As Integer
        Dim planned = ExcelDnaDataImporter.PlanImportSelections({New String() {local}}, {True},
            Function(role, requested)
                finds += 1
                Assert.AreEqual(letter & ":" & letter, requested)
                Return 7
            End Function)
        CollectionAssert.AreEqual({letter & "1:" & letter & "7"}, planned(0))
        Assert.AreEqual(1, finds)
    End Sub

    <DataTestMethod><DataRow("A2:A65536", 65536, 256)><DataRow("XFD2:XFD1048576", 1048576, 16384)>
    Public Sub OffsetToPhysicalSheetBottomRemainsAnExplicitBoundedSelection(address As String, rows As Integer, columns As Integer)
        Assert.AreEqual(address, WindowsInputRanges.LocalColumnSelection(WindowsInputRanges.Areas(address, "S")(0), rows, columns))
    End Sub

    <DataTestMethod><DataRow("A1:A65537", 65536, 256)><DataRow("IW:IW", 65536, 256)>
    <DataRow("A:B", 65536, 256)><DataRow("A1:A1048576", 65536, 256)>
    <DataRow("A1:A2", 0, 256)><DataRow("A1:A2", 1048577, 16384)>
    <DataRow("A1:A2", 10, 0)><DataRow("A1:A2", 10, 16385)>
    Public Sub InvalidActualWorksheetDimensionsRejectBeforeMetadataOrValues(address As String, rows As Integer, columns As Integer)
        Dim metadata As Integer, values As Integer
        Assert.ThrowsException(Of ArgumentException)(
            Sub()
                Dim local = WindowsInputRanges.LocalColumnSelection(WindowsInputRanges.Areas(address, "S")(0), rows, columns)
                Dim planned = ExcelDnaDataImporter.PlanImportSelections({New String() {local}}, {True},
                    Function(role, requested)
                        metadata += 1
                        Return 7
                    End Function)
                values += planned.Length
            End Sub)
        Assert.AreEqual(0, metadata) : Assert.AreEqual(0, values)
    End Sub

    <TestMethod>
    Public Sub LargeExplicitModernRectangleIsNotMistakenForLegacyWholeColumn()
        Dim local = WindowsInputRanges.LocalColumnSelection(WindowsInputRanges.Areas("A1:A65536", "S")(0), 1048576, 16384)
        Assert.AreEqual("A1:A65536", local)
        Dim metadata As Integer
        Assert.ThrowsException(Of SpreadsheetInputValidationException)(
            Function() ExcelDnaDataImporter.PlanImportSelections({New String() {local}}, {True},
                Function(role, requested)
                    metadata += 1
                    Return 7
                End Function))
        Assert.AreEqual(0, metadata)
    End Sub

    <TestMethod>
    Public Sub QuotedMultiAreaControlRetainsWholeSyntaxOriginAndExplicitRowLimits()
        OnSta(Sub()
                  Const selection As String = "'[Book.xlsx]O''Brien, Run!One'!$A:$A, $B$1:$B$65536, C2:C65536, '[Book.xlsx]O''Brien, Run!One'!D1:D1048576"
                  Using control As New Excel2007RefEdit()
                      control.txtAddress.Text = selection
                      Dim expressions = WindowsInputRanges.AreaExpressions(control.InputAddress())
                      Assert.AreEqual(4, expressions.Length)
                      CollectionAssert.AreEqual({True, False, False, False}, expressions.Select(Function(expression) WindowsInputRanges.IsWholeColumnSyntax(expression)).ToArray())
                      Dim areas = WindowsInputRanges.Areas(control.InputAddress())
                      Assert.IsTrue(areas.All(Function(area) area.WorksheetName = "O'Brien, Run!One" AndAlso area.WorkbookName = "Book.xlsx"))
                      Assert.AreEqual("A:A", WindowsInputRanges.LocalColumnSelection(areas(0), 65536, 256, WindowsInputRanges.IsWholeColumnSyntax(expressions(0))))
                      Assert.AreEqual("B:B", WindowsInputRanges.LocalColumnSelection(areas(1), 65536, 256, WindowsInputRanges.IsWholeColumnSyntax(expressions(1))))
                      Assert.AreEqual("C2:C65536", WindowsInputRanges.LocalColumnSelection(areas(2), 65536, 256, WindowsInputRanges.IsWholeColumnSyntax(expressions(2))))
                      Assert.ThrowsException(Of ArgumentException)(Function() WindowsInputRanges.LocalColumnSelection(areas(3), 65536, 256, WindowsInputRanges.IsWholeColumnSyntax(expressions(3))))
                      Assert.AreEqual("D:D", WindowsInputRanges.LocalColumnSelection(areas(3), 1048576, 16384, WindowsInputRanges.IsWholeColumnSyntax(expressions(3))))
                  End Using
              End Sub)
    End Sub

    <DataTestMethod><DataRow("B1:C65536", 65536, True)><DataRow("B1:C1048576", 1048576, True)>
    <DataRow("B1:C65536", 1048576, False)><DataRow("B2:C65536", 65536, False)>
    Public Sub HistoricalSelectionPlanningUsesActualSheetHeightAndKeepsOriginalReference(address As String, worksheetRows As Integer, whole As Boolean)
        Dim selected = SpreadsheetRangeReference.FromAddress(address, "O'Brien, History!Data", "Book.xlsx")
        selected.WorksheetId = "owner-selected-sheet" : selected.SelectionId = "owner-selected-range"
        Dim originalRows = selected.RowCount, originalAddress = selected.Address
        Dim planning = WindowsInputRanges.PlanningReference(selected, worksheetRows)
        Assert.AreEqual(originalRows, selected.RowCount)
        Assert.AreEqual(originalAddress, selected.Address)
        Assert.AreEqual("owner-selected-sheet", planning.WorksheetId)
        Assert.AreEqual("owner-selected-range", planning.SelectionId)
        Dim finds As Integer, reads As Integer
        If whole Then
            Assert.AreEqual(SpreadsheetRangeAddress.ExcelMaxRows, planning.RowCount)
            Dim acquired = Ui22MultivariateControlCharts.AcquireHistoricalValues(planning,
                Function()
                    finds += 1
                    Return 7
                End Function,
                Function(reference)
                    reads += 1
                    Assert.AreEqual("B1:C7", reference.Address)
                    Assert.AreEqual(7, reference.RowCount) : Assert.AreEqual(2, reference.ColumnCount)
                    Assert.AreEqual("owner-selected-sheet", reference.WorksheetId)
                    Assert.AreEqual("owner-selected-range", reference.SelectionId)
                    Dim raw = DirectCast(Array.CreateInstance(GetType(Object), {7, 2}, {1, 1}), Object(,))
                    For row = 1 To 7
                        For column = 1 To 2
                            raw(row, column) = row * 100 + column
                        Next
                    Next
                    Return raw
                End Function, Nothing)
            CollectionAssert.AreEqual({101.0, 102.0, 201.0, 202.0, 301.0, 302.0, 401.0, 402.0,
                                       501.0, 502.0, 601.0, 602.0, 701.0, 702.0}, acquired.Cast(Of Double)().ToArray())
            Assert.AreEqual(1, finds) : Assert.AreEqual(1, reads)
        Else
            Assert.AreEqual(originalRows, planning.RowCount)
            Assert.AreEqual(selected.StartRow, planning.StartRow)
            Dim coveredRows = 0
            Dim maximumRowsPerRead = InputSizeLimits.NativeWorksheet.MaxChunkCells \ 2
            Dim acquired = Ui22MultivariateControlCharts.AcquireHistoricalValues(planning,
                Function()
                    finds += 1
                    Return 7
                End Function,
                Function(reference)
                    reads += 1
                    Dim expectedStart = selected.StartRow + coveredRows
                    Dim expectedRows = Math.Min(maximumRowsPerRead, originalRows - coveredRows)
                    Assert.AreEqual($"B{expectedStart}:C{expectedStart + expectedRows - 1}", reference.Address)
                    Assert.AreEqual(expectedRows, reference.RowCount)
                    Assert.AreEqual(2, reference.ColumnCount)
                    Assert.AreEqual("owner-selected-sheet", reference.WorksheetId)
                    Assert.AreEqual("owner-selected-range", reference.SelectionId)
                    Dim raw = DirectCast(Array.CreateInstance(GetType(Object), {expectedRows, 2}, {1, 1}), Object(,))
                    For row = 1 To expectedRows
                        raw(row, 1) = reference.StartRow + row - 1
                        raw(row, 2) = (coveredRows + row) * 2
                    Next
                    coveredRows += expectedRows
                    Return raw
                End Function, Nothing)
            Assert.AreEqual(originalRows, acquired.GetLength(0))
            Assert.AreEqual(CDbl(selected.StartRow), acquired(0, 0))
            Assert.AreEqual(CDbl(selected.StartRow + originalRows - 1), acquired(originalRows - 1, 0))
            Assert.AreEqual(CDbl(originalRows * 2), acquired(originalRows - 1, 1))
            Assert.AreEqual(0, finds)
            Assert.AreEqual(originalRows, coveredRows)
            Assert.AreEqual((originalRows + maximumRowsPerRead - 1) \ maximumRowsPerRead, reads)
        End If
        Assert.AreEqual(originalRows, selected.RowCount)
        Assert.AreEqual(originalAddress, selected.Address)
    End Sub

    <DataTestMethod><DataRow(0)><DataRow(1048577)>
    Public Sub HistoricalPlanningRejectsInvalidWorksheetHeightBeforeAcquisition(worksheetRows As Integer)
        Assert.ThrowsException(Of ArgumentException)(Function() WindowsInputRanges.PlanningReference(
            SpreadsheetRangeReference.FromAddress("A1:B2", "S", "Book.xlsx"), worksheetRows))
    End Sub

    Private Shared Function HotellingValues(singleSample As Boolean) As WorksheetValues
        Dim fixture As New WorksheetValues With {.ExpectedRoleCount = 2}
        fixture.Put(1, 1, "first x") : fixture.Put(1, 2, "first y")
        fixture.Put(2, 1, 10.0) : fixture.Put(2, 2, 11.0)
        fixture.Put(3, 1, 30.0) : fixture.Put(3, 2, 35.0)
        fixture.Put(4, 1, 40.0)
        fixture.Put(5, 1, 50.0) : fixture.Put(5, 2, 51.0)
        If singleSample Then
            fixture.Put(1, 4, 15.0) : fixture.Put(1, 5, 16.0)
        Else
            fixture.Put(1, 4, "second x") : fixture.Put(1, 5, "second y")
            fixture.Put(2, 4, 100.0) : fixture.Put(2, 5, 101.0)
            fixture.Put(3, 4, 300.0)
            fixture.Put(4, 4, 400.0) : fixture.Put(4, 5, 410.0)
            fixture.Put(5, 4, 500.0) : fixture.Put(5, 5, 501.0)
            fixture.Put(7, 4, 700.0) : fixture.Put(7, 5, 709.0)
        End If
        Return fixture
    End Function

    <DataTestMethod><DataRow("independent", False)><DataRow("independent", True)>
    <DataRow("paired", False)><DataRow("paired", True)><DataRow("single", False)><DataRow("single", True)>
    Public Sub ActualHotellingModesKeepIndependentSamplesPairedRowsAndBoundedMeanVector(mode As String, whole As Boolean)
        OnSta(Sub()
                  Dim fixture = HotellingValues(mode = "single"), message As String = String.Empty
                  Using form As New UiTwoInputRefedits("Synthetic Hotelling input", CInt(HelpTopic.HotellingSTSquaredTest))
                      form.optIndependent.Checked = mode = "independent"
                      form.optPaired.Checked = mode = "paired"
                      form.optSingle.Checked = mode = "single"
                      form.InputOperationFactory = Function(references, physical, aligned)
                                                       Assert.AreEqual(mode = "paired", aligned)
                                                       Return fixture.Prepare(references, physical, aligned)
                                                   End Function
                      form.RefEdit1.txtAddress.Text = "'[Book.xlsx]S'!" & If(whole, "A:B", "A1:B5")
                      form.RefEdit2.txtAddress.Text = "'[Book.xlsx]S'!" & If(mode = "single", "D1:E1", If(whole, "D:E", "D1:E7"))
                      Dim operation As WindowsImportOperation = Nothing
                      Dim samples = form.getDataHotteling(message, operation)
                      Assert.AreEqual(String.Empty, message)
                      Assert.IsNotNull(samples.Item1) : Assert.IsNotNull(samples.Item2)
                      If mode = "paired" Then
                          CollectionAssert.AreEqual({2, 5}, samples.Item1.RowIds)
                          CollectionAssert.AreEqual({2, 5}, samples.Item2.RowIds)
                          CollectionAssert.AreEqual({10.0, 11.0, 50.0, 51.0}, samples.Item1.DataDbl.Cast(Of Double)().ToArray())
                          CollectionAssert.AreEqual({100.0, 101.0, 500.0, 501.0}, samples.Item2.DataDbl.Cast(Of Double)().ToArray())
                      Else
                          CollectionAssert.AreEqual({2, 3, 5}, samples.Item1.RowIds)
                          CollectionAssert.AreEqual({10.0, 11.0, 30.0, 35.0, 50.0, 51.0}, samples.Item1.DataDbl.Cast(Of Double)().ToArray())
                          If mode = "single" Then
                              CollectionAssert.AreEqual({1}, samples.Item2.RowIds)
                              CollectionAssert.AreEqual({15.0, 16.0}, samples.Item2.DataDbl.Cast(Of Double)().ToArray())
                              CollectionAssert.AreEqual({"D1:D1", "E1:E1"}, operation.PlannedSelection(1))
                          Else
                              CollectionAssert.AreEqual({2, 4, 5, 7}, samples.Item2.RowIds)
                              CollectionAssert.AreEqual({100.0, 101.0, 400.0, 410.0, 500.0, 501.0, 700.0, 709.0}, samples.Item2.DataDbl.Cast(Of Double)().ToArray())
                          End If
                      End If
                      Assert.AreEqual(4, fixture.Reads.Count)
                      Assert.AreEqual(If(whole, If(mode = "single", 2, 4), 0), fixture.Finds.Count)
                      operation.Verify()
                  End Using
              End Sub)
    End Sub

    <TestMethod>
    Public Sub ActualPairedHotellingMixedWholeAndOffsetBoundedSamplesJoinOriginalRows()
        OnSta(Sub()
                  Dim fixture = HotellingValues(False), message As String = String.Empty
                  Using form As New UiTwoInputRefedits("Synthetic mixed Hotelling input", CInt(HelpTopic.HotellingSTSquaredTest))
                      form.optPaired.Checked = True
                      form.InputOperationFactory = AddressOf fixture.Prepare
                      form.RefEdit1.txtAddress.Text = "'[Book.xlsx]S'!A:B"
                      form.RefEdit2.txtAddress.Text = "'[Book.xlsx]S'!D2:E7"
                      Dim operation As WindowsImportOperation = Nothing
                      Dim samples = form.getDataHotteling(message, operation)
                      Assert.AreEqual(String.Empty, message)
                      CollectionAssert.AreEqual({2, 5}, samples.Item1.RowIds)
                      CollectionAssert.AreEqual({2, 5}, samples.Item2.RowIds)
                      CollectionAssert.AreEqual({10.0, 11.0, 50.0, 51.0}, samples.Item1.DataDbl.Cast(Of Double)().ToArray())
                      CollectionAssert.AreEqual({100.0, 101.0, 500.0, 501.0}, samples.Item2.DataDbl.Cast(Of Double)().ToArray())
                      Assert.AreEqual(2, samples.Item2.CoreTable.FirstSourceRow)
                      CollectionAssert.AreEqual({"D2:D7", "E2:E7"}, operation.PlannedSelection(1))
                      Assert.AreEqual(2, fixture.Finds.Count)
                  End Using
              End Sub)
    End Sub

    <DataTestMethod><DataRow(False, False)><DataRow(False, True)><DataRow(True, False)><DataRow(True, True)>
    Public Sub ActualKappaFormHeaderModesKeepTextPairsRowsAndUnweightedHalfKappa(header As Boolean, whole As Boolean)
        OnSta(Sub()
                  Dim fixture As New WorksheetValues(), first = If(header, 2, 1)
                  If header Then
                      fixture.Put(1, 1, "rater one") : fixture.Put(1, 2, "rater two")
                  End If
                  fixture.Put(first, 1, "A") : fixture.Put(first, 2, "A")
                  fixture.Put(first + 1, 1, "A")
                  fixture.Put(first + 2, 1, "A") : fixture.Put(first + 2, 2, "B")
                  fixture.Put(first + 3, 1, "B") : fixture.Put(first + 3, 2, "B")
                  fixture.Put(first + 4, 2, "A")
                  fixture.Put(first + 5, 1, "B") : fixture.Put(first + 5, 2, "B")
                  Using form As New UiTwoInputRefedits("Synthetic Kappa input", CInt(HelpTopic.CohensKappa))
                      form.ckFirstRow.Checked = header
                      form.InputOperationFactory = AddressOf fixture.Prepare
                      form.RefEdit1.txtAddress.Text = "'[Book.xlsx]S'!" & If(whole, "$A:$A", "A1:A" & (first + 5).ToString(Globalization.CultureInfo.InvariantCulture))
                      form.RefEdit2.txtAddress.Text = "'[Book.xlsx]S'!" & If(whole, "$B$1:$B$1048576", "B1:B" & (first + 5).ToString(Globalization.CultureInfo.InvariantCulture))
                      Dim message As String = String.Empty, operation As WindowsImportOperation = Nothing
                      Dim data = form.getPairedCategoricalData(message, operation)
                      Assert.AreEqual(String.Empty, message)
                      CollectionAssert.AreEqual(New Object() {"A", "A", "B", "B"}, data.x)
                      CollectionAssert.AreEqual(New Object() {"A", "B", "B", "B"}, data.y)
                      CollectionAssert.AreEqual(If(header, {2, 4, 5, 7}, {1, 3, 4, 6}), data.axis.PhysicalRows.Select(Function(row) row.Value).ToArray())
                      Assert.AreEqual(4, data.axis.Count) : Assert.IsTrue(data.axis.IsCategorical)
                      Assert.AreEqual(header, data.axis.Header.Value)
                      Assert.AreEqual(If(header, "rater one", "Group 1"), data.name1)
                      Assert.AreEqual(If(header, "rater two", "Group 2"), data.name2)
                      Dim fit As New WeightedKappaAgreement(data.axis.FirstCategories(), data.axis.SecondCategories(), data.name1, data.name2,
                          New KappaOptions With {.Weighting = KappaWeightingScheme.Unweighted, .CiMethod = AgreementCiMethod.Analytical, .Categories = New Object() {"A", "B"}})
                      Dim result = fit.Fit()
                      Assert.AreEqual(0.5, result.KappaCI.Estimate)
                      Assert.AreEqual(0.75, result.ObservedAgreement) : Assert.AreEqual(0.5, result.ExpectedAgreement)
                      CollectionAssert.AreEqual({1.0, 1.0, 0.0, 2.0}, result.ConfusionMatrix.Cast(Of Double)().ToArray())
                      Assert.AreEqual(2, fixture.Reads.Count)
                  End Using
              End Sub)
    End Sub

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub ActualKappaHeadersOnlyReturnsNormalNoDataWithoutPairs(whole As Boolean)
        OnSta(Sub()
                  Dim fixture As New WorksheetValues(), message As String = String.Empty
                  fixture.Put(1, 1, "rater one") : fixture.Put(1, 2, "rater two")
                  Using form As New UiTwoInputRefedits("Synthetic empty Kappa input", CInt(HelpTopic.CohensKappa))
                      form.ckFirstRow.Checked = True
                      form.InputOperationFactory = AddressOf fixture.Prepare
                      form.RefEdit1.txtAddress.Text = "'[Book.xlsx]S'!" & If(whole, "A:A", "A1:A1")
                      form.RefEdit2.txtAddress.Text = "'[Book.xlsx]S'!" & If(whole, "B:B", "B1:B1")
                      Dim operation As WindowsImportOperation = Nothing
                      Dim data = form.getPairedCategoricalData(message, operation)
                      Assert.IsNull(data.x) : Assert.IsNull(data.y) : Assert.IsNull(data.axis)
                      StringAssert.Contains(message, "No valid paired categorical observations")
                  End Using
              End Sub)
    End Sub
End Class
