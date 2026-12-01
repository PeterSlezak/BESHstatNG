Option Explicit On
Option Strict On
Option Infer On
Imports System
Imports BESHStatNG.AppInfrastructure
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG
Imports BESHStatNG.Core
Imports BESHStatNG.Core.DataManagement
Imports BESHStatNG.Excel.Common
Imports ExcelDna.Integration
Imports Microsoft.VisualStudio.TestTools.UnitTesting

' The actual violin-ID form, shared planner, physical transport and DataObj are
' exercised with operation-local metadata/value callbacks. Native Excel is NOT_RUN.
<TestClass>
Public Class ViolinIdentifierAcquisitionTests
    Private Const BookName As String = "Selected.xlsx"
    Private Const SheetName As String = "O'Brien, Trial!Data"

    Private Shared Function Selected(local As String) As String
        Return "'[" & BookName & "]" & SheetName.Replace("'", "''") & "'!" & local
    End Function

    Private NotInheritable Class WorksheetValues
        Friend ReadOnly Cells As New Dictionary(Of Tuple(Of Integer, Integer), Object)
        Friend ReadOnly Metadata As New List(Of String)
        Friend ReadOnly Reads As New List(Of String)
        Friend LastTable As CoreDataTable
        Friend LastOperation As WindowsImportOperation
        Friend AfterMetadata As Action
        Friend AfterPlanning As Action
        Friend BeforePayload As Action
        Friend Checkpoint As Action
        Friend FactoryCalls As Integer

        Friend Sub Put(row As Integer, column As Integer, value As Object)
            Cells(Tuple.Create(row, column)) = value
        End Sub

        Friend Function Prepare(references As String()) As WindowsImportOperation
            FactoryCalls += 1
            Assert.AreEqual(1, references.Length, "Both violin roles must be planned as one joined physical selection.")
            Dim selections = references.Select(Function(address) WindowsInputRanges.Columns(address).
                Select(Function(area) WindowsInputRanges.Qualified(area)).ToArray()).ToArray()
            Assert.AreEqual(2, selections(0).Length)
            Dim plan = ExcelDnaDataImporter.PlanImportSelections(selections, {True},
                Function(role, address)
                    Checkpoint?.Invoke()
                    Assert.AreEqual(0, Reads.Count, "All bounds precede either role's payload.")
                    Metadata.Add(address)
                    Dim column = WindowsInputRanges.Areas(address)(0).StartColumn
                    Dim last = Cells.Where(Function(cell) cell.Key.Item2 = column AndAlso cell.Value IsNot Nothing).
                        Select(Function(cell) cell.Key.Item1).DefaultIfEmpty(1).Max()
                    AfterMetadata?.Invoke()
                    Checkpoint?.Invoke()
                    Return last
                End Function)
            AfterPlanning?.Invoke()
            LastOperation = New WindowsImportOperation(1,
                Function(index)
                    LastTable = ExcelDnaDataImporter.ImportPhysicalSelection(references(index), plan(index),
                        Function(addresses)
                            Dim selection As New SpreadsheetRangeSelection With {.SelectionId = "violin-identifier-synthetic-selection"}
                            For Each address In addresses
                                selection.Ranges.Add(SpreadsheetRangeReference.FromAddress(address, SheetName, BookName))
                            Next
                            Return ExcelDnaSharedApplicationAdapter.SnapshotSelection(selection,
                                Function(reference)
                                    Checkpoint?.Invoke()
                                    BeforePayload?.Invoke()
                                    Reads.Add(reference.Address)
                                    Dim values(reference.RowCount - 1, reference.ColumnCount - 1) As Object
                                    For row = 0 To reference.RowCount - 1
                                        For column = 0 To reference.ColumnCount - 1
                                            Dim value As Object = Nothing
                                            Cells.TryGetValue(Tuple.Create(reference.StartRow + row, reference.StartColumn + column), value)
                                            values(row, column) = value
                                        Next
                                    Next
                                    Checkpoint?.Invoke()
                                    Return ExcelDnaSharedApplicationAdapter.SnapshotValues(reference, values, Nothing, Nothing, SpreadsheetDateSystem.Excel1900)
                                End Function)
                        End Function)
                    Return LastTable
                End Function, Checkpoint, plan)
            Return LastOperation
        End Function
    End Class

    Private Shared Sub OnSta(body As Action)
        Dim failure As Exception = Nothing
        Dim worker As New Thread(Sub()
                                    Try
                                        Assert.IsNull(AppGlobals.app, "This test must not attach an Excel application.")
                                        body()
                                    Catch ex As Exception
                                        failure = ex
                                    End Try
                                End Sub)
        worker.IsBackground = True
        worker.SetApartmentState(ApartmentState.STA)
        worker.Start()
        Assert.IsTrue(worker.Join(30000), "Managed violin acquisition exceeded its deadline")
        If failure IsNot Nothing Then Throw failure
    End Sub

    Private Shared Sub Configure(form As UibyID, values As WorksheetValues, group As String, data As String)
        form.optByColumn.Checked = False
        form.optByID.Checked = True
        form.RefEdit1.txtAddress.Text = Selected(group)
        form.RefEdit2.txtAddress.Text = Selected(data)
        values.Checkpoint = WindowsInputRanges.CaptureInputContext({form.RefEdit1, form.RefEdit2})
        form.GroupedColumnOperationFactory = AddressOf values.Prepare
    End Sub

    Private Shared Function PairedValues() As WorksheetValues
        Dim values As New WorksheetValues
        values.Put(1, 1, "Treatment") : values.Put(1, 2, "Outcome")
        values.Put(2, 1, "red") : values.Put(2, 2, 12.0R)
        values.Put(3, 1, "red") ' Missing continuous value must not shift later pairs.
        values.Put(4, 2, 41.0R) ' Missing ID must not shift later pairs.
        values.Put(5, 1, "blue") : values.Put(5, 2, 52.0R)
        values.Put(6, 1, 7.0R) : values.Put(6, 2, 62.0R)
        values.Put(7, 1, ExcelError.ExcelErrorNA) : values.Put(7, 2, 72.0R)
        values.Put(8, 1, "blue") : values.Put(8, 2, ExcelError.ExcelErrorDiv0)
        values.Put(9, 1, "red") : values.Put(9, 2, "92")
        values.Put(10, 1, 7.0R) : values.Put(10, 2, 102.0R)
        values.Put(12, 2, 999.0R) ' Last continuous column is longer; no ID means no observation.
        values.Put(900000, 20, "unrelated far-down cell")
        Return values
    End Function

    Private Shared Function AdmittedRows(table As CoreDataTable) As Integer()
        Dim admitted As New DataObj
        admitted.LoadCoreDataTable(table, CharCols:=0)
        Return admitted.RowIds
    End Function

    <DataTestMethod>
    <DataRow("A:A", "B:B")>
    <DataRow("$A:$A", "$B:$B")>
    <DataRow("$A$1:$A$1048576", "$B$1:$B$1048576")>
    Public Sub ActualViolinIdentifierWholeColumnsEqualBoundedRowsGroupsAndDensity(group As String, data As String)
        OnSta(Sub()
                  Dim bounded As ViolinPlotResult = Nothing
                  For Each whole In {False, True}
                      Dim fixture = PairedValues(), message = ""
                      Using form As New UibyID(CInt(HelpTopic.ViolinPlot))
                          Configure(form, fixture, If(whole, group, "A1:A12"), If(whole, data, "B1:B12"))
                          Dim input = form.getGroupedContinuousData(message)
                          Assert.AreEqual("", message)
                          CollectionAssert.AreEqual(New Double() {12, 52, 62, 92, 102}, input.Values)
                          CollectionAssert.AreEqual(New Object() {"red", "blue", "7", "red", "7"}, input.Groups)
                          Assert.AreEqual("Treatment", input.GroupName)
                          Assert.AreEqual("Outcome", input.ContinuousName)
                          CollectionAssert.AreEqual(New Integer() {2, 5, 6, 9, 10}, AdmittedRows(fixture.LastTable))
                          CollectionAssert.AreEqual(New String() {"A1:A12", "B1:B12"}, fixture.Reads.ToArray())
                          Assert.AreEqual(If(whole, 2, 0), fixture.Metadata.Count)
                          Dim frame = ExcelDnaDataImporter.GetPhysicalImportEvidence(fixture.LastTable).Data
                          Assert.AreEqual(12, frame.SourceAt(11, 1).WorksheetRow)
                          Assert.AreEqual(2, frame.SourceAt(11, 1).WorksheetColumn)
                          Assert.AreEqual(BookName, frame.SourceAt(1, 0).WorkbookName)
                          Assert.AreEqual(SheetName, frame.SourceAt(1, 0).WorksheetName)
                          StringAssert.Contains(fixture.LastTable.SourceInfo.Address, If(whole, group, "A1:A12"))
                          Dim result = ViolinPlotCore.Compute(input.Values, input.Groups)
                          CollectionAssert.AreEqual(New String() {"red", "blue", "7"}, result.Series.Select(Function(series) series.Name).ToArray())
                          CollectionAssert.AreEqual(New Double() {52, 52, 82}, result.Series.Select(Function(series) series.Mean).ToArray())
                          CollectionAssert.AreEqual(New Integer() {2, 1, 2}, result.Series.Select(Function(series) series.SampleSize).ToArray())
                          CollectionAssert.AreEqual(New Integer() {0, 3}, result.Series(0).SourceObservationOrdinals)
                          If whole Then
                              For index = 0 To result.Series.Count - 1
                                  CollectionAssert.AreEqual(bounded.Series(index).Observations, result.Series(index).Observations)
                                  CollectionAssert.AreEqual(bounded.Series(index).EvaluationPoints, result.Series(index).EvaluationPoints)
                                  CollectionAssert.AreEqual(bounded.Series(index).Density, result.Series(index).Density)
                                  CollectionAssert.AreEqual(bounded.Series(index).ScaledHalfWidths, result.Series(index).ScaledHalfWidths)
                              Next
                          Else
                              bounded = result
                          End If
                      End Using
                  Next
              End Sub)
    End Sub

    <TestMethod>
    Public Sub ActualViolinMixedWholeAndOffsetBoundedPreservesPhysicalIntersectionAndTrailingSelection()
        OnSta(Sub()
                  For Each whole In {False, True}
                      Dim fixture As New WorksheetValues, message = ""
                      fixture.Put(1, 1, "Outside header") : fixture.Put(2, 1, "outside")
                      fixture.Put(4, 1, "Group") : fixture.Put(4, 2, "Value")
                      For row = 5 To 8
                          fixture.Put(row, 1, If(row Mod 2 = 1, "red", "blue"))
                          fixture.Put(row, 2, CDbl(row * 10 + row - 4))
                      Next
                      Using form As New UibyID(CInt(HelpTopic.ViolinPlot))
                          Configure(form, fixture, If(whole, "A:A", "A4:A8"), If(whole, "B4:B10", "B4:B8"))
                          Dim input = form.getGroupedContinuousData(message)
                          Assert.AreEqual("", message)
                          CollectionAssert.AreEqual(New Double() {51, 62, 73, 84}, input.Values)
                          CollectionAssert.AreEqual(New Object() {"red", "blue", "red", "blue"}, input.Groups)
                          CollectionAssert.AreEqual(New Integer() {5, 6, 7, 8}, AdmittedRows(fixture.LastTable))
                          CollectionAssert.AreEqual(If(whole, New String() {"A1:A8", "B4:B10"}, New String() {"A4:A8", "B4:B8"}), fixture.Reads.ToArray())
                          Dim frame = ExcelDnaDataImporter.GetPhysicalImportEvidence(fixture.LastTable).Data
                          Assert.AreEqual(4, frame.SourceAt(0, 0).WorksheetRow)
                          Assert.AreEqual(8, frame.SourceAt(4, 1).WorksheetRow)
                          Dim result = ViolinPlotCore.Compute(input.Values, input.Groups)
                          CollectionAssert.AreEqual(New Double() {62, 73}, result.Series.Select(Function(series) series.Mean).ToArray())
                      End Using
                  Next
              End Sub)
    End Sub

    <DataTestMethod>
    <DataRow(False)>
    <DataRow(True)>
    Public Sub ActualViolinEmptyOrHeaderOnlyReturnsNormalNoData(headerOnly As Boolean)
        OnSta(Sub()
                  Dim fixture As New WorksheetValues, message = ""
                  If headerOnly Then
                      fixture.Put(1, 1, "ID") : fixture.Put(1, 2, "Value")
                  End If
                  Using form As New UibyID(CInt(HelpTopic.ViolinPlot))
                      Configure(form, fixture, "A:A", "B:B")
                      Assert.IsNull(form.getGroupedContinuousData(message))
                      StringAssert.Contains(message, "No valid paired")
                      CollectionAssert.AreEqual(New String() {"A1:A1", "B1:B1"}, fixture.Reads.ToArray())
                  End Using
              End Sub)
    End Sub

    <TestMethod>
    Public Sub ActualViolinExactCombinedTenThousandCellsRemainsAdmitted()
        OnSta(Sub()
                  Dim fixture As New WorksheetValues, message = ""
                  fixture.Put(1, 1, "ID") : fixture.Put(1, 2, "Value")
                  fixture.Put(2, 1, "g") : fixture.Put(2, 2, 2.0R)
                  fixture.Put(5000, 1, "g") : fixture.Put(5000, 2, 10.0R)
                  Using form As New UibyID(CInt(HelpTopic.ViolinPlot))
                      Configure(form, fixture, "A:A", "B:B")
                      Dim input = form.getGroupedContinuousData(message)
                      Assert.AreEqual("", message)
                      CollectionAssert.AreEqual(New Double() {2, 10}, input.Values)
                      CollectionAssert.AreEqual(New Integer() {2, 5000}, AdmittedRows(fixture.LastTable))
                      CollectionAssert.AreEqual(New String() {"A1:A5000", "B1:B5000"}, fixture.Reads.ToArray())
                      Assert.AreEqual(6.0R, ViolinPlotCore.Compute(input.Values, input.Groups).Series(0).Mean)
                  End Using
              End Sub)
    End Sub

    <DataTestMethod>
    <DataRow(False)>
    <DataRow(True)>
    Public Sub ActualViolinCombinedBudgetFailureReadsNeitherRole(oneCellBeyond As Boolean)
        OnSta(Sub()
                  Dim fixture As New WorksheetValues, message = ""
                  fixture.Put(1, 1, "ID") : fixture.Put(1, 2, "Value")
                  fixture.Put(If(oneCellBeyond, 5001, 2), 1, "g")
                  fixture.Put(If(oneCellBeyond, 5000, 5001), 2, 10.0R)
                  Using form As New UibyID(CInt(HelpTopic.ViolinPlot))
                      Configure(form, fixture, "A:A", If(oneCellBeyond, "B1:B5000", "B:B"))
                      Assert.ThrowsException(Of SpreadsheetInputValidationException)(Function() form.getGroupedContinuousData(message))
                      Assert.AreEqual(0, fixture.Reads.Count)
                      Assert.IsNull(fixture.LastTable)
                      Assert.AreEqual(If(oneCellBeyond, 1, 2), fixture.Metadata.Count)
                  End Using
              End Sub)
    End Sub

    <DataTestMethod>
    <DataRow("A1:A3,A5:A6", "B1:B6")>
    <DataRow("A:B", "C:C")>
    <DataRow("A2:A6", "B3:B7")>
    Public Sub ActualViolinUnsupportedShapeOrBoundedRowMismatchStopsBeforeFactory(group As String, data As String)
        OnSta(Sub()
                  Dim fixture As New WorksheetValues, message = ""
                  Using form As New UibyID(CInt(HelpTopic.ViolinPlot))
                      Configure(form, fixture, group, data)
                      Assert.IsNull(form.getGroupedContinuousData(message))
                      Assert.AreNotEqual("", message)
                      Assert.AreEqual(0, fixture.FactoryCalls)
                      Assert.AreEqual(0, fixture.Reads.Count)
                  End Using
              End Sub)
    End Sub

    <DataTestMethod>
    <DataRow("'[Other.xlsx]O''Brien, Trial!Data'!B:B")>
    <DataRow("'[Selected.xlsx]Other sheet'!B:B")>
    Public Sub ActualViolinExplicitWrongOwnerStopsBeforeFactory(dataAddress As String)
        OnSta(Sub()
                  Dim fixture As New WorksheetValues, message = ""
                  Using form As New UibyID(CInt(HelpTopic.ViolinPlot))
                      Configure(form, fixture, "A:A", "B:B")
                      form.RefEdit2.txtAddress.Text = dataAddress
                      Assert.ThrowsException(Of ArgumentException)(Function() form.getGroupedContinuousData(message))
                      Assert.AreEqual(0, fixture.FactoryCalls)
                      Assert.AreEqual(0, fixture.Reads.Count)
                  End Using
              End Sub)
    End Sub

    <TestMethod>
    Public Sub ActualViolinChangedGenerationDuringMetadataStopsBeforeAnyPayload()
        OnSta(Sub()
                  Dim fixture = PairedValues(), message = ""
                  Using form As New UibyID(CInt(HelpTopic.ViolinPlot))
                      Configure(form, fixture, "A:A", "B:B")
                      fixture.AfterMetadata = Sub() form.RefEdit2.ExcelConnector = Nothing
                      Assert.ThrowsException(Of ArgumentException)(Function() form.getGroupedContinuousData(message))
                      Assert.AreEqual(1, fixture.Metadata.Count)
                      Assert.AreEqual(0, fixture.Reads.Count)
                  End Using
              End Sub)
    End Sub

    <TestMethod>
    Public Sub ActualViolinChangedTextAfterPlanningStopsBeforeEitherPayload()
        OnSta(Sub()
                  Dim fixture = PairedValues(), message = ""
                  Using form As New UibyID(CInt(HelpTopic.ViolinPlot))
                      Configure(form, fixture, "A:A", "B:B")
                      fixture.AfterPlanning = Sub() form.RefEdit1.txtAddress.Text = Selected("C:C")
                      Assert.ThrowsException(Of ArgumentException)(Function() form.getGroupedContinuousData(message))
                      Assert.AreEqual(2, fixture.Metadata.Count)
                      Assert.AreEqual(0, fixture.Reads.Count)
                  End Using
              End Sub)
    End Sub

    <TestMethod>
    Public Sub ActualViolinReadFaultReturnsNoInputAndClosesTheActualOperation()
        OnSta(Sub()
                  Dim fixture = PairedValues(), message = ""
                  Using form As New UibyID(CInt(HelpTopic.ViolinPlot))
                      Configure(form, fixture, "A:A", "B:B")
                      fixture.BeforePayload = Sub() Throw New InvalidOperationException("synthetic value read failure")
                      Assert.ThrowsException(Of InvalidOperationException)(Function() form.getGroupedContinuousData(message))
                      Assert.AreEqual(0, fixture.Reads.Count)
                      Assert.IsNull(fixture.LastTable)
                      Assert.ThrowsException(Of InvalidOperationException)(Sub() fixture.LastOperation.Verify())
                  End Using
              End Sub)
    End Sub
End Class
