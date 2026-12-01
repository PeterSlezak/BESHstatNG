Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.parametric
Imports BESHStatNG.Excel.Common
Imports ExcelDna.Integration
Imports Microsoft.VisualStudio.TestTools.UnitTesting

' Managed tests of shipping operation-local acquisition seams. They do not prove
' native Find/events/workbook attribution, and do not claim untested form routes.
<TestClass>
Public Class WholeColumnImportPlanningTests
    Private Shared Function PhysicalTable(original As String, addresses As String(),
                                          cell As Func(Of Integer, Integer, Object),
                                          Optional payloads As List(Of String) = Nothing) As CoreDataTable
        Return ExcelDnaDataImporter.ImportPhysicalSelection(original, addresses,
            Function(selected)
                Dim request As New SpreadsheetRangeSelection
                For Each address In selected
                    request.Ranges.Add(SpreadsheetRangeReference.FromAddress(address, "Selected", "Book.xlsx"))
                Next
                Return ExcelDnaSharedApplicationAdapter.SnapshotSelection(request,
                    Function(reference)
                        payloads?.Add(reference.Address)
                        Dim values(reference.RowCount - 1, reference.ColumnCount - 1) As Object
                        For r = 0 To reference.RowCount - 1
                            For c = 0 To reference.ColumnCount - 1
                                values(r, c) = cell(reference.StartRow + r, reference.StartColumn + c)
                            Next
                        Next
                        Return ExcelDnaSharedApplicationAdapter.SnapshotValues(reference, values, Nothing, Nothing, SpreadsheetDateSystem.Excel1900)
                    End Function)
            End Function)
    End Function

    Private Shared Function PairCell(row As Integer, column As Integer) As Object
        If row = 1 Then Return If(column = 1, "First", "Second")
        If column = 1 Then
            Select Case row
                Case 2 : Return 10.0
                Case 4 : Return 20.0
                Case 5 : Return 30.0
            End Select
        ElseIf column = 2 Then
            Select Case row
                Case 2 : Return 8.0
                Case 3 : Return 6.0
                Case 5 : Return 21.0
                Case 7 : Return 99.0
            End Select
        End If
        Return Nothing
    End Function

    <DataTestMethod>
    <DataRow("A:A", "B:B")>
    <DataRow("$A:$A", "$B:$B")>
    <DataRow("$A$1:$A$1048576", "$B$1:$B$1048576")>
    Public Sub WholeAndFullHeightPlansMatchBoundedPairsAndActualStatistic(first As String, second As String)
        Dim statistics As New List(Of Double), probabilities As New List(Of Double)
        For Each whole In {False, True}
            Dim metadata As New List(Of String), payloads As New List(Of String)
            Dim selected As String()() = {If(whole, New String() {first, second}, New String() {"A1:A7", "B1:B7"})}
            Dim plan = ExcelDnaDataImporter.PlanImportSelections(selected, {True},
                Function(role, address)
                    metadata.Add(address)
                    Return If(WindowsInputRanges.Areas(address, "Selected")(0).StartColumn = 1, 5, 7)
                End Function)
            CollectionAssert.AreEqual(New String() {"A1:A7", "B1:B7"}, plan(0))
            Assert.AreEqual(If(whole, 2, 0), metadata.Count)
            Dim table = PhysicalTable(If(whole, "'Selected'!" & first & "," & second, "'Selected'!A1:B7"), plan(0), AddressOf PairCell, payloads)
            Dim operation As New WindowsImportOperation(1, Function(role) table, Nothing)
            Dim imported As New DataObj
            operation.ImportInto(0, imported)
            Assert.AreSame(table, imported.CoreTable)
            Dim errorText = "", pairs = WindowsPairedInputAdapter.SelectPairs(imported, errorText)
            Assert.AreEqual("", errorText)
            CollectionAssert.AreEqual(New Double() {10, 8, 30, 21}, pairs.X.Cast(Of Double)().ToArray())
            Dim evidence = WindowsPairedInputAdapter.GetPairEvidence(pairs)
            CollectionAssert.AreEqual(New Integer() {2, 5}, evidence.Pairs.Select(Function(p) p.First.WorksheetRow).ToArray())
            CollectionAssert.AreEqual(New Integer() {2, 5}, evidence.Pairs.Select(Function(p) p.Second.WorksheetRow).ToArray())
            CollectionAssert.AreEqual(New Integer() {1, 1}, evidence.Pairs.Select(Function(p) p.First.WorksheetColumn).ToArray())
            CollectionAssert.AreEqual(New Integer() {2, 2}, evidence.Pairs.Select(Function(p) p.Second.WorksheetColumn).ToArray())
            Dim tested As New PairedTtest(pairs.X, {pairs.name1, pairs.name2}), result = tested.compute()
            CollectionAssert.AreEqual(New Double() {2, 9}, tested.Differences)
            Assert.AreEqual(11.0 / 7.0, result.TestStatistics1, 0.000000000001)
            Assert.AreEqual(1.0 - 2.0 * Math.Atan(11.0 / 7.0) / Math.PI, result.Pvalue, 0.000000000001)
            statistics.Add(result.TestStatistics1) : probabilities.Add(result.Pvalue)
            Dim prepared = WindowsPairedTtest.Prepare(pairs, True)
            CollectionAssert.AreEqual(New Integer() {2, 5}, prepared.Plot.SourceRows)
            CollectionAssert.AreEqual(New Double() {2, 9}, prepared.Differences)
            CollectionAssert.AreEqual(New String() {"A1:A7", "B1:B7"}, payloads)
            Assert.AreEqual(If(whole, "'Selected'!" & first & "," & second, "'Selected'!A1:B7"), table.SourceInfo.Address)
            Assert.AreEqual("Book.xlsx", ExcelDnaDataImporter.GetPhysicalImportEvidence(table).Data.SourceAt(4, 1).WorkbookName)
        Next
        Assert.AreEqual(statistics(0), statistics(1))
        Assert.AreEqual(probabilities(0), probabilities(1))
    End Sub

    <TestMethod>
    Public Sub IndependentRoleExtentsRetainUnequalSamplesAndOriginalRows()
        Dim lengths As Integer() = {4, 5, 6}, originals As String() = {"A:A", "B:B", "C:C"}
        For Each whole In {False, True}
            Dim selections As String()() = If(whole, New String()() {New String() {"A:A"}, New String() {"B:B"}, New String() {"C:C"}},
                New String()() {New String() {"A1:A4"}, New String() {"B1:B5"}, New String() {"C1:C6"}})
            Dim plan = ExcelDnaDataImporter.PlanImportSelections(selections, {True, True, True}, Function(role, address) lengths(role))
            CollectionAssert.AreEqual(New String() {"A1:A4"}, plan(0))
            CollectionAssert.AreEqual(New String() {"B1:B5"}, plan(1))
            CollectionAssert.AreEqual(New String() {"C1:C6"}, plan(2))
            Dim values As Object(,) = {{"A", "B", "C"}, {1.0, 2.0, 5.0}, {Nothing, 4.0, 6.0}, {3.0, Nothing, 7.0}, {Nothing, 8.0, Nothing}, {Nothing, Nothing, 9.0}}
            Dim operation As New WindowsImportOperation(3,
                Function(role) PhysicalTable("'Selected'!" & If(whole, originals(role), plan(role)(0)), plan(role), Function(r, c) values(r - 1, c - 1)), Nothing)
            Dim imported As New List(Of DataObj)
            For role = 0 To 2
                Dim data As New DataObj
                operation.ImportInto(role, data)
                imported.Add(data)
            Next
            Dim errorText = "", groups = WindowsUnivariateInputAdapter.SelectColumns(imported, errorText)
            Assert.AreEqual("", errorText)
            CollectionAssert.AreEqual(New String() {"A", "B", "C"}, groups.varNames)
            CollectionAssert.AreEqual(New Double() {1, 3}, groups.X(0))
            CollectionAssert.AreEqual(New Double() {2, 4, 8}, groups.X(1))
            CollectionAssert.AreEqual(New Double() {5, 6, 7, 9}, groups.X(2))
            CollectionAssert.AreEqual(New Integer() {2, 4}, imported(0).RowIds)
            CollectionAssert.AreEqual(New Integer() {2, 3, 5}, imported(1).RowIds)
            CollectionAssert.AreEqual(New Integer() {2, 3, 4, 6}, imported(2).RowIds)
        Next
    End Sub

    <TestMethod>
    Public Sub IdAndValueColumnsJoinBeforeAdmissionWithoutMovingMissingRows()
        Dim cells As Object(,) = {{"Group", "Value"}, {"B", 10.0}, {"A", Nothing}, {"B", 30.0}, {Nothing, 50.0}, {"A", 60.0}, {Nothing, 999.0}}
        For Each whole In {False, True}
            Dim plan = ExcelDnaDataImporter.PlanImportSelections({If(whole, New String() {"A:A", "B:B"}, New String() {"A1:A7", "B1:B7"})}, {True},
                Function(role, address) If(WindowsInputRanges.Areas(address, "Input")(0).StartColumn = 1, 6, 7))
            Dim table = PhysicalTable(If(whole, "'Selected'!A:A,B:B", "'Selected'!A1:B7"), plan(0), Function(row, column) cells(row - 1, column - 1))
            Dim operation As New WindowsImportOperation(1, Function(role) table, Nothing)
            Dim data As New DataObj
            operation.ImportInto(0, data, characterColumns:=0)
            Dim message = "", groups = WindowsUnivariateInputAdapter.SelectById(data, message)
            Assert.AreEqual("", message)
            CollectionAssert.AreEqual(New String() {"B", "A"}, groups.varNames)
            CollectionAssert.AreEqual(New Double() {10, 30}, groups.X(0))
            CollectionAssert.AreEqual(New Double() {60}, groups.X(1))
            CollectionAssert.AreEqual(New Integer() {2, 4, 6}, data.RowIds)
            CollectionAssert.AreEqual(New Integer() {2, 4, 6}, WindowsUnivariateInputAdapter.GetOriginalSelection(groups).Sources.Select(Function(source) source.WorksheetRow).ToArray())
        Next
    End Sub

    <TestMethod>
    Public Sub AlignedWholeRolesUseLongestSelectedExtentWithoutRebasingBoundedOffset()
        Dim metadata As New List(Of String)
        Dim plan = ExcelDnaDataImporter.PlanImportSelections({New String() {"A7:A12"}, New String() {"C:C"}, New String() {"E:E"}}, {True, True, True},
            Function(role, address)
                metadata.Add(address)
                Return If(role = 1, 8, 10)
            End Function, alignWholeColumns:=True)
        CollectionAssert.AreEqual(New String() {"A7:A12"}, plan(0))
        CollectionAssert.AreEqual(New String() {"C1:C10"}, plan(1))
        CollectionAssert.AreEqual(New String() {"E1:E10"}, plan(2))
        CollectionAssert.AreEqual(New String() {"C:C", "E:E"}, metadata)
        Dim table = PhysicalTable("'Selected'!A7:A12,C:C,E:E", {plan(0)(0), plan(1)(0), plan(2)(0)},
            Function(row, column) If(row = 9, Nothing, DirectCast(row * 100 + column, Object)))
        CollectionAssert.AreEqual(New Integer() {7, 8, 9, 10}, table.RowIds)
        Assert.AreEqual(701.0, table.NumericMatrix(0, 0))
        Assert.AreEqual(1005.0, table.NumericMatrix(3, 2))
        Assert.IsTrue(table.MissingMask(2, 0))
        Assert.IsTrue(table.MissingMask(2, 1))
        Assert.IsTrue(table.MissingMask(2, 2))
    End Sub

    <TestMethod>
    Public Sub BoundedPhysicalSelectionsKeepExplicitBlankTailWithoutMetadataQuery()
        Dim plan = ExcelDnaDataImporter.PlanImportSelections({New String() {"A7:A12", "D7:D12"}}, {True},
            Function(role, address) As Integer
                Assert.Fail("Bounded selections must not query occupancy.")
                Return 0
            End Function)
        CollectionAssert.AreEqual(New String() {"A7:A12", "D7:D12"}, plan(0))
        Dim table = PhysicalTable("'Selected'!A7:A12,D7:D12", plan(0),
            Function(row, column) If(row <= 9, DirectCast(row * 10 + column, Object), Nothing))
        CollectionAssert.AreEqual(New Integer() {7, 8, 9, 10, 11, 12}, table.RowIds)
        Assert.AreEqual(6, table.RowCount)
        Assert.IsTrue(table.MissingMask(5, 0)) : Assert.IsTrue(table.MissingMask(5, 1))
        Dim imported As New DataObj
        imported.LoadCoreDataTable(table, cloneTable:=False)
        CollectionAssert.AreEqual(New Integer() {7, 8, 9}, imported.RowIds)
        Assert.AreEqual(6, imported.CoreTable.RowCount)
    End Sub

    <TestMethod>
    Public Sub LegacyFalsePolicyRetainsRowOneAndFirstAreaHeightForBoundedSelections()
        Dim plan = ExcelDnaDataImporter.PlanImportSelections({New String() {"B7:B10", "D20:D21"}}, {False}, Function(role, address) 999)
        CollectionAssert.AreEqual(New String() {"B1:B4", "D1:D4"}, plan(0))
        Dim reads As New List(Of String)
        Dim table = ExcelDnaDataImporter.ImportLegacySelection("'Selected'!B7:B10,D20:D21", plan(0), "Selected",
            Function(column, row)
                reads.Add(column & ":" & row)
                If row = 1 Then Return DirectCast(If(column = 0, "First", "Second"), Object)
                Return DirectCast(100 * column + row, Object)
            End Function)
        CollectionAssert.AreEqual(New Integer() {1, 2, 3, 4}, table.RowIds)
        CollectionAssert.AreEqual(New String() {"First", "Second"}, table.ColumnNames)
        Assert.AreEqual(4, table.RowCount)
        Assert.AreEqual(2.0, table.NumericMatrix(1, 0))
        Assert.AreEqual(104.0, table.NumericMatrix(3, 1))
        Assert.AreEqual(8, reads.Count, "The same Value snapshot supplies the header and first row without duplicate payload reads.")
        Assert.AreEqual("'Selected'!B7:B10,D20:D21", table.SourceInfo.Address)
        Assert.IsNull(ExcelDnaDataImporter.GetPhysicalImportEvidence(table), "Legacy positional acquisition must not invent physical provenance.")
    End Sub

    <TestMethod>
    Public Sub LegacyFalseSingletonKeepsItsStartAndFirstAreaPositionalHeight()
        Dim plan = ExcelDnaDataImporter.PlanImportSelections({New String() {"A5:A8", "C17"}}, {False}, Function(role, address) 999)
        CollectionAssert.AreEqual(New String() {"A1:A4", "C17:C20"}, plan(0))
        Dim selected = plan(0).Select(Function(address) WindowsInputRanges.Areas(address, "Selected")(0)).ToArray()
        Dim reads As New List(Of String)
        Dim table = ExcelDnaDataImporter.ImportLegacySelection("'Selected'!A5:A8,C17", plan(0), "Selected",
            Function(column, row)
                Dim actualRow = selected(column).StartRow + row - 1
                reads.Add(column & ":" & actualRow)
                Return DirectCast(actualRow * 100 + column, Object)
            End Function)
        CollectionAssert.AreEqual(New String() {"100", "1701"}, table.ColumnNames)
        CollectionAssert.AreEqual(New Object() {100, 1701, 200, 1801, 300, 1901, 400, 2001}, table.ObjectMatrix.Cast(Of Object)().ToArray())
        CollectionAssert.AreEqual(New String() {"0:1", "0:2", "0:3", "0:4", "1:17", "1:18", "1:19", "1:20"}, reads)
        CollectionAssert.AreEqual(New Integer() {1, 2, 3, 4}, table.RowIds)
        Assert.AreEqual(1, table.SourceInfo.FirstSourceRow, "Retain the historical positional provenance; do not invent a physical join.")
        Assert.AreEqual("'Selected'!A5:A8,C17", table.SourceInfo.Address)
        Assert.IsNull(ExcelDnaDataImporter.GetPhysicalImportEvidence(table))

        Dim singletonFirst = ExcelDnaDataImporter.PlanImportSelections({New String() {"A17", "C5:C8"}}, {False}, Function(role, address) 999)
        CollectionAssert.AreEqual(New String() {"A17:A17", "C1:C1"}, singletonFirst(0))
        Dim lastCell = ExcelDnaDataImporter.PlanImportSelections({New String() {"XFD1048576"}}, {False}, Function(role, address) 999)
        CollectionAssert.AreEqual(New String() {"XFD1048576:XFD1048576"}, lastCell(0))
    End Sub

    <TestMethod>
    Public Sub LegacySingletonExpansionPastLastWorksheetRowRejectsBeforeAnyPayload()
        Dim metadata = 0, payloads = 0
        Assert.ThrowsException(Of ArgumentException)(Sub()
            Dim plan = ExcelDnaDataImporter.PlanImportSelections({New String() {"A1:A4", "C1048575"}}, {False}, Function(role, address)
                metadata += 1
                Return 1
            End Function)
            ExcelDnaDataImporter.ImportLegacySelection("Selected!A1:A4,C1048575", plan(0), "Selected", Function(column, row)
                payloads += 1
                Return 1.0
            End Function)
        End Sub)
        Assert.AreEqual(0, metadata)
        Assert.AreEqual(0, payloads)
    End Sub

    <DataTestMethod>
    <DataRow("A:A", "C:C")>
    <DataRow("A1:A1048576", "$C$1:$C$1048576")>
    Public Sub LegacyWholeColumnsUseLastSelectedColumnAndMatchBoundedCells(first As String, last As String)
        Dim tables As New List(Of CoreDataTable)
        For Each whole In {False, True}
            Dim metadata As New List(Of String)
            Dim plan = ExcelDnaDataImporter.PlanImportSelections({If(whole, New String() {first, last}, New String() {"A1:A6", "C1:C6"})}, {False},
                Function(role, address)
                    metadata.Add(address)
                    Return If(WindowsInputRanges.Areas(address, "Input")(0).StartColumn = 1, 4, 6)
                End Function)
            CollectionAssert.AreEqual(New String() {"A1:A6", "C1:C6"}, plan(0))
            Assert.AreEqual(If(whole, 2, 0), metadata.Count)
            tables.Add(ExcelDnaDataImporter.ImportLegacySelection(If(whole, "A:A,C:C", "A1:A6,C1:C6"), plan(0), "Selected",
                Function(column, row) If(row = 1, DirectCast(If(column = 0, "A", "C"), Object), If(column = 0 AndAlso row > 4, Nothing, DirectCast(10 * column + row, Object)))))
        Next
        CollectionAssert.AreEqual(tables(0).ObjectMatrix.Cast(Of Object)().ToArray(), tables(1).ObjectMatrix.Cast(Of Object)().ToArray())
        CollectionAssert.AreEqual(tables(0).MissingMask.Cast(Of Boolean)().ToArray(), tables(1).MissingMask.Cast(Of Boolean)().ToArray())
        Assert.AreEqual(16.0, tables(1).NumericMatrix(5, 1))
        Assert.IsTrue(tables(1).MissingMask(5, 0))
    End Sub

    <DataTestMethod> <DataRow("")> <DataRow("sk-SK")>
    Public Sub LegacyValueSemanticsPreserveDatesBooleansNumericTextAndNativeMissing(culture As String)
        Dim saved = Thread.CurrentThread.CurrentCulture
        Try
            Thread.CurrentThread.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim stamp = New DateTime(2026, 11, 30), numeric = If(culture = "sk-SK", "1,25", "1.25")
            Dim values As Object() = {"Header", numeric, True, stamp, "", Nothing, ExcelError.ExcelErrorNA, 0.0, 2D}
            Dim table = ExcelDnaDataImporter.ImportLegacySelection("Selected!A:A", {"A1:A9"}, "Selected", Function(column, row) values(row - 1))
            Assert.AreEqual(numeric, table.ObjectMatrix(1, 0))
            Assert.AreEqual(1.25, table.NumericMatrix(1, 0))
            Assert.AreEqual(True, table.ObjectMatrix(2, 0))
            Assert.AreEqual(stamp, table.ObjectMatrix(3, 0))
            Assert.IsTrue(Double.IsNaN(table.NumericMatrix(2, 0)))
            Assert.IsTrue(Double.IsNaN(table.NumericMatrix(3, 0)))
            Assert.IsFalse(table.MissingMask(2, 0)) : Assert.IsFalse(table.MissingMask(3, 0))
            Assert.IsTrue(table.MissingMask(4, 0)) : Assert.IsTrue(table.MissingMask(5, 0)) : Assert.IsTrue(table.MissingMask(6, 0))
            Assert.IsNull(table.ObjectMatrix(6, 0))
            Assert.AreEqual(0.0, table.NumericMatrix(7, 0))
            Assert.IsTrue(TypeOf table.ObjectMatrix(8, 0) Is Decimal)
            CollectionAssert.AreEqual(Enumerable.Range(1, 9).ToArray(), table.RowIds)
        Finally
            Thread.CurrentThread.CurrentCulture = saved
        End Try
    End Sub

    <TestMethod>
    Public Sub EveryRolePreflightsAtExactCombinedCapBeforeAnyLegacyValueRead()
        Dim metadata As New List(Of Integer), reads = 0
        Dim plan = ExcelDnaDataImporter.PlanImportSelections({New String() {"A:A"}, New String() {"D:D"}}, {False, False},
            Function(role, address)
                metadata.Add(role)
                Assert.AreEqual(0, reads)
                Return 5000
            End Function)
        CollectionAssert.AreEqual(New Integer() {0, 1}, metadata)
        Dim operation As New WindowsImportOperation(2,
            Function(role) ExcelDnaDataImporter.ImportLegacySelection("Selected!" & If(role = 0, "A:A", "D:D"), plan(role), "Selected",
                Function(column, row)
                    Assert.AreEqual(2, metadata.Count)
                    reads += 1
                    Return DirectCast(row, Object)
                End Function), Nothing)
        Assert.AreEqual(5000, operation.Acquire(0).RowCount)
        Assert.AreEqual(5000, operation.Acquire(1).RowCount)
        Assert.AreEqual(10000, reads)
    End Sub

    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub CombinedOneBeyondAndFarDownLastRowRejectBeforePayload(physical As Boolean)
        For Each last In {5001, SpreadsheetRangeAddress.ExcelMaxRows}
            Dim payloads = 0, metadata = 0
            Assert.ThrowsException(Of SpreadsheetInputValidationException)(
                Sub()
                    Dim plan = ExcelDnaDataImporter.PlanImportSelections({New String() {"A:A"}, New String() {"B:B"}}, {physical, physical},
                        Function(role, address)
                            metadata += 1
                            Return If(role = 0, 5000, last)
                        End Function)
                    Dim operation As New WindowsImportOperation(2, Function(role)
                        payloads += 1
                        Return PhysicalTable("Selected!A:A", plan(role), Function(row, column) 1.0)
                    End Function, Nothing)
                    operation.Acquire(0)
                End Sub)
            Assert.AreEqual(2, metadata)
            Assert.AreEqual(0, payloads)
        Next
    End Sub

    <TestMethod>
    Public Sub RangeCountPreflightRejectsWideInputsBeforeAnyMetadataCallback()
        Dim metadata = 0
        Dim allowed = Enumerable.Range(1, 64).Select(Function(column) SpreadsheetRangeAddress.ColumnLetters(column) & ":" & SpreadsheetRangeAddress.ColumnLetters(column)).ToArray()
        Dim accepted = ExcelDnaDataImporter.PlanImportSelections({allowed}, {True}, Function(role, address)
            metadata += 1
            Return 1
        End Function)
        Assert.AreEqual(64, metadata) : Assert.AreEqual(64, accepted(0).Length)
        metadata = 0
        Dim excessive = allowed.Concat({"BM:BM"}).ToArray()
        Dim fault = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() ExcelDnaDataImporter.PlanImportSelections({excessive}, {True}, Function(role, address)
            metadata += 1
            Return 1
        End Function))
        Assert.AreEqual("input.range-count", fault.Report.Issues(0).Code)
        Assert.AreEqual(0, metadata)
    End Sub

    <DataTestMethod>
    <DataRow(-1)> <DataRow(0)> <DataRow(1048577)>
    Public Sub InvalidOccupiedMetadataNeverProducesAPlan(last As Integer)
        Assert.ThrowsException(Of ArgumentException)(Sub() ExcelDnaDataImporter.PlanImportSelections({New String() {"A:A"}}, {True}, Function(role, address) last))
        Assert.ThrowsException(Of ArgumentException)(Sub() WindowsInputRanges.BoundColumns({"A1:A1048576"}, Function(address) last))
    End Sub

    <TestMethod>
    Public Sub FullHeightBoundingAcceptsLastExcelRowMetadataButBudgetRejectsBeforeRead()
        Dim calls = 0
        Dim bound = WindowsInputRanges.BoundColumns({"$XFD$1:$XFD$1048576"}, Function(address)
            calls += 1
            Return SpreadsheetRangeAddress.ExcelMaxRows
        End Function)
        CollectionAssert.AreEqual(New String() {"XFD1:XFD1048576"}, bound)
        Assert.AreEqual(1, calls)
        Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() ExcelDnaDataImporter.PlanImportSelections({New String() {"XFD:XFD"}}, {True}, Function(role, address) SpreadsheetRangeAddress.ExcelMaxRows))
    End Sub

    <TestMethod>
    Public Sub HeaderOnlyAndEmptySelectionsDoNotInventObservations()
        For Each header As Object In New Object() {Nothing, "Only header"}
            Dim plan = ExcelDnaDataImporter.PlanImportSelections({New String() {"A:A"}}, {False}, Function(role, address) 1)
            CollectionAssert.AreEqual(New String() {"A1:A1"}, plan(0))
            Dim table = ExcelDnaDataImporter.ImportLegacySelection("Selected!A:A", plan(0), "Selected", Function(column, row) header)
            Dim imported As New DataObj
            imported.LoadCoreDataTable(table, cloneTable:=False)
            Dim message = "", admitted = WindowsUnivariateInputAdapter.SelectColumns({imported}, message)
            Assert.IsNull(admitted)
            Assert.IsFalse(String.IsNullOrWhiteSpace(message))
        Next
    End Sub

    <TestMethod>
    Public Sub OccupiedEmptyFormulaTailBoundsAcquisitionButDoesNotAdmitASample()
        Dim metadata As New List(Of String)
        Dim plan = ExcelDnaDataImporter.PlanImportSelections({New String() {"A:A"}}, {True}, Function(role, address)
            metadata.Add(address)
            Return 10 'Metadata fixture: row10 is a formula with an empty-string result.
        End Function)
        CollectionAssert.AreEqual(New String() {"A:A"}, metadata)
        CollectionAssert.AreEqual(New String() {"A1:A10"}, plan(0))
        Dim table = PhysicalTable("Selected!A:A", plan(0), Function(row, column)
            Select Case row
                Case 1 : Return DirectCast("Header", Object)
                Case 2 : Return DirectCast(3.5, Object)
                Case 4 : Return DirectCast(7.5, Object)
                Case 10 : Return DirectCast("", Object)
                Case Else : Return Nothing
            End Select
        End Function)
        Assert.AreEqual(10, table.RowCount)
        Assert.IsTrue(table.MissingMask(9, 0))
        Dim data As New DataObj
        data.LoadCoreDataTable(table, cloneTable:=False)
        CollectionAssert.AreEqual(New Integer() {2, 4}, data.RowIds)
        CollectionAssert.AreEqual(New Double() {3.5, 7.5}, data.DataDbl.Cast(Of Double)().ToArray())
        Assert.AreEqual(SpreadsheetCellKind.Text, ExcelDnaDataImporter.GetPhysicalImportEvidence(table).Data.Data.Rows(9)(0).Kind)
        Assert.AreEqual(SpreadsheetCellKind.Blank, ExcelDnaDataImporter.GetPhysicalImportEvidence(table).Data.Data.Rows(8)(0).Kind)
    End Sub

    <TestMethod>
    Public Sub LegacyShapeAndBudgetFailuresNeverInvokeValueReader()
        Dim reads = 0
        For Each addresses In {New String() {"A1:A2", "B1:B3"}, New String() {"A1:B2"}, New String() {"A1:A5001", "B1:B5001"}}
            Try
                ExcelDnaDataImporter.ImportLegacySelection("Selected!A:A", addresses, "Selected", Function(column, row)
                    reads += 1
                    Return Nothing
                End Function)
                Assert.Fail("Invalid shape or quota must fail before values.")
            Catch ex As ArgumentException
                ' Exact route's normal shape or derived acquisition-quota validation.
            End Try
        Next
        Assert.AreEqual(0, reads)
    End Sub

    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub MetadataFaultOrCancellationPreventsEarlierRolePayload(cancel As Boolean)
        Dim metadata = 0, payloads = 0
        Try
            Dim plan = ExcelDnaDataImporter.PlanImportSelections({New String() {"A:A"}, New String() {"B:B"}}, {True, True},
                Function(role, address)
                    metadata += 1
                    If role = 1 Then
                        If cancel Then Throw New OperationCanceledException()
                        Throw New InvalidOperationException("synthetic metadata failure")
                    End If
                    Return 3
                End Function)
            Dim operation As New WindowsImportOperation(2, Function(role)
                payloads += 1
                Return PhysicalTable("Selected!A:A", plan(role), Function(row, column) 1.0)
            End Function, Nothing)
            operation.Acquire(0)
            Assert.Fail("Metadata failure must prevent any payload acquisition.")
        Catch ex As OperationCanceledException
            Assert.IsTrue(cancel)
        Catch ex As InvalidOperationException
            Assert.IsFalse(cancel)
            Assert.AreEqual("synthetic metadata failure", ex.Message)
        End Try
        Assert.AreEqual(2, metadata)
        Assert.AreEqual(0, payloads)
    End Sub

    <TestMethod>
    Public Sub AcquisitionIsOneShotAndReadFaultRequiresAFreshOperation()
        Dim reads = 0, table = CoreDataTable.FromObjectMatrix(New Object(,) {{1.0}}, {"Value"})
        Dim operation As New WindowsImportOperation(2, Function(role)
            reads += 1
            If role = 1 Then Throw New InvalidOperationException("synthetic read fault")
            Return table
        End Function, Nothing)
        Assert.AreSame(table, operation.Acquire(0))
        Assert.ThrowsException(Of InvalidOperationException)(Sub() operation.Acquire(0))
        Assert.AreEqual(1, reads)
        Assert.AreEqual("synthetic read fault", Assert.ThrowsException(Of InvalidOperationException)(Sub() operation.Acquire(1)).Message)
        Assert.ThrowsException(Of InvalidOperationException)(Sub() operation.Acquire(1))
        Assert.AreEqual(2, reads)
        Dim retry As New WindowsImportOperation(1, Function(role) table, Nothing)
        Assert.AreSame(table, retry.Acquire(0))
    End Sub

    <TestMethod>
    Public Sub CancellationBeforeAndBetweenRolesNeverReadsAnotherPayload()
        Dim reads = 0, cancelled = True, table = CoreDataTable.FromObjectMatrix(New Object(,) {{1.0}}, {"Value"})
        Dim checkpoint As Action = Sub()
            If cancelled Then Throw New OperationCanceledException()
        End Sub
        Dim before As New WindowsImportOperation(2, Function(role)
            reads += 1
            Return table
        End Function, checkpoint)
        Assert.ThrowsException(Of OperationCanceledException)(Sub() before.Acquire(0))
        Assert.AreEqual(0, reads)
        cancelled = False
        Assert.ThrowsException(Of InvalidOperationException)(Sub() before.Acquire(1))
        Dim between As New WindowsImportOperation(2, Function(role)
            reads += 1
            Return table
        End Function, checkpoint)
        between.Acquire(0)
        cancelled = True
        Assert.ThrowsException(Of OperationCanceledException)(Sub() between.Acquire(1))
        Assert.AreEqual(1, reads)
    End Sub

    <TestMethod>
    Public Sub ChangedContextAfterReadCannotReturnAPartialTableOrContinue()
        Dim reads = 0, checks = 0, table = CoreDataTable.FromObjectMatrix(New Object(,) {{1.0}}, {"Value"})
        Dim operation As New WindowsImportOperation(2, Function(role)
            reads += 1
            Return table
        End Function, Sub()
            checks += 1
            If checks = 2 Then Throw New ArgumentException("synthetic context changed")
        End Sub)
        Assert.ThrowsException(Of ArgumentException)(Sub() operation.Acquire(0))
        Assert.ThrowsException(Of InvalidOperationException)(Sub() operation.Acquire(1))
        Assert.AreEqual(1, reads)
    End Sub

    <TestMethod>
    Public Sub LegacyCancellationBeforeAllocationOrDuringColumnsReturnsNoTable()
        Dim reads = 0
        Assert.ThrowsException(Of OperationCanceledException)(Sub() ExcelDnaDataImporter.ImportLegacySelection("Selected!A:A", {"A1:A3"}, "Selected",
            Function(column, row)
                reads += 1
                Return 1.0
            End Function, Sub() Throw New OperationCanceledException()))
        Assert.AreEqual(0, reads)
        Dim checks = 0
        Assert.ThrowsException(Of OperationCanceledException)(Sub() ExcelDnaDataImporter.ImportLegacySelection("Selected!A:B", {"A1:A3", "B1:B3"}, "Selected",
            Function(column, row)
                reads += 1
                Return 1.0
            End Function, Sub()
                checks += 1
                If checks = 3 Then Throw New OperationCanceledException()
            End Sub))
        Assert.AreEqual(1, reads, "The per-cell checkpoint cancels after the separate header; no observation or later column is read.")
    End Sub

    <TestMethod>
    Public Sub QuotedWorkbookAreasKeepOwnershipAndPortableAnchorParserStaysStrict()
        Dim address = "'[Book.xlsx]Joe''s, ! sheet'!$A:$A,C:C"
        Dim columns = WindowsInputRanges.Columns(address)
        Assert.AreEqual(2, columns.Length)
        For Each column In columns
            Assert.AreEqual("Book.xlsx", column.WorkbookName)
            Assert.AreEqual("Joe's, ! sheet", column.WorksheetName)
        Next
        Assert.AreEqual("'[Book.xlsx]Joe''s, ! sheet'!A:A", WindowsInputRanges.Qualified(columns(0)))
        Assert.AreEqual("'[Book.xlsx]Joe''s, ! sheet'!C:C", WindowsInputRanges.Qualified(columns(1)))
        Assert.ThrowsException(Of ArgumentException)(Sub() WindowsInputRanges.Areas("'[Book.xlsx]S'!A:A,'[Other.xlsx]S'!C:C"))
        Assert.ThrowsException(Of ArgumentException)(Sub() WindowsInputRanges.Areas("Other!A:A", "Selected"))
        Assert.ThrowsException(Of ArgumentException)(Sub() SpreadsheetRangeAddress.Parse("A:A"))
        Assert.ThrowsException(Of ArgumentException)(Sub() SpreadsheetRangeAddress.Parse("A"))
        Assert.AreEqual("'Joe''s, ! sheet'!$A:$A", WindowsInputRanges.InWorksheet("$A:$A", "Joe's, ! sheet"))
    End Sub

    <TestMethod>
    Public Sub MetadataAndAcquisitionUseOneOperationClockWithoutRenewingTheBudget()
        Dim elapsed As Double = 0, finds As Integer, reads As Integer
        Dim expired = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub()
            ExcelDnaDataImporter.PlanImportSelections({New String() {"A:A"}}, {True},
                Function(role, address)
                    finds += 1
                    elapsed = 30001
                    Return 7
                End Function, elapsedMilliseconds:=Function() elapsed)
        End Sub)
        Assert.AreEqual("input.time-budget", expired.Report.Issues(0).Code)
        Assert.AreEqual(1, finds)
        elapsed = 20000
        Dim plan = {New String() {"A1:A7"}}
        Dim operation As New WindowsImportOperation(1,
            Function(role)
                reads += 1
                Return Nothing
            End Function, Nothing, plan, Function() elapsed)
        elapsed = 35000
        Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() operation.Acquire(0))
        Assert.AreEqual(0, reads)
        Assert.ThrowsException(Of InvalidOperationException)(Sub() operation.Acquire(0))
    End Sub

    <TestMethod>
    Public Sub CompletedAcquisitionKeepsIdentityChecksWithoutAddingAnAnalysisTimeLimit()
        Dim elapsed As Double, checks As Integer
        Dim table = PhysicalTable("'Selected'!A1:A2", {"A1:A2"}, Function(row, column) If(row=1,CType("Header",Object),7.0R))
        Dim operation As New WindowsImportOperation(1, Function(role) table, Sub() checks += 1,
            {New String() {"A1:A2"}}, Function() elapsed)
        Assert.AreSame(table, operation.Acquire(0))
        elapsed = 90000 'An unchanged consumer may take longer than acquisition.
        operation.Verify()
        Assert.IsTrue(checks >= 3)
        Assert.ThrowsException(Of InvalidOperationException)(Sub() operation.AddAuxiliaryRange(1,1))
    End Sub

    <TestMethod>
    Public Sub LegacyHeaderAndFirstObservationShareOneValueSnapshotWithinTheExactCellBudget()
        Dim reads As New Dictionary(Of String, Integer)
        Dim table = ExcelDnaDataImporter.ImportLegacySelection("'Selected'!A1:B5000", {"A1:A5000", "B1:B5000"}, "Selected",
            Function(column, row)
                Dim key = column.ToString() & ":" & row.ToString()
                Assert.IsFalse(reads.ContainsKey(key), "Each legacy Value cell is acquired once.")
                reads.Add(key, 1)
                Return 10000.0R * column + row
            End Function)
        Assert.AreEqual(10000, reads.Count)
        Assert.AreEqual(5000, table.RowCount)
        Assert.AreEqual(1.0R, table.NumericMatrix(0,0))
        Assert.AreEqual(10001.0R, table.NumericMatrix(0,1))
        CollectionAssert.AreEqual(New String() {"1", "10001"}, table.ColumnNames)
    End Sub
    <DataTestMethod>
    <DataRow("A:A")><DataRow("$A:$A")><DataRow("$A$1:$A$65536")>
    Public Sub IndependentColumnBoundsUseActualLegacyWorksheetHeightOnly(selection As String)
        Dim metadata = 0
        Dim bounded = MannWhitneyRangeReader.ResolveBound("'[Selected.xlsx]O''Brien, Trial!'!" & selection,
            Function(address)
                metadata += 1
                Return 7
            End Function, 65536, 256)
        Assert.AreEqual("'[Selected.xlsx]O''Brien, Trial!'!A1:A7", bounded)
        Assert.AreEqual(1, metadata)
        metadata = 0
        Dim explicitModern = MannWhitneyRangeReader.ResolveBound("'S'!A1:A65536",
            Function(address)
                metadata += 1
                Throw New InvalidOperationException("Explicit modern-height subset must not query occupancy.")
            End Function)
        Assert.AreEqual("'S'!A1:A65536", explicitModern)
        Assert.AreEqual(0, metadata)
        Assert.ThrowsException(Of ArgumentException)(Function() MannWhitneyRangeReader.ResolveBound("'S'!IW:IW", Function(address) 3, 65536, 256))
    End Sub
    Private NotInheritable Class WorksheetHeightReader
        Implements IGroupedRangeReader, IColumnBounds, IWholeColumnBounds
        Friend Height As Integer
        Friend Payloads As Integer
        Friend ShrinkExplicit As Boolean
        Public ReadOnly Property WorkbookName As String Implements IGroupedRangeReader.WorkbookName
            Get
                Return "Selected.xlsx"
            End Get
        End Property
        Public Function BoundColumn(address As String) As String Implements IColumnBounds.BoundColumn
            If ShrinkExplicit Then Return "'[Selected.xlsx]S'!A1:A4"
            Return MannWhitneyRangeReader.ResolveBound(address, Function(qualified) 4, Height, 256)
        End Function
        Public Function IsWholeColumnSelection(address As String) As Boolean Implements IWholeColumnBounds.IsWholeColumnSelection
            Return WindowsInputRanges.IsWholeColumnSyntax(address) OrElse WindowsInputRanges.IsFullHeightSelection(WindowsInputRanges.Areas(address)(0), Height)
        End Function
        Public Function Read(address As String, characterColumn As Integer) As DataObj Implements IGroupedRangeReader.Read
            Payloads += 1
            Dim result As New DataObj
            result.DataImportRawMatrix(New Object(,) {{"value"}, {1.0R}, {2.0R}, {3.0R}}, {"value"})
            Return result
        End Function
    End Class

    <TestMethod>
    Public Sub ActualGroupedBoundsAcceptVerifiedLegacyWholeShapeButRejectShrunkenModernBoundedInput()
        Dim legacy As New WorksheetHeightReader With {.Height = 65536}, message = ""
        Dim groups = WindowsInputRanges.AcquireGrouped(False, "", "'[Selected.xlsx]S'!A1:A65536", "Selected.xlsx", AddressOf legacy.Read, message, legacy)
        Assert.AreEqual("", message)
        CollectionAssert.AreEqual(New Double() {1, 2, 3}, groups.X(0))
        Assert.AreEqual(1, legacy.Payloads)
        Dim modern As New WorksheetHeightReader With {.Height = SpreadsheetRangeAddress.ExcelMaxRows, .ShrinkExplicit = True}
        Assert.ThrowsException(Of ArgumentException)(Sub() WindowsInputRanges.AcquireGrouped(False, "", "'[Selected.xlsx]S'!A1:A65536", "Selected.xlsx", AddressOf modern.Read, message, modern))
        Assert.AreEqual(0, modern.Payloads)
    End Sub

    <TestMethod>
    Public Sub OutputCoordinateWholeShapeUsesActualHeightAndKeepsModernBoundedMeaning()
        Dim area = WindowsInputRanges.Areas("'S'!A1:B65536")(0)
        Assert.IsTrue(WindowsInputRanges.IsFullHeightSelection(area, 65536))
        Assert.IsFalse(WindowsInputRanges.IsFullHeightSelection(area, SpreadsheetRangeAddress.ExcelMaxRows))
        Assert.IsFalse(WindowsInputRanges.IsFullHeightSelection(WindowsInputRanges.Areas("'S'!A2:B65536")(0), 65536))
    End Sub
    <TestMethod>
    Public Sub LegacyFalseRetainsNativeCanonicalSingletonForOneRowRectangles()
        'Old native ColumList uses Range(...).AddressLocal: each one-row column
        'becomes a singleton before the frozen private address rewrite is called.
        For Each selection In {New String() {"A17"}, New String() {"A17:A17"}, New String() {"A17:A17", "C17:C17"}}
            Dim plan = ExcelDnaDataImporter.PlanImportSelections({selection}, {False}, Function(role, address) 999)
            Assert.AreEqual("A17:A17", plan(0)(0))
            If selection.Length > 1 Then Assert.AreEqual("C17:C17", plan(0)(1))
        Next
    End Sub
End Class
