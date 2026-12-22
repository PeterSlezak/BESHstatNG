Option Explicit On
Option Strict Off
Option Infer On
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common

Imports BESHStatNG.Core.AppInfrastructure, BESHStatNG.AppInfrastructure
Imports ExcelDna.Integration
Imports Microsoft.Office.Interop.Excel

''' <summary>
''' Excel-DNA/Excel Interop adapter that imports worksheet ranges into the portable <see cref="CoreDataTable"/> model.
''' Keep Excel object-model code here rather than in <see cref="DataObj"/>.
''' </summary>
Public Class ExcelDnaDataImporter
    ' Weak-key metadata sidecar: no Excel objects, no public Core schema change.
    Private Shared ReadOnly physicalEvidence As New System.Runtime.CompilerServices.ConditionalWeakTable(Of CoreDataTable, Global.BESHStatNG.Excel.Common.SpreadsheetTypedParseResult(Of Global.BESHStatNG.Excel.Common.SpreadsheetTransportFrame))

    ''' <summary>Lossless snapshot; COM acquisition remains Windows-owned.</summary>
    Public Shared Function AcquireRangeData(source As Range) As Global.BESHStatNG.Excel.Common.SpreadsheetRangeData
        Return ExcelDnaSharedApplicationAdapter.ToRangeData(source)
    End Function

    Public Shared Function AcquireRangeSetData(source As Range) As Global.BESHStatNG.Excel.Common.SpreadsheetRangeSetData
        Return ExcelDnaSharedApplicationAdapter.ToRangeSetData(New Range() {source})
    End Function

    Public Shared Function AcquireRangeSetData(sources As IEnumerable(Of Range)) As Global.BESHStatNG.Excel.Common.SpreadsheetRangeSetData
        Return ExcelDnaSharedApplicationAdapter.ToRangeSetData(sources)
    End Function

    Public Shared Function AcquireRangeSetData(selection As Global.BESHStatNG.Excel.Common.SpreadsheetRangeSelection,
                                               book As Workbook) As Global.BESHStatNG.Excel.Common.SpreadsheetRangeSetData
        Return ExcelDnaSharedApplicationAdapter.ToRangeSetData(selection, book)
    End Function

    Public Shared Function Import(ref As String, Optional bStartRow As Boolean = False) As CoreDataTable
        Return ImportFromBook(ref,bStartRow,Nothing)
    End Function

    Friend Shared Function ImportFromBook(ref As String, bStartRow As Boolean, book As Workbook) As CoreDataTable
        If book Is Nothing Then book = DirectCast(WorksheetFromRefAdress(ref).Parent, Workbook)
        Return PrepareImports({ref}, {bStartRow}, book).Acquire(0)
    End Function

    ''' <summary>Plan every role before any payload is read. The caller retains its selected
    ''' workbook; this operation never activates or opens a workbook.</summary>
    Friend Shared Function PrepareImports(references As String(), physicalRows As Boolean(), book As Workbook,
                                         Optional alignWholeColumns As Boolean = False,
                                         Optional checkpoint As System.Action = Nothing,
                                         Optional cancellation As System.Threading.CancellationToken = Nothing) As WindowsImportOperation
        Try
        Dim timer = System.Diagnostics.Stopwatch.StartNew()
        Dim elapsed As Func(Of Double) = Function() timer.Elapsed.TotalMilliseconds
        If book Is Nothing Then Throw New ArgumentException("The selected input workbook is unavailable.")
        If references Is Nothing OrElse physicalRows Is Nothing OrElse references.Length <> physicalRows.Length OrElse references.Length = 0 Then Throw New ArgumentException("Input roles and row policies are required.")
        references = CType(references.Clone(), String())
        physicalRows = CType(physicalRows.Clone(), Boolean())
        checkpoint?.Invoke()
        Dim bookName = book.Name, sheets(references.Length - 1) As Worksheet, sheetNames(references.Length - 1) As String
        Dim columns(references.Length - 1)() As String
        Dim limits = InputSizeLimits.NativeWorksheet
        Dim minimum As New InputAcquisitionBudget(limits, elapsedMilliseconds:=elapsed)
        For index = 0 To references.Length - 1
            Dim parsedAreas=WindowsInputRanges.Areas(references(index)), expressions=WindowsInputRanges.AreaExpressions(references(index))
            Dim syntax As New List(Of Boolean)
            For areaIndex=0 To parsedAreas.Length-1
                Dim area=parsedAreas(areaIndex)
                For column = area.StartColumn To area.EndColumn
                    minimum.AddRange(1, 1)
                    syntax.Add(WindowsInputRanges.IsWholeColumnSyntax(expressions(areaIndex)))
                Next
            Next
            Dim parsed = WindowsInputRanges.Columns(references(index))
            sheets(index) = WorksheetFromRefAdress(references(index), book)
            sheetNames(index) = sheets(index).Name
            For Each column In parsed
                If Not String.Equals(column.WorksheetName, sheets(index).Name, StringComparison.OrdinalIgnoreCase) OrElse
                    (column.WorkbookName <> "" AndAlso Not String.Equals(column.WorkbookName, bookName, StringComparison.OrdinalIgnoreCase)) Then Throw New ArgumentException("Input areas must belong to their selected workbook and worksheet.")
            Next
            Dim worksheetRows = sheets(index).Rows.Count, worksheetColumns = sheets(index).Columns.Count
            columns(index) = parsed.Select(Function(c, columnIndex) WindowsInputRanges.LocalColumnSelection(c, worksheetRows, worksheetColumns, syntax(columnIndex))).ToArray()
        Next
        Dim verify As System.Action = Sub()
            checkpoint?.Invoke()
            If Not String.Equals(book.Name, bookName, StringComparison.OrdinalIgnoreCase) OrElse
                Not Object.ReferenceEquals(book.Application.Workbooks.Item(bookName), book) Then Throw New ArgumentException("The selected input workbook is no longer available.")
            For index = 0 To sheets.Length - 1
                Dim sheet = sheets(index)
                If Not String.Equals(sheet.Name, sheetNames(index), StringComparison.Ordinal) OrElse Not Object.ReferenceEquals(sheet.Parent, book) OrElse Not Object.ReferenceEquals(book.Worksheets.Item(sheetNames(index)), sheet) Then Throw New ArgumentException("The selected input worksheet changed; refresh the selection.")
            Next
        End Sub
        verify()
        Dim planned = PlanImportSelections(columns, physicalRows,
            Function(index, address)
                verify()
                Dim area As Range = sheets(index).Range(address)
                Dim expected = ExcelDnaSharedApplicationAdapter.ToRangeReference(area)
                Dim occupied = LastOccupiedRow(area)
                verify()
                ExcelDnaSharedApplicationAdapter.VerifyReference(expected, ExcelDnaSharedApplicationAdapter.ToRangeReference(area))
                Return occupied
            End Function, alignWholeColumns, elapsed, limits)
        Dim ranges(planned.Length - 1)() As Range, identities(planned.Length - 1)() As SpreadsheetRangeReference
        For index = 0 To planned.Length - 1
            Dim selectedSheet = sheets(index)
            ranges(index) = planned(index).Select(Function(a) selectedSheet.Range(a)).ToArray()
            identities(index) = ranges(index).Select(Function(a) ExcelDnaSharedApplicationAdapter.ToRangeReference(a)).ToArray()
            For Each area In ranges(index)
                ValidatePhysicalMergeState(area.MergeCells)
            Next
        Next
        Return New WindowsImportOperation(planned.Length, Function(index)
            verify()
            For col = 0 To ranges(index).Length - 1
                ExcelDnaSharedApplicationAdapter.VerifyReference(identities(index)(col), ExcelDnaSharedApplicationAdapter.ToRangeReference(ranges(index)(col)))
            Next
            Dim table As CoreDataTable
            If physicalRows(index) Then
                table = ImportPhysicalSelection(references(index), planned(index), Function(selected)
                    Return ExcelDnaSharedApplicationAdapter.ToRangeSetData(ranges(index), limits, cancellation)
                End Function)
            Else
                table = ImportLegacySelection(references(index), planned(index), sheets(index).Name,
                    Function(column, row) ranges(index)(column).Cells.Item(row, 1).Value, verify, elapsed, limits)
            End If
            verify()
            For col = 0 To ranges(index).Length - 1
                ExcelDnaSharedApplicationAdapter.VerifyReference(identities(index)(col), ExcelDnaSharedApplicationAdapter.ToRangeReference(ranges(index)(col)))
            Next
            Return table
        End Function, verify, planned, elapsed, limits)
        Catch ex As Runtime.InteropServices.COMException
            Throw New ArgumentException("The selected input workbook or worksheet could not be verified; select the ranges again.", ex)
        End Try
    End Function

    ''' <summary>Same metadata plan for the shipping COM operation and managed host fixtures.
    ''' False retains the historical row-one positional interpretation of bounded inputs.</summary>
    Friend Shared Function PlanImportSelections(selections As String()(), physicalRows As Boolean(),
                                               lastOccupied As Func(Of Integer, String, Integer),
                                               Optional alignWholeColumns As Boolean = False,
                                               Optional elapsedMilliseconds As Func(Of Double) = Nothing, Optional limits As InputSizeLimits = Nothing) As String()()
        If selections Is Nothing OrElse physicalRows Is Nothing OrElse selections.Length = 0 OrElse selections.Length <> physicalRows.Length Then Throw New ArgumentException("Input roles and row policies are required.")
        If lastOccupied Is Nothing Then Throw New ArgumentNullException(NameOf(lastOccupied))
        Dim timer = System.Diagnostics.Stopwatch.StartNew()
        Dim elapsed = If(elapsedMilliseconds, Function() timer.Elapsed.TotalMilliseconds)
        Dim minimum As New InputAcquisitionBudget(limits, elapsedMilliseconds:=elapsed)
        Dim result(selections.Length - 1)() As String
        For Each selection In selections
            If selection Is Nothing OrElse selection.Length = 0 Then Throw New ArgumentException("Select at least one input column.")
            For Each address In selection
                Dim area = WindowsInputRanges.Areas(address, If(address.Contains("!"), Nothing, "Input"))
                If area.Length <> 1 OrElse area(0).ColumnCount <> 1 Then Throw New ArgumentException("Import planning requires individual selected columns.")
                minimum.AddRange(1, 1)
            Next
        Next
        Dim occupied(selections.Length - 1) As Integer, common = 1
        For index = 0 To selections.Length - 1
            occupied(index) = 1
            For Each address In selections(index)
                Dim area = WindowsInputRanges.Areas(address, If(address.Contains("!"), Nothing, "Input"))(0)
                If area.StartRow = 1 AndAlso area.EndRow = SpreadsheetRangeAddress.ExcelMaxRows Then
                    minimum.Checkpoint()
                    Dim last = lastOccupied(index, address)
                    If last < 1 OrElse last > SpreadsheetRangeAddress.ExcelMaxRows Then Throw New ArgumentException("Invalid occupied input row bound.")
                    occupied(index) = Math.Max(occupied(index), last)
                End If
            Next
            common = Math.Max(common, occupied(index))
        Next
        Dim budget As New InputAcquisitionBudget(limits, elapsedMilliseconds:=elapsed)
        For index = 0 To selections.Length - 1
            Dim occupiedRow = If(alignWholeColumns, common, occupied(index))
            Dim bounded = WindowsInputRanges.BoundColumns(selections(index), Function(a) occupiedRow)
            Dim first = WindowsInputRanges.Areas(bounded(0), If(bounded(0).Contains("!"), Nothing, "Input"))(0)
            result(index) = New String(bounded.Length - 1) {}
            For col = 0 To bounded.Length - 1
                Dim area = WindowsInputRanges.Areas(bounded(col), If(bounded(col).Contains("!"), Nothing, "Input"))(0)
                Dim original = WindowsInputRanges.Areas(selections(index)(col), If(selections(index)(col).Contains("!"), Nothing, "Input"))(0)
                'The old False path leaves a singleton's start in place; only colon
                'ranges are rebased. Keep that positional bounded-input contract.
                'The old native column expander canonicalizes each one-row column
                'to a singleton AddressLocal, including typed A17:A17 or A17:C17.
                Dim firstRow = If(physicalRows(index), area.StartRow, If(original.RowCount = 1, original.StartRow, 1))
                Dim lastRow = If(physicalRows(index), area.EndRow, firstRow + first.RowCount - 1)
                If lastRow > SpreadsheetRangeAddress.ExcelMaxRows Then Throw New ArgumentException("Input range exceeds worksheet bounds.")
                budget.AddRange(CLng(lastRow) - firstRow + 1, 1)
                Dim letter = SpreadsheetRangeAddress.ColumnLetters(area.StartColumn)
                result(index)(col) = If(physicalRows(index), letter & firstRow & ":" & letter & lastRow,
                    BuildConcreteRangeAddress(area.Address, firstRow, first.RowCount))
            Next
        Next
        Return result
    End Function

    Friend Shared Function ImportLegacySelection(original As String, addresses As IReadOnlyList(Of String), worksheetName As String,
                                                readValue As Func(Of Integer, Integer, Object), Optional checkpoint As System.Action = Nothing,
                                                Optional elapsedMilliseconds As Func(Of Double) = Nothing, Optional limits As InputSizeLimits = Nothing) As CoreDataTable
        If addresses Is Nothing OrElse addresses.Count = 0 Then Throw New ArgumentException("Select at least one input column.")
        If readValue Is Nothing Then Throw New ArgumentNullException(NameOf(readValue))
        Dim parsed = addresses.Select(Function(a) WindowsInputRanges.Areas(a, worksheetName)(0)).ToArray()
        Dim budget As New InputAcquisitionBudget(limits, elapsedMilliseconds:=elapsedMilliseconds), nRows = parsed(0).RowCount
        For Each area In parsed
            If area.ColumnCount <> 1 OrElse area.RowCount <> nRows Then Throw New ArgumentException("Legacy import requires equal positional row counts.")
            budget.AddRange(area.RowCount, area.ColumnCount)
        Next
        checkpoint?.Invoke()
        Dim values(nRows - 1, addresses.Count - 1) As Object, names(addresses.Count - 1) As String
        For col = 0 To addresses.Count - 1
            checkpoint?.Invoke()
            Dim header = NormalizeExcelValue(readValue(col, 1))
            names(col) = If(header Is Nothing, "Var" & SpreadsheetRangeAddress.ColumnLetters(parsed(col).StartColumn), CStr(header))
            For row = 1 To nRows
                budget.Checkpoint()
                checkpoint?.Invoke()
                'The first cell is both the legacy name source and the first value.
                'Use its same Value snapshot rather than reading that payload twice.
                values(row - 1, col) = If(row = 1, header, NormalizeExcelValue(readValue(col, row)))
            Next
        Next
        checkpoint?.Invoke()
        Dim source As New DataSourceInfo With {.SourceKind = "WorksheetRange", .Address = original, .SheetName = worksheetName, .FirstSourceRow = 1, .ColumnNames = names}
        Return CoreDataTable.FromObjectMatrix(values, names, firstSourceRow:=1, sourceInfo:=source, copyValues:=False)
    End Function

    Friend Shared Function LastOccupiedRow(area As Object) As Integer
        'Explicit Find options avoid inherited Excel search state. Formulas returning
        'empty strings count as occupied; formatting alone does not. Only this area is searched.
        Try
        Dim found=area.Find(What:="*",After:=area.Cells(1,1),LookIn:=XlFindLookIn.xlFormulas,LookAt:=XlLookAt.xlPart,
            SearchOrder:=XlSearchOrder.xlByRows,SearchDirection:=XlSearchDirection.xlPrevious,MatchCase:=False,MatchByte:=False,SearchFormat:=False)
        Return If(found Is Nothing,1,CInt(found.Row))
        Catch ex As Runtime.InteropServices.COMException
            Throw New ArgumentException("The selected input occupancy could not be verified; select the ranges again.", ex)
        End Try
    End Function

    Friend Shared Function ImportPhysicalColumns(original As String, addresses As String(), lastOccupied As Func(Of String,Integer),
        acquire As Func(Of IReadOnlyList(Of String),Global.BESHStatNG.Excel.Common.SpreadsheetRangeSetData)) As CoreDataTable
        Return ImportPhysicalSelection(original,WindowsInputRanges.BoundColumns(addresses,lastOccupied),acquire)
    End Function

    ''' <summary>Operation-local acquisition boundary used by the shipping True path.
    ''' Tests supply snapshots; no global Excel object or mutable host override.</summary>
    Friend Shared Function ImportPhysicalSelection(original As String, addresses As IEnumerable(Of String),
        acquire As Func(Of IReadOnlyList(Of String), Global.BESHStatNG.Excel.Common.SpreadsheetRangeSetData)) As CoreDataTable
        If addresses Is Nothing Then Throw New ArgumentNullException(NameOf(addresses))
        If acquire Is Nothing Then Throw New ArgumentNullException(NameOf(acquire))
        Dim selected = addresses.ToArray()
        If selected.Length = 0 OrElse selected.Any(Function(a) String.IsNullOrWhiteSpace(a)) Then Throw New ArgumentException("Selected area addresses are required.")
        Dim snapshots = acquire(Array.AsReadOnly(selected))
        Dim joined = Global.BESHStatNG.Excel.Common.SpreadsheetSelectionTransport.JoinColumns(snapshots,
            Global.BESHStatNG.Excel.Common.SpreadsheetAreaAlignment.PhysicalIntersection, InputSizeLimits.NativeWorksheet)
        If Not joined.Success Then Throw New Global.BESHStatNG.Excel.Common.SpreadsheetInputValidationException(joined.Validation)
        Dim frame = joined.Data
        Dim names = PhysicalColumnNames(frame)
        Dim policy As New Global.BESHStatNG.Excel.Common.SpreadsheetCellPolicyOptions With {
            .Errors = Global.BESHStatNG.Excel.Common.SpreadsheetErrorPolicy.TreatAsMissing,
            .MissingText = Global.BESHStatNG.Excel.Common.SpreadsheetMissingTextPolicy.BlankOrWhitespaceText,
            .NumericText = If(Globalization.CultureInfo.CurrentCulture.Equals(Globalization.CultureInfo.InvariantCulture),
                Global.BESHStatNG.Excel.Common.SpreadsheetNumericTextPolicy.Invariant, Global.BESHStatNG.Excel.Common.SpreadsheetNumericTextPolicy.ExplicitCulture),
            .NumericCultureName = Globalization.CultureInfo.CurrentCulture.Name}
        Dim result = frame.ToCoreDataTable(names, policy)
        result.SourceInfo.Address = original
        ' ImportInto transfers this very table (cloneTable=False), so both the
        ' original area/row sidecar and exclusion warnings remain retrievable.
        physicalEvidence.Add(result, joined)
        Return result
    End Function

    Friend Shared Function PhysicalColumnNames(frame As Global.BESHStatNG.Excel.Common.SpreadsheetTransportFrame) As String()
        Dim first = frame.Data
        Dim names(first.ColumnCount - 1) As String
        For c As Integer = 0 To names.Length - 1
            Dim cell = first.Rows(0)(c)
            Select Case cell.Kind
                Case Global.BESHStatNG.Excel.Common.SpreadsheetCellKind.Text
                    names(c) = cell.TextValue
                Case Global.BESHStatNG.Excel.Common.SpreadsheetCellKind.Number
                    names(c) = cell.NumberValue.ToString(Globalization.CultureInfo.CurrentCulture)
                Case Global.BESHStatNG.Excel.Common.SpreadsheetCellKind.Bool
                    names(c) = cell.BooleanValue.ToString()
                Case Else
                    names(c) = "Var" & Global.BESHStatNG.Excel.Common.SpreadsheetRangeAddress.ColumnLetters(frame.SourceAt(0, c).WorksheetColumn)
            End Select
        Next
        Return names
    End Function

    Friend Shared Sub ValidatePhysicalMergeState(merged As Object)
        If Not TypeOf merged Is Boolean OrElse CBool(merged) Then Throw New ArgumentException("Merged or unverifiable merge regions are not supported by this transport.")
    End Sub

    Friend Shared Function GetPhysicalImportEvidence(table As CoreDataTable) As Global.BESHStatNG.Excel.Common.SpreadsheetTypedParseResult(Of Global.BESHStatNG.Excel.Common.SpreadsheetTransportFrame)
        If table Is Nothing Then Return Nothing
        Dim evidence As Global.BESHStatNG.Excel.Common.SpreadsheetTypedParseResult(Of Global.BESHStatNG.Excel.Common.SpreadsheetTransportFrame) = Nothing
        If physicalEvidence.TryGetValue(table, evidence) Then Return evidence
        Return Nothing
    End Function

    Public Shared Sub ImportInto(target As DataObj,
                                 ref As String,
                                 Optional bStartRow As Boolean = False,
                                 Optional CharCols As Integer = -1,
                                 Optional SkipRow As Integer = 0)
        If target Is Nothing Then CoreServices.Errors.LogAndThrow(New ArgumentNullException(NameOf(target)))
        Dim table As CoreDataTable = Import(ref, bStartRow)
        target.LoadCoreDataTable(table, CharCols:=CharCols, SkipRow:=SkipRow, cloneTable:=False)
    End Sub

    Friend Shared Sub ImportInto(target As DataObj, ref As String, bStartRow As Boolean,
                                 CharCols As Integer, SkipRow As Integer, book As Workbook)
        If target Is Nothing Then Throw New ArgumentNullException(NameOf(target))
        PrepareImports({ref}, {bStartRow}, book).ImportInto(0, target, CharCols, SkipRow)
    End Sub

    Friend Shared Function NormalizeExcelValue(value As Object) As Object
        If value Is Nothing Then Return Nothing
        If TypeOf value Is ExcelEmpty OrElse TypeOf value Is ExcelMissing OrElse TypeOf value Is ExcelError Then Return Nothing
        Return value
    End Function


    Private Shared Function BuildConcreteRangeAddress(rangeAddress As String, startRow As Integer, nRows As Integer) As String
        If InStr(rangeAddress, ":") = 0 Then Return rangeAddress

        Dim partString As Object = Split(rangeAddress, ":")
        Dim str1 As Object = Split(partString(0), StrReverse(Val(StrReverse(partString(0)))))
        Dim str2 As Object = Split(partString(1), StrReverse(Val(StrReverse(partString(1)))))
        Return CStr(str1(0)) & CStr(startRow) & ":" & CStr(str2(0)) & CStr(nRows + (startRow - 1))
    End Function

End Class

''' <summary>A single preflighted acquisition. Roles are read at most once; a failure
''' or cancellation closes the operation so no later role can expose partial data.</summary>
Friend NotInheritable Class WindowsImportOperation
    Private ReadOnly acquireTable As Func(Of Integer, CoreDataTable)
    Private ReadOnly checkpoint As System.Action
    Private ReadOnly consumed As Boolean()
    Private ReadOnly plannedSelections As String()()
    Private ReadOnly importedRoles As ImportedRole()
    Private ReadOnly budget As InputAcquisitionBudget
    Private failed As Boolean
    Friend ReadOnly Property AgreementIdentity As Object = New Object()

    Private NotInheritable Class ImportedRole
        Friend Sub New(target As DataObj, table As CoreDataTable, characterColumns As Integer, skipRows As Integer)
            Me.Target = New WeakReference(Of DataObj)(target)
            Me.Table = New WeakReference(Of CoreDataTable)(table)
            Me.CharacterColumns = characterColumns
            Me.SkipRows = skipRows
        End Sub
        Friend ReadOnly Target As WeakReference(Of DataObj)
        Friend ReadOnly Table As WeakReference(Of CoreDataTable)
        Friend ReadOnly CharacterColumns As Integer
        Friend ReadOnly SkipRows As Integer
    End Class

    Friend Sub New(count As Integer, acquireTable As Func(Of Integer, CoreDataTable), checkpoint As System.Action,
                   Optional plannedSelections As String()() = Nothing, Optional elapsedMilliseconds As Func(Of Double) = Nothing, Optional limits As InputSizeLimits = Nothing)
        If count < 1 Then Throw New ArgumentOutOfRangeException(NameOf(count))
        If acquireTable Is Nothing Then Throw New ArgumentNullException(NameOf(acquireTable))
        Me.acquireTable = acquireTable
        Me.checkpoint = checkpoint
        budget = New InputAcquisitionBudget(limits, elapsedMilliseconds:=elapsedMilliseconds)
        consumed = New Boolean(count - 1) {}
        importedRoles = New ImportedRole(count - 1) {}
        If plannedSelections IsNot Nothing Then
            If plannedSelections.Length <> count Then Throw New ArgumentException("Planned input roles disagree with their reader.")
            Me.plannedSelections = plannedSelections.Select(Function(selection) CType(selection.Clone(), String())).ToArray()
            For Each selection In Me.plannedSelections
                For Each address In selection
                    Dim area = WindowsInputRanges.Areas(address, If(address.Contains("!"), Nothing, "Input"))(0)
                    budget.AddRange(area.RowCount, area.ColumnCount)
                Next
            Next
        End If
    End Sub

    Friend Function PlannedSelection(index As Integer) As String()
        If plannedSelections Is Nothing Then Throw New InvalidOperationException("This reader has no worksheet selection plan.")
        Return CType(plannedSelections(index).Clone(), String())
    End Function

    Friend Sub VerifyAgreementRole(index As Integer, imported As DataObj, frame As Global.BESHStatNG.Excel.Common.SpreadsheetTransportFrame,
                                   Optional characterColumns As Integer = -1, Optional skipRows As Integer = 0)
        Dim role = importedRoles(index)
        Dim target As DataObj = Nothing
        Dim table As CoreDataTable = Nothing
        If role Is Nothing OrElse Not role.Target.TryGetTarget(target) OrElse Not Object.ReferenceEquals(target, imported) OrElse
           Not role.Table.TryGetTarget(table) OrElse Not Object.ReferenceEquals(table, imported.CoreTable) OrElse
           role.CharacterColumns <> characterColumns OrElse role.SkipRows <> skipRows Then
            Throw New ArgumentException("The evaluated agreement input does not match the acquired role and header decision.")
        End If
        If plannedSelections Is Nothing OrElse frame Is Nothing Then Return
        Dim areas = frame.Areas
        Dim planned = plannedSelections(index)
        If areas.Count <> planned.Length Then Throw New ArgumentException("The acquired agreement ranges do not match the planned role.")
        For column = 0 To planned.Length - 1
            Dim source = areas(column)
            Dim selected = WindowsInputRanges.Areas(planned(column), If(planned(column).Contains("!"), Nothing, source.WorksheetName))(0)
            If selected.StartRow <> source.StartRow OrElse selected.RowCount <> source.RowCount OrElse
               selected.StartColumn <> source.StartColumn OrElse selected.ColumnCount <> source.ColumnCount OrElse
               Not String.Equals(selected.WorksheetName, source.WorksheetName, StringComparison.OrdinalIgnoreCase) OrElse
               (selected.WorkbookName <> "" AndAlso Not String.Equals(selected.WorkbookName, source.WorkbookName, StringComparison.OrdinalIgnoreCase)) Then
                Throw New ArgumentException("The acquired agreement range does not match the planned role.")
            End If
        Next
    End Sub

    Friend Sub AddAuxiliaryRange(rows As Long, columns As Long)
        If failed OrElse consumed.Any(Function(value) value) Then Throw New InvalidOperationException("Plan every auxiliary input before reading values.")
        Try
            budget.AddRange(rows, columns)
            Verify()
        Catch
            failed = True
            Throw
        End Try
    End Sub

    Friend Function Acquire(index As Integer) As CoreDataTable
        If failed Then Throw New InvalidOperationException("The input acquisition failed; refresh the selection and retry.")
        If index < 0 OrElse index >= consumed.Length Then Throw New ArgumentOutOfRangeException(NameOf(index))
        If consumed(index) Then Throw New InvalidOperationException("This input role was already acquired.")
        Try
            budget.Checkpoint()
            checkpoint?.Invoke()
            consumed(index) = True
            Dim table = acquireTable(index)
            checkpoint?.Invoke()
            budget.Checkpoint()
            If table Is Nothing Then Throw New ArgumentException("The input reader returned no table.")
            Return table
        Catch ex As Runtime.InteropServices.COMException
            failed = True
            Throw New ArgumentException("The selected input could not be read; select the ranges again.", ex)
        Catch
            failed = True
            Throw
        End Try
    End Function

    Friend Sub Verify()
        If failed Then Throw New InvalidOperationException("The input acquisition failed; refresh the selection and retry.")
        Try
            checkpoint?.Invoke()
        Catch ex As Runtime.InteropServices.COMException
            failed = True
            Throw New ArgumentException("The selected input context is no longer available; select the ranges again.", ex)
        Catch
            failed = True
            Throw
        End Try
    End Sub

    Friend Sub ImportInto(index As Integer, target As DataObj, Optional characterColumns As Integer = -1, Optional skipRows As Integer = 0)
        If target Is Nothing Then Throw New ArgumentNullException(NameOf(target))
        Dim table = Acquire(index)
        target.LoadCoreDataTable(table, CharCols:=characterColumns, SkipRow:=skipRows, cloneTable:=False)
        importedRoles(index) = New ImportedRole(target, table, characterColumns, skipRows)
    End Sub
End Class
