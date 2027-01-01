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
        Dim operation = PrepareImports({ref}, {bStartRow}, book)
        Dim table = operation.Acquire(0)
        operation.ConfirmInput()
        Return table
    End Function

    ''' <summary>Plan every role before any payload is read. The caller retains its selected
    ''' workbook; this operation never activates or opens a workbook.</summary>
    Friend Shared Function PrepareImports(references As String(), physicalRows As Boolean(), book As Workbook,
                                         Optional alignWholeColumns As Boolean = False,
                                         Optional checkpoint As System.Action = Nothing,
                                         Optional cancellation As System.Threading.CancellationToken = Nothing,
                                         Optional independentColumns As Boolean = False,
                                         Optional collectiveAlignedRoles As Boolean = False,
                                         Optional independentObservationRows As Boolean = False,
                                         Optional referenceVectorFirst As Boolean = False,
                                         Optional runInput As WorksheetCellAllowance = Nothing,
                                         Optional collectivePositionalRoles As Boolean = False,
                                         Optional preserveLegacyTypedCells As Boolean = False,
                                         Optional unformattedLegacyRole As Integer = -1,
                                         Optional preservedLegacyColumns As IReadOnlyCollection(Of Integer) = Nothing,
                                         Optional retainRegressionValues As Boolean = False) As WindowsImportOperation
        Try
        Dim allowance = If(runInput, WindowsWorksheetIo.Capture().Input)
        Dim maximum = allowance.Maximum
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
            If Not Nullable.Equals(maximum, AppGlobals.GetCurrentSettings().WorksheetInputCells) Then
                Throw New ArgumentException("The worksheet Input limit changed. Select the original data and run again.")
            End If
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
        Dim sourceValues = If(retainRegressionValues, New RetainedRegressionValues(), Nothing)
        Dim readLegacy As Func(Of Integer, Integer, Integer, Object) =
            Function(role, column, row)
                Dim cell = ranges(role)(column).Cells.Item(row, 1)
                If role = unformattedLegacyRole Then
                    Dim raw = cell.Value2
                    Return If(ExcelDnaSharedApplicationAdapter.ToSnapshotCell(raw, Nothing, 0, 0).Kind = SpreadsheetCellKind.CellError,
                              Nothing, raw)
                End If
                Return If(preserveLegacyTypedCells, cell.Value2, cell.Value)
            End Function
        Dim readCaptured = If(sourceValues Is Nothing, readLegacy,
            Function(role As Integer, column As Integer, row As Integer) sourceValues.Capture(role, column, row, readLegacy(role, column, row)))
        Dim verifyRetained As System.Action = Nothing
        If sourceValues IsNot Nothing Then
            verifyRetained = Sub()
                                 verify()
                                 For role = 0 To ranges.Length - 1
                                     For column = 0 To ranges(role).Length - 1
                                         ExcelDnaSharedApplicationAdapter.VerifyReference(identities(role)(column),
                                             ExcelDnaSharedApplicationAdapter.ToRangeReference(ranges(role)(column)))
                                     Next
                                 Next
                                 sourceValues.Verify(readLegacy, checkpoint)
                             End Sub
        End If
        Dim operation As WindowsImportOperation = Nothing
        Dim samples As SpreadsheetRangeData() = Nothing
        Dim admitted As SpreadsheetRangeSetData = Nothing
        Dim admittedObservations As SpreadsheetRangeSetData() = Nothing
        Dim admittedPositional As CoreDataTable = Nothing
        Dim firstRoleColumn = New Integer(ranges.Length - 1) {}
        If maximum.HasValue AndAlso collectiveAlignedRoles Then
            If independentColumns OrElse physicalRows.Any(Function(physical) Not physical) OrElse
               sheets.Any(Function(sheet) Not Object.ReferenceEquals(sheet, sheets(0))) Then
                Throw New ArgumentException("Select aligned physical roles on the same worksheet.")
            End If
            For index = 1 To ranges.Length - 1
                firstRoleColumn(index) = firstRoleColumn(index - 1) + ranges(index - 1).Length
            Next
        End If
        If maximum.HasValue AndAlso independentColumns AndAlso
           (physicalRows.Any(Function(physical) Not physical) OrElse ranges.Any(Function(role) role.Length <> 1)) Then
            Throw New ArgumentException("Select one physical worksheet column per independent sample.")
        End If
        operation = New WindowsImportOperation(planned.Length, Function(index)
            verify()
            For col = 0 To ranges(index).Length - 1
                ExcelDnaSharedApplicationAdapter.VerifyReference(identities(index)(col), ExcelDnaSharedApplicationAdapter.ToRangeReference(ranges(index)(col)))
            Next
            Dim table As CoreDataTable
            If maximum.HasValue AndAlso collectivePositionalRoles Then
                If admittedPositional Is Nothing Then
                    If physicalRows.Any(Function(physical) physical) OrElse
                        sheets.Any(Function(sheet) Not Object.ReferenceEquals(sheet, sheets(0))) Then
                        Throw New ArgumentException("Select positional model roles on one worksheet.")
                    End If
                    Dim sourceColumns = ranges.SelectMany(Function(role, roleIndex) role.Select(Function(area, column) Tuple.Create(roleIndex, column))).ToArray()
                    Dim extract As WorksheetCellPrefix = Nothing
                    admittedPositional = ImportLegacySelection(String.Join(", ", references),
                        planned.SelectMany(Function(role) role).ToArray(), sheets(0).Name,
                        Function(column, row) readCaptured(sourceColumns(column).Item1, sourceColumns(column).Item2, row), verify, elapsed, limits,
                        allowance, extract, WindowsWorksheetIo.Identity(book), WindowsWorksheetIo.Identity(sheets(0)))
                    If extract.WasTruncated Then operation.InputWarning = extract.Describe(String.Join(", ", references))
                End If
                Dim startColumn = planned.Take(index).Sum(Function(role) role.Length)
                Dim names = admittedPositional.ColumnNames.Skip(startColumn).Take(planned(index).Length).ToArray()
                Dim values(admittedPositional.RowCount - 1, names.Length - 1) As Object
                For row = 0 To admittedPositional.RowCount - 1
                    For column = 0 To names.Length - 1
                        values(row, column) = admittedPositional.ObjectMatrix(row, startColumn + column)
                    Next
                Next
                table = CoreDataTable.FromObjectMatrix(values, names, firstSourceRow:=1,
                    sourceInfo:=New DataSourceInfo With {.SourceKind = "WorksheetRange", .Address = references(index),
                        .SheetName = sheets(index).Name}, copyValues:=False)
            ElseIf maximum.HasValue AndAlso independentObservationRows Then
                If admittedObservations Is Nothing Then
                    Dim warning As String = Nothing
                    Dim retained As Long
                    admittedObservations = ExcelDnaSharedApplicationAdapter.ReadCountedObservationRows(ranges, allowance.Remaining.Value,
                        referenceVectorFirst, cancellation, warning, retained, allowance)
                    operation.InputWarning = warning
                End If
                Dim selected = admittedObservations(index)
                table = ImportPhysicalSelection(references(index), selected.Ranges.Select(Function(area) area.Address),
                    Function(selection) selected)
            ElseIf maximum.HasValue AndAlso collectiveAlignedRoles Then
                If admitted Is Nothing Then
                    Dim prefix As IWorksheetInputPrefix = Nothing
                    admitted = ExcelDnaSharedApplicationAdapter.ReadAlignedAcquisition(
                        ranges.SelectMany(Function(role) role).ToArray(), allowance, cancellation, prefix)
                    If prefix.WasTruncated Then operation.InputWarning = prefix.Describe(String.Join(", ", references))
                End If
                Dim selected As New SpreadsheetRangeSetData With {.Ranges = admitted.Ranges.GetRange(firstRoleColumn(index), ranges(index).Length)}
                table = ImportPhysicalSelection(references(index), selected.Ranges.Select(Function(area) area.Address),
                    Function(selection) selected)
            ElseIf maximum.HasValue AndAlso independentColumns Then
                If samples Is Nothing Then
                    Dim samplePlan As WorksheetColumnReadPlan = Nothing
                    samples = ExcelDnaSharedApplicationAdapter.ReadIndependentColumns(
                        ranges.Select(Function(role) role(0)).ToArray(), allowance.Remaining.Value, cancellation, samplePlan, allowance)
                    operation.InputWarning = DescribeIndependentInput(samplePlan, maximum.Value, references)
                End If
                If samples(index) Is Nothing Then Throw New ArgumentException(operation.InputWarning & " A selected sample has no retained cells.")
                Dim sample = samples(index)
                table = ImportPhysicalSelection(references(index), {sample.Address},
                    Function(selected) New SpreadsheetRangeSetData With {.Ranges = New List(Of SpreadsheetRangeData) From {sample}})
            ElseIf physicalRows(index) Then
                Dim prefix As IWorksheetInputPrefix = Nothing
                Dim acquired = ExcelDnaSharedApplicationAdapter.ReadAlignedAcquisition(ranges(index), allowance, cancellation, prefix)
                If prefix IsNot Nothing AndAlso prefix.WasTruncated Then
                    operation.AddInputWarning(prefix.Describe(references(index)))
                End If
                table = ImportPhysicalSelection(references(index),
                    If(prefix Is Nothing OrElse Not prefix.WasTruncated, planned(index), acquired.Ranges.Select(Function(area) area.Address).ToArray()),
                    Function(selected) acquired)
            Else
                Dim prefix As WorksheetCellPrefix = Nothing
                table = ImportLegacySelection(references(index), planned(index), sheets(index).Name,
                    Function(column, row) readCaptured(index, column, row), verify, elapsed, limits, allowance, prefix,
                    If(maximum.HasValue, WindowsWorksheetIo.Identity(book), Nothing),
                    If(maximum.HasValue, WindowsWorksheetIo.Identity(sheets(index)), Nothing),
                    preserveLegacyTypedCells, preservedLegacyColumns)
                If prefix.WasTruncated Then operation.AddInputWarning(prefix.Describe(references(index)))
            End If
            verify()
            For col = 0 To ranges(index).Length - 1
                ExcelDnaSharedApplicationAdapter.VerifyReference(identities(index)(col), ExcelDnaSharedApplicationAdapter.ToRangeReference(ranges(index)(col)))
            Next
            Return table
        End Function, verify, planned, elapsed, limits, verifyRetained)
        Return operation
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
                                                Optional elapsedMilliseconds As Func(Of Double) = Nothing, Optional limits As InputSizeLimits = Nothing,
                                                Optional allowance As WorksheetCellAllowance = Nothing,
                                                Optional ByRef extract As WorksheetCellPrefix = Nothing,
                                                Optional workbookId As String = Nothing, Optional sheetId As String = Nothing,
                                                Optional preserveTypedCells As Boolean = False,
                                                Optional preservedColumns As IReadOnlyCollection(Of Integer) = Nothing) As CoreDataTable
        If addresses Is Nothing OrElse addresses.Count = 0 Then Throw New ArgumentException("Select at least one input column.")
        If readValue Is Nothing Then Throw New ArgumentNullException(NameOf(readValue))
        Dim parsed = addresses.Select(Function(a) WindowsInputRanges.Areas(a, worksheetName)(0)).ToArray()
        Dim budget As New InputAcquisitionBudget(limits, elapsedMilliseconds:=elapsedMilliseconds), nRows = parsed(0).RowCount
        For Each area In parsed
            If area.ColumnCount <> 1 OrElse area.RowCount <> nRows Then Throw New ArgumentException("Legacy import requires equal positional row counts.")
            budget.AddRange(area.RowCount, area.ColumnCount)
        Next
        checkpoint?.Invoke()
        Dim active = If(allowance, WindowsWorksheetIo.Capture().Input)
        Dim reservation = active.BeginAcquisition()
        Dim columns = Enumerable.Range(0, parsed.Length).
            GroupBy(Function(i) Tuple.Create(parsed(i).StartRow, parsed(i).StartColumn)).
            OrderBy(Function(group) group.Key.Item1).ThenBy(Function(group) group.Key.Item2).
            Select(Function(group) group.ToArray()).ToArray()
        Dim worksheetColumns = columns.Select(Function(group) parsed(group(0)).StartColumn).ToArray()
        Dim positionalRows = columns.Select(Function(group) parsed(group(0)).StartRow).ToArray()
        Dim useLedger = Not String.IsNullOrEmpty(workbookId) AndAlso Not String.IsNullOrEmpty(sheetId)
        If useLedger Then
            extract = reservation.AdmitRectangle(workbookId, sheetId, nRows, worksheetColumns, positionalRows)
        Else
            extract = New WorksheetCellPrefix(nRows, columns.Length, reservation.Remaining)
            reservation.Consume(extract.Retained)
        End If
        Dim complete = extract.CompleteRows
        Dim values(complete - 1, addresses.Count - 1) As Object, names(addresses.Count - 1) As String
        For Each group In columns
            For row = 1 To complete
                budget.Checkpoint()
                checkpoint?.Invoke()
                Dim raw = readValue(group(0), row)
                For Each column In group
                    Dim typed = preserveTypedCells OrElse (preservedColumns IsNot Nothing AndAlso preservedColumns.Contains(column))
                    Dim value = If(typed AndAlso (preserveTypedCells OrElse
                        (Not TypeOf raw Is ExcelEmpty AndAlso Not TypeOf raw Is ExcelMissing)), raw, NormalizeExcelValue(raw))
                    values(row - 1, column) = value
                    If row = 1 Then
                        Dim heading = If(typed, NormalizeExcelValue(value), value)
                        If typed AndAlso ExcelDnaSharedApplicationAdapter.ToSnapshotCell(value, Nothing, 0, 0).Kind = SpreadsheetCellKind.CellError Then heading = Nothing
                        names(column) = If(heading Is Nothing, "Var" & SpreadsheetRangeAddress.ColumnLetters(parsed(column).StartColumn), CStr(heading))
                    End If
                Next
            Next
        Next
        For Each group In columns.Take(extract.PartialColumns)
            budget.Checkpoint()
            checkpoint?.Invoke()
            Dim discarded = readValue(group(0), complete + 1)
        Next
        If complete = 0 Then Throw New ArgumentException(extract.Describe(original) & " No complete worksheet row can be analyzed.")
        checkpoint?.Invoke()
        active.CommitAcquisition(reservation)
        Dim firstRow = If(preserveTypedCells, parsed(0).StartRow, 1)
        Dim source As New DataSourceInfo With {.SourceKind = "WorksheetRange", .Address = original, .SheetName = worksheetName, .FirstSourceRow = firstRow, .ColumnNames = names}
        Return CoreDataTable.FromObjectMatrix(values, names, firstSourceRow:=firstRow, sourceInfo:=source, copyValues:=False)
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

    Friend Shared Function DescribeIndependentInput(plan As WorksheetColumnReadPlan, maximum As Long, references As String()) As String
        If plan.Retained = plan.Requested Then Return Nothing
        Return $"Input truncated. Read {plan.Retained} of {plan.Requested} cells at the configured limit {maximum}. " &
            $"{plan.Requested - plan.Retained} cells were omitted from {String.Join(", ", references)}. " &
            "Retained sample lengths including any headers: " & String.Join(", ", plan.RoleRows) & ". " &
            "Changing the retained observations can change estimates, tests and confidence intervals. Increase Input in Options to include more data."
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
        Dim operation = PrepareImports({ref}, {bStartRow}, book)
        operation.ImportInto(0, target, CharCols, SkipRow)
        operation.ConfirmInput()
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

Friend Module WindowsWorksheetIo
    Private ReadOnly current As New System.Threading.AsyncLocal(Of WorksheetScope)
    Private ReadOnly managedIdentities As New System.Runtime.CompilerServices.ConditionalWeakTable(Of Object, Tuple(Of String))

    Friend Function Identity(target As Object) As String
        If System.Runtime.InteropServices.Marshal.IsComObject(target) Then Return ExcelDnaOutputTargetAdapter.TargetIdentity(target)
        Return managedIdentities.GetValue(target, Function(key) Tuple.Create(Guid.NewGuid().ToString("N"))).Item1
    End Function

    Friend Function Capture() As WorksheetCellPolicy
        If current.Value IsNot Nothing Then Return current.Value.Policy
        Dim applied = AppGlobals.GetCurrentSettings()
        Return WorksheetCellPolicy.Windows(applied.WorksheetInputCells, applied.WorksheetOutputCells)
    End Function

    Friend Function Begin() As IDisposable
        If current.Value IsNot Nothing Then Return Nothing
        Return BeginCommand()
    End Function

    Friend Function BeginCommand(Optional inputConsent As Func(Of String, Boolean) = Nothing) As IDisposable
        Dim applied = AppGlobals.GetCurrentSettings()
        Dim owner As New WorksheetScope(current.Value,
            WorksheetCellPolicy.Windows(applied.WorksheetInputCells, applied.WorksheetOutputCells), inputConsent)
        current.Value = owner
        Return owner
    End Function

    Friend Function Publication() As WorksheetCellAllowance
        Dim scope = current.Value
        If scope Is Nothing Then Return Capture().Output
        ' Resolve Output when publication starts. An output-only edit can retain
        ' the fitted data and still authorize a different destination footprint.
        If scope.Output Is Nothing Then scope.Output = New WorksheetCellAllowance(AppGlobals.GetCurrentSettings().WorksheetOutputCells)
        Return scope.Output
    End Function

    Friend Function EnsureOperation() As IDisposable
        Return If(current.Value Is Nothing, Begin(), Nothing)
    End Function

    Friend Function InputDisclosure() As String
        Return If(current.Value Is Nothing, Nothing, String.Join(Environment.NewLine, current.Value.InputNotices))
    End Function

    Private NotInheritable Class WorksheetScope
        Implements IDisposable

        Private ReadOnly previous As WorksheetScope
        Friend ReadOnly Property Policy As WorksheetCellPolicy
        Friend Property Output As WorksheetCellAllowance
        Friend ReadOnly InputNotices As New List(Of String)
        Friend ReadOnly InputConsent As Func(Of String, Boolean)
        Private disposed As Boolean

        Friend Sub New(previous As WorksheetScope, policy As WorksheetCellPolicy, inputConsent As Func(Of String, Boolean))
            Me.previous = previous
            Me.Policy = policy
            Me.InputConsent = inputConsent
        End Sub

        Public Sub Dispose() Implements IDisposable.Dispose
            If disposed Then Return
            If current.Value IsNot Me Then Throw New InvalidOperationException("Worksheet operation scopes must close in order.")
            current.Value = previous
            disposed = True
        End Sub
    End Class
    Friend Sub ConfirmInput(warning As String)
        If String.IsNullOrEmpty(warning) Then Return
        Dim scope = current.Value
        If scope IsNot Nothing AndAlso scope.InputNotices.Contains(warning) Then Return
        Dim confirm = scope?.InputConsent
        Dim accepted = If(confirm IsNot Nothing, confirm(warning),
            System.Windows.Forms.MessageBox.Show(warning, "Input truncated", System.Windows.Forms.MessageBoxButtons.OKCancel,
                                                 System.Windows.Forms.MessageBoxIcon.Warning) = System.Windows.Forms.DialogResult.OK)
        If Not accepted Then
            Throw New OperationCanceledException("Worksheet input truncation was declined.")
        End If
        If scope IsNot Nothing Then scope.InputNotices.Add(warning)
    End Sub
End Module

''' <summary>A single preflighted acquisition. Roles are read at most once; a failure
''' or cancellation closes the operation so no later role can expose partial data.</summary>
Friend NotInheritable Class RetainedRegressionValues
    Private ReadOnly columns As New Dictionary(Of Tuple(Of Integer, Integer), List(Of Object))

    Friend Function Capture(role As Integer, column As Integer, row As Integer, value As Object) As Object
        Dim key = Tuple.Create(role, column)
        Dim values As List(Of Object) = Nothing
        If Not columns.TryGetValue(key, values) Then
            values = New List(Of Object)
            columns.Add(key, values)
        End If
        If row <> values.Count + 1 Then Throw New InvalidOperationException("Regression cells must be acquired once in worksheet order.")
        values.Add(value)
        Return value
    End Function

    Friend Sub Verify(read As Func(Of Integer, Integer, Integer, Object), Optional checkpoint As System.Action = Nothing)
        For Each column In columns
            For row = 1 To column.Value.Count
                checkpoint?.Invoke()
                Dim expected = column.Value(row - 1), actual = read(column.Key.Item1, column.Key.Item2, row)
                Dim expectedError = TryCast(expected, System.Runtime.InteropServices.ErrorWrapper)
                Dim actualError = TryCast(actual, System.Runtime.InteropServices.ErrorWrapper)
                Dim same = If(expectedError IsNot Nothing AndAlso actualError IsNot Nothing,
                              expectedError.ErrorCode = actualError.ErrorCode, Object.Equals(expected, actual))
                If Not same Then Throw New DocumentLifecycleException(DocumentInvalidationReason.DocumentChanged)
            Next
        Next
    End Sub
End Class

Friend NotInheritable Class WindowsImportOperation
    Private ReadOnly acquireTable As Func(Of Integer, CoreDataTable)
    Private ReadOnly checkpoint As System.Action
    Friend ReadOnly VerifyRetainedValues As System.Action
    Private ReadOnly consumed As Boolean()
    Private ReadOnly plannedSelections As String()()
    Private ReadOnly importedRoles As ImportedRole()
    Private ReadOnly budget As InputAcquisitionBudget
    Private failed As Boolean
    Friend ReadOnly Property AgreementIdentity As Object = New Object()
    Friend Property InputWarning As String

    Friend Sub AddInputWarning(warning As String)
        InputWarning = If(String.IsNullOrEmpty(InputWarning), warning, InputWarning & Environment.NewLine & warning)
    End Sub

    Friend Sub ConfirmInput()
        WindowsWorksheetIo.ConfirmInput(InputWarning)
    End Sub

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
                   Optional plannedSelections As String()() = Nothing, Optional elapsedMilliseconds As Func(Of Double) = Nothing,
                   Optional limits As InputSizeLimits = Nothing, Optional verifyRetainedValues As System.Action = Nothing)
        If count < 1 Then Throw New ArgumentOutOfRangeException(NameOf(count))
        If acquireTable Is Nothing Then Throw New ArgumentNullException(NameOf(acquireTable))
        Me.acquireTable = acquireTable
        Me.checkpoint = checkpoint
        Me.VerifyRetainedValues = verifyRetainedValues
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
        If Not String.IsNullOrEmpty(InputWarning) Then
            Dim captured = ExcelDnaDataImporter.GetPhysicalImportEvidence(table)
            If captured Is Nothing OrElse Not captured.Success OrElse Not Object.ReferenceEquals(captured.Data, frame) Then
                Throw New ArgumentException("The acquired agreement ranges do not match the retained role.")
            End If
            Return
        End If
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

    Friend Sub ImportInto(index As Integer, target As DataObj, Optional characterColumns As Integer = -1, Optional skipRows As Integer = 0,
                          Optional validate As Action(Of CoreDataTable) = Nothing)
        If target Is Nothing Then Throw New ArgumentNullException(NameOf(target))
        Dim table = Acquire(index)
        validate?.Invoke(table)
        target.LoadCoreDataTable(table, CharCols:=characterColumns, SkipRow:=skipRows, cloneTable:=False)
        importedRoles(index) = New ImportedRole(target, table, characterColumns, skipRows)
    End Sub
End Class
