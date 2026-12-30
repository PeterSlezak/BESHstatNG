Option Explicit On
Option Strict On

Imports System.Collections.Generic
Imports System.Globalization
Imports System.Runtime.InteropServices
Imports System.Threading
Imports ExcelDna.Integration
Imports Microsoft.Office.Interop.Excel
Imports BESHStatNG.Excel.Common

''' <summary>
''' Windows Excel-DNA adapter into the host-neutral BESHStat.Excel.Common application layer.
''' Acquires lossless rectangular snapshots and converts legacy grouped data without
''' introducing any Excel Interop dependency into the common project.
''' </summary>
Public NotInheritable Class ExcelDnaSharedApplicationAdapter

    Private Sub New()
    End Sub

    ''' <summary>Capture identity and coordinates of an existing Excel COM range.
    ''' This does not read cell values or replace the existing Windows importer.</summary>
    Public Shared Function ToRangeReference(source As Microsoft.Office.Interop.Excel.Range) As Global.BESHStatNG.Excel.Common.SpreadsheetRangeReference
        If source Is Nothing Then Throw New ArgumentNullException(NameOf(source))
        If source.Areas.Count <> 1 Then Throw New ArgumentException("Use one rectangular area per range reference.", NameOf(source))
        Dim sheet As Microsoft.Office.Interop.Excel.Worksheet = DirectCast(source.Worksheet, Microsoft.Office.Interop.Excel.Worksheet)
        Dim book As Microsoft.Office.Interop.Excel.Workbook = DirectCast(sheet.Parent, Microsoft.Office.Interop.Excel.Workbook)
        'Excel displays whole-column ranges as B:B. Capture its already-resolved
        'coordinates; the portable parser deliberately accepts cell rectangles only.
        Dim localAddress As String = BoundedCoordinateAddress(source.Row, source.Column, source.Rows.Count, source.Columns.Count)
        Dim result As Global.BESHStatNG.Excel.Common.SpreadsheetRangeReference =
            Global.BESHStatNG.Excel.Common.SpreadsheetRangeReference.FromAddress(localAddress, CStr(sheet.Name), CStr(book.Name))
        result.WorksheetId = CStr(sheet.CodeName)
        ' WorkbookId is deliberately unset: Excel COM does not provide a durable universal workbook ID.
        Return result
    End Function

    Friend Shared Function BoundedCoordinateAddress(row As Integer, column As Integer, rows As Integer, columns As Integer) As String
        If row<1 OrElse column<1 OrElse rows<1 OrElse columns<1 OrElse CLng(row)+rows-1>SpreadsheetRangeAddress.ExcelMaxRows OrElse CLng(column)+columns-1>SpreadsheetRangeAddress.ExcelMaxColumns Then Throw New ArgumentException("Input range exceeds worksheet bounds.")
        Return SpreadsheetRangeAddress.ColumnLetters(column) & row & ":" & SpreadsheetRangeAddress.ColumnLetters(column+columns-1) & (row+rows-1)
    End Function

    ''' <summary>Lossless raw acquisition, separate from legacy error-to-missing import.</summary>
    Public Shared Function ToRangeData(source As Range) As SpreadsheetRangeData
        Return ToRangeData(source, InputSizeLimits.NativeWorksheet, CancellationToken.None)
    End Function

    Public Shared Function ToRangeData(source As Range, limits As InputSizeLimits, cancellation As CancellationToken) As SpreadsheetRangeData
        Dim input = WindowsWorksheetIo.Capture().Input
        If input.Maximum.HasValue Then Return ReadRetainedRectangles({source}, limits, cancellation, input).Ranges.Single()
        Return ReadAuthorizedRange(source, limits, cancellation)
    End Function

    ''' <summary>Read the authorized heading prefix for role discovery, without fitting.</summary>
    Friend Shared Function ReadHeadingPrefix(source As Range) As IReadOnlyList(Of SpreadsheetCellValue)
        Dim shape = ToRangeReference(source)
        Dim sheet = DirectCast(source.Worksheet, Worksheet)
        Dim allowance = WindowsWorksheetIo.Capture().Input
        Dim reservation = allowance.BeginAcquisition()
        Dim prefix = reservation.AdmitRectangle(WindowsWorksheetIo.Identity(sheet.Parent), WindowsWorksheetIo.Identity(sheet), 1,
            Enumerable.Range(shape.StartColumn, shape.ColumnCount).ToArray(),
            Enumerable.Repeat(shape.StartRow, shape.ColumnCount).ToArray())
        Dim columns = If(prefix.CompleteRows = 1, shape.ColumnCount, prefix.PartialColumns)
        If columns = 0 Then Return Array.Empty(Of SpreadsheetCellValue)()
        Dim heading = sheet.Range(BoundedCoordinateAddress(shape.StartRow, shape.StartColumn, 1, columns))
        ExcelDnaDataImporter.ValidatePhysicalMergeState(heading.MergeCells)
        Dim retained = ReadAuthorizedRange(heading, InputSizeLimits.NativeWorksheet, CancellationToken.None)
        allowance.CommitAcquisition(reservation)
        Return retained.Rows(0)
    End Function

    Private Shared Function ReadAuthorizedRange(source As Range, limits As InputSizeLimits, cancellation As CancellationToken) As SpreadsheetRangeData
        Dim budget As InputAcquisitionBudget = WindowsBudget(limits, cancellation)
        Dim reference As SpreadsheetRangeReference = ToRangeReference(source)
        PreflightWindowsRange(reference, budget, limits)
        Return ReadRange(source, reference, budget)
    End Function

    Private Shared Function ReadRange(source As Range, reference As SpreadsheetRangeReference, budget As InputAcquisitionBudget) As SpreadsheetRangeData
        Dim sheet = DirectCast(source.Worksheet, Worksheet)
        Dim book = DirectCast(sheet.Parent, Workbook)
        Dim dates = If(book.Date1904, SpreadsheetDateSystem.Excel1904, SpreadsheetDateSystem.Excel1900)
        Dim result As SpreadsheetRangeData = Nothing
        For Each part In WorksheetBlocks(reference)
            budget.Checkpoint()
            Dim block As Range = sheet.Range(part.Address)
            VerifyReference(part, ToRangeReference(block))
            ' A mixed-format rectangle has no shared format. Only that case
            ' requires a per-cell lookup. Preserve Value2 and Excel error text.
            Dim uniform = TryCast(block.NumberFormat, String)
            Dim piece = SnapshotValueReader(part, Function() block.Value2,
                Function(row, column) If(uniform, CStr(DirectCast(block.Cells.Item(row, column), Range).NumberFormat)),
                Function(row, column) CStr(DirectCast(block.Cells.Item(row, column), Range).Text), dates, budget)
            If result Is Nothing Then
                result = piece
            Else
                result.Rows.AddRange(piece.Rows)
            End If
        Next
        VerifyReference(reference, ToRangeReference(source))
        result.Address = reference.Address
        result.RowCount = reference.RowCount
        result.SelectionId = reference.SelectionId
        Return result
    End Function

    ' Transfer complete rows. The block size is independent of total selection size.
    Friend Shared Iterator Function WorksheetBlocks(reference As SpreadsheetRangeReference) As IEnumerable(Of SpreadsheetRangeReference)
        Dim height = Math.Max(1, InputSizeLimits.NativeWorksheet.MaxChunkCells \ reference.ColumnCount)
        For offset As Integer = 0 To reference.RowCount - 1 Step height
            Dim count = Math.Min(height, reference.RowCount - offset)
            Dim address = BoundedCoordinateAddress(reference.StartRow + offset, reference.StartColumn, count, reference.ColumnCount)
            Dim part = SpreadsheetRangeReference.FromAddress(address, reference.WorksheetName, reference.WorkbookName)
            part.WorksheetId = reference.WorksheetId
            part.SelectionId = reference.SelectionId
            Yield part
        Next
    End Function

    ''' <summary>Each area remains a separate rectangle in host enumeration order.</summary>
    Public Shared Function ToRangeSetData(sources As IEnumerable(Of Range)) As SpreadsheetRangeSetData
        Return ToRangeSetData(sources, InputSizeLimits.NativeWorksheet, CancellationToken.None)
    End Function

    Public Shared Function ToRangeSetData(sources As IEnumerable(Of Range), limits As InputSizeLimits, cancellation As CancellationToken) As SpreadsheetRangeSetData
        If sources Is Nothing Then Throw New ArgumentNullException(NameOf(sources))
        Dim input = WindowsWorksheetIo.Capture().Input
        If Not input.Maximum.HasValue Then Return ReadAuthorizedRangeSet(sources, limits, cancellation)
        Dim areas As New List(Of Range)
        For Each source In sources
            cancellation.ThrowIfCancellationRequested()
            If source Is Nothing Then Throw New ArgumentException("A source range is missing.", NameOf(sources))
            For index = 1 To source.Areas.Count
                areas.Add(source.Areas.Item(index))
            Next
        Next
        Return ReadRetainedRectangles(areas, limits, cancellation, input)
    End Function

    Private Shared Function ReadRetainedRectangles(areas As IReadOnlyList(Of Range), limits As InputSizeLimits,
                                                   cancellation As CancellationToken, allowance As WorksheetCellAllowance) As SpreadsheetRangeSetData
        If areas.Count = 0 Then Throw New ArgumentException("At least one range is required.")
        Dim reservation = allowance.BeginAcquisition()
        Dim transfers As New List(Of Range), roles As New List(Of Integer)
        Dim admitted As New Dictionary(Of Tuple(Of String, String, String), Integer)
        Dim notices As New List(Of String)
        For Each area In areas
            cancellation.ThrowIfCancellationRequested()
            Dim shape = ToRangeReference(area)
            Dim sheet = DirectCast(area.Worksheet, Worksheet)
            Dim occupiedRows = shape.RowCount
            ExcelDnaDataImporter.ValidatePhysicalMergeState(area.MergeCells)
            If shape.StartRow = 1 AndAlso shape.RowCount = sheet.Rows.Count Then occupiedRows = ExcelDnaDataImporter.LastOccupiedRow(area)
            Dim address = BoundedCoordinateAddress(shape.StartRow, shape.StartColumn, occupiedRows, shape.ColumnCount)
            Dim key = Tuple.Create(WindowsWorksheetIo.Identity(sheet.Parent), WindowsWorksheetIo.Identity(sheet), address)
            Dim existing As Integer
            If admitted.TryGetValue(key, existing) Then
                roles.Add(existing)
                Continue For
            End If
            Dim prefix = reservation.AdmitRectangle(key.Item1, key.Item2, occupiedRows,
                Enumerable.Range(shape.StartColumn, shape.ColumnCount).ToArray(),
                Enumerable.Repeat(shape.StartRow, shape.ColumnCount).ToArray())
            Dim ordinal = If(prefix.CompleteRows = 0, -1, transfers.Count)
            admitted.Add(key, ordinal)
            roles.Add(ordinal)
            If prefix.CompleteRows > 0 Then
                transfers.Add(sheet.Range(BoundedCoordinateAddress(shape.StartRow, shape.StartColumn, prefix.CompleteRows, shape.ColumnCount)))
            End If
            If prefix.PartialColumns > 0 Then
                transfers.Add(sheet.Range(BoundedCoordinateAddress(shape.StartRow + prefix.CompleteRows, shape.StartColumn, 1, prefix.PartialColumns)))
            End If
            If prefix.WasTruncated Then notices.Add(prefix.Describe(shape.WorksheetName & "!" & address))
        Next
        Dim captured = If(transfers.Count = 0, New SpreadsheetRangeSetData(),
                          ReadAuthorizedRangeSet(transfers, limits, cancellation))
        Dim warning = String.Join(Environment.NewLine, notices)
        If roles.Any(Function(role) role < 0) Then
            Throw New ArgumentException(warning & " A required source has no complete worksheet rows.")
        End If
        WindowsWorksheetIo.ConfirmInput(warning)
        allowance.CommitAcquisition(reservation)
        Return New SpreadsheetRangeSetData With {.Ranges = roles.Select(Function(role) captured.Ranges(role)).ToList()}
    End Function

    Private Shared Function ReadAuthorizedRangeSet(sources As IEnumerable(Of Range), limits As InputSizeLimits, cancellation As CancellationToken) As SpreadsheetRangeSetData
        If sources Is Nothing Then Throw New ArgumentNullException(NameOf(sources))
        Dim budget As InputAcquisitionBudget = WindowsBudget(limits, cancellation)
        Dim areas As New List(Of Range)()
        Dim references As New List(Of SpreadsheetRangeReference)()
        For Each source As Range In sources
            budget.Checkpoint()
            If source Is Nothing Then Throw New ArgumentException("A source range is missing.", NameOf(sources))
            For index As Integer = 1 To source.Areas.Count
                Dim area As Range = source.Areas.Item(index)
                Dim reference As SpreadsheetRangeReference = ToRangeReference(area)
                PreflightWindowsRange(reference, budget, limits)
                areas.Add(area)
                references.Add(reference)
            Next
        Next
        If areas.Count = 0 Then Throw New ArgumentException("At least one range is required.", NameOf(sources))
        Dim result As New SpreadsheetRangeSetData()
        For index As Integer = 0 To areas.Count - 1
            VerifyReference(references(index), ToRangeReference(areas(index)))
            result.Ranges.Add(ReadRange(areas(index), references(index), budget))
        Next
        budget.Checkpoint()
        Return result
    End Function

    ''' <summary>Acquire an aligned dataset within its physical row-major input allowance.
    ''' The last incomplete physical record is transferred for the prefix, then excluded.</summary>
    Friend Shared Function ReadAlignedPrefix(areas As Range(), maximum As Long?, cancellation As CancellationToken,
                                              ByRef prefix As IWorksheetInputPrefix,
                                              Optional allowEmpty As Boolean = False) As SpreadsheetRangeSetData
        If maximum = 0L Then
            Dim empty As New WorksheetCellAllowance(1L)
            empty.Consume(1)
            Return ReadAlignedAcquisition(areas, empty, cancellation, prefix, allowEmpty)
        End If
        Return ReadAlignedAcquisition(areas, New WorksheetCellAllowance(maximum), cancellation, prefix, allowEmpty)
    End Function

    Friend Shared Function ReadAlignedAcquisition(areas As Range(), allowance As WorksheetCellAllowance, cancellation As CancellationToken,
                                                  ByRef prefix As IWorksheetInputPrefix,
                                                  Optional allowEmpty As Boolean = False) As SpreadsheetRangeSetData
        prefix = Nothing
        If Not allowance.Maximum.HasValue Then Return ReadAuthorizedRangeSet(areas, InputSizeLimits.NativeWorksheet, cancellation)
        If areas Is Nothing OrElse areas.Length = 0 Then Throw New ArgumentException("Select an input range.")
        Dim references = areas.Select(Function(area) ToRangeReference(area)).ToArray()
        Dim sheet = DirectCast(areas(0).Worksheet, Worksheet)
        If areas.Any(Function(area) Not Object.ReferenceEquals(area.Worksheet, sheet) OrElse Not Object.Equals(area.MergeCells, False)) Then
            Throw New ArgumentException("Select unmerged input cells on one worksheet.")
        End If
        Dim selectedTransfers As New List(Of Range)
        Dim completeExtent As New List(Of Tuple(Of Integer, Integer, Integer))
        Dim reservation = allowance.BeginAcquisition()
        Dim workbookId = WindowsWorksheetIo.Identity(sheet.Parent), sheetId = WindowsWorksheetIo.Identity(sheet)
        If areas.Length = 1 Then
            Dim reference = references(0)
            Dim rectangle = reservation.AdmitRectangle(workbookId, sheetId, reference.RowCount,
                Enumerable.Range(reference.StartColumn, reference.ColumnCount).ToArray(),
                Enumerable.Repeat(reference.StartRow, reference.ColumnCount).ToArray())
            prefix = rectangle
            If rectangle.CompleteRows > 0 Then
                selectedTransfers.Add(sheet.Range(BoundedCoordinateAddress(reference.StartRow, reference.StartColumn,
                    rectangle.CompleteRows, reference.ColumnCount)))
            End If
            If rectangle.PartialColumns > 0 Then
                selectedTransfers.Add(sheet.Range(BoundedCoordinateAddress(reference.StartRow + rectangle.CompleteRows,
                    reference.StartColumn, 1, rectangle.PartialColumns)))
            End If
            If selectedTransfers.Count = 0 Then Return RequireAlignedRecords(prefix, allowEmpty)
            Dim snapshots = ReadAuthorizedRangeSet(selectedTransfers, InputSizeLimits.NativeWorksheet, cancellation)
            VerifyReference(reference, ToRangeReference(areas(0)))
            allowance.CommitAcquisition(reservation)
            If rectangle.CompleteRows > 0 Then
                Return New SpreadsheetRangeSetData With {.Ranges = {snapshots.Ranges(0)}.ToList()}
            End If
            Return RequireAlignedRecords(prefix, allowEmpty)
        End If

        Dim aligned As New AlignedWorksheetColumnPrefix(references, reservation.Remaining.Value, reservation, workbookId, sheetId)
        prefix = aligned
        ' Merge overlapping portions of the same column so that repeated physical
        ' values are transferred once. Role order is preserved in the returned areas.
        For Each group In references.GroupBy(Function(reference) reference.StartColumn).OrderBy(Function(entry) entry.Key)
            Dim start = 0, finish = 0
            For Each reference In group.OrderBy(Function(entry) entry.StartRow)
                Dim ending = Math.Min(reference.StartRow + reference.RowCount, aligned.CutoffRow)
                If ending <= reference.StartRow Then Continue For
                If start = 0 OrElse reference.StartRow > finish Then
                    If start > 0 Then completeExtent.Add(Tuple.Create(start, group.Key, finish))
                    start = reference.StartRow
                    finish = ending
                Else
                    finish = Math.Max(finish, ending)
                End If
            Next
            If start > 0 Then completeExtent.Add(Tuple.Create(start, group.Key, finish))
        Next
        For Each span In completeExtent
            selectedTransfers.Add(sheet.Range(BoundedCoordinateAddress(span.Item1, span.Item2, span.Item3 - span.Item1, 1)))
        Next
        For Each column In aligned.PartialColumns
            selectedTransfers.Add(sheet.Range(BoundedCoordinateAddress(aligned.CutoffRow, column, 1, 1)))
        Next
        Dim transferred As SpreadsheetRangeSetData = Nothing
        If selectedTransfers.Count > 0 Then transferred = ReadAuthorizedRangeSet(selectedTransfers, InputSizeLimits.NativeWorksheet, cancellation)
        For index = 0 To areas.Length - 1
            VerifyReference(references(index), ToRangeReference(areas(index)))
        Next
        If aligned.CompleteIntersectionRows = 0 Then
            Dim empty = RequireAlignedRecords(prefix, allowEmpty)
            If transferred IsNot Nothing Then allowance.CommitAcquisition(reservation)
            Return empty
        End If
        Dim roles As New List(Of SpreadsheetRangeData)
        For index = 0 To references.Length - 1
            Dim reference = references(index)
            Dim rows = aligned.CompleteRowsByRole(index)
            Dim part = completeExtent.FindIndex(Function(span) span.Item2 = reference.StartColumn AndAlso
                span.Item1 <= reference.StartRow AndAlso span.Item3 >= reference.StartRow + rows)
            Dim source = transferred.Ranges(part)
            roles.Add(New SpreadsheetRangeData With {.StartRow = reference.StartRow, .StartColumn = reference.StartColumn,
                .RowCount = rows, .ColumnCount = 1, .Address = BoundedCoordinateAddress(reference.StartRow, reference.StartColumn, rows, 1),
                .WorkbookId = source.WorkbookId, .WorkbookName = source.WorkbookName, .WorksheetId = source.WorksheetId,
                .WorksheetName = source.WorksheetName, .DateSystem = source.DateSystem, .DateSerialOrigin = source.DateSerialOrigin,
                .AddressDialect = source.AddressDialect, .Rows = source.Rows.GetRange(reference.StartRow - source.StartRow, rows)})
        Next
        allowance.CommitAcquisition(reservation)
        Return New SpreadsheetRangeSetData With {.Ranges = roles}
    End Function

    Private Shared Function RequireAlignedRecords(prefix As IWorksheetInputPrefix, allowEmpty As Boolean) As SpreadsheetRangeSetData
        If allowEmpty Then Return New SpreadsheetRangeSetData()
        Throw New ArgumentException(prefix.Describe("the selection") & " No complete worksheet row can be analyzed.")
    End Function

    ''' <summary>Budget complete multivariate observation rows across two roles.
    ''' An essential reference vector precedes observations in the one-sample mode.</summary>
    Friend Shared Function ReadObservationRows(roles As Range()(), maximum As Long, referenceFirst As Boolean,
                                               cancellation As CancellationToken, ByRef warning As String) As SpreadsheetRangeSetData()
        Dim retained As Long
        Return ReadCountedObservationRows(roles, maximum, referenceFirst, cancellation, warning, retained)
    End Function

    Friend Shared Function ReadCountedObservationRows(roles As Range()(), maximum As Long, referenceFirst As Boolean,
                                                      cancellation As CancellationToken, ByRef warning As String,
                                                      ByRef transferredPositions As Long,
                                                      Optional allowance As WorksheetCellAllowance = Nothing) As SpreadsheetRangeSetData()
        Dim sheet = DirectCast(roles(0)(0).Worksheet, Worksheet)
        Dim workbookId = WindowsWorksheetIo.Identity(sheet.Parent), sheetId = WindowsWorksheetIo.Identity(sheet)
        Dim axes = roles.Select(Function(role) role.Select(Function(area) ToRangeReference(area)).ToArray()).ToArray()
        For index = 0 To 1
            Dim first = axes(index)(0)
            If roles(index).Any(Function(area) Not Object.ReferenceEquals(area.Worksheet, sheet)) OrElse
               axes(index).Any(Function(area) area.ColumnCount <> 1 OrElse area.StartRow <> first.StartRow OrElse area.RowCount <> first.RowCount) OrElse
               axes(index).Select(Function(area) area.StartColumn).Distinct().Count() <> axes(index).Length Then
                Throw New ArgumentException("Select disjoint columns of equal extent within each sample, on one worksheet.")
            End If
        Next
        If referenceFirst AndAlso axes(1)(0).RowCount <> 1 Then Throw New ArgumentException("The specified reference must be one worksheet row.")
        Dim starts = {axes(0)(0).StartRow, axes(1)(0).StartRow}
        Dim lengths = {axes(0)(0).RowCount, axes(1)(0).RowCount}
        Dim columns = axes.Select(Function(role) role.Select(Function(area) area.StartColumn).OrderBy(Function(column) column).ToArray()).ToArray()
        Dim overlap = Math.Max(0, Math.Min(starts(0) + lengths(0), starts(1) + lengths(1)) - Math.Max(starts(0), starts(1)))
        Dim requested = CLng(lengths(0)) * columns(0).Length + CLng(lengths(1)) * columns(1).Length -
            CLng(overlap) * columns(0).Intersect(columns(1)).Count()
        Dim retained As Long = 0, debited As Long = 0
        Dim complete = {0, 0}, partialWidths = {0, 0}
        Dim sharedColumns As New HashSet(Of Integer)(columns(0).Intersect(columns(1)))
        Dim takeRow As Func(Of Integer, Boolean) =
            Function(role)
                cancellation.ThrowIfCancellationRequested()
                Dim other = 1 - role, row = starts(role) + complete(role)
                Dim covered = row >= starts(other) AndAlso row < starts(other) + complete(other)
                For Each column In columns(role)
                    If Not covered OrElse Not sharedColumns.Contains(column) Then
                        Dim alreadyAdmitted = allowance IsNot Nothing AndAlso allowance.IsAdmitted(workbookId, sheetId, row, column)
                        If Not alreadyAdmitted Then
                            If debited = maximum Then Return False
                            debited += 1
                        End If
                        retained += 1
                    End If
                    partialWidths(role) += 1
                Next
                partialWidths(role) = 0
                complete(role) += 1
                Return True
            End Function
        Dim canContinue = Not referenceFirst OrElse takeRow(1)
        While canContinue AndAlso (complete(0) < lengths(0) OrElse complete(1) < lengths(1))
            For role = 0 To 1
                If complete(role) = lengths(role) Then Continue For
                If Not takeRow(role) Then
                    canContinue = False
                    Exit For
                End If
            Next
        End While

        ' Coalesce physical intervals before sending values. A cell shared by the
        ' two observation roles is transferred once and retains both identities.
        Dim transfers As New List(Of Range)
        For Each column In columns.SelectMany(Function(role) role).Distinct().OrderBy(Function(value) value)
            Dim intervals = Enumerable.Range(0, 2).Where(Function(role) columns(role).Contains(column)).
                Select(Function(role) Tuple.Create(starts(role), starts(role) + complete(role) +
                    If(Array.IndexOf(columns(role), column) < partialWidths(role), 1, 0))).
                Where(Function(span) span.Item1 < span.Item2).OrderBy(Function(span) span.Item1)
            Dim first = 0, afterLast = 0
            For Each interval In intervals
                If interval.Item1 > afterLast Then
                    If first > 0 Then transfers.Add(sheet.Range(BoundedCoordinateAddress(first, column, afterLast - first, 1)))
                    first = interval.Item1
                End If
                afterLast = Math.Max(afterLast, interval.Item2)
            Next
            If first > 0 Then transfers.Add(sheet.Range(BoundedCoordinateAddress(first, column, afterLast - first, 1)))
        Next
        If transfers.Count = 0 Then
            Throw New ArgumentException(If(referenceFirst, "The required reference vector is incomplete.",
                "The remaining worksheet allowance cannot admit a complete observation."))
        End If
        Dim reservation As WorksheetCellAllowance = Nothing
        If allowance IsNot Nothing Then
            reservation = allowance.BeginAcquisition()
            For Each transfer In transfers
                Dim reference = ToRangeReference(transfer)
                Dim planned = reservation.AdmitRectangle(workbookId, sheetId, reference.RowCount,
                    {reference.StartColumn}, {reference.StartRow})
                If planned.WasTruncated Then Throw New InvalidOperationException("Worksheet observation coverage changed during planning.")
            Next
        End If
        Dim snapshots = ReadAuthorizedRangeSet(transfers, InputSizeLimits.NativeWorksheet, cancellation)
        transferredPositions = retained
        If retained < requested Then warning = $"Input truncated. Read {retained} of {requested} cells at the configured limit {maximum}. " &
            $"Omitted {requested - retained} cells. Complete worksheet records by input: {complete(0)}, {complete(1)}. " &
            $"Excluded {partialWidths.Where(Function(count) count > 0).Count()} partial records. Results apply only to the retained observations. Increase Input in Options to include more data."
        If complete.Any(Function(rows) rows = 0) Then
            Throw New ArgumentException(warning & If(referenceFirst AndAlso complete(1) = 0,
                " The required reference vector is incomplete.", " Each input requires at least one complete row."))
        End If
        Dim results(1) As SpreadsheetRangeSetData
        For role = 0 To 1
            results(role) = New SpreadsheetRangeSetData()
            Dim row = starts(role), count = complete(role)
            For Each area In axes(role)
                Dim snapshot = snapshots.Ranges.First(Function(part) part.StartColumn = area.StartColumn AndAlso
                    part.StartRow <= row AndAlso part.StartRow + part.RowCount >= row + count)
                results(role).Ranges.Add(New SpreadsheetRangeData With {.StartRow = row, .StartColumn = area.StartColumn,
                    .RowCount = count, .ColumnCount = 1, .Address = BoundedCoordinateAddress(row, area.StartColumn, count, 1),
                    .WorkbookId = snapshot.WorkbookId, .WorkbookName = snapshot.WorkbookName, .WorksheetId = snapshot.WorksheetId,
                    .WorksheetName = snapshot.WorksheetName, .DateSystem = snapshot.DateSystem, .DateSerialOrigin = snapshot.DateSerialOrigin,
                    .AddressDialect = snapshot.AddressDialect, .Rows = snapshot.Rows.GetRange(row - snapshot.StartRow, count)})
            Next
        Next
        If reservation IsNot Nothing Then allowance.CommitAcquisition(reservation)
        Return results
    End Function

    ''' <summary>One allowance across independent sample roles. Read the union in
    ''' bounded transfers and return role-specific views without moving rows.</summary>
    Friend Shared Function ReadIndependentColumns(areas As Range(), maximum As Long, cancellation As CancellationToken,
                                                  ByRef plan As WorksheetColumnReadPlan,
                                                  Optional allowance As WorksheetCellAllowance = Nothing) As SpreadsheetRangeData()
        If areas Is Nothing OrElse areas.Length = 0 Then Throw New ArgumentException("Select the sample columns.")
        Dim references = areas.Select(Function(area)
                                          If area.Columns.Count <> 1 OrElse Not Object.Equals(area.MergeCells, False) Then
                                              Throw New ArgumentException("Select one unmerged column per sample.")
                                          End If
                                          Dim reference = ToRangeReference(area)
                                          reference.WorkbookId = WindowsWorksheetIo.Identity(area.Worksheet.Parent)
                                          reference.WorksheetId = WindowsWorksheetIo.Identity(area.Worksheet)
                                          Return reference
                                      End Function).ToArray()
        Dim reservation = allowance?.BeginAcquisition()
        plan = New WorksheetColumnReadPlan(references, maximum, independent:=True, allowance:=reservation)
        Dim transfers As New List(Of Tuple(Of WorksheetColumnSpan, SpreadsheetRangeData))
        For Each span In plan.Transfers
            cancellation.ThrowIfCancellationRequested()
            Dim role = Array.FindIndex(references, Function(source) source.WorkbookId = span.WorkbookId AndAlso
                source.WorksheetId = span.SheetId AndAlso source.WorksheetName = span.SheetName)
            Dim sheet = DirectCast(areas(role).Worksheet, Worksheet)
            Dim block = sheet.Range(BoundedCoordinateAddress(span.FirstRow, span.Column, span.Rows, 1))
            If Not Object.Equals(block.MergeCells, False) Then Throw New ArgumentException("A sample contains merged cells.")
            transfers.Add(Tuple.Create(span, ReadAuthorizedRange(block, InputSizeLimits.NativeWorksheet, cancellation)))
        Next
        Dim retained(areas.Length - 1) As SpreadsheetRangeData
        For role = 0 To references.Length - 1
            Dim reference = references(role), rows = plan.RoleRows(role)
            Dim current = ToRangeReference(areas(role))
            current.WorkbookId = WindowsWorksheetIo.Identity(areas(role).Worksheet.Parent)
            current.WorksheetId = WindowsWorksheetIo.Identity(areas(role).Worksheet)
            VerifyReference(reference, current)
            If rows = 0 Then Continue For
            Dim part = transfers.First(Function(candidate) candidate.Item1.WorkbookId = reference.WorkbookId AndAlso
                candidate.Item1.SheetId = reference.WorksheetId AndAlso candidate.Item1.SheetName = reference.WorksheetName AndAlso
                candidate.Item1.Column = reference.StartColumn AndAlso
                candidate.Item1.FirstRow <= reference.StartRow AndAlso
                candidate.Item1.FirstRow + candidate.Item1.Rows >= reference.StartRow + rows).Item2
            retained(role) = New SpreadsheetRangeData With {.StartRow = reference.StartRow, .StartColumn = reference.StartColumn,
                .RowCount = rows, .ColumnCount = 1, .Address = BoundedCoordinateAddress(reference.StartRow, reference.StartColumn, rows, 1),
                .WorkbookId = part.WorkbookId, .WorkbookName = part.WorkbookName, .WorksheetId = part.WorksheetId,
                .WorksheetName = part.WorksheetName, .DateSystem = part.DateSystem, .DateSerialOrigin = part.DateSerialOrigin,
                .AddressDialect = part.AddressDialect, .Rows = part.Rows.GetRange(reference.StartRow - part.StartRow, rows)}
        Next
        If reservation IsNot Nothing Then allowance.CommitAcquisition(reservation)
        Return retained
    End Function

    ''' <summary>Read explicit ordered rectangles, including different sheets in the supplied workbook.</summary>
    Public Shared Function ToRangeSetData(selection As SpreadsheetRangeSelection, book As Workbook) As SpreadsheetRangeSetData
        Return ToRangeSetData(selection, book, InputSizeLimits.NativeWorksheet, CancellationToken.None)
    End Function

    Public Shared Function ToRangeSetData(selection As SpreadsheetRangeSelection, book As Workbook,
                                        limits As InputSizeLimits, cancellation As CancellationToken) As SpreadsheetRangeSetData
        If book Is Nothing Then Throw New ArgumentNullException(NameOf(book))
        Dim budget As InputAcquisitionBudget = WindowsBudget(limits, cancellation)
        Dim references As List(Of SpreadsheetRangeReference) = PreflightSelection(selection, budget, limits)
        Dim sources As New List(Of Range)()
        Dim hostReferences As New List(Of SpreadsheetRangeReference)()
        For Each reference As SpreadsheetRangeReference In references
            budget.Checkpoint()
            If reference.WorkbookName.Length > 0 AndAlso Not String.Equals(reference.WorkbookName, book.Name, StringComparison.OrdinalIgnoreCase) Then
                Throw New ArgumentException("The requested workbook is not the supplied workbook.")
            End If
            Dim sheet As Worksheet = DirectCast(book.Worksheets.Item(reference.WorksheetName), Worksheet)
            Dim source As Range = sheet.Range(reference.Address)
            hostReferences.Add(VerifiedSnapshotReference(reference, ToRangeReference(source)))
            sources.Add(source)
        Next
        Dim result As New SpreadsheetRangeSetData With {.SelectionId = If(selection.SelectionId, String.Empty)}
        Dim input = WindowsWorksheetIo.Capture().Input
        If input.Maximum.HasValue Then
            Dim captured = ReadRetainedRectangles(sources, limits, cancellation, input)
            captured.SelectionId = result.SelectionId
            Return captured
        End If
        For index As Integer = 0 To sources.Count - 1
            VerifyReference(hostReferences(index), ToRangeReference(sources(index)))
            result.Ranges.Add(ReadRange(sources(index), hostReferences(index), budget))
        Next
        budget.Checkpoint()
        Return result
    End Function

    ' The callback isolates COM from controlled host-value tests without introducing a provider hierarchy.
    Friend Shared Function SnapshotSelection(selection As SpreadsheetRangeSelection,
                                            acquire As Func(Of SpreadsheetRangeReference, SpreadsheetRangeData),
                                            Optional limits As InputSizeLimits = Nothing,
                                            Optional cancellation As CancellationToken = Nothing) As SpreadsheetRangeSetData
        Dim budget As InputAcquisitionBudget = WindowsBudget(limits, cancellation)
        Dim references As List(Of SpreadsheetRangeReference) = PreflightSelection(selection, budget, limits)
        If acquire Is Nothing Then Throw New ArgumentNullException(NameOf(acquire))
        Dim result As New SpreadsheetRangeSetData With {.SelectionId = If(selection.SelectionId, String.Empty)}
        For Each reference As SpreadsheetRangeReference In references
            budget.Checkpoint()
            ' Keep a private expected identity; the callback must not mutate its
            ' own verification authority or a previously accepted payload.
            Dim expected As SpreadsheetRangeReference = ValidateAcquisitionReference(reference)
            Dim snapshot As SpreadsheetRangeData = acquire(ValidateAcquisitionReference(reference))
            budget.Checkpoint()
            If snapshot Is Nothing OrElse snapshot.StartRow <> expected.StartRow OrElse snapshot.StartColumn <> expected.StartColumn OrElse
                snapshot.RowCount <> expected.RowCount OrElse snapshot.ColumnCount <> expected.ColumnCount Then
                Throw New ArgumentException("Observed snapshot coordinates disagree with the requested selection.")
            End If
            VerifyReference(expected, ValidateAcquisitionReference(snapshot.ToReference()))
            snapshot = WindowsSpreadsheetTransport.Require(SpreadsheetSelectionTransport.Capture(snapshot)).Data
            ' SelectionId is caller correlation metadata, not a host-issued revision token.
            snapshot.SelectionId = If(expected.SelectionId, String.Empty)
            result.Ranges.Add(snapshot)
        Next
        Return result
    End Function

    Private Shared Function PreflightSelection(selection As SpreadsheetRangeSelection, budget As InputAcquisitionBudget,
                                              limits As InputSizeLimits) As List(Of SpreadsheetRangeReference)
        If selection Is Nothing Then Throw New ArgumentNullException(NameOf(selection))
        selection.Validate()
        ' Validate every request before accessing COM or reading any cell values.
        Dim references As New List(Of SpreadsheetRangeReference)()
        For Each reference As SpreadsheetRangeReference In selection.Ranges
            Dim normalized As SpreadsheetRangeReference = ValidateAcquisitionReference(reference)
            PreflightWindowsRange(normalized, budget, limits)
            references.Add(normalized)
        Next
        Return references
    End Function

    Private Shared Function WindowsBudget(limits As InputSizeLimits, cancellation As CancellationToken) As InputAcquisitionBudget
        Return New InputAcquisitionBudget(If(limits, New InputSizeLimits(maxChunkCells:=10000)), cancellation)
    End Function

    Private Shared Sub PreflightWindowsRange(reference As SpreadsheetRangeReference, budget As InputAcquisitionBudget, limits As InputSizeLimits)
        budget.AddRange(reference.RowCount, reference.ColumnCount)
        ' The native worksheet reader splits transfers after preflighting all areas.
        If limits Is InputSizeLimits.NativeWorksheet Then Return
        Dim maximum As Long = Math.Min(10000, If(limits Is Nothing, 10000, limits.MaxChunkCells))
        Dim cells As Long = CLng(reference.RowCount) * reference.ColumnCount
        If cells > maximum Then
            Throw New SpreadsheetInputValidationException(New SpreadsheetValidationReport(
                {New SpreadsheetValidationIssue("input.windows-response", SpreadsheetValidationSeverity.Error,
                    String.Format(CultureInfo.InvariantCulture, "Windows lossless acquisition requested {0} cells; allowed {1} per unchunked Value2 read. Select smaller rectangles.", cells, maximum), "maxChunkCells")}))
        End If
    End Sub

    ' Test seam used by the live Value2 path: preflight must precede the delegate.
    Friend Shared Function SnapshotValueReader(reference As SpreadsheetRangeReference, readValues As Func(Of Object),
                                               numberFormatAt As Func(Of Integer, Integer, String),
                                               errorTextAt As Func(Of Integer, Integer, String), dateSystem As SpreadsheetDateSystem,
                                               Optional budget As InputAcquisitionBudget = Nothing) As SpreadsheetRangeData
        Dim operation As InputAcquisitionBudget = budget
        If operation Is Nothing Then
            operation = WindowsBudget(Nothing, CancellationToken.None)
            PreflightWindowsRange(ValidateAcquisitionReference(reference), operation, Nothing)
        End If
        operation.Checkpoint()
        Dim values As Object = readValues()
        operation.Checkpoint()
        Dim result As SpreadsheetRangeData = SnapshotValues(reference, values, numberFormatAt, errorTextAt, dateSystem, operation)
        operation.Checkpoint()
        Return result
    End Function

    Friend Shared Function ValidateAcquisitionReference(reference As SpreadsheetRangeReference) As SpreadsheetRangeReference
        If reference Is Nothing Then Throw New ArgumentNullException(NameOf(reference))
        If reference.AddressDialect <> SpreadsheetAddressDialect.ExcelA1 Then Throw New ArgumentException("Windows acquisition requires Excel A1 references.")
        If Not String.IsNullOrEmpty(reference.WorkbookId) Then Throw New ArgumentException("A workbook ID cannot be verified by this Windows adapter.")
        If Not String.IsNullOrEmpty(reference.SelectionRevision) Then Throw New ArgumentException("A selection revision cannot be verified by this Windows adapter.")
        Dim normalized As SpreadsheetRangeReference = SpreadsheetRangeReference.FromAddress(reference.Address, reference.WorksheetName, reference.WorkbookName)
        If String.IsNullOrWhiteSpace(normalized.WorksheetName) Then Throw New ArgumentException("A worksheet name is required.")
        CheckCoordinate(reference.StartRow, normalized.StartRow)
        CheckCoordinate(reference.StartColumn, normalized.StartColumn)
        CheckCoordinate(reference.RowCount, normalized.RowCount)
        CheckCoordinate(reference.ColumnCount, normalized.ColumnCount)
        normalized.WorksheetId = If(reference.WorksheetId, String.Empty)
        normalized.SelectionId = If(reference.SelectionId, String.Empty)
        Return normalized
    End Function

    Private Shared Sub CheckCoordinate(requested As Integer, actual As Integer)
        If requested <> 0 AndAlso requested <> actual Then Throw New ArgumentException("Source coordinates conflict with the requested address.")
    End Sub

    Friend Shared Sub VerifyReference(requested As SpreadsheetRangeReference, actual As SpreadsheetRangeReference)
        If Not String.Equals(requested.WorksheetName, actual.WorksheetName, StringComparison.OrdinalIgnoreCase) OrElse
           (requested.WorksheetId.Length > 0 AndAlso Not String.Equals(requested.WorksheetId, actual.WorksheetId, StringComparison.Ordinal)) OrElse
           (requested.WorkbookName.Length > 0 AndAlso Not String.Equals(requested.WorkbookName, actual.WorkbookName, StringComparison.OrdinalIgnoreCase)) OrElse
           requested.StartRow <> actual.StartRow OrElse requested.StartColumn <> actual.StartColumn OrElse
           requested.RowCount <> actual.RowCount OrElse requested.ColumnCount <> actual.ColumnCount Then
            Throw New ArgumentException("The source identity or coordinates changed; refresh the selection.")
        End If
    End Sub

    Friend Shared Function VerifiedSnapshotReference(requested As SpreadsheetRangeReference,
                                                     actual As SpreadsheetRangeReference) As SpreadsheetRangeReference
        VerifyReference(requested, actual)
        ' Optional request identity fields are constraints, not replacement host provenance.
        actual.SelectionId = If(requested.SelectionId, String.Empty)
        Return actual
    End Function

    ' Controlled Value2 fixtures exercise exactly the conversion used by live COM acquisition.
    ' Array lower bounds are host-defined; scalar Value2 is valid only for a single cell.
    Friend Shared Function SnapshotValues(reference As SpreadsheetRangeReference, values As Object,
                                         numberFormatAt As Func(Of Integer, Integer, String),
                                         errorTextAt As Func(Of Integer, Integer, String),
                                         dateSystem As SpreadsheetDateSystem,
                                         Optional budget As InputAcquisitionBudget = Nothing) As SpreadsheetRangeData
        Dim normalized As SpreadsheetRangeReference = ValidateAcquisitionReference(reference)
        Dim matrix As Array = TryCast(values, Array)
        If matrix IsNot Nothing Then
            If matrix.Rank <> 2 OrElse matrix.GetLength(0) <> normalized.RowCount OrElse matrix.GetLength(1) <> normalized.ColumnCount Then
                Throw New ArgumentException("Host values do not match the range dimensions.", NameOf(values))
            End If
        ElseIf normalized.RowCount <> 1 OrElse normalized.ColumnCount <> 1 Then
            Throw New ArgumentException("A multi-cell range requires a two-dimensional host value array.", NameOf(values))
        End If
        Dim result As New SpreadsheetRangeData With {
            .WorkbookName = normalized.WorkbookName, .WorksheetName = normalized.WorksheetName,
            .WorksheetId = normalized.WorksheetId, .Address = normalized.Address,
            .StartRow = normalized.StartRow, .StartColumn = normalized.StartColumn,
            .RowCount = normalized.RowCount, .ColumnCount = normalized.ColumnCount,
            .DateSystem = dateSystem, .SelectionId = normalized.SelectionId,
            .SelectionRevision = String.Empty
        }
        For row As Integer = 1 To result.RowCount
            If budget IsNot Nothing Then budget.Checkpoint()
            Dim cells As New List(Of SpreadsheetCellValue)()
            For column As Integer = 1 To result.ColumnCount
                Dim value As Object = If(matrix Is Nothing, values,
                    matrix.GetValue(matrix.GetLowerBound(0) + row - 1, matrix.GetLowerBound(1) + column - 1))
                Dim cell As SpreadsheetCellValue = ToSnapshotCell(value, errorTextAt, row, column)
                cell.NumberFormat = If(numberFormatAt Is Nothing, String.Empty, If(numberFormatAt(row, column), String.Empty))
                cells.Add(cell)
            Next
            result.Rows.Add(cells)
        Next
        Return WindowsSpreadsheetTransport.Require(SpreadsheetSelectionTransport.Capture(result)).Data
    End Function

    Friend Shared Function ToSnapshotCell(value As Object, errorTextAt As Func(Of Integer, Integer, String),
                                          row As Integer, column As Integer) As SpreadsheetCellValue
        If value Is Nothing OrElse TypeOf value Is DBNull OrElse TypeOf value Is ExcelEmpty OrElse TypeOf value Is ExcelMissing Then Return SpreadsheetCellValue.BlankCell()
        Dim nativeCode As String = Nothing
        If TypeOf value Is ExcelError Then
            nativeCode = CInt(DirectCast(value, ExcelError)).ToString(CultureInfo.InvariantCulture)
        ElseIf TypeOf value Is ErrorWrapper Then
            nativeCode = DirectCast(value, ErrorWrapper).ErrorCode.ToString(CultureInfo.InvariantCulture)
        ElseIf TypeOf value Is Integer AndAlso (CInt(value) And &HFFFF0000) = &H800A0000 Then
            ' VT_ERROR values returned by Excel COM use the FACILITY_CONTROL HRESULT.
            ' Preserve the supplied HRESULT, including newer Excel errors, without an error-name lookup.
            nativeCode = CInt(value).ToString(CultureInfo.InvariantCulture)
        End If
        If nativeCode IsNot Nothing Then
            Return SpreadsheetCellValue.ErrorCell(If(errorTextAt Is Nothing, String.Empty, errorTextAt(row, column)), nativeCode)
        End If
        If TypeOf value Is String Then Return SpreadsheetCellValue.TextCell(DirectCast(value, String))
        If TypeOf value Is Boolean Then Return SpreadsheetCellValue.BooleanCell(CBool(value))
        Select Case Type.GetTypeCode(value.GetType())
            Case TypeCode.Byte, TypeCode.SByte, TypeCode.Int16, TypeCode.UInt16, TypeCode.Int32, TypeCode.UInt32,
                 TypeCode.Int64, TypeCode.UInt64, TypeCode.Single, TypeCode.Double, TypeCode.Decimal
                Return SpreadsheetCellValue.NumberCell(Convert.ToDouble(value, CultureInfo.InvariantCulture))
            Case Else
                Throw New ArgumentException("Unsupported host cell value type: " & value.GetType().FullName)
        End Select
    End Function

    Public Shared Function ToGroupedNumericData(data As MultiGroupsUnpairedData) As Global.BESHStatNG.Excel.Common.GroupedNumericData
        If data Is Nothing Then Throw New ArgumentNullException(NameOf(data))
        If data.X Is Nothing Then Throw New ArgumentException("Grouped data are missing.", NameOf(data))
        If data.varNames Is Nothing Then Throw New ArgumentException("Group names are missing.", NameOf(data))
        If data.X.Length <> data.varNames.Length Then
            Throw New ArgumentException("The number of groups and group names must match.", NameOf(data))
        End If
        If data.X.Length < 2 Then
            Throw New ArgumentException("At least two groups are required.", NameOf(data))
        End If

        Dim names As String() = DirectCast(data.varNames.Clone(), String())
        Dim groups(data.X.Length - 1)() As Double

        For i As Integer = 0 To data.X.Length - 1
            If data.X(i) Is Nothing Then
                Throw New ArgumentException("Group '" & names(i) & "' has no data array.", NameOf(data))
            End If

            groups(i) = DirectCast(data.X(i).Clone(), Double())
        Next

        Return New Global.BESHStatNG.Excel.Common.GroupedNumericData(names, groups)
    End Function

End Class
