Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG.Excel.Common
Imports InteropExcel = Microsoft.Office.Interop.Excel

''' <summary>One operation's selected plot rectangles, bounded and budgeted before any
''' payload. Value-based plots retain Excel Date/Currency coercion; Sankey retains its
''' existing CoreDataTable importer. Metadata and value callbacks are operation-local.</summary>
Friend NotInheritable Class WindowsPlotInputPlan
    Private ReadOnly references As SpreadsheetRangeReference()
    Private ReadOnly readValue As Func(Of Integer, SpreadsheetRangeReference, Object)
    Private ReadOnly verify As Action
    Private ReadOnly budget As InputAcquisitionBudget
    Private ReadOnly consumed As Boolean()
    Private ReadOnly sourceIndices As Integer()
    Private ReadOnly adjacentHeaderIndices As Dictionary(Of Integer, Integer)
    Private failed As Boolean
    Private reading As Boolean
    Friend Property SourceRanges As IReadOnlyList(Of InteropExcel.Range)

    Private Sub New(planned As SpreadsheetRangeReference(), reader As Func(Of Integer, SpreadsheetRangeReference, Object),
                    ensureCurrent As Action, acquisitionBudget As InputAcquisitionBudget,
                    readerIndices As Integer(), headerIndices As Dictionary(Of Integer, Integer))
        references = planned
        readValue = reader
        verify = ensureCurrent
        budget = acquisitionBudget
        ReDim consumed(planned.Length - 1)
        sourceIndices = readerIndices
        adjacentHeaderIndices = headerIndices
    End Sub

    Friend Shared Function IsWholeColumn(reference As SpreadsheetRangeReference) As Boolean
        Return reference.StartRow = 1 AndAlso reference.RowCount = SpreadsheetRangeAddress.ExcelMaxRows
    End Function

    Friend Shared Function CanShareRows(first As SpreadsheetRangeReference, second As SpreadsheetRangeReference) As Boolean
        If first Is Nothing OrElse second Is Nothing Then Return False
        If IsWholeColumn(first) OrElse IsWholeColumn(second) Then Return True
        Return first.StartRow = second.StartRow AndAlso first.RowCount = second.RowCount
    End Function

    ''' <summary>Actual COM entry. Captures owners once and never activates a workbook.
    ''' Distinct alignment groups permit independent auxiliary observations.</summary>
    Friend Shared Function Create(sources As IEnumerable(Of InteropExcel.Range), groups As Integer(),
                                  Optional checkpoint As Action = Nothing,
                                  Optional useCoreImporter As Boolean = False,
                                  Optional controls As Excel2007RefEdit() = Nothing,
                                  Optional adjacentHeaders As Integer() = Nothing,
                                  Optional allowCrossOwnerGroups As Integer() = Nothing,
                                  Optional rawValue2 As Boolean = False) As WindowsPlotInputPlan
        If sources Is Nothing Then Throw New ArgumentNullException(NameOf(sources))
        checkpoint?.Invoke()
        Dim selected = sources.ToArray()
        Dim original = selected.Select(Function(r) ExcelDnaSharedApplicationAdapter.ToRangeReference(r)).ToArray()
        Dim sheets = selected.Select(Function(r) DirectCast(r.Worksheet, InteropExcel.Worksheet)).ToArray()
        Dim books = sheets.Select(Function(s) DirectCast(s.Parent, InteropExcel.Workbook)).ToArray()
        'Use host height only to recognize a resolved whole-column planning shape.
        'The actual original range remains separate authority for identity checks.
        Dim planning = original.Select(Function(reference, index) WindowsInputRanges.PlanningReference(reference, CInt(sheets(index).Rows.Count))).ToArray()
        If controls IsNot Nothing AndAlso controls.Length <> selected.Length Then Throw New ArgumentException("Plot controls and selected ranges disagree.")
        Dim verifyControls As Action = If(controls Is Nothing, Nothing,
            WindowsInputRanges.CaptureInputContext(controls.Where(Function(control) control IsNot Nothing)))
        Dim ensureCurrent As Action = Sub()
                                          checkpoint?.Invoke()
                                          verifyControls?.Invoke()
                                          For index = 0 To selected.Length - 1
                                              Dim book = books(index), sheet = sheets(index)
                                              If Not Object.ReferenceEquals(book.Application.Workbooks.Item(book.Name), book) OrElse
                                                 Not Object.ReferenceEquals(book.Worksheets.Item(sheet.Name), sheet) OrElse
                                                 Not Object.ReferenceEquals(sheet.Parent, book) Then Throw New ArgumentException("The selected plot workbook or worksheet is no longer available.")
                                              ExcelDnaSharedApplicationAdapter.VerifyReference(original(index), ExcelDnaSharedApplicationAdapter.ToRangeReference(selected(index)))
                                          Next
                                      End Sub
        ensureCurrent()
        Dim input = WindowsWorksheetIo.Capture().Input
        Dim ownerKeys = sheets.Select(Function(sheet, index) Tuple.Create(WindowsWorksheetIo.Identity(books(index)),
                                                                           WindowsWorksheetIo.Identity(sheet))).ToArray()
        Dim plan = Prepare(planning, groups,
            Function(index)
                ensureCurrent()
                Dim last = ExcelDnaDataImporter.LastOccupiedRow(selected(index))
                ensureCurrent()
                Return last
            End Function,
            Function(index, reference)
                ensureCurrent()
                Dim bounded As InteropExcel.Range = sheets(index).Range(reference.Address)
                ExcelDnaSharedApplicationAdapter.VerifyReference(reference, ExcelDnaSharedApplicationAdapter.ToRangeReference(bounded))
                ExcelDnaDataImporter.ValidatePhysicalMergeState(bounded.MergeCells)
                Dim value As Object
                If useCoreImporter AndAlso Not input.Maximum.HasValue Then
                    value = ExcelDnaDataImporter.ImportFromBook(reference.QualifiedAddress, True, books(index)).ObjectMatrix
                ElseIf useCoreImporter OrElse rawValue2 Then
                    value = ReadWorksheetValues(bounded, reference, ensureCurrent, useValue2:=True)
                Else
                    'Keep Value: these plot consumers accept DateTime axis values.
                    value = ReadWorksheetValues(bounded, reference, ensureCurrent)
                End If
                ensureCurrent()
                ExcelDnaSharedApplicationAdapter.VerifyReference(reference, ExcelDnaSharedApplicationAdapter.ToRangeReference(bounded))
                Return value
            End Function, ensureCurrent, limits:=InputSizeLimits.NativeWorksheet, adjacentHeaders:=adjacentHeaders, allowCrossOwnerGroups:=allowCrossOwnerGroups,
            validateEffective:=Sub(index, reference)
                                   ensureCurrent()
                                   Dim bounded As InteropExcel.Range = sheets(index).Range(reference.Address)
                                   ExcelDnaSharedApplicationAdapter.VerifyReference(reference, ExcelDnaSharedApplicationAdapter.ToRangeReference(bounded))
                                   ExcelDnaDataImporter.ValidatePhysicalMergeState(bounded.MergeCells)
                                   ensureCurrent()
                               End Sub, worksheetInput:=input, ownerKeys:=ownerKeys)
        plan.SourceRanges = Array.AsReadOnly(selected)
        Return plan
    End Function

    ''' <summary>The shipping metadata/value boundary used by managed host-free tests.
    ''' All groups are planned and all quotas checked before the first reader callback.</summary>
    Friend Shared Function Prepare(selected As IReadOnlyList(Of SpreadsheetRangeReference), groups As Integer(),
                                   lastOccupied As Func(Of Integer, Integer),
                                   reader As Func(Of Integer, SpreadsheetRangeReference, Object),
                                   Optional ensureCurrent As Action = Nothing,
                                   Optional limits As InputSizeLimits = Nothing,
                                   Optional adjacentHeaders As Integer() = Nothing,
                                   Optional allowCrossOwnerGroups As Integer() = Nothing,
                                   Optional validateEffective As Action(Of Integer, SpreadsheetRangeReference) = Nothing,
                                   Optional worksheetInput As WorksheetCellAllowance = Nothing,
                                   Optional ownerKeys As IReadOnlyList(Of Tuple(Of String, String)) = Nothing) As WindowsPlotInputPlan
        If selected Is Nothing OrElse selected.Count = 0 Then Throw New ArgumentException("Select plot input ranges.")
        If groups Is Nothing OrElse groups.Length <> selected.Count Then Throw New ArgumentException("Each plot input requires an alignment group.")
        Dim alignmentGroups = CType(groups.Clone(), Integer())
        Dim crossOwnerGroups = If(allowCrossOwnerGroups Is Nothing, Array.Empty(Of Integer)(), CType(allowCrossOwnerGroups.Clone(), Integer()))
        Dim headers = If(adjacentHeaders Is Nothing, Array.Empty(Of Integer)(), CType(adjacentHeaders.Clone(), Integer()))
        If headers.Distinct().Count() <> headers.Length OrElse headers.Any(Function(i) i < 0 OrElse i >= selected.Count) Then Throw New ArgumentException("Adjacent header roles must identify distinct selected inputs.")
        If lastOccupied Is Nothing OrElse reader Is Nothing Then Throw New ArgumentNullException("Plot metadata and value readers are required.")
        'Freeze every reference before invoking even the caller's first checkpoint.
        'A cooperative callback must not be able to redefine later selected roles.
        Dim originals(selected.Count - 1) As SpreadsheetRangeReference
        For index = 0 To selected.Count - 1
            If selected(index) Is Nothing Then Throw New ArgumentException("A plot input range is missing.")
            originals(index) = CopyReference(selected(index))
        Next
        Dim current = If(ensureCurrent, Sub()
                                      End Sub)
        current()
        Dim acquisitionBudget As New InputAcquisitionBudget(limits)
        Dim minimum As New InputAcquisitionBudget(limits)
        For index = 0 To originals.Length - 1
            current()
            minimum.AddRange(1, originals(index).ColumnCount)
        Next
        Dim occupied(selected.Count - 1) As Integer
        For index = 0 To originals.Length - 1
            current()
            If IsWholeColumn(originals(index)) Then
                occupied(index) = lastOccupied(index)
                current()
                If occupied(index) < 1 OrElse occupied(index) > SpreadsheetRangeAddress.ExcelMaxRows Then Throw New ArgumentException("The occupied plot row bound is invalid.")
            End If
        Next
        Dim planned(originals.Length - 1) As SpreadsheetRangeReference
        For Each group In alignmentGroups.Distinct()
            Dim indices = Enumerable.Range(0, alignmentGroups.Length).Where(Function(i) alignmentGroups(i) = group).ToArray()
            Dim first = originals(indices(0)), hasWhole = indices.Any(Function(i) IsWholeColumn(originals(i)))
            Dim firstRow = 1, lastRow = If(hasWhole, indices.Where(Function(i) IsWholeColumn(originals(i))).Max(Function(i) occupied(i)), first.StartRow + first.RowCount - 1)
            If Not hasWhole Then firstRow = first.StartRow
            For Each index In indices
                Dim reference = originals(index)
                If Not crossOwnerGroups.Contains(group) AndAlso Not SameOwner(first, reference) Then Throw New ArgumentException("Aligned plot inputs must belong to the same selected workbook and worksheet.")
                If Not hasWhole AndAlso Not CanShareRows(first, reference) Then Throw New ArgumentException("Aligned plot input ranges must start on the same row and contain the same number of rows.")
                If Not IsWholeColumn(reference) Then
                    firstRow = Math.Max(firstRow, reference.StartRow)
                    lastRow = Math.Min(lastRow, reference.StartRow + reference.RowCount - 1)
                End If
            Next
            If lastRow < firstRow Then Throw New ArgumentException("The selected plot inputs have no common physical data rows.")
            For Each index In indices
                Dim reference = CopyReference(originals(index))
                reference.StartRow = firstRow
                reference.RowCount = lastRow - firstRow + 1
                reference.Address = ExcelDnaSharedApplicationAdapter.BoundedCoordinateAddress(firstRow, reference.StartColumn, reference.RowCount, reference.ColumnCount)
                acquisitionBudget.AddRange(reference.RowCount, reference.ColumnCount)
                Dim maximum As Long = Math.Min(10000L, If(limits Is Nothing, 10000L, CLng(limits.MaxChunkCells)))
                If limits IsNot InputSizeLimits.NativeWorksheet AndAlso CLng(reference.RowCount) * reference.ColumnCount > maximum Then Throw New ArgumentException("Windows plot input exceeds the permitted unchunked read size. Select smaller ranges.")
                planned(index) = reference
            Next
        Next
        Dim allReferences As New List(Of SpreadsheetRangeReference)(planned)
        Dim readerIndices As New List(Of Integer)(Enumerable.Range(0, planned.Length))
        Dim partialReads As New List(Of KeyValuePair(Of Integer, SpreadsheetRangeReference))
        Dim warnings As New List(Of String)
        Dim reservation As WorksheetCellAllowance = Nothing
        Dim coordinate As Func(Of Integer, Integer, Tuple(Of String, String, Integer)) =
            Function(index, column)
                Dim reference = planned(index)
                Dim owner = If(ownerKeys Is Nothing,
                    Tuple.Create(If(String.IsNullOrEmpty(reference.WorkbookId), "book:" & reference.WorkbookName, reference.WorkbookId),
                                 If(String.IsNullOrEmpty(reference.WorksheetId), "sheet:" & reference.WorksheetName, reference.WorksheetId)),
                    ownerKeys(index))
                Return Tuple.Create(owner.Item1, owner.Item2, column)
            End Function
        If worksheetInput IsNot Nothing AndAlso worksheetInput.Maximum.HasValue Then
            reservation = worksheetInput.BeginAcquisition()
            For Each group In alignmentGroups.Distinct()
                Dim indices = Enumerable.Range(0, alignmentGroups.Length).Where(Function(i) alignmentGroups(i) = group).ToArray()
                Dim first = planned(indices(0))
                Dim columnRoles As New Dictionary(Of Tuple(Of String, String, Integer), Integer)
                Dim crossOwner = indices.Any(Function(i) Not SameOwner(first, planned(i)))
                For Each index In indices
                    Dim reference = planned(index)
                    For column = reference.StartColumn To reference.StartColumn + reference.ColumnCount - 1
                        Dim key = coordinate(index, column)
                        If Not columnRoles.ContainsKey(key) Then columnRoles.Add(key, index)
                    Next
                Next
                Dim axes = If(crossOwner, columnRoles.ToArray(), columnRoles.OrderBy(Function(role) role.Key.Item3).ToArray())
                Dim extract = reservation.AdmitColumnRoles(first.RowCount, axes.Select(Function(role) role.Key).ToArray(),
                    Enumerable.Repeat(first.StartRow, axes.Length).ToArray())
                If Not extract.WasTruncated Then Continue For
                warnings.Add(extract.Describe(String.Join(", ", indices.Select(Function(i) planned(i).QualifiedAddress))))
                For Each physical In axes.Take(extract.PartialColumns)
                    Dim lastTile = CopyReference(planned(physical.Value))
                    lastTile.StartRow = first.StartRow + extract.CompleteRows
                    lastTile.RowCount = 1
                    lastTile.StartColumn = physical.Key.Item3
                    lastTile.ColumnCount = 1
                    lastTile.Address = ExcelDnaSharedApplicationAdapter.BoundedCoordinateAddress(lastTile.StartRow, lastTile.StartColumn, 1, 1)
                    partialReads.Add(New KeyValuePair(Of Integer, SpreadsheetRangeReference)(physical.Value, lastTile))
                Next
                For Each index In indices
                    Dim reference = CopyReference(planned(index))
                    reference.RowCount = extract.CompleteRows
                    If reference.RowCount > 0 Then reference.Address = ExcelDnaSharedApplicationAdapter.BoundedCoordinateAddress(
                        reference.StartRow, reference.StartColumn, reference.RowCount, reference.ColumnCount)
                    allReferences(index) = reference
                Next
            Next
        End If
        Dim headerIndices As New Dictionary(Of Integer, Integer)
        For Each index In headers
            Dim reference = CopyReference(planned(index))
            If reference.StartRow > 1 Then
                If reservation IsNot Nothing Then
                    Dim header = reservation.AdmitColumnRoles(1, {coordinate(index, reference.StartColumn)}, {reference.StartRow - 1})
                    If header.WasTruncated Then
                        warnings.Add("An optional plot label cell was omitted by the Input limit.")
                        Continue For
                    End If
                End If
                reference.StartRow -= 1
                reference.RowCount = 1
                reference.ColumnCount = 1
                reference.Address = ExcelDnaSharedApplicationAdapter.BoundedCoordinateAddress(reference.StartRow, reference.StartColumn, 1, 1)
                acquisitionBudget.AddRange(1, 1)
                headerIndices.Add(index, allReferences.Count)
                allReferences.Add(reference)
                readerIndices.Add(index)
            End If
        Next
        current()
        acquisitionBudget.Checkpoint()
        For index = 0 To allReferences.Count - 1
            If allReferences(index).RowCount = 0 Then Continue For
            current()
            validateEffective?.Invoke(readerIndices(index), CopyReference(allReferences(index)))
            current()
            acquisitionBudget.Checkpoint()
        Next
        If reservation IsNot Nothing Then
            'Acquire the exact retained input before showing a notice or rejecting
            'a group without any complete observation.
            Dim captured As New Dictionary(Of String, Object)(StringComparer.Ordinal)
            For index = 0 To allReferences.Count - 1
                If allReferences(index).RowCount = 0 Then Continue For
                current()
                Dim reference = allReferences(index)
                If Not captured.ContainsKey(reference.QualifiedAddress & "|" & reference.WorkbookId) Then
                    captured.Add(reference.QualifiedAddress & "|" & reference.WorkbookId,
                                 reader(readerIndices(index), CopyReference(reference)))
                End If
            Next
            For Each lastTile In partialReads
                current()
                validateEffective?.Invoke(lastTile.Key, CopyReference(lastTile.Value))
                Dim ignored = reader(lastTile.Key, CopyReference(lastTile.Value))
            Next
            Dim message = String.Join(Environment.NewLine, warnings)
            If allReferences.Any(Function(reference) reference.RowCount = 0) Then
                Throw New ArgumentException(message & Environment.NewLine & "The plot requires at least one complete observation per required input.")
            End If
            WindowsWorksheetIo.ConfirmInput(message)
            current()
            acquisitionBudget.Checkpoint()
            worksheetInput.CommitAcquisition(reservation)
            Return New WindowsPlotInputPlan(allReferences.ToArray(),
                Function(index, reference) captured(reference.QualifiedAddress & "|" & reference.WorkbookId),
                current, acquisitionBudget, readerIndices.ToArray(), headerIndices)
        End If
        Return New WindowsPlotInputPlan(allReferences.ToArray(), reader, current, acquisitionBudget, readerIndices.ToArray(), headerIndices)
    End Function

    Private Shared Function ReadWorksheetValues(source As InteropExcel.Range, reference As SpreadsheetRangeReference,
                                                ensureCurrent As Action, Optional useValue2 As Boolean = False) As Object
        If CLng(reference.RowCount) * reference.ColumnCount <= InputSizeLimits.NativeWorksheet.MaxChunkCells Then
            Return If(useValue2, source.Value2, source.Value(InteropExcel.XlRangeValueDataType.xlRangeValueDefault))
        End If
        Dim values(reference.RowCount - 1, reference.ColumnCount - 1) As Object
        For Each part In ExcelDnaSharedApplicationAdapter.WorksheetBlocks(reference)
            ensureCurrent()
            Dim block As InteropExcel.Range = source.Worksheet.Range(part.Address)
            ExcelDnaSharedApplicationAdapter.VerifyReference(part, ExcelDnaSharedApplicationAdapter.ToRangeReference(block))
            Dim raw = If(useValue2, block.Value2, block.Value(InteropExcel.XlRangeValueDataType.xlRangeValueDefault))
            Dim offset = part.StartRow - reference.StartRow
            If part.RowCount = 1 AndAlso part.ColumnCount = 1 Then
                values(offset, 0) = raw
            Else
                Dim matrix = DirectCast(raw, Array)
                If matrix.Rank <> 2 OrElse matrix.GetLength(0) <> part.RowCount OrElse matrix.GetLength(1) <> part.ColumnCount Then
                    Throw New ArgumentException("The selected plot input changed during acquisition.")
                End If
                For row = 0 To part.RowCount - 1
                    For column = 0 To part.ColumnCount - 1
                        values(offset + row, column) = matrix.GetValue(row + matrix.GetLowerBound(0), column + matrix.GetLowerBound(1))
                    Next
                Next
            End If
        Next
        Return values
    End Function

    Private Shared Function CopyReference(reference As SpreadsheetRangeReference) As SpreadsheetRangeReference
        Dim copy = SpreadsheetRangeReference.FromAddress(reference.Address, reference.WorksheetName, reference.WorkbookName)
        If copy.StartRow <> reference.StartRow OrElse copy.StartColumn <> reference.StartColumn OrElse copy.RowCount <> reference.RowCount OrElse copy.ColumnCount <> reference.ColumnCount Then Throw New ArgumentException("The selected plot address and coordinates disagree.")
        copy.WorkbookId = reference.WorkbookId
        copy.WorksheetId = reference.WorksheetId
        Return copy
    End Function

    Private Shared Function SameOwner(first As SpreadsheetRangeReference, second As SpreadsheetRangeReference) As Boolean
        Return String.Equals(first.WorkbookName, second.WorkbookName, StringComparison.OrdinalIgnoreCase) AndAlso
               String.Equals(first.WorksheetName, second.WorksheetName, StringComparison.OrdinalIgnoreCase) AndAlso
               String.Equals(first.WorkbookId, second.WorkbookId, StringComparison.Ordinal) AndAlso
               String.Equals(first.WorksheetId, second.WorksheetId, StringComparison.Ordinal)
    End Function

    Friend Function ReferenceAt(index As Integer) As SpreadsheetRangeReference
        EnsureCurrent()
        Return CopyReference(references(index))
    End Function

    Friend Sub EnsureCurrent()
        If failed Then Throw New InvalidOperationException("This plot input acquisition is no longer available. Start the operation again.")
        Try
            verify()
            If reading OrElse consumed.Any(Function(value) Not value) Then budget.Checkpoint()
        Catch
            failed = True
            Throw
        End Try
    End Sub

    Friend Function HeaderIndexFor(inputIndex As Integer) As Integer
        Dim index As Integer
        Return If(adjacentHeaderIndices.TryGetValue(inputIndex, index), index, -1)
    End Function

    Friend Function ReadMatrix(index As Integer) As Object(,)
        EnsureCurrent()
        Try
            If index < 0 OrElse index >= references.Length Then Throw New ArgumentOutOfRangeException(NameOf(index))
            If consumed(index) OrElse reading Then Throw New InvalidOperationException("A planned plot input can be acquired only once.")
            consumed(index) = True
            reading = True
            Dim reference = references(index)
            Dim raw = readValue(sourceIndices(index), CopyReference(reference))
            EnsureCurrent()
            Dim result(reference.RowCount - 1, reference.ColumnCount - 1) As Object
            If reference.RowCount = 1 AndAlso reference.ColumnCount = 1 AndAlso Not TypeOf raw Is Array Then
                result(0, 0) = raw
            Else
                Dim matrix = TryCast(raw, Array)
                If matrix Is Nothing OrElse matrix.Rank <> 2 OrElse matrix.GetLength(0) <> reference.RowCount OrElse matrix.GetLength(1) <> reference.ColumnCount Then Throw New ArgumentException("The plot input values no longer match their planned rectangle.")
                For row = 0 To reference.RowCount - 1
                    For column = 0 To reference.ColumnCount - 1
                        result(row, column) = matrix.GetValue(row + matrix.GetLowerBound(0), column + matrix.GetLowerBound(1))
                    Next
                Next
            End If
            EnsureCurrent()
            reading = False
            Return result
        Catch
            failed = True
            reading = False
            Throw
        End Try
    End Function

    Friend Function ReadVector(index As Integer) As Object()
        EnsureCurrent()
        Try
            If index < 0 OrElse index >= references.Length Then Throw New ArgumentOutOfRangeException(NameOf(index))
            If references(index).ColumnCount <> 1 Then Throw New ArgumentException("A plot vector requires one selected column.")
            Dim matrix = ReadMatrix(index)
            Dim result(matrix.GetLength(0) - 1) As Object
            For row = 0 To result.Length - 1
                result(row) = matrix(row, 0)
            Next
            Return result
        Catch
            failed = True
            Throw
        End Try
    End Function
End Class
