Option Explicit On
Option Strict On

Imports System.Collections.Generic
Imports System.Linq

''' <summary>Logical worksheet positions available to one acquisition or publication.</summary>
Public NotInheritable Class WorksheetCellAllowance
    Public Sub New(maximum As Long?)
        If maximum.HasValue AndAlso maximum.Value < 1 Then Throw New ArgumentOutOfRangeException(NameOf(maximum))
        Me.Maximum = maximum
    End Sub

    Public ReadOnly Property Maximum As Long?
    Public ReadOnly Property Remaining As Long?
        Get
            If Not Maximum.HasValue Then Return Nothing
            Return Maximum.Value - used
        End Get
    End Property

    Private used As Long
    Private ReadOnly admittedColumns As New Dictionary(Of Tuple(Of String, String, Integer), List(Of Tuple(Of Integer, Integer)))
    Private revision As Long
    Private parent As WorksheetCellAllowance
    Private parentRevision As Long

    ''' <summary>Plan against the current positions and publish the ledger only
    ''' after the bounded host transfers have completed and been verified.</summary>
    Public Function BeginAcquisition() As WorksheetCellAllowance
        Dim plan As New WorksheetCellAllowance(Maximum) With {
            .used = used, .parent = Me, .parentRevision = revision
        }
        For Each entry In admittedColumns
            plan.admittedColumns.Add(entry.Key, entry.Value)
        Next
        Return plan
    End Function

    Public Sub CommitAcquisition(plan As WorksheetCellAllowance)
        If plan Is Nothing OrElse plan.parent IsNot Me OrElse plan.parentRevision <> revision Then
            Throw New InvalidOperationException("Worksheet input reservation is stale.")
        End If
        admittedColumns.Clear()
        For Each entry In plan.admittedColumns
            admittedColumns.Add(entry.Key, entry.Value)
        Next
        used = plan.used
        revision += 1
        plan.parent = Nothing
    End Sub

    Public Sub Consume(positions As Long)
        If positions < 0 OrElse positions > Long.MaxValue - used OrElse
           (Maximum.HasValue AndAlso positions > Remaining.Value) Then
            Throw New InvalidOperationException("Worksheet transfer exceeds its logical cell allowance.")
        End If
        used += positions
        revision += 1
    End Sub

    Private Function CountUnadmitted(key As Tuple(Of String, String, Integer), first As Integer, ending As Integer) As Long
        Dim intervals As List(Of Tuple(Of Integer, Integer)) = Nothing
        Dim count As Long = ending - first
        If admittedColumns.TryGetValue(key, intervals) Then
            Dim low As Integer = 0, high As Integer = intervals.Count
            While low < high
                Dim middle = low + (high - low) \ 2
                If intervals(middle).Item2 <= first Then
                    low = middle + 1
                Else
                    high = middle
                End If
            End While
            For index = low To intervals.Count - 1
                Dim known = intervals(index)
                If known.Item1 >= ending Then Exit For
                count -= Math.Max(0, Math.Min(ending, known.Item2) - Math.Max(first, known.Item1))
            Next
        End If
        Return count
    End Function

    Public Function IsAdmitted(workbookId As String, sheetId As String, row As Integer, column As Integer) As Boolean
        Return CountUnadmitted(Tuple.Create(workbookId, sheetId, column), row, row + 1) = 0
    End Function

    Friend Function CountUnadmitted(spans As IEnumerable(Of WorksheetColumnSpan)) As Long
        Return spans.Sum(Function(span) CountUnadmitted(Tuple.Create(span.WorkbookId, span.SheetId, span.Column),
                                                        span.FirstRow, span.FirstRow + span.Rows))
    End Function

    Friend Sub AdmitSpans(spans As IReadOnlyList(Of WorksheetColumnSpan))
        Consume(CountUnadmitted(spans))
        For Each span In spans
            Remember(Tuple.Create(span.WorkbookId, span.SheetId, span.Column), span.FirstRow, span.FirstRow + span.Rows)
        Next
    End Sub

    Private Sub Remember(key As Tuple(Of String, String, Integer), first As Integer, ending As Integer)
        Remember(key, {Tuple.Create(first, ending)})
    End Sub

    Private Sub Remember(key As Tuple(Of String, String, Integer), additions As IEnumerable(Of Tuple(Of Integer, Integer)))
        Dim known As List(Of Tuple(Of Integer, Integer)) = Nothing
        admittedColumns.TryGetValue(key, known)
        Dim intervals As New List(Of Tuple(Of Integer, Integer))
        For Each span In additions.Concat(If(DirectCast(known, IEnumerable(Of Tuple(Of Integer, Integer))),
                Enumerable.Empty(Of Tuple(Of Integer, Integer))())).OrderBy(Function(item) item.Item1)
            If span.Item1 = span.Item2 Then Continue For
            Dim last = intervals.Count - 1
            If last < 0 OrElse intervals(last).Item2 < span.Item1 Then
                intervals.Add(span)
            ElseIf span.Item2 > intervals(last).Item2 Then
                intervals(last) = Tuple.Create(intervals(last).Item1, span.Item2)
            End If
        Next
        admittedColumns(key) = intervals
    End Sub

    ''' <summary>Admit a row-major rectangle of physical column roles.
    ''' Previously admitted positions can be read
    ''' again without spending the allowance. A column's first physical row may differ
    ''' for legacy positional roles.</summary>
    Public Function AdmitRectangle(workbookId As String, sheetId As String, rows As Integer,
                                   columns As IReadOnlyList(Of Integer), firstRows As IReadOnlyList(Of Integer)) As WorksheetCellPrefix
        If columns Is Nothing Then Throw New ArgumentNullException(NameOf(columns))
        Return AdmitColumnRoles(rows, columns.Select(Function(column) Tuple.Create(workbookId, sheetId, column)).ToArray(), firstRows)
    End Function

    ''' <summary>Admit positional columns that can belong to different worksheets.</summary>
    Public Function AdmitColumnRoles(rows As Integer, columns As IReadOnlyList(Of Tuple(Of String, String, Integer)),
                                     firstRows As IReadOnlyList(Of Integer)) As WorksheetCellPrefix
        If columns Is Nothing OrElse
           firstRows Is Nothing OrElse rows < 1 OrElse columns.Count = 0 OrElse columns.Count <> firstRows.Count Then
            Throw New ArgumentException("Physical worksheet identity and column roles are required.")
        End If
        For index = 0 To columns.Count - 1
            Dim key = columns(index)
            If key Is Nothing OrElse String.IsNullOrEmpty(key.Item1) OrElse String.IsNullOrEmpty(key.Item2) OrElse
               key.Item3 < 1 OrElse key.Item3 > SpreadsheetRangeAddress.ExcelMaxColumns OrElse
               firstRows(index) < 1 OrElse rows > SpreadsheetRangeAddress.ExcelMaxRows - firstRows(index) + 1 Then
                Throw New ArgumentException("Invalid worksheet column role.")
            End If
        Next
        Dim groups = Enumerable.Range(0, columns.Count).GroupBy(Function(index) columns(index)).
            Select(Function(group) Tuple.Create(group.Key,
                                                group.OrderBy(Function(index) firstRows(index)).ToArray())).ToArray()
        Dim lower As Long = 0, upper As Long = CLng(rows) * columns.Count
        Dim countNew As Func(Of Long, Long) =
            Function(positions)
                Dim result As Long = 0
                Dim complete = CInt(positions \ columns.Count), remainder = positions Mod columns.Count
                For Each group In groups
                    Dim ending = 0
                    For Each index In group.Item2
                        Dim first = firstRows(index), afterLast = first + complete + If(index < remainder, 1, 0)
                        Dim newStart = Math.Max(first, ending)
                        If afterLast > newStart Then result += CountUnadmitted(group.Item1, newStart, afterLast)
                        ending = Math.Max(ending, afterLast)
                    Next
                Next
                Return result
            End Function
        Dim available = Remaining
        If Not available.HasValue Then
            lower = upper
        ElseIf countNew(upper) <= available.Value Then
            lower = upper
        Else
            While lower < upper
                Dim candidate = lower + (upper - lower + 1) \ 2
                If countNew(candidate) <= available.Value Then
                    lower = candidate
                Else
                    upper = candidate - 1
                End If
            End While
        End If
        Dim prefix As New WorksheetCellPrefix(rows, columns.Count, lower)
        Consume(countNew(lower))
        For Each group In groups
            Remember(group.Item1, group.Item2.Select(Function(index)
                                                        Dim count = prefix.CompleteRows + If(index < prefix.PartialColumns, 1, 0)
                                                        Return Tuple.Create(firstRows(index), firstRows(index) + count)
                                                    End Function))
        Next
        Return prefix
    End Function
End Class

''' <summary>Settings captured together for a worksheet analysis. The host owns the lifetime.</summary>
Public NotInheritable Class WorksheetCellPolicy
    Private Sub New(input As Long?, output As Long?)
        Me.Input = New WorksheetCellAllowance(input)
        Me.Output = New WorksheetCellAllowance(output)
    End Sub

    Public ReadOnly Property Input As WorksheetCellAllowance
    Public ReadOnly Property Output As WorksheetCellAllowance

    Public Shared Function Windows(input As Long?, output As Long?) As WorksheetCellPolicy
        Return New WorksheetCellPolicy(input, output)
    End Function

    Public Shared Function Office(settings As PreferenceSnapshot) As WorksheetCellPolicy
        If settings Is Nothing Then Throw New ArgumentNullException(NameOf(settings))
        Return New WorksheetCellPolicy(If(settings.WorksheetInputCells, PreferenceSnapshot.OfficeInputDefault),
                                       If(settings.WorksheetOutputCells, PreferenceSnapshot.PortableOutputDefault))
    End Function
End Class

Public Interface IWorksheetInputPrefix
    ReadOnly Property Requested As Long
    ReadOnly Property Retained As Long
    ReadOnly Property WasTruncated As Boolean
    Function Describe(address As String) As String
End Interface

''' <summary>Logical row-major prefix of a physical input rectangle after effective extents are resolved.</summary>
Public NotInheritable Class WorksheetCellPrefix
    Implements IWorksheetInputPrefix

    Public Sub New(rows As Integer, columns As Integer, available As Long?)
        If rows < 1 OrElse columns < 1 Then Throw New ArgumentOutOfRangeException("shape")
        If available.HasValue AndAlso available.Value < 0 Then Throw New ArgumentOutOfRangeException(NameOf(available))
        RequestedRows = rows
        RequestedColumns = columns
        Requested = CLng(rows) * columns
        Retained = Math.Min(Requested, available.GetValueOrDefault(Requested))
        CompleteRows = CInt(Retained \ columns)
        PartialColumns = CInt(Retained Mod columns)
    End Sub

    Public ReadOnly Property Requested As Long Implements IWorksheetInputPrefix.Requested
    Public ReadOnly Property RequestedRows As Integer
    Public ReadOnly Property RequestedColumns As Integer
    Public ReadOnly Property Retained As Long Implements IWorksheetInputPrefix.Retained
    Public ReadOnly Property CompleteRows As Integer
    Public ReadOnly Property PartialColumns As Integer
    Public ReadOnly Property WasTruncated As Boolean Implements IWorksheetInputPrefix.WasTruncated
        Get
            Return Retained < Requested
        End Get
    End Property

    Public Function Describe(address As String) As String Implements IWorksheetInputPrefix.Describe
        If Not WasTruncated Then Return String.Empty
        Return $"Input truncated in {address}. Read {Retained} of {Requested} cells. " &
            $"{Requested - Retained} cells were omitted. Retained {CompleteRows} complete worksheet rows, including any header. " &
            If(PartialColumns > 0, "One incomplete row was excluded. ", "") &
            "Changing the retained observations can change estimates, tests and confidence intervals. Increase Input in Options to include more data."
    End Function
End Class
