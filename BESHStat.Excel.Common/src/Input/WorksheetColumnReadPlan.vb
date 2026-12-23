Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq

''' <summary>Worksheet positions consumed independently of the number of input roles.
''' For independent samples, each round takes the next physical position from each
''' sample in role order. Already retained positions cost no additional allowance.</summary>
Public NotInheritable Class WorksheetColumnReadPlan
    Private ReadOnly _roleRows As Integer()
    Private ReadOnly _reads As IReadOnlyList(Of WorksheetColumnSpan)

    Public Sub New(references As IReadOnlyList(Of SpreadsheetRangeReference), maximum As Long, independent As Boolean)
        Me.New(references, maximum, independent, Nothing)
    End Sub

    Public Sub New(references As IReadOnlyList(Of SpreadsheetRangeReference), maximum As Long, independent As Boolean,
                   allowance As WorksheetCellAllowance)
        If references Is Nothing OrElse references.Count = 0 OrElse maximum < 0 OrElse
            references.Any(Function(reference) reference Is Nothing OrElse reference.ColumnCount <> 1 OrElse reference.RowCount < 1) Then
            Throw New ArgumentException("Selected columns and a nonnegative input allowance are required.")
        End If
        Dim counts = references.Select(Function(reference) reference.RowCount).ToArray()
        Requested = Count(Merge(references, counts))
        If independent Then
            Dim cost As Func(Of Integer(), Long) =
                Function(roleCounts)
                    Dim spans = Merge(references, roleCounts)
                    Return If(allowance Is Nothing, Count(spans), allowance.CountUnadmitted(spans))
                End Function
            Dim low As Integer, high = counts.Max()
            While low < high
                Dim middle = low + (high - low + 1) \ 2
                If cost(counts.Select(Function(length) Math.Min(length, middle)).ToArray()) <= maximum Then
                    low = middle
                Else
                    high = middle - 1
                End If
            End While
            _roleRows = counts.Select(Function(length) Math.Min(length, low)).ToArray()
            For role = 0 To counts.Length - 1
                If _roleRows(role) = counts(role) Then Continue For
                _roleRows(role) += 1
                If cost(_roleRows) > maximum Then
                    _roleRows(role) -= 1
                    Exit For
                End If
            Next
            _reads = Merge(references, _roleRows)
            If allowance IsNot Nothing Then allowance.AdmitSpans(_reads)
        Else
            Dim aligned As New AlignedWorksheetColumnPrefix(references, maximum, allowance, references(0).WorkbookId, references(0).WorksheetId)
            _roleRows = aligned.CompleteRowsByRole.ToArray()
            FirstIncompleteRow = aligned.FirstIncompleteRow
            Dim spans = Merge(references, _roleRows).ToList()
            For Each column In aligned.PartialColumns
                Dim reference = references.First(Function(source) source.StartColumn = column AndAlso
                    source.StartRow <= aligned.FirstIncompleteRow AndAlso source.StartRow + source.RowCount > aligned.FirstIncompleteRow)
                spans.Add(New WorksheetColumnSpan(reference, aligned.FirstIncompleteRow, 1))
            Next
            _reads = spans.AsReadOnly()
        End If
        Retained = Count(_reads)
    End Sub

    Public ReadOnly Property Requested As Long
    Public ReadOnly Property Retained As Long
    Public ReadOnly Property FirstIncompleteRow As Integer
    Public ReadOnly Property RoleRows As IReadOnlyList(Of Integer)
        Get
            Return Array.AsReadOnly(_roleRows)
        End Get
    End Property
    Public ReadOnly Property Transfers As IReadOnlyList(Of WorksheetColumnSpan)
        Get
            Return _reads
        End Get
    End Property

    Private Shared Function Count(spans As IReadOnlyList(Of WorksheetColumnSpan)) As Long
        Return spans.Sum(Function(span) CLng(span.Rows))
    End Function

    Private Shared Function Merge(references As IReadOnlyList(Of SpreadsheetRangeReference),
                                  counts As Integer()) As IReadOnlyList(Of WorksheetColumnSpan)
        Dim reads As New List(Of WorksheetColumnSpan)
        For Each group In Enumerable.Range(0, references.Count).Where(Function(index) counts(index) > 0).
            GroupBy(Function(index) Tuple.Create(references(index).WorkbookId, references(index).WorkbookName,
                references(index).WorksheetId, references(index).WorksheetName, references(index).StartColumn))
            Dim first As Integer, ending As Integer, source As SpreadsheetRangeReference = Nothing
            For Each role In group.OrderBy(Function(index) references(index).StartRow)
                Dim reference = references(role)
                Dim nextEnd = reference.StartRow + counts(role)
                If source Is Nothing OrElse reference.StartRow > ending Then
                    If source IsNot Nothing Then reads.Add(New WorksheetColumnSpan(source, first, ending - first))
                    first = reference.StartRow
                    ending = nextEnd
                    source = reference
                Else
                    ending = Math.Max(ending, nextEnd)
                End If
            Next
            If source IsNot Nothing Then reads.Add(New WorksheetColumnSpan(source, first, ending - first))
        Next
        Return reads.AsReadOnly()
    End Function
End Class

Public NotInheritable Class WorksheetColumnSpan
    Friend Sub New(origin As SpreadsheetRangeReference, firstRow As Integer, rows As Integer)
        WorkbookId = origin.WorkbookId
        WorkbookName = origin.WorkbookName
        SheetId = origin.WorksheetId
        SheetName = origin.WorksheetName
        Column = origin.StartColumn
        Me.FirstRow = firstRow
        Me.Rows = rows
    End Sub
    Public ReadOnly Property WorkbookId As String
    Public ReadOnly Property WorkbookName As String

    Public ReadOnly Property SheetId As String
    Public ReadOnly Property SheetName As String
    Public ReadOnly Property Column As Integer
    Public ReadOnly Property FirstRow As Integer
    Public ReadOnly Property Rows As Integer
End Class

