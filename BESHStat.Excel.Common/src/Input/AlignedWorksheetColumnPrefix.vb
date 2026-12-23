Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq

''' <summary>One input prefix across discontiguous roles on one physical worksheet.
''' Only complete physical rows reach aligned analyses. The last partial row still
''' consumes its exact logical budget and has its own worksheet transfer.</summary>
Public NotInheritable Class AlignedWorksheetColumnPrefix
    Implements IWorksheetInputPrefix

    Private ReadOnly _complete As Integer()
    Private ReadOnly _partial As Integer()

    Public Sub New(columns As IReadOnlyList(Of SpreadsheetRangeReference), maximum As Long)
        Me.New(columns, maximum, Nothing, Nothing, Nothing)
    End Sub

    Public Sub New(columns As IReadOnlyList(Of SpreadsheetRangeReference), maximum As Long,
                   allowance As WorksheetCellAllowance, workbookId As String, sheetId As String)
        If columns Is Nothing OrElse columns.Count = 0 OrElse maximum < 0 Then Throw New ArgumentException("Selected columns and a nonnegative remaining allowance are required.")
        Dim first = columns(0)
        If first Is Nothing OrElse columns.Any(Function(entry) entry Is Nothing OrElse entry.ColumnCount <> 1 OrElse entry.RowCount < 1 OrElse
                entry.WorkbookId <> first.WorkbookId OrElse entry.WorkbookName <> first.WorkbookName OrElse
                entry.WorksheetId <> first.WorksheetId OrElse entry.WorksheetName <> first.WorksheetName) Then
            Throw New ArgumentException("Aligned input roles must be physical columns on the same worksheet.")
        End If
        Dim boundaries = columns.SelectMany(Function(entry) {entry.StartRow, entry.StartRow + entry.RowCount}).Distinct().OrderBy(Function(row) row).ToArray()
        Dim cutoff = boundaries.Last()
        Dim residue As Integer
        Dim partialRoleColumns = Array.Empty(Of Integer)()
        Dim available = maximum
        Dim retained As Long
        Dim fixedCut As Boolean = False
        For index = 0 To boundaries.Length - 2
            Dim row = boundaries(index)
            Dim active = columns.Where(Function(entry) entry.StartRow <= row AndAlso entry.StartRow + entry.RowCount > row).
                Select(Function(entry) entry.StartColumn).Distinct().OrderBy(Function(column) column).ToArray()
            If active.Length = 0 Then Continue For
            Dim count = CLng(boundaries(index + 1) - row) * active.Length
            _Requested += count
            If fixedCut Then Continue For
            Dim prefix As WorksheetCellPrefix
            If allowance Is Nothing Then
                prefix = New WorksheetCellPrefix(boundaries(index + 1) - row, active.Length, available)
                available -= prefix.Retained
            Else
                prefix = allowance.AdmitRectangle(workbookId, sheetId, boundaries(index + 1) - row, active,
                                                  Enumerable.Repeat(row, active.Length).ToArray())
            End If
            retained += prefix.Retained
            If prefix.WasTruncated Then
                cutoff = row + prefix.CompleteRows
                residue = prefix.PartialColumns
                partialRoleColumns = active.Take(residue).ToArray()
                fixedCut = True
            End If
        Next
        _Retained = retained
        _FirstIncompleteRow = If(residue = 0, 0, cutoff)
        _CutoffRow = cutoff
        _CompleteIntersectionRows = Math.Max(0, Math.Min(cutoff, columns.Min(Function(entry) entry.StartRow + entry.RowCount)) -
            columns.Max(Function(entry) entry.StartRow))
        _complete = columns.Select(Function(entry) Math.Min(entry.RowCount, Math.Max(0, cutoff - entry.StartRow))).ToArray()
        _partial = partialRoleColumns
    End Sub

    Public ReadOnly Property Requested As Long Implements IWorksheetInputPrefix.Requested
    Public ReadOnly Property Retained As Long Implements IWorksheetInputPrefix.Retained
    Public ReadOnly Property FirstIncompleteRow As Integer
    Public ReadOnly Property CutoffRow As Integer
    Public ReadOnly Property CompleteIntersectionRows As Integer
    Public ReadOnly Property WasTruncated As Boolean Implements IWorksheetInputPrefix.WasTruncated
        Get
            Return Retained < Requested
        End Get
    End Property

    Public Function Describe(address As String) As String Implements IWorksheetInputPrefix.Describe
        If Not WasTruncated Then Return String.Empty
        Return $"Input truncated in {address}. Read {Retained} of {Requested} cells. " &
            $"{Requested - Retained} cells were omitted. Retained {CompleteIntersectionRows} complete aligned worksheet rows, including any header. " &
            If(FirstIncompleteRow > 0, "One incomplete row was excluded. ", "") &
            "Changing the retained observations can change estimates, tests and confidence intervals. Increase Input in Options to include more data."
    End Function
    Public ReadOnly Property CompleteRowsByRole As IReadOnlyList(Of Integer)
        Get
            Return Array.AsReadOnly(_complete)
        End Get
    End Property
    Public ReadOnly Property PartialColumns As IReadOnlyList(Of Integer)
        Get
            Return Array.AsReadOnly(_partial)
        End Get
    End Property
End Class

