Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Runtime.InteropServices
Imports System.Threading
Imports BESHStatNG.AppInfrastructure
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Excel.Common.Nca
Imports InteropExcel = Microsoft.Office.Interop.Excel

''' <summary>Source rectangle and verified, detached input for one NCA validation.</summary>
Friend NotInheritable Class WindowsNcaSource
    ' Apply independent time and estimated-memory limits while leaving the default worksheet cell allowance unlimited.
    Private Shared ReadOnly SafetyLimits As New InputSizeLimits(maxRangeCells:=Long.MaxValue, maxTotalCells:=Long.MaxValue,
        maxRanges:=1, maxChunkCells:=512, maxEstimatedBytes:=128L * 1024 * 1024, estimatedBytesPerCell:=256,
        timeBudgetMilliseconds:=60000)

    Private ReadOnly snapshot As SpreadsheetRangeData
    Private ReadOnly readCurrent As Func(Of CancellationToken, SpreadsheetRangeData)
    Private ReadOnly verifyOwner As Action
    Friend ReadOnly Property Input As NcaCapture
    Friend ReadOnly Property Range As InteropExcel.Range

    Private Sub New(input As NcaCapture, values As SpreadsheetRangeData,
                    read As Func(Of CancellationToken, SpreadsheetRangeData), verify As Action,
                    Optional physicalRange As InteropExcel.Range = Nothing)
        Me.Input = input
        snapshot = values
        readCurrent = read
        verifyOwner = verify
        Range = physicalRange
    End Sub

    Friend Shared Function Acquire(source As InteropExcel.Range, roles As Integer(), hasHeader As Boolean,
                                   verifySelection As Action, token As CancellationToken) As WindowsNcaSource
        Dim reference = ExcelDnaSharedApplicationAdapter.ToRangeReference(source)
        Dim sheet = DirectCast(source.Worksheet, InteropExcel.Worksheet)
        Dim book = DirectCast(sheet.Parent, InteropExcel.Workbook)
        Dim allowance = WindowsWorksheetIo.Capture().Input
        Dim verify As Action =
            Sub()
                Try
                    verifySelection?.Invoke()
                    If Not Nullable.Equals(allowance.Maximum, AppGlobals.GetCurrentSettings().WorksheetInputCells) OrElse
                        Not Object.ReferenceEquals(book.Application.Workbooks.Item(book.Name), book) OrElse
                        Not Object.ReferenceEquals(book.Worksheets.Item(sheet.Name), sheet) OrElse
                        Not Object.ReferenceEquals(sheet.Parent, book) Then
                        Throw New DocumentLifecycleException(DocumentInvalidationReason.SelectionChanged)
                    End If
                    ExcelDnaSharedApplicationAdapter.VerifyReference(reference, ExcelDnaSharedApplicationAdapter.ToRangeReference(source))
                Catch ex As Exception When TypeOf ex Is COMException OrElse TypeOf ex Is ArgumentException
                    Throw New DocumentLifecycleException(DocumentInvalidationReason.SelectionChanged)
                End Try
            End Sub
        Return CaptureReference(reference, roles, hasHeader, allowance, verify,
            Function(cancellation) ReadSnapshot(reference, source, sheet, book, verify, cancellation), token, source)
    End Function

    ' Shared by the native entry and managed fixtures. A shortened prefix is never treated as a profile.
    Friend Shared Function CaptureReference(reference As SpreadsheetRangeReference, roles As Integer(), hasHeader As Boolean,
                                            allowance As WorksheetCellAllowance, verify As Action,
                                            read As Func(Of CancellationToken, SpreadsheetRangeData),
                                            token As CancellationToken,
                                            Optional physicalRange As InteropExcel.Range = Nothing) As WindowsNcaSource
        CheckRoles(roles, reference.ColumnCount)
        verify()
        token.ThrowIfCancellationRequested()
        Dim cells = CLng(reference.RowCount) * reference.ColumnCount
        Dim physicalColumn As Func(Of Integer, Integer) =
            Function(role) If(roles(role) = 0, 0, reference.StartColumn + roles(role) - 1)
        Dim input As New NcaCapture With {.Rows = Array.Empty(Of NcaSourceRow)(), .Complete = False,
            .HasHeader = hasHeader, .Source = reference.QualifiedAddress,
            .ProfileColumns = New NcaProfileColumns(reference.WorksheetName,
                physicalColumn(2), physicalColumn(3), physicalColumn(4), physicalColumn(5))}
        If allowance.Remaining.HasValue AndAlso cells > allowance.Remaining.Value Then
            Return New WindowsNcaSource(input, Nothing, read, verify, physicalRange)
        End If
        Dim values = read(token)
        verify()
        token.ThrowIfCancellationRequested()
        If Not SameShape(reference, values) Then Return New WindowsNcaSource(input, Nothing, read, verify, physicalRange)
        allowance.Consume(cells)
        input.Rows = MapRows(values, reference, roles, hasHeader, token)
        input.Complete = True
        Return New WindowsNcaSource(input, values, read, verify, physicalRange)
    End Function

    Private Shared Sub CheckRoles(roles As Integer(), columns As Integer)
        If roles Is Nothing OrElse roles.Length <> 13 OrElse roles(0) = 0 OrElse roles(1) = 0 OrElse
            roles.Any(Function(role) role < 0 OrElse role > columns) OrElse
            roles.Where(Function(role) role <> 0).Distinct().Count() <> roles.Count(Function(role) role <> 0) Then
            Throw New ArgumentException("nca.windows.roles")
        End If
    End Sub

    Private Shared Function SameShape(reference As SpreadsheetRangeReference, values As SpreadsheetRangeData) As Boolean
        Return values IsNot Nothing AndAlso values.Rows IsNot Nothing AndAlso values.Rows.Count = reference.RowCount AndAlso
            values.Rows.All(Function(row) row IsNot Nothing AndAlso row.Count = reference.ColumnCount) AndAlso
            reference.StartRow = values.StartRow AndAlso reference.StartColumn = values.StartColumn AndAlso
            reference.RowCount = values.RowCount AndAlso reference.ColumnCount = values.ColumnCount AndAlso
            String.Equals(reference.WorkbookName, values.WorkbookName, StringComparison.Ordinal) AndAlso
            String.Equals(reference.WorksheetId, values.WorksheetId, StringComparison.Ordinal) AndAlso
            String.Equals(reference.WorksheetName, values.WorksheetName, StringComparison.Ordinal)
    End Function

    Private Shared Function ReadSnapshot(reference As SpreadsheetRangeReference, source As InteropExcel.Range,
                                         sheet As InteropExcel.Worksheet, book As InteropExcel.Workbook,
                                         verify As Action, token As CancellationToken) As SpreadsheetRangeData
        Dim budget As New InputAcquisitionBudget(SafetyLimits, token)
        budget.AddRange(reference.RowCount, reference.ColumnCount)
        ExcelDnaDataImporter.ValidatePhysicalMergeState(source.MergeCells)
        Dim dateSystem = If(book.Date1904, SpreadsheetDateSystem.Excel1904, SpreadsheetDateSystem.Excel1900)
        Dim snapshot As SpreadsheetRangeData = Nothing
        Dim actualBytes As Long = 0
        Dim blockColumns = Math.Min(SafetyLimits.MaxChunkCells, reference.ColumnCount)
        Dim blockRows = Math.Max(1, SafetyLimits.MaxChunkCells \ blockColumns)
        For rowOffset = 0 To reference.RowCount - 1 Step blockRows
            Dim rowBlock As SpreadsheetRangeData = Nothing
            For columnOffset = 0 To reference.ColumnCount - 1 Step blockColumns
                verify()
                budget.Checkpoint()
                Dim blockAddress = ExcelDnaSharedApplicationAdapter.BoundedCoordinateAddress(
                    reference.StartRow + rowOffset, reference.StartColumn + columnOffset,
                    Math.Min(blockRows, reference.RowCount - rowOffset), Math.Min(blockColumns, reference.ColumnCount - columnOffset))
                Dim part = SpreadsheetRangeReference.FromAddress(blockAddress, reference.WorksheetName, reference.WorkbookName)
                part.WorksheetId = reference.WorksheetId
                Dim block = sheet.Range(part.Address)
                ExcelDnaSharedApplicationAdapter.VerifyReference(part, ExcelDnaSharedApplicationAdapter.ToRangeReference(block))
                Dim piece = ExcelDnaSharedApplicationAdapter.SnapshotValueReader(part, Function() block.Value2, Nothing,
                    Function(row, column) CStr(DirectCast(block.Cells.Item(row, column), InteropExcel.Range).Text), dateSystem, budget)
                For Each row In piece.Rows
                    For Each value In row
                        actualBytes += InputSizeLimits.OfficeSnapshotCellCost(value)
                    Next
                Next
                If actualBytes > SafetyLimits.MaxEstimatedBytes Then Throw New ArgumentException("nca.windows.bytes")
                If rowBlock Is Nothing Then
                    rowBlock = piece
                Else
                    For index = 0 To piece.Rows.Count - 1
                        rowBlock.Rows(index).AddRange(piece.Rows(index))
                    Next
                End If
            Next
            If snapshot Is Nothing Then
                snapshot = rowBlock
            Else
                snapshot.Rows.AddRange(rowBlock.Rows)
            End If
        Next
        verify()
        budget.Checkpoint()
        snapshot.Address = reference.Address
        snapshot.RowCount = reference.RowCount
        snapshot.ColumnCount = reference.ColumnCount
        Return snapshot
    End Function

    Private Shared Function MapRows(values As SpreadsheetRangeData, reference As SpreadsheetRangeReference,
                                    roles As Integer(), hasHeader As Boolean, token As CancellationToken) As NcaSourceRow()
        Dim rows As New List(Of NcaSourceRow)
        Dim qualified = reference.QualifiedAddress
        Dim sheetPrefix = qualified.Substring(0, qualified.LastIndexOf("!"c) + 1)
        For index = If(hasHeader, 1, 0) To values.Rows.Count - 1
            token.ThrowIfCancellationRequested()
            Dim cells = values.Rows(index)
            Dim row = reference.StartRow + index
            Dim cell As Func(Of Integer, Object) = Function(role) If(roles(role) = 0, Nothing, ValueOf(cells(roles(role) - 1)))
            Dim coordinate = ExcelDnaSharedApplicationAdapter.BoundedCoordinateAddress(row, reference.StartColumn, 1, reference.ColumnCount)
            rows.Add(New NcaSourceRow With {.Row = row, .Address = sheetPrefix & coordinate, .Time = cell(0), .Concentration = cell(1),
                .Subject = cell(2), .Period = cell(3), .Treatment = cell(4), .Analyte = cell(5), .Sequence = cell(6),
                .DoseEvent = cell(7), .Dose = cell(8), .DoseTime = cell(9), .InfusionDuration = cell(10),
                .InfusionRate = cell(11), .Terminal = cell(12)})
        Next
        Return rows.ToArray()
    End Function

    Private Shared Function ValueOf(value As SpreadsheetCellValue) As Object
        Select Case value.Kind
            Case SpreadsheetCellKind.Blank : Return Nothing
            Case SpreadsheetCellKind.Number : Return value.NumberValue
            Case SpreadsheetCellKind.Text : Return value.TextValue
            Case SpreadsheetCellKind.Bool : Return value.BooleanValue
            Case SpreadsheetCellKind.CellError : Return New SpreadsheetExcelErrorValue(value.TextValue, value.NativeErrorCode)
            Case Else : Throw New ArgumentException("nca.windows.cell-kind")
        End Select
    End Function

    Friend Sub EnsureUnchanged(token As CancellationToken)
        token.ThrowIfCancellationRequested()
        verifyOwner()
        If Not Input.Complete OrElse Not SameSnapshot(snapshot, readCurrent(token), token) Then
            Throw New DocumentLifecycleException(DocumentInvalidationReason.SelectionChanged)
        End If
        verifyOwner()
    End Sub

    Private Shared Function SameSnapshot(first As SpreadsheetRangeData, current As SpreadsheetRangeData,
                                         token As CancellationToken) As Boolean
        If current Is Nothing OrElse Not String.Equals(first.Address, current.Address, StringComparison.Ordinal) OrElse
            Not String.Equals(first.WorkbookName, current.WorkbookName, StringComparison.Ordinal) OrElse
            Not String.Equals(first.WorksheetName, current.WorksheetName, StringComparison.Ordinal) OrElse
            Not String.Equals(first.WorksheetId, current.WorksheetId, StringComparison.Ordinal) OrElse
            first.StartRow <> current.StartRow OrElse first.StartColumn <> current.StartColumn OrElse
            first.RowCount <> current.RowCount OrElse first.ColumnCount <> current.ColumnCount OrElse
            first.DateSystem <> current.DateSystem OrElse first.Rows.Count <> current.Rows.Count Then Return False
        For row = 0 To first.Rows.Count - 1
            token.ThrowIfCancellationRequested()
            If first.Rows(row).Count <> current.Rows(row).Count Then Return False
            For column = 0 To first.Rows(row).Count - 1
                Dim a = first.Rows(row)(column), b = current.Rows(row)(column)
                If a.Kind <> b.Kind OrElse a.BooleanValue <> b.BooleanValue OrElse
                    BitConverter.DoubleToInt64Bits(a.NumberValue) <> BitConverter.DoubleToInt64Bits(b.NumberValue) OrElse
                    Not String.Equals(a.TextValue, b.TextValue, StringComparison.Ordinal) OrElse
                    Not String.Equals(a.NativeErrorCode, b.NativeErrorCode, StringComparison.Ordinal) Then Return False
            Next
        Next
        Return True
    End Function

    Friend Sub Publish(report As OutputDocument, writer As Action(Of OutputDocument, Action), token As CancellationToken)
        If report Is Nothing Then Throw New InvalidOperationException("No retained NCA report.")
        Dim guard As Action = Sub() EnsureUnchanged(token)
        guard()
        writer(report, guard)
    End Sub
End Class
