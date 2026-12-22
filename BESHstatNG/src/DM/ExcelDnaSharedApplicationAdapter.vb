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
