Option Strict On
Imports BESHStatNG.Core
Imports System
Imports BESHStatNG.Excel.Common
Imports InteropExcel=Microsoft.Office.Interop.Excel

'Metadata-only preflight for independent sample ranges. All value acquisition
'still delegates to the accepted ExcelGroupedRangeReader/importer.
Friend Interface IColumnBounds
    Function BoundColumn(address As String) As String
End Interface
Friend NotInheritable Class MannWhitneyRangeReader
    Implements IGroupedRangeReader,IColumnBounds
    Private ReadOnly _reader As ExcelGroupedRangeReader
    Friend Sub New(book As InteropExcel.Workbook,checkpoint As System.Action)
        _reader=New ExcelGroupedRangeReader(book,checkpoint)
    End Sub
    Public ReadOnly Property WorkbookName As String Implements IGroupedRangeReader.WorkbookName
        Get
            Return _reader.WorkbookName
        End Get
    End Property
    Public Function BoundColumn(address As String) As String Implements IColumnBounds.BoundColumn
        Return _reader.BoundColumn(address)
    End Function
    Friend Shared Function ResolveBound(address As String,lastOccupied As Func(Of String,Integer),
                                       Optional worksheetRows As Integer = SpreadsheetRangeAddress.ExcelMaxRows,
                                       Optional worksheetColumns As Integer = SpreadsheetRangeAddress.ExcelMaxColumns) As String
        Dim columns=WindowsInputRanges.Columns(address)
        If columns.Length<>1 Then Throw New ArgumentException("One column per independent sample is required.")
        Dim selected=WindowsInputRanges.Qualified(columns(0)),bang=selected.LastIndexOf("!"c)
        Dim local = WindowsInputRanges.LocalColumnSelection(columns(0), worksheetRows, worksheetColumns, WindowsInputRanges.IsWholeColumnSyntax(address))
        Dim bounded=WindowsInputRanges.BoundColumns({local},Function(ignored) lastOccupied(selected))(0)
        Return selected.Substring(0,bang+1) & bounded
    End Function
    Public Function Read(address As String,characterColumn As Integer) As DataObj Implements IGroupedRangeReader.Read
        Return _reader.Read(address,characterColumn)
    End Function
End Class
