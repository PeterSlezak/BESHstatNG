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
    Private ReadOnly _book As InteropExcel.Workbook
    Private ReadOnly _reader As ExcelGroupedRangeReader
    Friend Sub New(book As InteropExcel.Workbook,checkpoint As System.Action)
        _book=book : _reader=New ExcelGroupedRangeReader(book,checkpoint)
    End Sub
    Public ReadOnly Property WorkbookName As String Implements IGroupedRangeReader.WorkbookName
        Get
            Return _reader.WorkbookName
        End Get
    End Property
    Public Function BoundColumn(address As String) As String Implements IColumnBounds.BoundColumn
        Return ResolveBound(address,Function(qualified)
            Dim area=WindowsInputRanges.Columns(qualified)(0),sheet=DirectCast(_book.Worksheets(area.WorksheetName),InteropExcel.Worksheet)
            Dim column=SpreadsheetRangeAddress.ColumnLetters(area.StartColumn)
            Return ExcelDnaDataImporter.LastOccupiedRow(sheet.Range(column & ":" & column))
        End Function)
    End Function
    Friend Shared Function ResolveBound(address As String,lastOccupied As Func(Of String,Integer)) As String
        Dim columns=WindowsInputRanges.Columns(address)
        If columns.Length<>1 Then Throw New ArgumentException("One column per independent sample is required.")
        Dim selected=WindowsInputRanges.Qualified(columns(0)),bang=selected.LastIndexOf("!"c)
        Dim bounded=WindowsInputRanges.BoundColumns({selected.Substring(bang+1)},Function(local) lastOccupied(selected))(0)
        Return selected.Substring(0,bang+1) & bounded
    End Function
    Public Function Read(address As String,characterColumn As Integer) As DataObj Implements IGroupedRangeReader.Read
        Return _reader.Read(address,characterColumn)
    End Function
End Class
