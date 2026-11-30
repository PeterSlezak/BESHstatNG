Option Strict On
Imports BESHStatNG.Core
Imports System
Imports BESHStatNG.Excel.Common
Imports InteropExcel=Microsoft.Office.Interop.Excel

'Metadata-only preflight for independent sample ranges. All value acquisition
'still delegates to the accepted ExcelGroupedRangeReader55/importer.
Friend Interface IColumnBounds59
    Function BoundColumn(address As String) As String
End Interface
Friend NotInheritable Class MannWhitneyRangeReader59
    Implements IGroupedRangeReader55,IColumnBounds59
    Private ReadOnly _book As InteropExcel.Workbook
    Private ReadOnly _reader As ExcelGroupedRangeReader55
    Friend Sub New(book As InteropExcel.Workbook,checkpoint As System.Action)
        _book=book : _reader=New ExcelGroupedRangeReader55(book,checkpoint)
    End Sub
    Public ReadOnly Property WorkbookName As String Implements IGroupedRangeReader55.WorkbookName
        Get
            Return _reader.WorkbookName
        End Get
    End Property
    Public Function BoundColumn(address As String) As String Implements IColumnBounds59.BoundColumn
        Return ResolveBound(address,Function(qualified)
            Dim area=WindowsInputRanges55.Columns(qualified)(0),sheet=DirectCast(_book.Worksheets(area.WorksheetName),InteropExcel.Worksheet)
            Dim column=SpreadsheetRangeAddress.ColumnLetters(area.StartColumn)
            Return ExcelDnaDataImporter.LastOccupiedRow55(sheet.Range(column & ":" & column))
        End Function)
    End Function
    Friend Shared Function ResolveBound(address As String,lastOccupied As Func(Of String,Integer)) As String
        Dim columns=WindowsInputRanges55.Columns(address)
        If columns.Length<>1 Then Throw New ArgumentException("One column per independent sample is required.")
        Dim selected=WindowsInputRanges55.Qualified(columns(0)),bang=selected.LastIndexOf("!"c)
        Dim bounded=WindowsInputRanges55.BoundColumns({selected.Substring(bang+1)},Function(local) lastOccupied(selected))(0)
        Return selected.Substring(0,bang+1) & bounded
    End Function
    Public Function Read(address As String,characterColumn As Integer) As DataObj Implements IGroupedRangeReader55.Read
        Return _reader.Read(address,characterColumn)
    End Function
End Class
