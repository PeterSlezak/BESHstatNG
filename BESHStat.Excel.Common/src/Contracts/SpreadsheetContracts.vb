Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic



    ''' <summary>
    ''' Marker base class for host-neutral analysis inputs consumed by the shared Excel
    ''' application layer. Concrete analyses can introduce strongly typed input contracts
    ''' without coupling the application dispatcher to Office.js, Excel-DNA, COM, or UI code.
    ''' </summary>
    Public MustInherit Class SpreadsheetAnalysisInput
    End Class

    ''' <summary>
    ''' Portable representation of the small set of primitive spreadsheet values used by
    ''' BESHStatNG analysis-input adapters. Host adapters translate Excel/Office.js/COM cells
    ''' into this type before any analysis-specific validation occurs.
    ''' </summary>
    <Global.System.Runtime.Serialization.DataContract(Name:="SpreadsheetCellKind", Namespace:="http://schemas.datacontract.org/2004/07/BESHStatNG.ExcelCommon")>
    Public Enum SpreadsheetCellKind
        <Global.System.Runtime.Serialization.EnumMember(Value:="Blank")>
        Blank = 0
        <Global.System.Runtime.Serialization.EnumMember(Value:="Number")>
        Number = 1
        <Global.System.Runtime.Serialization.EnumMember(Value:="Text")>
        Text = 2
        <Global.System.Runtime.Serialization.EnumMember(Value:="Bool")>
        Bool = 3
        <Global.System.Runtime.Serialization.EnumMember(Value:="CellError")>
        CellError = 4
    End Enum

    Public Class SpreadsheetCellValue

        Public Sub New()
            Kind = SpreadsheetCellKind.Blank
            TextValue = String.Empty
            NumberFormat = String.Empty
        End Sub

        Public Property Kind As SpreadsheetCellKind
        Public Property NumberValue As Double
        Public Property TextValue As String
        Public Property BooleanValue As Boolean
        ' Optional Excel number-format hint; this is never sufficient by itself to treat a numeric cell as a date.
        Public Property NumberFormat As String
        ''' <summary>Optional native host error identity, independent of Excel error text.</summary>
        Public Property NativeErrorCode As String = String.Empty

        Public Shared Function BlankCell() As SpreadsheetCellValue
            Return New SpreadsheetCellValue()
        End Function

        Public Shared Function NumberCell(value As Double) As SpreadsheetCellValue
            Return New SpreadsheetCellValue With {
                .Kind = SpreadsheetCellKind.Number,
                .NumberValue = value
            }
        End Function

        Public Shared Function TextCell(value As String) As SpreadsheetCellValue
            Return New SpreadsheetCellValue With {
                .Kind = SpreadsheetCellKind.Text,
                .TextValue = If(value, String.Empty)
            }
        End Function

        Public Shared Function BooleanCell(value As Boolean) As SpreadsheetCellValue
            Return New SpreadsheetCellValue With {
                .Kind = SpreadsheetCellKind.Bool,
                .BooleanValue = value
            }
        End Function

        Public Shared Function ErrorCell(value As String) As SpreadsheetCellValue
            Return ErrorCell(value, Nothing)
        End Function

        Public Shared Function ErrorCell(value As String, nativeErrorCode As String) As SpreadsheetCellValue
            Return New SpreadsheetCellValue With {
                .Kind = SpreadsheetCellKind.CellError,
                .TextValue = If(value, String.Empty),
                .NativeErrorCode = If(nativeErrorCode, String.Empty)
            }
        End Function
    End Class

    ''' <summary>
    ''' Host-neutral rectangular worksheet selection. Rows are zero-based in memory, while
    ''' RowCount/ColumnCount describe the original host range.
    ''' </summary>
    Public Class SpreadsheetRangeData
        Inherits SpreadsheetAnalysisInput

        Public Sub New()
            WorksheetName = String.Empty
            Address = String.Empty
            WorkbookId = String.Empty
            WorkbookName = String.Empty
            WorksheetId = String.Empty
            Rows = New List(Of List(Of SpreadsheetCellValue))()
            DateSystem = SpreadsheetDateSystem.Unknown
            AddressDialect = SpreadsheetAddressDialect.ExcelA1
        End Sub

        Public Property WorksheetName As String
        Public Property Address As String
        ' Source identity is optional for older Stage 3.04 payloads.
        Public Property WorkbookId As String
        Public Property WorkbookName As String
        Public Property WorksheetId As String
        ' Unknown means the host has not verified this workbook setting.
        Public Property DateSystem As SpreadsheetDateSystem
        ''' <summary>
        ''' Non-Excel hosts may explicitly specify the midnight origin for serial day values.
        ''' Nothing means unknown. Do not use with a known Excel DateSystem.
        ''' </summary>
        Public Property DateSerialOrigin As Nullable(Of DateTime)
        Public Property AddressDialect As SpreadsheetAddressDialect
        Public Property SelectionId As String
        Public Property SelectionRevision As String
        ' One-based worksheet coordinates; zero means legacy/unknown.
        Public Property StartRow As Integer
        Public Property StartColumn As Integer
        Public Property LinearModelPhysicalColumns As Integer()
        Public ReadOnly Property QualifiedAddress As String
            Get
                If String.IsNullOrWhiteSpace(Address) Then Return String.Empty
                If AddressDialect = SpreadsheetAddressDialect.HostNative Then Return If(Address, String.Empty)
                If AddressDialect <> SpreadsheetAddressDialect.ExcelA1 Then Return String.Empty
                Return SpreadsheetRangeAddress.Parse(Address, WorksheetName).QualifiedAddress
            End Get
        End Property
        Public Function ToReference() As SpreadsheetRangeReference
            Dim reference As SpreadsheetRangeReference
            Select Case AddressDialect
                Case SpreadsheetAddressDialect.ExcelA1
                    reference = SpreadsheetRangeReference.FromAddress(Address, WorksheetName, WorkbookName)
                Case SpreadsheetAddressDialect.HostNative
                    reference = SpreadsheetRangeReference.FromCoordinates(WorksheetName, StartRow, StartColumn,
                                                                         RowCount, ColumnCount, Address)
                    reference.WorkbookName = If(WorkbookName, String.Empty)
                Case Else
                    Throw New ArgumentException("Unknown source address dialect.", NameOf(AddressDialect))
            End Select
            reference.WorkbookId = If(WorkbookId, String.Empty)
            reference.WorksheetId = If(WorksheetId, String.Empty)
            reference.SelectionId = If(SelectionId, String.Empty)
            reference.SelectionRevision = If(SelectionRevision, String.Empty)
            If StartRow > 0 Then reference.StartRow = StartRow
            If StartColumn > 0 Then reference.StartColumn = StartColumn
            Return reference
        End Function
        Public Property RowCount As Integer
        Public Property ColumnCount As Integer
        Public Property Rows As List(Of List(Of SpreadsheetCellValue))
    End Class

    ''' <summary>
    ''' Where a host-specific result writer should place an output table.
    ''' NewWorkbook is part of the shared contract; individual hosts may report it as unsupported.
    ''' </summary>
    Public Enum SpreadsheetOutputDestination
        CurrentWorksheet = 0
        NewWorksheet = 1
        NewWorkbook = 2
    End Enum

    Public Class SpreadsheetOutputTarget

        Public Sub New()
            Destination = SpreadsheetOutputDestination.NewWorksheet
            WorksheetName = "BESHStat_Result"
            StartRow = 1
            StartColumn = 1
        End Sub

        Public Property Destination As SpreadsheetOutputDestination
        Public Property WorksheetName As String
        Public Property StartRow As Integer
        Public Property StartColumn As Integer

        Public Sub EnsureDefaults()
            If StartRow < 1 Then StartRow = 1
            If StartColumn < 1 Then StartColumn = 1
            If String.IsNullOrWhiteSpace(WorksheetName) Then WorksheetName = "BESHStat_Result"
        End Sub
    End Class
