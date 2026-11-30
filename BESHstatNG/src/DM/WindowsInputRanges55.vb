Option Explicit On
Option Strict On
Imports BESHStatNG.Core
Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Text.RegularExpressions
Imports BESHStatNG.Excel.Common

Friend Interface IGroupedRangeReader55
    ReadOnly Property WorkbookName As String
    Function Read(address As String, characterColumn As Integer) As DataObj
End Interface

Friend NotInheritable Class ExcelGroupedRangeReader55
    Implements IGroupedRangeReader55
    Private ReadOnly book As Microsoft.Office.Interop.Excel.Workbook
    Private ReadOnly checkpoint As Action
    Friend Sub New(book As Microsoft.Office.Interop.Excel.Workbook, checkpoint As Action)
        Me.book=book : Me.checkpoint=checkpoint
    End Sub
    Public ReadOnly Property WorkbookName As String Implements IGroupedRangeReader55.WorkbookName
        Get
            Return book.Name
        End Get
    End Property
    Public Function Read(address As String, characterColumn As Integer) As DataObj Implements IGroupedRangeReader55.Read
        checkpoint()
        Dim result As New DataObj
        result.LoadCoreDataTable(ExcelDnaDataImporter.ImportFromBook55(address,True,book),CharCols:=characterColumn,cloneTable:=False)
        Return result
    End Function
End Class

''' <summary>Input range context only. The shared cell/output-anchor parser stays strict.</summary>
Friend NotInheritable Class WindowsInputRanges55
    Private Sub New()
    End Sub
    Friend Shared Function QualifierEnd(value As String) As Integer
        Dim quoted=False,i=0
        While i<value.Length
            If value(i)="'"c Then
                If quoted AndAlso i+1<value.Length AndAlso value(i+1)="'"c Then
                    i+=1
                Else
                    quoted=Not quoted
                End If
            ElseIf value(i)="!"c AndAlso Not quoted Then
                Return i
            End If
            i+=1
        End While
        Throw New ArgumentException("Input range must identify a valid worksheet.")
    End Function
    Friend Shared Function Qualifier(value As String) As SpreadsheetRangeAddress
        If String.IsNullOrWhiteSpace(value) Then Throw New ArgumentException("Select an input range.")
        Return SpreadsheetRangeAddress.Parse(value.Substring(0,QualifierEnd(value)+1) & "A1")
    End Function
    Friend Shared Function InWorksheet(value As String, worksheetName As String) As String
        If String.IsNullOrWhiteSpace(value) OrElse value.Contains("!") Then Return value
        If String.IsNullOrWhiteSpace(worksheetName) Then Throw New SpreadsheetInputValidationException(New SpreadsheetValidationReport({New SpreadsheetValidationIssue("input.range",SpreadsheetValidationSeverity.Error,"Select an explicit worksheet for this unqualified input range.","input")}))
        'Validate in input context without treating a bare letter as a cell or output anchor.
        Try
            Areas(value,worksheetName)
        Catch ex As ArgumentException
            Throw New SpreadsheetInputValidationException(New SpreadsheetValidationReport({New SpreadsheetValidationIssue("input.range",SpreadsheetValidationSeverity.Error,"Select a valid bounded or whole-column input range.","input")}))
        End Try
        Return "'" & worksheetName.Replace("'","''") & "'!" & value
    End Function
    Friend Shared Function Areas(value As String, Optional sheet As String = Nothing) As SpreadsheetRangeAddress()
        If String.IsNullOrWhiteSpace(value) Then Throw New ArgumentException("Select an input range.")
        Dim pieces As New List(Of String), start=0, quoted=False, i=0
        While i<value.Length
            If value(i)="'"c Then
                If quoted AndAlso i+1<value.Length AndAlso value(i+1)="'"c Then
                    i+=1
                Else
                    quoted=Not quoted
                End If
            ElseIf value(i)=","c AndAlso Not quoted Then
                pieces.Add(value.Substring(start,i-start)) : start=i+1
            End If
            i+=1
        End While
        If quoted Then Throw New ArgumentException("Unclosed quoted worksheet name.")
        pieces.Add(value.Substring(start))
        Dim result As New List(Of SpreadsheetRangeAddress), book=""
        For Each piece In pieces
            Dim expression=piece.Trim(), bang=expression.LastIndexOf("!"c)
            Dim address=If(bang<0,expression,expression.Substring(bang+1))
            Dim whole=Regex.Match(address,"^\$?([A-Za-z]{1,3}):\$?([A-Za-z]{1,3})$",RegexOptions.CultureInvariant)
            If whole.Success Then expression=If(bang<0,"",expression.Substring(0,bang+1)) & whole.Groups(1).Value & "1:" & whole.Groups(2).Value & SpreadsheetRangeAddress.ExcelMaxRows.ToString(Globalization.CultureInfo.InvariantCulture)
            Dim parsed=SpreadsheetRangeAddress.Parse(expression,sheet)
            If String.IsNullOrWhiteSpace(parsed.WorksheetName) Then Throw New ArgumentException("Input ranges must identify a worksheet.")
            If book<>"" AndAlso parsed.WorkbookName<>"" AndAlso Not String.Equals(book,parsed.WorkbookName,StringComparison.OrdinalIgnoreCase) Then Throw New ArgumentException("Input ranges must belong to the same workbook.")
            If parsed.WorkbookName<>"" Then book=parsed.WorkbookName
            sheet=parsed.WorksheetName : result.Add(parsed)
        Next
        Return result.ToArray()
    End Function
    Friend Shared Function Qualified(column As SpreadsheetRangeAddress, Optional whole As Boolean=True) As String
        Dim letters=SpreadsheetRangeAddress.ColumnLetters(column.StartColumn)
        Dim address=If(whole AndAlso column.StartRow=1 AndAlso column.EndRow=SpreadsheetRangeAddress.ExcelMaxRows,letters & ":" & letters,letters & column.StartRow & ":" & letters & column.EndRow)
        Return "'" & column.WorksheetName.Replace("'","''") & "'!" & address
    End Function
    Friend Shared Function Columns(value As String) As SpreadsheetRangeAddress()
        Dim result As New List(Of SpreadsheetRangeAddress)
        For Each area In Areas(value)
            For c=area.StartColumn To area.EndColumn
                Dim column=SpreadsheetRangeAddress.Parse(SpreadsheetRangeAddress.ColumnLetters(c) & area.StartRow & ":" & SpreadsheetRangeAddress.ColumnLetters(c) & area.EndRow,area.WorksheetName)
                column.WorkbookName=area.WorkbookName : result.Add(column)
            Next
        Next
        Return result.ToArray()
    End Function
    ''' <summary>Full columns share their last occupied row before physical intersection.
    ''' Bounded selections are never independently compacted or rebased.</summary>
    Friend Shared Function BoundColumns(addresses As IReadOnlyList(Of String), lastOccupied As Func(Of String,Integer)) As String()
        Dim whole=addresses.Select(Function(a) Regex.IsMatch(a.Trim(),"^\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}$",RegexOptions.CultureInvariant)).ToArray()
        Dim last=1
        For i=0 To addresses.Count-1
            If whole(i) Then last=Math.Max(last,lastOccupied(addresses(i)))
        Next
        If last<1 OrElse last>SpreadsheetRangeAddress.ExcelMaxRows Then Throw New ArgumentException("Invalid occupied input row bound.")
        Return addresses.Select(Function(a,i) If(whole(i),a.Split(":"c)(0) & "1:" & a.Split(":"c)(1) & last.ToString(Globalization.CultureInfo.InvariantCulture),a)).ToArray()
    End Function
    Friend Shared Function AcquireGrouped(byId As Boolean, groupAddress As String, dataAddress As String, workbookName As String,
                                          read As Func(Of String,Integer,DataObj), ByRef errorText As String) As MultiGroupsUnpairedData
        Dim values As SpreadsheetRangeAddress(),groups As SpreadsheetRangeAddress()
        Try
        values=Columns(dataAddress)
        groups=If(byId,Columns(groupAddress),New SpreadsheetRangeAddress(){})
        For Each area In values.Concat(groups)
            If area.WorkbookName<>"" AndAlso Not String.Equals(area.WorkbookName,workbookName,StringComparison.OrdinalIgnoreCase) Then Throw New ArgumentException("Input workbook does not match the selected workbook.")
            If Not String.Equals(area.WorksheetName,values(0).WorksheetName,StringComparison.OrdinalIgnoreCase) Then Throw New ArgumentException("Input ranges must be on the same worksheet.")
        Next
        If byId AndAlso (values.Length<>1 OrElse groups.Length<>1) Then Throw New ArgumentException("Group by ID requires one group column and one value column.")
        Catch ex As ArgumentException
            Throw New SpreadsheetInputValidationException(New SpreadsheetValidationReport({New SpreadsheetValidationIssue("input.range",SpreadsheetValidationSeverity.Error,
                "Select valid whole-column or bounded A1 input ranges on one worksheet in the selected workbook. " & ex.Message,"input")}))
        End Try
        If byId Then
            Dim address=Qualified(groups(0)) & "," & Qualified(values(0)).Substring(Qualified(values(0)).LastIndexOf("!"c)+1)
            Return WindowsUnivariateInputAdapter.SelectById(read(address,0),errorText)
        End If
        Dim capturedColumns As New List(Of UnivariateImportedColumn)
        For Each column In values
            capturedColumns.Add(Global.BESHStatNG.Excel.Common.UnivariateSelectionPolicy.CaptureImportedColumn(read(Qualified(column),-1)))
        Next
        Return WindowsUnivariateInputAdapter.SelectCapturedColumns(capturedColumns,errorText)
    End Function
End Class
