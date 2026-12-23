Option Explicit On
Option Strict On
Imports BESHStatNG.Core
Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Text.RegularExpressions
Imports BESHStatNG.Excel.Common

Friend Interface IGroupedRangeReader
    ReadOnly Property WorkbookName As String
    Function Read(address As String, characterColumn As Integer) As DataObj
End Interface

Friend Interface IWholeColumnBounds
    Function IsWholeColumnSelection(address As String) As Boolean
End Interface

Friend NotInheritable Class ExcelGroupedRangeReader
    Implements IGroupedRangeReader, IColumnBounds, IWholeColumnBounds
    Private ReadOnly book As Microsoft.Office.Interop.Excel.Workbook
    Private ReadOnly checkpoint As Action
    Private ReadOnly allowance As WorksheetCellAllowance
    Friend ReadOnly Property InputWarning As String
    Friend Sub New(book As Microsoft.Office.Interop.Excel.Workbook, checkpoint As Action)
        Me.book=book : Me.checkpoint=checkpoint
        Me.allowance = WindowsWorksheetIo.Capture().Input
    End Sub
    Public ReadOnly Property WorkbookName As String Implements IGroupedRangeReader.WorkbookName
        Get
            Return book.Name
        End Get
    End Property
    Public Function Read(address As String, characterColumn As Integer) As DataObj Implements IGroupedRangeReader.Read
        checkpoint()
        Dim result As New DataObj
        Dim operation = ExcelDnaDataImporter.PrepareImports({address}, {True}, book, checkpoint:=checkpoint,
                                                            runInput:=allowance)
        operation.ImportInto(0, result, characterColumn)
        _InputWarning = operation.InputWarning
        Return result
    End Function
    Friend Function ReadSamples(addresses As String()) As DataObj()
        Dim operation = ExcelDnaDataImporter.PrepareImports(addresses, addresses.Select(Function(address) True).ToArray(),
                                                            book, checkpoint:=checkpoint, independentColumns:=True,
                                                            runInput:=allowance)
        Dim samples(addresses.Length - 1) As DataObj
        For index = 0 To samples.Length - 1
            samples(index) = New DataObj()
            operation.ImportInto(index, samples(index))
        Next
        _InputWarning = operation.InputWarning
        Return samples
    End Function
    Friend ReadOnly Property RequiresSamplePlanning As Boolean
        Get
            Return allowance.Maximum.HasValue
        End Get
    End Property
    Public Function IsWholeColumnSelection(address As String) As Boolean Implements IWholeColumnBounds.IsWholeColumnSelection
        Try
        checkpoint()
        Dim selected = WindowsInputRanges.Columns(address)
        If selected.Length <> 1 OrElse (selected(0).WorkbookName <> "" AndAlso Not String.Equals(selected(0).WorkbookName, book.Name, StringComparison.OrdinalIgnoreCase)) Then Throw New ArgumentException("Select one input column in the selected workbook.")
        Dim sheet = DirectCast(book.Worksheets.Item(selected(0).WorksheetName), Microsoft.Office.Interop.Excel.Worksheet)
        Dim result = WindowsInputRanges.IsWholeColumnSyntax(address) OrElse WindowsInputRanges.IsFullHeightSelection(selected(0), sheet.Rows.Count)
        checkpoint()
        Return result
        Catch ex As Runtime.InteropServices.COMException
            Throw New ArgumentException("The selected input column is no longer available; select the ranges again.", ex)
        End Try
    End Function
    Public Function BoundColumn(address As String) As String Implements IColumnBounds.BoundColumn
        Try
        checkpoint()
        Dim selected=WindowsInputRanges.Columns(address)
        If selected.Length<>1 OrElse (selected(0).WorkbookName<>"" AndAlso Not String.Equals(selected(0).WorkbookName,book.Name,StringComparison.OrdinalIgnoreCase)) Then Throw New ArgumentException("Select one input column in the selected workbook.")
        Dim sheet=DirectCast(book.Worksheets.Item(selected(0).WorksheetName),Microsoft.Office.Interop.Excel.Worksheet)
        Dim result=MannWhitneyRangeReader.ResolveBound(address,Function(qualified)
            checkpoint()
            Dim column=SpreadsheetRangeAddress.ColumnLetters(selected(0).StartColumn)
            Dim area=sheet.Range(column & ":" & column)
            Dim expected=ExcelDnaSharedApplicationAdapter.ToRangeReference(area)
            Dim last=ExcelDnaDataImporter.LastOccupiedRow(area)
            checkpoint()
            ExcelDnaSharedApplicationAdapter.VerifyReference(expected,ExcelDnaSharedApplicationAdapter.ToRangeReference(area))
            Return last
        End Function, sheet.Rows.Count, sheet.Columns.Count)
        checkpoint()
        Return result
        Catch ex As Runtime.InteropServices.COMException
            Throw New ArgumentException("The selected input column is no longer available; select the ranges again.", ex)
        End Try
    End Function
End Class

''' <summary>Input range context only. The shared cell/output-anchor parser stays strict.</summary>
Friend NotInheritable Class WindowsInputRanges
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
    Friend Shared Function AreaExpressions(value As String) As String()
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
        Return pieces.ToArray()
    End Function
    Friend Shared Function IsWholeColumnSyntax(value As String) As Boolean
        Dim expression=value.Trim()
        If expression.Contains("!") Then expression=expression.Substring(QualifierEnd(expression)+1)
        Return Regex.IsMatch(expression.Trim(),"^\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}$",RegexOptions.CultureInvariant)
    End Function
    Friend Shared Function Areas(value As String, Optional sheet As String = Nothing) As SpreadsheetRangeAddress()
        Dim pieces=AreaExpressions(value)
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
            If parsed.WorkbookName="" Then parsed.WorkbookName=book
            sheet=parsed.WorksheetName : result.Add(parsed)
        Next
        Return result.ToArray()
    End Function
    Friend Shared Function Qualified(column As SpreadsheetRangeAddress, Optional whole As Boolean=True) As String
        Dim letters=SpreadsheetRangeAddress.ColumnLetters(column.StartColumn)
        Dim address=If(whole AndAlso column.StartRow=1 AndAlso column.EndRow=SpreadsheetRangeAddress.ExcelMaxRows,letters & ":" & letters,letters & column.StartRow & ":" & letters & column.EndRow)
        Dim owner=If(String.IsNullOrEmpty(column.WorkbookName),"","[" & column.WorkbookName & "]") & column.WorksheetName
        Return "'" & owner.Replace("'","''") & "'!" & address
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
    Friend Shared Function IsFullHeightSelection(area As SpreadsheetRangeAddress,
                                                 Optional worksheetRows As Integer = SpreadsheetRangeAddress.ExcelMaxRows) As Boolean
        If area Is Nothing OrElse worksheetRows < 1 OrElse worksheetRows > SpreadsheetRangeAddress.ExcelMaxRows Then Throw New ArgumentException("The selected worksheet height is invalid.")
        Return area.StartRow = 1 AndAlso area.EndRow = worksheetRows
    End Function
    Friend Shared Function LocalColumnSelection(column As SpreadsheetRangeAddress, worksheetRows As Integer, worksheetColumns As Integer,
                                               Optional wholeColumnSyntax As Boolean=False) As String
        If column Is Nothing OrElse worksheetRows<1 OrElse worksheetRows>SpreadsheetRangeAddress.ExcelMaxRows OrElse worksheetColumns<1 OrElse worksheetColumns>SpreadsheetRangeAddress.ExcelMaxColumns Then Throw New ArgumentException("The selected worksheet dimensions are invalid.")
        If column.ColumnCount<>1 OrElse column.EndColumn>worksheetColumns Then Throw New ArgumentException("The selected input column exceeds this worksheet's bounds.")
        Dim letter=SpreadsheetRangeAddress.ColumnLetters(column.StartColumn)
        If column.StartRow=1 AndAlso ((wholeColumnSyntax AndAlso column.EndRow=SpreadsheetRangeAddress.ExcelMaxRows) OrElse column.EndRow=worksheetRows) Then Return letter & ":" & letter
        If column.EndRow>worksheetRows Then Throw New ArgumentException("The selected input rows exceed this worksheet's bounds.")
        Return letter & column.StartRow & ":" & letter & column.EndRow
    End Function
    ''' <summary>Planning-only canonical full height. Keep the actual selected host
    ''' reference separately; returned payload coordinates always use the bounded plan.</summary>
    Friend Shared Function PlanningReference(reference As SpreadsheetRangeReference, worksheetRows As Integer) As SpreadsheetRangeReference
        If worksheetRows<1 OrElse worksheetRows>SpreadsheetRangeAddress.ExcelMaxRows Then Throw New ArgumentException("The selected worksheet height is invalid.")
        Dim selected=ExcelDnaSharedApplicationAdapter.ValidateAcquisitionReference(reference)
        If selected.StartRow<>1 OrElse selected.RowCount<>worksheetRows Then Return selected
        Dim result=SpreadsheetRangeReference.FromAddress(ExcelDnaSharedApplicationAdapter.BoundedCoordinateAddress(1,selected.StartColumn,SpreadsheetRangeAddress.ExcelMaxRows,selected.ColumnCount),selected.WorksheetName,selected.WorkbookName)
        result.WorksheetId=selected.WorksheetId
        result.SelectionId=selected.SelectionId
        Return result
    End Function
    Friend Shared Function JoinAlignedInputs(addresses As IEnumerable(Of String), workbookName As String) As String
        If addresses Is Nothing OrElse String.IsNullOrWhiteSpace(workbookName) Then Throw New ArgumentException("The selected input workbook is unavailable.")
        Dim selected=addresses.ToArray()
        If selected.Length=0 Then Throw New ArgumentException("Select aligned input columns.")
        Dim sheet As String=Nothing
        For Each address In selected
            For Each area In Areas(address)
                If sheet Is Nothing Then sheet=area.WorksheetName
                If Not String.Equals(sheet,area.WorksheetName,StringComparison.OrdinalIgnoreCase) OrElse
                    (area.WorkbookName<>"" AndAlso Not String.Equals(area.WorkbookName,workbookName,StringComparison.OrdinalIgnoreCase)) Then Throw New ArgumentException("Aligned inputs must belong to the same selected workbook and worksheet.")
            Next
        Next
        Return String.Join(",",selected)
    End Function
    Friend Shared Function CaptureInputContext(controls As IEnumerable(Of Excel2007RefEdit)) As Action
        If controls Is Nothing Then Throw New ArgumentNullException(NameOf(controls))
        Dim selected=controls.ToArray(), addresses=selected.Select(Function(control) control.InputAddress()).ToArray()
        Dim books=selected.Select(Function(control) control.ExcelWorkBook).ToArray()
        Dim generations=selected.Select(Function(control) control.InputGeneration).ToArray()
        Dim workbookGenerations=selected.Select(Function(control) control.WorkbookGeneration).ToArray()
        Dim sheets=selected.Select(Function(control,index) If(books(index) Is Nothing,Nothing,WorksheetFromRefAdress(addresses(index),books(index)))).ToArray()
        Return Sub()
            Try
                For index=0 To selected.Length-1
                    Dim control=selected(index)
                    If control.InputGeneration<>generations(index) OrElse control.WorkbookGeneration<>workbookGenerations(index) OrElse
                        Not Object.ReferenceEquals(books(index),control.ExcelWorkBook) OrElse Not String.Equals(addresses(index),control.InputAddress(),StringComparison.Ordinal) Then Throw New ArgumentException("An input selection changed; select the ranges again.")
                    If books(index) IsNot Nothing AndAlso (Not Object.ReferenceEquals(books(index).Application.Workbooks.Item(books(index).Name),books(index)) OrElse
                        Not Object.ReferenceEquals(books(index).Worksheets.Item(sheets(index).Name),sheets(index))) Then Throw New ArgumentException("The selected input workbook or worksheet is no longer available.")
                Next
            Catch ex As Runtime.InteropServices.COMException
                Throw New ArgumentException("The selected input workbook or worksheet is no longer available; select the ranges again.",ex)
            End Try
        End Sub
    End Function
    ''' <summary>Full columns share their last occupied row before physical intersection.
    ''' Bounded selections are never independently compacted or rebased.</summary>
    Friend Shared Function BoundColumns(addresses As IReadOnlyList(Of String), lastOccupied As Func(Of String,Integer)) As String()
        If addresses Is Nothing Then Throw New ArgumentNullException(NameOf(addresses))
        If lastOccupied Is Nothing Then Throw New ArgumentNullException(NameOf(lastOccupied))
        Dim selected=addresses.Select(Function(a) Areas(a,If(a.Contains("!"),Nothing,"Input"))).ToArray()
        If selected.Any(Function(a) a.Length<>1) Then Throw New ArgumentException("Each input area must be one rectangle.")
        Dim whole=selected.Select(Function(a) a(0).StartRow=1 AndAlso a(0).EndRow=SpreadsheetRangeAddress.ExcelMaxRows).ToArray()
        Dim last=1
        For i=0 To addresses.Count-1
            If whole(i) Then
                Dim occupied=lastOccupied(addresses(i))
                If occupied<1 OrElse occupied>SpreadsheetRangeAddress.ExcelMaxRows Then Throw New ArgumentException("Invalid occupied input row bound.")
                last=Math.Max(last,occupied)
            End If
        Next
        Return addresses.Select(Function(a,i)
            If Not whole(i) Then Return a
            Dim prefix=If(a.Contains("!"),a.Substring(0,QualifierEnd(a)+1),"")
            Return prefix & SpreadsheetRangeAddress.ColumnLetters(selected(i)(0).StartColumn) & "1:" &
                SpreadsheetRangeAddress.ColumnLetters(selected(i)(0).EndColumn) & last.ToString(Globalization.CultureInfo.InvariantCulture)
        End Function).ToArray()
    End Function
    Friend Shared Function AcquireGrouped(byId As Boolean, groupAddress As String, dataAddress As String, workbookName As String,
                                          read As Func(Of String,Integer,DataObj), ByRef errorText As String,
                                          Optional bounds As IColumnBounds=Nothing,
                                          Optional readSamples As Func(Of String(), DataObj()) = Nothing) As MultiGroupsUnpairedData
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
        Dim addresses=values.Select(Function(column) Qualified(column)).ToArray()
        If readSamples IsNot Nothing Then
            Dim captured = readSamples(addresses).Select(Function(sample) UnivariateSelectionPolicy.CaptureImportedColumn(sample)).ToArray()
            Return WindowsUnivariateInputAdapter.SelectCapturedColumns(captured, errorText)
        End If
        If bounds IsNot Nothing Then
            Dim budget As New InputAcquisitionBudget(InputSizeLimits.NativeWorksheet)
            For index=0 To addresses.Length-1
                addresses(index)=bounds.BoundColumn(addresses(index))
                Dim bounded=Columns(addresses(index))
                If bounded.Length<>1 OrElse bounded(0).StartColumn<>values(index).StartColumn OrElse
                    Not String.Equals(bounded(0).WorksheetName,values(index).WorksheetName,StringComparison.OrdinalIgnoreCase) OrElse
                    (bounded(0).WorkbookName<>"" AndAlso Not String.Equals(bounded(0).WorkbookName,workbookName,StringComparison.OrdinalIgnoreCase)) Then Throw New ArgumentException("The bounded input column changed ownership or coordinates.")
                Dim shape = TryCast(bounds, IWholeColumnBounds)
                Dim whole = IsFullHeightSelection(values(index)) OrElse (shape IsNot Nothing AndAlso shape.IsWholeColumnSelection(Qualified(values(index))))
                If Not whole AndAlso (bounded(0).StartRow<>values(index).StartRow OrElse bounded(0).EndRow<>values(index).EndRow) Then Throw New ArgumentException("Explicit bounded input rows must be retained.")
                budget.AddRange(bounded(0).RowCount,1)
            Next
            budget.Checkpoint()
        End If
        For Each address In addresses
            capturedColumns.Add(Global.BESHStatNG.Excel.Common.UnivariateSelectionPolicy.CaptureImportedColumn(read(address,-1)))
        Next
        Return WindowsUnivariateInputAdapter.SelectCapturedColumns(capturedColumns,errorText)
    End Function
End Class
