Option Explicit On
Option Strict On
Imports System
Imports BESHStatNG.Excel.Common
Imports InteropExcel = Microsoft.Office.Interop.Excel

''' <summary>One pinned joined acquisition for the paired t and signed-rank routes.
''' Selected rows are intersected physically before complete pairs are admitted.</summary>
Friend NotInheritable Class WindowsPairedRangeReader
    Private Sub New()
    End Sub

    Friend Shared Function Acquire(firstAddress As String, secondAddress As String,
                                   firstBook As InteropExcel.Workbook, secondBook As InteropExcel.Workbook,
                                   checkpoint As Action, ByRef errorText As String,
                                   Optional describe As Action(Of String) = Nothing) As TwoGroupsPairedData
        checkpoint?.Invoke()
        If firstBook Is Nothing OrElse secondBook Is Nothing Then Throw New ArgumentException("The selected paired input workbook is unavailable.")
        If Not String.Equals(firstBook.FullName, secondBook.FullName, StringComparison.OrdinalIgnoreCase) Then
            Throw New ArgumentException("Paired input ranges must belong to the same workbook and worksheet.")
        End If
        Dim verify As Action = If(checkpoint, Sub()
                                             End Sub)
        Dim reader As New ExcelGroupedRangeReader(firstBook, verify)
        Dim result = Acquire(firstAddress, secondAddress, firstBook.Name, reader, errorText)
        verify()
        If Not String.IsNullOrEmpty(reader.InputWarning) Then describe?.Invoke(reader.InputWarning)
        Return result
    End Function

    ''' <summary>The shipping parse/join/read route with an operation-local managed reader.
    ''' The reader retains selected workbook ownership and shared transport budgets.</summary>
    Friend Shared Function Acquire(firstAddress As String, secondAddress As String, workbookName As String,
                                   reader As IGroupedRangeReader, ByRef errorText As String) As TwoGroupsPairedData
        If reader Is Nothing Then Throw New ArgumentNullException(NameOf(reader))
        If String.IsNullOrWhiteSpace(workbookName) OrElse Not String.Equals(workbookName, reader.WorkbookName, StringComparison.OrdinalIgnoreCase) Then
            Throw New ArgumentException("The paired input reader does not own the selected workbook.")
        End If
        Dim first = WindowsInputRanges.Columns(firstAddress), second = WindowsInputRanges.Columns(secondAddress)
        If first.Length <> 1 OrElse second.Length <> 1 Then Throw New ArgumentException("Select one column for each paired input.")
        For Each selected In {first(0), second(0)}
            If selected.WorkbookName <> "" AndAlso Not String.Equals(selected.WorkbookName, workbookName, StringComparison.OrdinalIgnoreCase) Then
                Throw New ArgumentException("Paired input range does not belong to the selected workbook.")
            End If
        Next
        If Not String.Equals(first(0).WorksheetName, second(0).WorksheetName, StringComparison.OrdinalIgnoreCase) Then
            Throw New ArgumentException("Paired input ranges must belong to the same workbook and worksheet.")
        End If
        Dim firstQualified = WindowsInputRanges.Qualified(first(0)), secondQualified = WindowsInputRanges.Qualified(second(0))
        Dim joined = firstQualified & ", " & secondQualified.Substring(secondQualified.LastIndexOf("!"c) + 1)
        Return WindowsPairedInputAdapter.SelectPairs(reader.Read(joined, -1), errorText)
    End Function
End Class
