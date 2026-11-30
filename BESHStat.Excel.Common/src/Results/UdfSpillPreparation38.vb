Option Explicit On
Option Strict On
Imports BESHStatNG.Core

Imports System
Imports System.Collections.Generic


    ''' <summary>A zero-based spill-array cell, unrelated to a worksheet address.</summary>
    Public NotInheritable Class UdfSpillCell38
        Public Sub New(rowOrdinal As Integer, columnOrdinal As Integer)
            Me.RowOrdinal = rowOrdinal
            Me.ColumnOrdinal = columnOrdinal
        End Sub
        Public ReadOnly Property RowOrdinal As Integer
        Public ReadOnly Property ColumnOrdinal As Integer

    End Class

    Public NotInheritable Class UdfSpillPreparation38
        Private Sub New()
        End Sub

        Public Shared Function TwoValueTable(title As String, firstLabel As String, secondLabel As String) As UdfReportProjection38
            Dim table As New Global.BESHStatNG.Core.ResultTable()
            table.SetBody(New Object(,) {{firstLabel, New UdfSourceCellReference38(0)}, {secondLabel, New UdfSourceCellReference38(1)}})
            table.AddPvalueCellToFormat(2, 2)
            table.AddHeaderTopRow({title, ""})
            Return New UdfReportProjection38(table.ToOutputModel(), UdfReportPreparation38.NormalizeBlanks)
        End Function

        ''' <summary>Supplies computed scalar values to the existing two-value layout without duplicating its grammar.</summary>
        Public Shared Function TwoValueTable(title As String, firstLabel As String, firstValue As Double,
                                             secondLabel As String, secondValue As Double) As UdfReportProjection38
            Dim projection = TwoValueTable(title, firstLabel, secondLabel)
            Dim model = projection.ToOutputModel()
            Dim values() As Double = {firstValue, secondValue}
            For row = model.Values.GetLowerBound(0) To model.Values.GetUpperBound(0)
                For column = model.Values.GetLowerBound(1) To model.Values.GetUpperBound(1)
                    Dim reference = TryCast(model.Values(row, column), UdfSourceCellReference38)
                    If reference IsNot Nothing Then model.Values(row, column) = values(reference.SourceOrdinal)
                Next
            Next
            Return New UdfReportProjection38(model, projection.Preparation)
        End Function

        ''' <summary>Retains column-first then explicit-cell order, including repeated cells.</summary>
        Public Shared Function PvalueCells(model As Global.BESHStatNG.Core.ResultTableOutputModel,
                                          rows As Integer, columns As Integer) As UdfSpillCell38()
            Dim result As New List(Of UdfSpillCell38)()
            Dim firstBodyRow As Integer = model.TitleRows + model.HeaderTopRows
            Dim lastBodyRow As Integer = rows - model.FooterRows - 1
            For Each bodyColumn As Integer In model.PvalueColumns
                Dim columnIndex As Integer = model.HeaderLeftColumns + bodyColumn - 1
                If columnIndex < 0 OrElse columnIndex >= columns Then Continue For
                For rowIndex As Integer = Math.Max(0, firstBodyRow) To Math.Min(lastBodyRow, rows - 1)
                    result.Add(New UdfSpillCell38(rowIndex, columnIndex))
                Next
            Next
            For Each address As Global.BESHStatNG.Core.ResultTableCellAddress In model.PvalueCells
                Dim rowIndex As Integer = firstBodyRow + address.BodyRow - 1
                Dim columnIndex As Integer = model.HeaderLeftColumns + address.BodyColumn - 1
                If rowIndex < firstBodyRow OrElse rowIndex > lastBodyRow Then Continue For
                If columnIndex < 0 OrElse columnIndex >= columns Then Continue For
                result.Add(New UdfSpillCell38(rowIndex, columnIndex))
            Next
            Return result.ToArray()
        End Function

        Public Shared Function IsPValueLabel(label As String) As Boolean
            If String.IsNullOrWhiteSpace(label) Then Return False
            Dim normalized As New System.Text.StringBuilder(label.Length)
            For Each ch As Char In label
                If Char.IsLetterOrDigit(ch) Then normalized.Append(Char.ToLowerInvariant(ch))
            Next
            Return normalized.ToString().Contains("pvalue")
        End Function

        Public Shared Function StackWithBlankRow(a As Object(,), b As Object(,)) As Object(,)
            If a Is Nothing Then Return b
            If b Is Nothing Then Return a

            Dim rowsA As Integer = a.GetLength(0)
            Dim colsA As Integer = a.GetLength(1)
            Dim rowsB As Integer = b.GetLength(0)
            Dim colsB As Integer = b.GetLength(1)
            Dim layout As New Global.BESHStatNG.Excel.Common.UdfSpillStack38(rowsA, colsA, rowsB, colsB)
            Dim out(layout.RowCount - 1, layout.ColumnCount - 1) As Object

            For i As Integer = 0 To rowsA - 1
                For j As Integer = 0 To colsA - 1
                    out(i, j) = a(i, j)
                Next
            Next

            For i As Integer = 0 To rowsB - 1
                For j As Integer = 0 To colsB - 1
                    out(layout.SecondStartRow + i, j) = b(i, j)
                Next
            Next

            Return out
        End Function

        Public Shared Function NormalizeBlanks(table As Object) As Object(,)    
            Dim arr As Object(,) = TryCast(table, Object(,))
            If arr Is Nothing Then Return Nothing
    
            Dim rows As Integer = arr.GetLength(0)
            Dim cols As Integer = arr.GetLength(1)
            Dim out(rows - 1, cols - 1) As Object
    
            For r As Integer = 0 To rows - 1
                For c As Integer = 0 To cols - 1
                    Dim v As Object = arr(r, c)
    
                    If v Is Nothing Then
                        out(r, c) = String.Empty ' ExcelEmpty.Value
                    ElseIf TypeOf v Is DBNull Then
                        out(r, c) = String.Empty ' ExcelEmpty.Value
                    Else
                        out(r, c) = v
                    End If
                Next
            Next
    
            Return out
        End Function
    End Class
