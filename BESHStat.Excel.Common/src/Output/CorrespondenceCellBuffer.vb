Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Threading
Imports BESHStatNG.Core

''' <summary>Compact immutable-on-seal storage for the five correspondence scalar types.
''' Integer and IEEE 754 values retain their original types and bits. String slots are shared
''' within each table. No table-sized boxed matrix is required for preview, paging or slicing.</summary>
Friend NotInheritable Class CorrespondenceCellBuffer
    Friend Const MaximumCells As Integer = 4500000
    Friend Const MaximumBytes As Long = 128L * 1024L * 1024L
    Friend Const CellBytes As Integer = 9
    Friend Const Blank As Byte = 0
    Friend Const Int32Value As Byte = 1
    Friend Const Int64Value As Byte = 2
    Friend Const DoubleValue As Byte = 3
    Friend Const FalseValue As Byte = 4
    Friend Const TrueValue As Byte = 5
    Friend Const TextValue As Byte = 6

    Private ReadOnly _tags As Byte()
    Private ReadOnly _values As Long()
    Private ReadOnly _strings As New List(Of String)
    Private _unique As New Dictionary(Of String, Integer)(StringComparer.Ordinal)
    Private _count As Integer
    Private _bytes As Long

    Friend Sub New(rows As Integer, columns As Integer)
        Dim count = CLng(rows) * columns
        If rows < 1 OrElse columns < 1 OrElse count > MaximumCells Then
            Throw New ArgumentException("Correspondence table exceeds its compact cell budget.")
        End If
        RowCount = rows
        ColumnCount = columns
        ReDim _tags(CInt(count) - 1)
        ReDim _values(CInt(count) - 1)
        _bytes = CellBytes * count
    End Sub

    Friend ReadOnly Property RowCount As Integer
    Friend ReadOnly Property ColumnCount As Integer

    Friend ReadOnly Property Bytes As Long
        Get
            Return _bytes
        End Get
    End Property

    Friend Sub Append(value As Object)
        If value Is Nothing Then
            Append(Blank)
        ElseIf TypeOf value Is Integer Then
            Append(Int32Value, DirectCast(value, Integer))
        ElseIf TypeOf value Is Long Then
            Append(Int64Value, DirectCast(value, Long))
        ElseIf TypeOf value Is Double Then
            Append(DoubleValue, BitConverter.DoubleToInt64Bits(DirectCast(value, Double)))
        ElseIf TypeOf value Is Boolean Then
            Append(If(DirectCast(value, Boolean), TrueValue, FalseValue))
        ElseIf TypeOf value Is String Then
            Append(TextValue, text:=DirectCast(value, String))
        Else
            Throw New ArgumentException("Unsupported correspondence scalar.")
        End If
    End Sub

    Friend Sub Append(tag As Byte, Optional bits As Long = 0, Optional text As String = Nothing)
        If _unique Is Nothing OrElse _count = _tags.Length Then Throw New InvalidOperationException("The correspondence table is full.")
        Select Case tag
            Case Blank, FalseValue, TrueValue
                If bits <> 0 OrElse text IsNot Nothing Then Throw New ArgumentException("Unexpected correspondence scalar payload.")
            Case Int32Value
                If bits < Integer.MinValue OrElse bits > Integer.MaxValue OrElse text IsNot Nothing Then
                    Throw New ArgumentException("Invalid 32-bit correspondence integer.")
                End If
            Case Int64Value, DoubleValue
                If text IsNot Nothing Then Throw New ArgumentException("Unexpected correspondence numeric payload.")
                If tag = DoubleValue Then
                    Dim value = BitConverter.Int64BitsToDouble(bits)
                    If Double.IsNaN(value) OrElse Double.IsInfinity(value) Then Throw New ArgumentException("Nonfinite correspondence value.")
                End If
            Case TextValue
                If bits <> 0 OrElse text Is Nothing OrElse text.Length > 32767 Then
                    Throw New ArgumentException("Invalid correspondence text payload.")
                End If
                Dim index As Integer
                If Not _unique.TryGetValue(text, index) Then
                    _bytes += 96L + 2L * text.Length
                    If _bytes > MaximumBytes Then Throw New ArgumentException("Correspondence text exceeds its compact byte budget.")
                    index = _strings.Count
                    _unique.Add(text, index)
                    _strings.Add(text)
                End If
                bits = index
            Case Else
                Throw New ArgumentException("Invalid correspondence scalar tag.")
        End Select
        _tags(_count) = tag
        _values(_count) = bits
        _count += 1
    End Sub

    Friend Sub Seal()
        If _count <> _tags.Length Then Throw New ArgumentException("Incomplete correspondence table.")
        _unique = Nothing
    End Sub

    Friend Function Tag(position As Integer) As Byte
        Return _tags(position)
    End Function

    Friend Function Bits(position As Integer) As Long
        Return _values(position)
    End Function

    Friend Function Text(position As Integer) As String
        Return _strings(CInt(_values(position)))
    End Function

    Friend Function Read(position As Integer) As Object
        Select Case Tag(position)
            Case Blank : Return Nothing
            Case Int32Value : Return CInt(Bits(position))
            Case Int64Value : Return Bits(position)
            Case DoubleValue : Return BitConverter.Int64BitsToDouble(Bits(position))
            Case FalseValue : Return False
            Case TrueValue : Return True
            Case TextValue : Return Text(position)
            Case Else : Throw New InvalidOperationException("Invalid correspondence storage state.")
        End Select
    End Function

    Friend Shared Function Pack(id As String, caption As String, model As ResultTableOutputModel,
                                cancellation As CancellationToken) As OutputTableArtifact
        Dim buffer As New CorrespondenceCellBuffer(model.RowCount, model.ColumnCount)
        For row = 0 To model.RowCount - 1
            cancellation.ThrowIfCancellationRequested()
            For column = 0 To model.ColumnCount - 1
                buffer.Append(model.Values(row, column))
            Next
        Next
        buffer.Seal()
        Return New OutputTableArtifact(id, caption, model, buffer)
    End Function
End Class
