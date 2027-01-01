Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports BESHStatNG.Excel.Common.ChartPreparation
Imports System.IO
Imports System.Linq
Imports System.Text
Imports BESHStatNG.Core

''' <summary>Mathematical coordinates expressed in outer-radius units. Y points up.</summary>
Public NotInheritable Class PolarDrawingPoint
    Friend Sub New(x As Double, y As Double)
        Me.X = x
        Me.Y = y
    End Sub
    Public ReadOnly Property X As Double
    Public ReadOnly Property Y As Double
End Class

Public NotInheritable Class PolarDrawingLabel
    Friend Sub New(text As String, position As PolarDrawingPoint)
        Me.Text = text
        Me.Position = position
    End Sub
    Public ReadOnly Property Text As String
    Public ReadOnly Property Position As PolarDrawingPoint
End Class

Public NotInheritable Class PolarDrawingGroup
    Friend Sub New(name As String, rows As Integer(), markers As PolarDrawingPoint(), paths As PolarDrawingPoint()())
        Me.Name = name
        Me.Rows = rows
        Me.Markers = markers
        Me.Paths = paths
    End Sub
    Public ReadOnly Property Name As String
    Public ReadOnly Property Rows As Integer()
    Public ReadOnly Property Markers As PolarDrawingPoint()
    Public ReadOnly Property Paths As PolarDrawingPoint()()
End Class

Public NotInheritable Class PolarDrawing
    Friend Sub New(rings As Double(), spokes As PolarDrawingPoint(), angular As PolarDrawingLabel(),
                   radial As PolarDrawingLabel(), groups As PolarDrawingGroup())
        Me.Rings = rings
        Me.Spokes = spokes
        Me.Angular = angular
        Me.Radial = radial
        Me.Groups = groups
    End Sub
    Public ReadOnly Property Rings As Double()
    Public ReadOnly Property Spokes As PolarDrawingPoint()
    Public ReadOnly Property Angular As PolarDrawingLabel()
    Public ReadOnly Property Radial As PolarDrawingLabel()
    Public ReadOnly Property Groups As PolarDrawingGroup()
End Class

''' <summary>Bounded drawing payload. Audit tables are independent of drawing limits.</summary>
Friend Module PolarPlotTransport
    Private Const MaxPoints As Integer = 3500
    Private Const MaxGroups As Integer = 200
    Private Const MaxTicks As Integer = 1000
    Private Const MaxBytes As Integer = 400000
    Private Const MaxText As Integer = 1024
    Private Const WorksheetRows As Integer = 1048576

    Friend Function Write(result As PolarPlotResult, firstRow As Integer, displayCulture As CultureInfo) As String
        If result.ValidPointCount > MaxPoints OrElse result.GroupCount > MaxGroups OrElse result.RadialSpan < 1.0E-300 Then Return ""
        Dim span = result.RadialSpan
        Dim groups = result.GroupSeries, radial = result.RadialLabels, angular = result.AngularLabels
        Dim rings = result.GridCircles, spokes = result.Spokes
        Dim captions = If(result.HasGrouping,
                          PolarChartPreparation.ResolveSeriesNames(groups, result, New PolarChartSettings(), displayCulture),
                          New String() {String.Empty})
        If captions.Any(Function(caption) Encoding.UTF8.GetByteCount(caption) > MaxText) Then Return ""
        Using stream As New MemoryStream(), writer As New BinaryWriter(stream, Encoding.UTF8, leaveOpen:=True)
            writer.Write(1)
            writer.Write(rings.Length)
            For Each ring In rings
                writer.Write(ring.PlotRadius / span)
            Next
            writer.Write(spokes.Length)
            For Each spoke In spokes
                writer.Write(Math.Cos(spoke.PlotAngleRadians))
                writer.Write(Math.Sin(spoke.PlotAngleRadians))
            Next
            For Each label In angular.Concat(radial)
                WriteText(writer, label.Text)
                writer.Write(label.X / span)
                writer.Write(label.Y / span)
            Next
            writer.Write(groups.Length)
            For i = 0 To groups.Length - 1
                Dim group = groups(i)
                WriteText(writer, captions(i))
                Dim rows = group.SourceIndices
                writer.Write(rows.Length)
                For Each row In rows
                    writer.Write(firstRow + row)
                Next
                WriteSeries(writer, group.MarkerSeries, span)
                Dim paths = If(result.ConnectPoints, group.DataSegments.Where(Function(segment) segment.Count > 1).ToArray(),
                               Array.Empty(Of PolarPlotSeries)())
                writer.Write(paths.Length)
                For Each path In paths
                    writer.Write(path.Count)
                    WriteSeries(writer, path, span)
                Next
            Next
            writer.Flush()
            Return If(stream.Length <= MaxBytes, Convert.ToBase64String(stream.ToArray()), "")
        End Using
    End Function

    Private Sub WriteSeries(writer As BinaryWriter, series As PolarPlotSeries, span As Double)
        Dim xs = series.XValues, ys = series.YValues
        For i = 0 To xs.Length - 1
            writer.Write(xs(i) / span)
            writer.Write(ys(i) / span)
        Next
    End Sub

    Friend Function Read(payload As String) As PolarDrawing
        If String.IsNullOrEmpty(payload) OrElse payload.Length > (MaxBytes + 2) \ 3 * 4 Then Throw Invalid()
        Try
            Dim bytes = Convert.FromBase64String(payload)
            If bytes.Length > MaxBytes Then Throw Invalid()
            Using stream As New MemoryStream(bytes, writable:=False), reader As New BinaryReader(stream, New UTF8Encoding(False, True))
                If reader.ReadInt32() <> 1 Then Throw Invalid()
                Dim rings(Count(reader, 1, MaxTicks - 1) - 1) As Double
                Dim previous = 0.0R
                For i = 0 To rings.Length - 1
                    rings(i) = Number(reader, 1)
                    If rings(i) <= previous Then Throw Invalid()
                    previous = rings(i)
                Next
                If rings(rings.Length - 1) <> 1 Then Throw Invalid()
                Dim spokes = Points(reader, Count(reader, 1, MaxTicks), 1)
                If spokes.Any(Function(p) Math.Abs(p.X * p.X + p.Y * p.Y - 1) > 0.000000000001R) Then Throw Invalid()
                Dim angular = Labels(reader, spokes.Length), radial = Labels(reader, rings.Length + 1)
                Dim groups(Count(reader, 1, MaxGroups) - 1) As PolarDrawingGroup
                Dim remaining = MaxPoints
                Dim seen As New HashSet(Of Integer)
                For i = 0 To groups.Length - 1
                    Dim name = Text(reader)
                    Dim length = Count(reader, 1, remaining)
                    remaining -= length
                    Dim rows(length - 1) As Integer, lastRow = 0
                    For j = 0 To length - 1
                        rows(j) = Count(reader, lastRow + 1, WorksheetRows)
                        lastRow = rows(j)
                        If Not seen.Add(lastRow) Then Throw Invalid()
                    Next
                    Dim markers = Points(reader, length, 1)
                    Dim paths(Count(reader, 0, length \ 2) - 1)() As PolarDrawingPoint
                    Dim left = length
                    For j = 0 To paths.Length - 1
                        Dim segmentLength = Count(reader, 2, left)
                        left -= segmentLength
                        paths(j) = Points(reader, segmentLength, 1)
                    Next
                    groups(i) = New PolarDrawingGroup(name, rows, markers, paths)
                Next
                If stream.Position <> stream.Length Then Throw Invalid()
                Return New PolarDrawing(rings, spokes, angular, radial, groups)
            End Using
        Catch ex As Exception When TypeOf ex Is IOException OrElse TypeOf ex Is FormatException OrElse TypeOf ex Is ArgumentException
            Throw Invalid()
        End Try
    End Function

    Private Function Points(reader As BinaryReader, count As Integer, limit As Double) As PolarDrawingPoint()
        Dim result(count - 1) As PolarDrawingPoint
        For i = 0 To count - 1
            result(i) = New PolarDrawingPoint(Number(reader, limit), Number(reader, limit))
        Next
        Return result
    End Function

    Private Function Labels(reader As BinaryReader, count As Integer) As PolarDrawingLabel()
        Dim result(count - 1) As PolarDrawingLabel
        For i = 0 To count - 1
            result(i) = New PolarDrawingLabel(Text(reader), New PolarDrawingPoint(Number(reader, 1.1R), Number(reader, 1.1R)))
        Next
        Return result
    End Function

    Private Function Count(reader As BinaryReader, minimum As Integer, maximum As Integer) As Integer
        Dim value = reader.ReadInt32()
        If value < minimum OrElse value > maximum Then Throw Invalid()
        Return value
    End Function

    Private Function Number(reader As BinaryReader, limit As Double) As Double
        Dim value = reader.ReadDouble()
        If Double.IsNaN(value) OrElse Math.Abs(value) > limit Then Throw Invalid()
        Return value
    End Function

    Private Sub WriteText(writer As BinaryWriter, value As String)
        Dim bytes = Encoding.UTF8.GetBytes(value)
        writer.Write(bytes.Length)
        writer.Write(bytes)
    End Sub

    Private Function Text(reader As BinaryReader) As String
        Dim length = reader.ReadInt32()
        If length < 0 OrElse length > MaxText Then Throw Invalid()
        Dim bytes = reader.ReadBytes(length)
        If bytes.Length <> length Then Throw Invalid()
        Return New UTF8Encoding(False, True).GetString(bytes)
    End Function

    Private Function Invalid() As FormatException
        Return New FormatException("Invalid polar drawing payload.")
    End Function
End Module
