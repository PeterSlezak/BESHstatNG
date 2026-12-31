Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.IO
Imports System.Linq
Imports System.Text
Imports BESHStatNG.Core

''' <summary>Versioned, bounded topology payload. Row provenance travels in the report tables.</summary>
Friend Module SankeyPlotTransport
    Friend Const MaximumNodes As Integer = 3000
    Friend Const MaximumLinks As Integer = 5000
    Friend Const MaximumStages As Integer = 500
    Friend Const MaximumPayload As Integer = 1000000

    Friend Function Write(flow As SankeyPlotResult) As String
        If flow.WeightScale <= 0 OrElse flow.NodeCount > MaximumNodes OrElse flow.LinkCount > MaximumLinks OrElse
            flow.StageCount > MaximumStages Then Return ""
        Dim names = flow.StageNames, totals = flow.StageTotals
        Dim nodes = flow.Nodes, links = flow.Links
        Using stream As New MemoryStream(), writer As New BinaryWriter(stream, Encoding.UTF8, leaveOpen:=True)
            writer.Write(1)
            writer.Write(names.Length)
            For i = 0 To names.Length - 1
                writer.Write(names(i))
                writer.Write(totals(i))
                If stream.Length > MaximumPayload Then Return ""
            Next
            writer.Write(flow.SourceObservationCount)
            writer.Write(flow.UsableObservationCount)
            writer.Write(flow.RawLinkCount)
            writer.Write(flow.WeightScale)
            writer.Write(nodes.Length)
            Dim indexes As New Dictionary(Of String, Integer)(StringComparer.Ordinal)
            For i = 0 To nodes.Length - 1
                Dim n = nodes(i)
                indexes.Add(n.Id, i)
                writer.Write(n.Id)
                writer.Write(n.Label)
                writer.Write(n.ColorKey)
                writer.Write(n.StageIndex)
                writer.Write(n.OrderInStage)
                writer.Write(n.FirstAppearanceIndex)
                writer.Write(n.IncomingWeight)
                writer.Write(n.OutgoingWeight)
                writer.Write(n.X)
                writer.Write(n.Y)
                writer.Write(n.Height)
                If stream.Length > MaximumPayload Then Return ""
            Next
            writer.Write(links.Length)
            For Each link In links
                writer.Write(indexes(link.SourceNodeId))
                writer.Write(indexes(link.TargetNodeId))
                writer.Write(link.FirstAppearanceIndex)
                writer.Write(link.Value)
                writer.Write(link.Thickness)
                writer.Write(link.SourceTop)
                writer.Write(link.TargetTop)
            Next
            writer.Flush()
            Return If(stream.Length <= MaximumPayload, Convert.ToBase64String(stream.ToArray()), "")
        End Using
    End Function

    Friend Function Read(payload As String) As SankeyPlotResult
        If String.IsNullOrEmpty(payload) OrElse payload.Length > (MaximumPayload + 2) \ 3 * 4 Then Throw Invalid()
        Try
            Dim bytes = Convert.FromBase64String(payload)
            If bytes.Length > MaximumPayload Then Throw Invalid()
            Using stream As New MemoryStream(bytes, writable:=False), reader As New BinaryReader(stream, New UTF8Encoding(False, True))
                If reader.ReadInt32() <> 1 Then Throw Invalid()
                Dim stages = Count(reader, 2, MaximumStages)
                Dim names(stages - 1) As String, totals(stages - 1) As Double
                For i = 0 To stages - 1
                    names(i) = Text(reader)
                    totals(i) = Number(reader, Double.MaxValue)
                Next
                Dim observed = Count(reader, 1, Integer.MaxValue)
                Dim used = Count(reader, 1, observed)
                Dim raw = Count(reader, used, Integer.MaxValue)
                Dim scale = Number(reader, Double.MaxValue)
                If scale <= 0 Then Throw Invalid()
                Dim nodes(Count(reader, 2, MaximumNodes) - 1) As SankeyNode
                Dim ids As New HashSet(Of String)(StringComparer.Ordinal)
                Dim stageSums(stages - 1) As Double
                For i = 0 To nodes.Length - 1
                    Dim id = Text(reader), label = Text(reader), color = Text(reader)
                    Dim stage = Count(reader, 0, stages - 1), order = Count(reader, 0, nodes.Length - 1)
                    Dim appearance = Count(reader, 0, nodes.Length - 1)
                    Dim incoming = Number(reader, Double.MaxValue), outgoing = Number(reader, Double.MaxValue)
                    Dim x = Number(reader, 1), y = Number(reader, 1), height = Number(reader, 1.000000000001R)
                    Dim value = Math.Max(incoming, outgoing)
                    If Not ids.Add(id) OrElse value <= 0 OrElse y + height > 1.000000000001R Then Throw Invalid()
                    nodes(i) = New SankeyNode(id, label, stage, order, incoming, outgoing, value, x, y, height, appearance, color)
                    stageSums(stage) += value
                Next
                For i = 0 To stages - 1
                    If Not Close(stageSums(i), totals(i)) Then Throw Invalid()
                Next
                Dim links(Count(reader, 1, Math.Min(raw, MaximumLinks)) - 1) As SankeyLink
                Dim endpoints As New HashSet(Of Tuple(Of Integer, Integer))
                Dim incomingSums(nodes.Length - 1) As Double, outgoingSums(nodes.Length - 1) As Double
                For i = 0 To links.Length - 1
                    Dim s = Count(reader, 0, nodes.Length - 1), t = Count(reader, 0, nodes.Length - 1)
                    Dim appearance = Count(reader, 0, links.Length - 1)
                    Dim weight = Number(reader, Double.MaxValue), thickness = Number(reader, 1.000000000001R)
                    Dim sourceTop = Number(reader, 1.000000000001R), targetTop = Number(reader, 1.000000000001R)
                    If weight <= 0 OrElse nodes(s).StageIndex >= nodes(t).StageIndex OrElse Not endpoints.Add(Tuple.Create(s, t)) OrElse
                        Not Close(thickness, scale * weight) OrElse
                        Not Contains(nodes(s), sourceTop, thickness) OrElse Not Contains(nodes(t), targetTop, thickness) Then Throw Invalid()
                    outgoingSums(s) += weight
                    incomingSums(t) += weight
                    links(i) = New SankeyLink(nodes(s).Id, nodes(t).Id, weight, thickness, sourceTop, targetTop, appearance)
                Next
                For i = 0 To nodes.Length - 1
                    If Not Close(incomingSums(i), nodes(i).IncomingWeight) OrElse Not Close(outgoingSums(i), nodes(i).OutgoingWeight) Then Throw Invalid()
                Next
                If stream.Position <> stream.Length Then Throw Invalid()
                Return New SankeyPlotResult(nodes, links, names, totals, observed, used, observed - used, raw, scale)
            End Using
        Catch ex As Exception When TypeOf ex Is IOException OrElse TypeOf ex Is ArgumentException
            Throw New FormatException("Invalid Sankey topology payload.", ex)
        End Try
    End Function

    Private Function Contains(node As SankeyNode, top As Double, height As Double) As Boolean
        Return top >= node.Y - 0.000000000001R AndAlso top + height <= node.Y + node.Height + 0.000000000001R
    End Function

    Private Function Close(left As Double, right As Double) As Boolean
        Return Not Double.IsInfinity(left) AndAlso Math.Abs(left - right) <= Math.Max(left, right) * 0.000000000001R
    End Function

    Private Function Count(reader As BinaryReader, minimum As Integer, maximum As Integer) As Integer
        Dim result = reader.ReadInt32()
        If result < minimum OrElse result > maximum Then Throw Invalid()
        Return result
    End Function

    Private Function Text(reader As BinaryReader) As String
        Dim value = reader.ReadString()
        If String.IsNullOrWhiteSpace(value) OrElse value.Length > 32769 Then Throw Invalid()
        Return value
    End Function

    Private Function Number(reader As BinaryReader, maximum As Double) As Double
        Dim result = reader.ReadDouble()
        If Double.IsNaN(result) OrElse result < 0 OrElse result > maximum Then Throw Invalid()
        Return result
    End Function

    Private Function Invalid() As FormatException
        Return New FormatException("Invalid Sankey topology payload.")
    End Function
End Module
