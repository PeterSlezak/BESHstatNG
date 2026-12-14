Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Linq

''' <summary>Optional grouped plot projection respects the unchanged portable budgets.
''' Full prepared typed data remains owned by the analysis; no inference is repeated here.</summary>
Friend NotInheritable Class GroupedPlotTransportPolicy
    Friend Const UnavailableMessage As String = "Supplementary plot data exceeds the portable transport limits. Complete prepared data remains available in memory; no chart was rendered."
    Friend Shared Function IsLimitFailure(ex As ArgumentException) As Boolean
        Select Case ex.Message
            Case "Cell/point budget exceeded.", "Metadata array budget exceeded.", "Semantic text budget exceeded.",
                 "Serialized character/byte budget exceeded.", "Too many artifacts.", "Too many plot series.",
                 "Supplementary plot data exceeds the portable transport limits."
                Return True
        End Select
        Return False
    End Function
    Friend Shared Function IsOversizedTextFailure(ex As ArgumentException, texts As IEnumerable(Of String)) As Boolean
        'The codec combines null and excessive length in one error. Only proven
        'oversized, non-null captured text qualifies; null never grants a bypass.
        If ex.Message <> "Null or oversized semantic text." Then Return False
        Dim values = texts.ToArray()
        Return values.All(Function(s) s IsNot Nothing) AndAlso values.Any(Function(s) s.Length > PortableOutputCodec.MaximumCharacters)
    End Function
    Friend Shared Function Project(document As OutputDocument) As OutputDocument
        Dim items = document.Artifacts.ToList()
        For i = 0 To items.Count - 1
            Dim plot = TryCast(items(i), OutputPlotArtifact)
            If plot IsNot Nothing AndAlso plot.Data IsNot Nothing AndAlso Not plot.Data.TransportAvailable Then
                RemovePayload(items, i, plot)
            End If
        Next
        Do
            Dim projected As New OutputDocument(items, document.OutlierWitness, document.PairedWitness)
            If Not items.Any(Function(a) TypeOf a Is OutputPlotArtifact AndAlso DirectCast(a, OutputPlotArtifact).Data IsNot Nothing) Then Return projected
            Try
                PortableOutputCodec.WriteDocument(projected)
                Return projected
            Catch ex As ArgumentException When IsLimitFailure(ex) OrElse OversizedSourcePlotIndex(ex, items) >= 0
                'The enclosing UTF16/base64 document has its own existing budget.
                'Remove only an optional plot payload, retaining all independent tables.
                Dim index = OversizedSourcePlotIndex(ex, items)
                If index < 0 Then index = items.FindLastIndex(Function(a) TypeOf a Is OutputPlotArtifact AndAlso DirectCast(a, OutputPlotArtifact).Data IsNot Nothing)
                If index < 0 Then Return projected 'Tables alone remain subject to the ordinary writer limit.
                RemovePayload(items, index, DirectCast(items(index), OutputPlotArtifact))
            End Try
        Loop
    End Function
    Private Shared Function OversizedSourcePlotIndex(ex As ArgumentException, items As List(Of OutputArtifact)) As Integer
        If ex.Message <> "Null or oversized semantic text." Then Return -1
        For i = 0 To items.Count - 1
            Dim plot = TryCast(items(i), OutputPlotArtifact)
            If plot Is Nothing OrElse plot.Data Is Nothing OrElse plot.Data.Sources.Any(Function(s) s Is Nothing) Then Continue For
            Dim text = plot.Data.Sources.SelectMany(Function(s) New String() {s.WorkbookId, s.WorksheetId, s.WorksheetName, s.Address})
            If IsOversizedTextFailure(ex, text) Then Return i
        Next
        Return -1
    End Function
    Private Shared Sub RemovePayload(items As List(Of OutputArtifact), index As Integer, plot As OutputPlotArtifact)
        items(index) = New OutputPlotArtifact(plot.Id, plot.ReferenceKey, plot.Purpose, plot.Caption,
            If(plot.Description = "", "", plot.Description & " ") & UnavailableMessage)
        Dim stem = plot.Id & "-transport-unavailable", diagnosticId = stem, suffix = 0
        While items.Any(Function(a) String.Equals(a.Id, diagnosticId, StringComparison.Ordinal))
            suffix += 1
            diagnosticId = stem & "-" & suffix.ToString(Globalization.CultureInfo.InvariantCulture)
        End While
        items.Add(New OutputDiagnosticArtifact(diagnosticId, OutputDiagnosticSeverity.Warning,
            "plot.transport-unavailable", UnavailableMessage, plot.Id))
    End Sub
End Class
