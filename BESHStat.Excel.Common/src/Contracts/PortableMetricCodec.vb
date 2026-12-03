Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Runtime.Serialization

Partial Public NotInheritable Class PortableOutputCodec
    Private Const MetricSchema As String = "beshstat.result.metrics"
    ''' <summary>Lossless opt-in numeric metrics, independent of the legacy structural snapshot's display markers.</summary>
    Public Shared Function WriteMetrics(metrics As IEnumerable(Of AnalysisMetricArtifact)) As String
        If metrics Is Nothing Then Throw New ArgumentNullException(NameOf(metrics))
        Dim budget As New Budget(), data As New List(Of WireMetric)()
        For Each item In metrics
            If item Is Nothing OrElse data.Count >= MaximumArtifacts OrElse (item.Role <> AnalysisMetricRole.Statistic AndAlso item.Role <> AnalysisMetricRole.PValue) Then Throw Invalid("Invalid metric collection or role.")
            budget.AddValues(1)
            data.Add(New WireMetric With {.Name = EncodeText(item.Name, budget), .Value = DoubleBits(item.Value), .Role = CInt(item.Role), .Unit = EncodeText(item.Unit, budget)})
        Next
        Return Serialize(New WireMetricEnvelope With {.Schema = MetricSchema, .Version = 1, .TextEncoding = TextEncoding, .Metrics = data.ToArray()})
    End Function
    Public Shared Function ReadMetrics(json As String) As IReadOnlyList(Of AnalysisMetricArtifact)
        If json Is Nothing Then Throw New ArgumentNullException(NameOf(json))
        Try
            Dim wire = Deserialize(Of WireMetricEnvelope)(json, "metric-envelope", AddressOf MetricShape)
            ValidateEnvelope(wire.Schema, wire.Version, wire.TextEncoding, MetricSchema)
            If wire.Metrics Is Nothing OrElse wire.Metrics.Length > MaximumArtifacts Then Throw Invalid("Invalid metric array.")
            Dim budget As New Budget(), result As New List(Of AnalysisMetricArtifact)()
            budget.AddValues(wire.Metrics.Length)
            For Each item In wire.Metrics
                If item Is Nothing OrElse item.Role < 0 OrElse item.Role > 1 Then Throw Invalid("Invalid metric or role.")
                result.Add(New AnalysisMetricArtifact(DecodeText(item.Name, budget), ReadDouble(item.Value), CType(item.Role, AnalysisMetricRole), DecodeText(item.Unit, budget)))
            Next
            Return result.AsReadOnly()
        Catch ex As ArgumentException
            Throw New FormatException("Invalid portable metric records.", ex)
        End Try
    End Function
    Private Shared Function MetricShape(owner As String, name As String) As String
        If owner = "metric-envelope" Then
            Select Case name
                Case "schema", "textEncoding" : Return "string"
                Case "version" : Return "number"
                Case "metrics" : Return "array:metric"
            End Select
        ElseIf owner = "metric" Then
            Select Case name
                Case "name", "value", "unit" : Return "string"
                Case "role" : Return "number"
            End Select
        End If
        Return Nothing
    End Function
    <DataContract(Name:="metric-envelope", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireMetricEnvelope
        <DataMember(Name:="schema", Order:=0, IsRequired:=True)> Public Property Schema As String
        <DataMember(Name:="version", Order:=1, IsRequired:=True)> Public Property Version As Integer
        <DataMember(Name:="textEncoding", Order:=2, IsRequired:=True)> Public Property TextEncoding As String
        <DataMember(Name:="metrics", Order:=3, IsRequired:=True)> Public Property Metrics As WireMetric()
    End Class
    <DataContract(Name:="metric", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireMetric
        <DataMember(Name:="name", Order:=0, IsRequired:=True)> Public Property Name As String
        <DataMember(Name:="value", Order:=1, IsRequired:=True)> Public Property Value As String
        <DataMember(Name:="role", Order:=2, IsRequired:=True)> Public Property Role As Integer
        <DataMember(Name:="unit", Order:=3, IsRequired:=True)> Public Property Unit As String
    End Class
End Class
