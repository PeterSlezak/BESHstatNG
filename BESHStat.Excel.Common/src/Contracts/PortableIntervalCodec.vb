Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Runtime.Serialization

Partial Public NotInheritable Class PortableOutputCodec
    Private Const IntervalSchema As String = "beshstat.result.intervals"
    ''' <summary>Transports stored interval facts and identities, not an interval estimator or drawable-geometry certification.</summary>
    Public Shared Function WriteIntervals(values As IEnumerable(Of ConfidenceIntervalSnapshot)) As String
        If values Is Nothing Then Throw New ArgumentNullException(NameOf(values))
        Dim items As New List(Of WireInterval)(), budget As New Budget()
        For Each item In values
            If items.Count >= MaximumArtifacts Then Throw Invalid("Too many interval records.")
            budget.AddValues(1)
            If item Is Nothing Then
                items.Add(Nothing)
            Else
                items.Add(New WireInterval With {.Id = EncodeText(item.Id, budget), .Label = EncodeText(item.Label, budget),
                    .Estimate = DoubleBits(item.Estimate), .Lower = DoubleBits(item.LowerLimit), .Upper = DoubleBits(item.UpperLimit),
                    .Alpha = DoubleBits(item.Alpha), .StandardError = If(item.StandardError.HasValue, DoubleBits(item.StandardError.GetValueOrDefault()), Nothing),
                    .Available = item.Available, .Diagnostic = EncodeText(item.Diagnostic, budget)})
            End If
        Next
        Return Serialize(New WireIntervalEnvelope With {.Schema = IntervalSchema, .Version = 1, .TextEncoding = TextEncoding, .Items = items.ToArray()})
    End Function
    Public Shared Function ReadIntervals(json As String) As IReadOnlyList(Of ConfidenceIntervalSnapshot)
        If json Is Nothing Then Throw New ArgumentNullException(NameOf(json))
        Try
            Dim wire = Deserialize(Of WireIntervalEnvelope)(json, "interval-envelope", AddressOf IntervalShape)
            ValidateEnvelope(wire.Schema, wire.Version, wire.TextEncoding, IntervalSchema)
            If wire.Items Is Nothing OrElse wire.Items.Length > MaximumArtifacts Then Throw Invalid("Invalid interval array.")
            Dim result As New List(Of ConfidenceIntervalSnapshot)(), budget As New Budget()
            budget.AddValues(wire.Items.Length)
            For Each item In wire.Items
                If item Is Nothing Then
                    result.Add(Nothing)
                Else
                    Dim standardError As Double? = Nothing
                    If item.StandardError IsNot Nothing Then standardError = ReadDouble(item.StandardError)
                    result.Add(New ConfidenceIntervalSnapshot(DecodeText(item.Id, budget), DecodeText(item.Label, budget),
                        ReadDouble(item.Estimate), ReadDouble(item.Lower), ReadDouble(item.Upper), ReadDouble(item.Alpha), standardError,
                        DecodeText(item.Diagnostic, budget), item.Available))
                End If
            Next
            Return result.AsReadOnly()
        Catch ex As ArgumentException
            Throw New FormatException("Invalid portable interval records.", ex)
        End Try
    End Function
    Private Shared Function IntervalShape(owner As String, name As String) As String
        If owner = "interval-envelope" Then
            Select Case name
                Case "schema", "textEncoding" : Return "string"
                Case "version" : Return "number"
                Case "items" : Return "array:nullable-object:interval"
            End Select
        ElseIf owner = "interval" Then
            Select Case name
                Case "id", "label", "estimate", "lower", "upper", "alpha", "diagnostic" : Return "string"
                Case "standardError" : Return "string?"
                Case "available" : Return "boolean"
            End Select
        End If
        Return Nothing
    End Function
    <DataContract(Name:="interval-envelope", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireIntervalEnvelope
        <DataMember(Name:="schema", Order:=0, IsRequired:=True)> Public Property Schema As String
        <DataMember(Name:="version", Order:=1, IsRequired:=True)> Public Property Version As Integer
        <DataMember(Name:="textEncoding", Order:=2, IsRequired:=True)> Public Property TextEncoding As String
        <DataMember(Name:="items", Order:=3, IsRequired:=True)> Public Property Items As WireInterval()
    End Class
    <DataContract(Name:="interval", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireInterval
        <DataMember(Name:="id", Order:=0, IsRequired:=True)> Public Property Id As String
        <DataMember(Name:="label", Order:=1, IsRequired:=True)> Public Property Label As String
        <DataMember(Name:="estimate", Order:=2, IsRequired:=True)> Public Property Estimate As String
        <DataMember(Name:="lower", Order:=3, IsRequired:=True)> Public Property Lower As String
        <DataMember(Name:="upper", Order:=4, IsRequired:=True)> Public Property Upper As String
        <DataMember(Name:="alpha", Order:=5, IsRequired:=True)> Public Property Alpha As String
        <DataMember(Name:="standardError", Order:=6, IsRequired:=True)> Public Property StandardError As String
        <DataMember(Name:="available", Order:=7, IsRequired:=True)> Public Property Available As Boolean
        <DataMember(Name:="diagnostic", Order:=8, IsRequired:=True)> Public Property Diagnostic As String
    End Class
End Class
