Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Runtime.Serialization
Imports BESHStatNG.Core.parametric

Partial Public NotInheritable Class PortableOutputCodec
    Private Const McpSchema As String = "beshstat.plot.mcp"

    ''' <summary>
    ''' Opt-in transport of the existing completed MCP payload. Procedure, alpha,
    ''' ordered labels, estimates and endpoints are copied exactly. This does not
    ''' certify drawable geometry or transport a complete inference object, native
    ''' marker styles, chart ownership, resize handlers or numerical work state.
    ''' </summary>
    Public Shared Function WriteMcp(data As MultipleComparisonPlotData) As String
        If data Is Nothing Then Throw New ArgumentNullException(NameOf(data))
        ComparisonChartPolicy.ValidatePlotData(data)
        Dim budget As New Budget(), count = data.Estimates.Length
        budget.AddValues(count) : budget.AddMetadata(count)
        Dim labels(count - 1) As WireMcpLabel
        For index = 0 To count - 1
            labels(index) = New WireMcpLabel With {
                .Text = If(data.Labels(index) Is Nothing, Nothing, EncodeText(data.Labels(index), budget))}
        Next
        Dim captured As New WireMcpData With {
            .Procedure = If(data.ProcedureName Is Nothing, Nothing, EncodeText(data.ProcedureName, budget)),
            .Alpha = DoubleBits(data.Alpha), .Labels = labels,
            .Estimates = EncodeDoubles(data.Estimates), .Lower = EncodeDoubles(data.LowerLimits), .Upper = EncodeDoubles(data.UpperLimits)}
        Return Serialize(New WireMcpEnvelope With {
            .Schema = McpSchema, .Version = 1, .TextEncoding = TextEncoding, .Data = captured})
    End Function

    ''' <summary>
    ''' Restores the existing public Core payload without evaluating statistics,
    ''' deriving decisions, changing unavailable numbers or constructing a host.
    ''' The same shared JSON grammar, duplicate/type-hint and resource guards apply.
    ''' </summary>
    Public Shared Function ReadMcp(json As String) As MultipleComparisonPlotData
        If json Is Nothing Then Throw New ArgumentNullException(NameOf(json))
        Try
            Dim envelope = Deserialize(Of WireMcpEnvelope)(json, "mcp-envelope", AddressOf McpMemberShape)
            ValidateEnvelope(envelope.Schema, envelope.Version, envelope.TextEncoding, McpSchema)
            Dim data = envelope.Data
            If data Is Nothing OrElse data.Labels Is Nothing OrElse data.Estimates Is Nothing OrElse
               data.Lower Is Nothing OrElse data.Upper Is Nothing Then Throw Invalid("Missing MCP data or arrays.")
            Dim count = data.Estimates.Length
            If count = 0 OrElse data.Labels.Length <> count OrElse data.Lower.Length <> count OrElse data.Upper.Length <> count Then
                Throw Invalid("MCP arrays must have equal nonzero lengths.")
            End If
            Dim budget As New Budget()
            budget.AddValues(count) : budget.AddMetadata(count)
            Dim labels(count - 1) As String
            For index = 0 To count - 1
                If data.Labels(index) Is Nothing Then Throw Invalid("Null MCP label record.")
                labels(index) = If(data.Labels(index).Text Is Nothing, Nothing, DecodeText(data.Labels(index).Text, budget))
            Next
            Dim restored As New MultipleComparisonPlotData With {
                .ProcedureName = If(data.Procedure Is Nothing, Nothing, DecodeText(data.Procedure, budget)),
                .Alpha = ReadDouble(data.Alpha), .Labels = labels,
                .Estimates = DecodeDoubles(data.Estimates), .LowerLimits = DecodeDoubles(data.Lower), .UpperLimits = DecodeDoubles(data.Upper)}
            ComparisonChartPolicy.ValidatePlotData(restored)
            Return restored
        Catch ex As ArgumentException
            Throw New FormatException("Invalid portable MCP payload.", ex)
        End Try
    End Function

    Private Shared Function McpMemberShape(owner As String, member As String) As String
        Select Case owner
            Case "mcp-envelope"
                Select Case member
                    Case "schema", "textEncoding" : Return "string"
                    Case "version" : Return "number"
                    Case "mcp" : Return "object:mcp-data"
                End Select
            Case "mcp-data"
                Select Case member
                    Case "procedure" : Return "string?"
                    Case "alpha" : Return "string"
                    Case "labels" : Return "array:mcp-label"
                    Case "estimates", "lower", "upper" : Return "array:string"
                End Select
            Case "mcp-label"
                If member = "text" Then Return "string?"
        End Select
        Return Nothing
    End Function

    <DataContract(Name:="mcp-envelope", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireMcpEnvelope
        <DataMember(Name:="schema", Order:=0, IsRequired:=True)> Public Property Schema As String
        <DataMember(Name:="version", Order:=1, IsRequired:=True)> Public Property Version As Integer
        <DataMember(Name:="textEncoding", Order:=2, IsRequired:=True)> Public Property TextEncoding As String
        <DataMember(Name:="mcp", Order:=3, IsRequired:=True)> Public Property Data As WireMcpData
    End Class

    <DataContract(Name:="mcp-data", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireMcpData
        <DataMember(Name:="procedure", Order:=0, IsRequired:=True)> Public Property Procedure As String
        <DataMember(Name:="alpha", Order:=1, IsRequired:=True)> Public Property Alpha As String
        <DataMember(Name:="labels", Order:=2, IsRequired:=True)> Public Property Labels As WireMcpLabel()
        <DataMember(Name:="estimates", Order:=3, IsRequired:=True)> Public Property Estimates As String()
        <DataMember(Name:="lower", Order:=4, IsRequired:=True)> Public Property Lower As String()
        <DataMember(Name:="upper", Order:=5, IsRequired:=True)> Public Property Upper As String()
    End Class

    <DataContract(Name:="mcp-label", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireMcpLabel
        <DataMember(Name:="text", Order:=0, IsRequired:=True)> Public Property Text As String
    End Class
End Class
