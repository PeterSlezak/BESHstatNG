Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Runtime.Serialization

Partial Public NotInheritable Class PortableOutputCodec
    Private Const NormalPlotSchema As String = "beshstat.plot.normal-detrended"

    ''' <summary>Transports the stored detrended geometry and source permutation without computing normal scores or fitting a line.</summary>
    Public Shared Function WriteDetrendedNormalPlot(plot As DetrendedNormalPlotSpec) As String
        If plot Is Nothing Then Throw New ArgumentNullException(NameOf(plot))
        If plot.PointCount > MaximumValues Then Throw Invalid("Normal plot point budget exceeded.")
        Dim budget As New Budget(), x = plot.X, delta = plot.Delta, zx = plot.ZeroLineX, zy = plot.ZeroLineY, ordinals = plot.SourceOrdinals
        ValidateNormalGeometry(x, delta, zx, zy, ordinals, plot.ScoreMethod, plot.LineMethod, plot.Available, budget)
        Dim data As New WireNormalPlot With {.Available = plot.Available, .Diagnostic = EncodeText(plot.Diagnostic, budget),
            .ScoreMethod = EncodeText(plot.ScoreMethod, budget), .LineMethod = EncodeText(plot.LineMethod, budget),
            .X = EncodeDoubles(x), .Delta = EncodeDoubles(delta), .ZeroLineX = EncodeDoubles(zx), .ZeroLineY = EncodeDoubles(zy),
            .SourceOrdinals = DirectCast(ordinals.Clone(), Integer()), .ChartTitle = EncodeText(plot.ChartTitle, budget),
            .XTitle = EncodeText(plot.XAxisTitle, budget), .YTitle = EncodeText(plot.YAxisTitle, budget)}
        Return Serialize(New WireNormalEnvelope With {.Schema = NormalPlotSchema, .Version = 1, .TextEncoding = TextEncoding, .Plot = data})
    End Function

    Public Shared Function ReadDetrendedNormalPlot(json As String) As DetrendedNormalPlotSpec
        If json Is Nothing Then Throw New ArgumentNullException(NameOf(json))
        Try
            Dim wire = Deserialize(Of WireNormalEnvelope)(json, "normal-envelope", AddressOf NormalMemberShape)
            ValidateEnvelope(wire.Schema, wire.Version, wire.TextEncoding, NormalPlotSchema)
            Dim data = wire.Plot
            If data Is Nothing OrElse data.X Is Nothing OrElse data.Delta Is Nothing OrElse data.ZeroLineX Is Nothing OrElse
                data.ZeroLineY Is Nothing OrElse data.SourceOrdinals Is Nothing Then Throw Invalid("Null normal plot data.")
            If data.X.Length > MaximumValues OrElse data.Delta.Length <> data.X.Length OrElse data.SourceOrdinals.Length <> data.X.Length OrElse
                data.ZeroLineX.Length > 2 OrElse data.ZeroLineY.Length > 2 Then Throw Invalid("Invalid normal plot array shape.")
            Dim budget As New Budget(), score = DecodeText(data.ScoreMethod, budget), line = DecodeText(data.LineMethod, budget)
            Dim x = DecodeDoubles(data.X), delta = DecodeDoubles(data.Delta), zx = DecodeDoubles(data.ZeroLineX), zy = DecodeDoubles(data.ZeroLineY)
            ValidateNormalGeometry(x, delta, zx, zy, data.SourceOrdinals, score, line, data.Available, budget)
            'The natural owner's constructor copies already stored facts. It does not call
            'NormalPlotSeriesData.Compute, DetrendedNormalPlot.Build or any inference method.
            Dim result As New DetrendedNormalPlotSpec(x, delta, zx, zy, data.SourceOrdinals, score, line,
                DecodeText(data.Diagnostic, budget), data.Available)
            If DecodeText(data.ChartTitle, budget) <> result.ChartTitle OrElse DecodeText(data.XTitle, budget) <> result.XAxisTitle OrElse
                DecodeText(data.YTitle, budget) <> result.YAxisTitle Then Throw Invalid("Unsupported normal plot captions.")
            Return result
        Catch ex As ArgumentException
            Throw New FormatException("Invalid portable detrended normal plot.", ex)
        End Try
    End Function

    Private Shared Sub ValidateNormalGeometry(x As Double(), delta As Double(), zx As Double(), zy As Double(), ordinals As Integer(),
                                              score As String, line As String, available As Boolean, budget As Budget)
        If x Is Nothing OrElse delta Is Nothing OrElse zx Is Nothing OrElse zy Is Nothing OrElse ordinals Is Nothing Then Throw Invalid("Null normal plot geometry.")
        If x.Length <> delta.Length OrElse x.Length <> ordinals.Length Then Throw Invalid("Normal plot arrays must agree.")
        budget.AddValues(CLng(x.Length) + zx.Length) : budget.AddMetadata(ordinals.Length)
        If Not available Then
            If x.Length <> 0 OrElse delta.Length <> 0 OrElse ordinals.Length <> 0 OrElse zx.Length <> 0 OrElse zy.Length <> 0 Then Throw Invalid("Unavailable normal geometry cannot contain partial points.")
            Return
        End If
        If x.Length < 2 OrElse zx.Length <> 2 OrElse zy.Length <> 2 OrElse x(0) >= x(x.Length - 1) Then Throw Invalid("Available normal geometry needs a nonzero observed span and zero reference.")
        If Array.IndexOf(New String() {"Blom", "Rankit", "Van Der Waerden"}, score) < 0 OrElse
            Array.IndexOf(New String() {"SPSS", "OLS", "R"}, line) < 0 Then Throw Invalid("Unknown available normal scoring or line method.")
        Dim seen(ordinals.Length - 1) As Boolean
        For i = 0 To x.Length - 1
            If Not NormalFinite(x(i)) OrElse Not NormalFinite(delta(i)) OrElse (i > 0 AndAlso x(i) < x(i - 1)) Then Throw Invalid("Normal points must be finite and retain sorted order.")
            Dim ordinal = ordinals(i)
            If ordinal < 0 OrElse ordinal >= ordinals.Length OrElse seen(ordinal) Then Throw Invalid("Normal source ordinals must be an exact permutation.")
            seen(ordinal) = True
        Next
        If BitConverter.DoubleToInt64Bits(zx(0)) <> BitConverter.DoubleToInt64Bits(x(0)) OrElse
            BitConverter.DoubleToInt64Bits(zx(1)) <> BitConverter.DoubleToInt64Bits(x(x.Length - 1)) OrElse zy(0) <> 0.0R OrElse zy(1) <> 0.0R Then Throw Invalid("Normal zero reference must retain the observed endpoints at zero.")
    End Sub

    Private Shared Function NormalFinite(value As Double) As Boolean
        Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
    End Function

    Private Shared Function NormalMemberShape(owner As String, name As String) As String
        If owner = "normal-envelope" Then
            Select Case name
                Case "schema", "textEncoding" : Return "string"
                Case "version" : Return "number"
                Case "plot" : Return "object:normal-data"
            End Select
        ElseIf owner = "normal-data" Then
            Select Case name
                Case "available" : Return "boolean"
                Case "diagnostic", "scoreMethod", "lineMethod", "chartTitle", "xTitle", "yTitle" : Return "string"
                Case "x", "delta", "zeroLineX", "zeroLineY" : Return "array:string"
                Case "sourceOrdinals" : Return "array:number"
            End Select
        End If
        Return Nothing
    End Function

    <DataContract(Name:="normal-envelope", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireNormalEnvelope
        <DataMember(Name:="schema", Order:=0, IsRequired:=True)> Public Property Schema As String
        <DataMember(Name:="version", Order:=1, IsRequired:=True)> Public Property Version As Integer
        <DataMember(Name:="textEncoding", Order:=2, IsRequired:=True)> Public Property TextEncoding As String
        <DataMember(Name:="plot", Order:=3, IsRequired:=True)> Public Property Plot As WireNormalPlot
    End Class

    <DataContract(Name:="normal-data", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireNormalPlot
        <DataMember(Name:="available", Order:=0, IsRequired:=True)> Public Property Available As Boolean
        <DataMember(Name:="diagnostic", Order:=1, IsRequired:=True)> Public Property Diagnostic As String
        <DataMember(Name:="scoreMethod", Order:=2, IsRequired:=True)> Public Property ScoreMethod As String
        <DataMember(Name:="lineMethod", Order:=3, IsRequired:=True)> Public Property LineMethod As String
        <DataMember(Name:="x", Order:=4, IsRequired:=True)> Public Property X As String()
        <DataMember(Name:="delta", Order:=5, IsRequired:=True)> Public Property Delta As String()
        <DataMember(Name:="zeroLineX", Order:=6, IsRequired:=True)> Public Property ZeroLineX As String()
        <DataMember(Name:="zeroLineY", Order:=7, IsRequired:=True)> Public Property ZeroLineY As String()
        <DataMember(Name:="sourceOrdinals", Order:=8, IsRequired:=True)> Public Property SourceOrdinals As Integer()
        <DataMember(Name:="chartTitle", Order:=9, IsRequired:=True)> Public Property ChartTitle As String
        <DataMember(Name:="xTitle", Order:=10, IsRequired:=True)> Public Property XTitle As String
        <DataMember(Name:="yTitle", Order:=11, IsRequired:=True)> Public Property YTitle As String
    End Class
End Class
