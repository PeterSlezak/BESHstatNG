Option Explicit On
Option Strict On
Imports System
Imports System.Linq
Imports System.Runtime.Serialization
Imports BESHStatNG.Core

Partial Public NotInheritable Class PortableOutputCodec
    Private Const BoxSchema As String = "beshstat.plot.box"
    ''' <summary>Copies completed Core box statistics/geometry, including raw order,
    ''' sorted-to-input permutation, whiskers, all outliers and the exact captured axes.</summary>
    Public Shared Function WriteBox(data As BoxPlotSeriesData) As String
        If data Is Nothing Then Throw New ArgumentNullException(NameOf(data))
        Dim budget As New Budget(), series = CaptureBoxSeries(data, budget)
        ValidateBox(series)
        Return Serialize(New WireBoxEnvelope With {.Schema = BoxSchema, .Version = 1, .TextEncoding = TextEncoding, .Series = series})
    End Function
    Public Shared Function ReadBox(json As String) As BoxPlotSeriesData
        If json Is Nothing Then Throw New ArgumentNullException(NameOf(json))
        Try
            Dim wire = Deserialize(Of WireBoxEnvelope)(json, "box-envelope", AddressOf BoxShape)
            ValidateEnvelope(wire.Schema, wire.Version, wire.TextEncoding, BoxSchema)
            ValidateBox(wire.Series)
            Return RestoreBoxSeries(wire.Series, New Budget())
        Catch ex As ArgumentException
            Throw New FormatException("Invalid portable grouped box geometry.", ex)
        End Try
    End Function
    Private Shared Sub ValidateBox(series As WireBoxSeries)
        If series Is Nothing OrElse series.Groups Is Nothing OrElse series.Labels Is Nothing OrElse series.Positions Is Nothing OrElse series.Axis Is Nothing OrElse
            series.Groups.Length = 0 OrElse series.Groups.Length <> series.Labels.Length OrElse series.Groups.Length <> series.Positions.Length Then Throw Invalid("Invalid box group axes.")
        For i = 0 To series.Groups.Length - 1
            Dim g = series.Groups(i)
            If g Is Nothing OrElse g.Aggregate Is Nothing OrElse series.Labels(i) Is Nothing OrElse g.Ordinal <> i OrElse series.Positions(i) <> DoubleBits(i + 1.0) Then Throw Invalid("Invalid stored box group identity.")
            Dim a = g.Aggregate, n = a.N
            If n < 1 OrElse n > MaximumValues OrElse a.Raw Is Nothing OrElse a.Sorted Is Nothing OrElse a.Small Is Nothing OrElse a.Large Is Nothing OrElse
                a.SmallFlags Is Nothing OrElse a.LargeFlags Is Nothing OrElse a.SortedToInput Is Nothing OrElse g.X Is Nothing OrElse g.Segments Is Nothing OrElse
                a.Raw.Length <> n OrElse a.Sorted.Length <> n OrElse a.SmallFlags.Length <> n OrElse a.LargeFlags.Length <> n OrElse a.SortedToInput.Length <> n OrElse g.X.Length <> n Then Throw Invalid("Invalid stored box observation shape.")
            Dim seen(n - 1) As Boolean, prior As Double = Double.NegativeInfinity
            For j = 0 To n - 1
                Dim ordinal = a.SortedToInput(j), value = ReadDouble(a.Sorted(j))
                If ordinal < 0 OrElse ordinal >= n OrElse seen(ordinal) OrElse a.Sorted(j) <> a.Raw(ordinal) OrElse Not NormalFinite(value) OrElse value < prior OrElse Not NormalFinite(ReadDouble(g.X(j))) Then Throw Invalid("Invalid stored box permutation/coordinates.")
                seen(ordinal) = True : prior = value
            Next
            If Not a.Sorted.Where(Function(token, j) a.SmallFlags(j)).SequenceEqual(a.Small) OrElse Not a.Sorted.Where(Function(token, j) a.LargeFlags(j)).SequenceEqual(a.Large) Then Throw Invalid("Stored box outliers disagree with flags.")
            'Undefined/nonrepresentable summary and axis bits remain data, never
            'manufactured finite geometry. OutputPlotData carries honest availability.
            For Each token In {a.Q1, a.Median, a.Q3, a.Iqr, a.Mean, a.Min, a.Max, g.LowerWhisker, g.UpperWhisker,
                g.Segments.Blank, g.Segments.Median, g.Segments.Q3, g.Segments.Q3Minus, g.Segments.MedianMinus, series.Axis.Min, series.Axis.Max, series.Axis.Scale}
                ReadDouble(token)
            Next
        Next
    End Sub
    Private Shared Function BoxShape(owner As String, member As String) As String
        If owner = "box-envelope" Then
            Select Case member
                Case "schema", "textEncoding" : Return "string"
                Case "version" : Return "number"
                Case "series" : Return "object:box-series"
            End Select
        End If
        Return DistributionShape(owner, member)
    End Function
    <DataContract(Name:="box-envelope", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireBoxEnvelope
        <DataMember(Name:="schema", Order:=0, IsRequired:=True)> Public Property Schema As String
        <DataMember(Name:="version", Order:=1, IsRequired:=True)> Public Property Version As Integer
        <DataMember(Name:="textEncoding", Order:=2, IsRequired:=True)> Public Property TextEncoding As String
        <DataMember(Name:="series", Order:=3, IsRequired:=True)> Public Property Series As WireBoxSeries
    End Class
End Class
