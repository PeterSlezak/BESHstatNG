Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Runtime.Serialization
Imports BESHStatNG.Core.nonparametric

Partial Public NotInheritable Class PortableOutputCodec
    Private Const FriedmanSchema As String = "beshstat.plot.friedman"

    ''' <summary>Transports the existing published rank specification; does not recalculate ranks, Nemenyi decisions, maximal groups or native layout.</summary>
    Public Shared Function WriteFriedmanPlot(spec As FriedmanPlotSpec) As String
        If spec Is Nothing Then Throw New ArgumentNullException(NameOf(spec))
        Dim b As New Budget(), points = spec.Points, groups = spec.Groups
        b.AddValues(points.Length) : b.AddMetadata(groups.Length)
        Dim data As New WireFriedman With {.SourceVersion = spec.Version, .Available = spec.IsAvailable,
            .Diagnostic = FriedmanText(spec.Diagnostic, b), .Method = FriedmanText(spec.MethodIdentifier, b), .SourceIdentity = FriedmanText(spec.SourceIdentity, b),
            .Alpha = DoubleBits(spec.Alpha), .Cd = If(spec.CD.HasValue, DoubleBits(spec.CD.GetValueOrDefault()), Nothing),
            .TreatmentCount = spec.TreatmentCount, .BlockCount = spec.BlockCount, .DomainMaximum = DoubleBits(spec.DomainMaximum),
            .Points = points.Select(Function(point)
                If point Is Nothing Then Throw Invalid("Null Friedman rank point.")
                Return New WireFriedmanPoint With {.Ordinal = point.Ordinal, .Label = FriedmanText(point.Label, b),
                    .MeanRank = DoubleBits(point.MeanRank), .SumRank = DoubleBits(point.SumRank), .NormalizedX = DoubleBits(point.NormalizedX)}
            End Function).ToArray(), .Groups = groups.Select(Function(group)
                If group Is Nothing Then Throw Invalid("Null Friedman rank group.")
                Dim members = group.Members
                b.AddMetadata(members.Length)
                Return New WireFriedmanGroup With {.Members = members, .LeftRank = DoubleBits(group.LeftRank), .RightRank = DoubleBits(group.RightRank), .Lane = group.Lane}
            End Function).ToArray(), .NoDiscrimination = spec.NoWithinBlockDiscrimination, .HasTies = spec.HasTies,
            .DecisionDisagreement = spec.PValueDecisionDisagreement, .SourceStatus = CInt(spec.SourceStatus)}
        ValidateFriedman(data)
        Return Serialize(New WireFriedmanEnvelope With {.Schema = FriedmanSchema, .Version = 1, .TextEncoding = TextEncoding, .Spec = data})
    End Function

    Public Shared Function ReadFriedmanPlot(json As String) As FriedmanPlotSpec
        If json Is Nothing Then Throw New ArgumentNullException(NameOf(json))
        Try
            Dim e = Deserialize(Of WireFriedmanEnvelope)(json, "friedman-envelope", AddressOf FriedmanShape)
            ValidateEnvelope(e.Schema, e.Version, e.TextEncoding, FriedmanSchema)
            ValidateFriedman(e.Spec)
            Dim d = e.Spec, b As New Budget()
            b.AddValues(d.Points.Length) : b.AddMetadata(d.Groups.Length)
            Dim points = d.Points.Select(Function(point) New FriedmanRankPoint(point.Ordinal, FriedmanReadText(point.Label, b),
                ReadDouble(point.MeanRank), ReadDouble(point.SumRank), ReadDouble(point.NormalizedX))).ToArray()
            Dim groups = d.Groups.Select(Function(group)
                b.AddMetadata(group.Members.Length)
                Return New FriedmanRankGroup(group.Members, ReadDouble(group.LeftRank), ReadDouble(group.RightRank), group.Lane)
            End Function).ToArray()
            Dim cd As Double? = Nothing
            If d.Cd IsNot Nothing Then cd = ReadDouble(d.Cd)
            Return New FriedmanPlotSpec(d.Available, FriedmanReadText(d.Diagnostic, b), FriedmanReadText(d.Method, b), FriedmanReadText(d.SourceIdentity, b),
                ReadDouble(d.Alpha), cd, d.TreatmentCount, d.BlockCount, ReadDouble(d.DomainMaximum), points, groups,
                d.NoDiscrimination, d.HasTies, d.DecisionDisagreement, CType(d.SourceStatus, FriedmanNemenyiStatus))
        Catch ex As ArgumentException
            Throw New FormatException("Invalid portable Friedman specification.", ex)
        End Try
    End Function

    Private Shared Function FriedmanText(value As String, b As Budget) As String
        Return If(value Is Nothing, Nothing, EncodeText(value, b))
    End Function
    Private Shared Function FriedmanReadText(value As String, b As Budget) As String
        Return If(value Is Nothing, Nothing, DecodeText(value, b))
    End Function
    Private Shared Sub ValidateFriedman(d As WireFriedman)
        If d Is Nothing OrElse d.SourceVersion <> 1 OrElse d.SourceStatus < 0 OrElse d.SourceStatus > 7 OrElse d.TreatmentCount < 0 OrElse d.BlockCount < 0 OrElse
            d.Points Is Nothing OrElse d.Groups Is Nothing OrElse d.Points.Length > 200 OrElse d.Groups.Length > MaximumArtifacts Then Throw Invalid("Invalid Friedman snapshot shape/version/status.")
        If d.Available Then
            Dim alpha = ReadDouble(d.Alpha), domain = ReadDouble(d.DomainMaximum)
            If d.SourceStatus <> 0 OrElse d.TreatmentCount < 3 OrElse d.TreatmentCount > 200 OrElse d.BlockCount < 2 OrElse d.Points.Length <> d.TreatmentCount OrElse
                Not NormalFinite(alpha) OrElse alpha <= 0 OrElse alpha >= 1 OrElse d.Cd Is Nothing OrElse Not NormalFinite(ReadDouble(d.Cd)) OrElse ReadDouble(d.Cd) <= 0 OrElse
                Not NormalFinite(domain) OrElse domain < d.TreatmentCount Then Throw Invalid("Invalid available Friedman fields.")
        End If
        'Unavailable Create paths can retain partial rank/group facts after a plot-only
        'failure. Preserve those snapshots; do not turn unavailability into empty defaults.
        Dim byId As New Dictionary(Of Integer, Integer)(), priorRank As Double = Double.NegativeInfinity
        For i = 0 To d.Points.Length - 1
            Dim point = d.Points(i)
            If point Is Nothing OrElse point.Ordinal < 1 OrElse point.Ordinal > d.TreatmentCount OrElse byId.ContainsKey(point.Ordinal) Then Throw Invalid("Invalid Friedman treatment identity.")
            Dim rank = ReadDouble(point.MeanRank), sum = ReadDouble(point.SumRank), normalized = ReadDouble(point.NormalizedX), domain = ReadDouble(d.DomainMaximum)
            If Not NormalFinite(rank) OrElse rank < 1 OrElse rank > d.TreatmentCount OrElse Not NormalFinite(sum) OrElse Not NormalFinite(normalized) OrElse normalized < 0 OrElse normalized > 1 OrElse
                Not NormalFinite(domain) OrElse domain <= 1 OrElse rank < priorRank OrElse DoubleBits((rank - 1.0R) / (domain - 1.0R)) <> point.NormalizedX Then Throw Invalid("Invalid Friedman stored rank coordinate.")
            If i > 0 AndAlso rank = priorRank Then
                Dim previous = d.Points(i - 1), previousSum = ReadDouble(previous.SumRank)
                If sum < previousSum OrElse (sum = previousSum AndAlso point.Ordinal < previous.Ordinal) Then Throw Invalid("Friedman tied ranks must retain stored deterministic order.")
            End If
            byId.Add(point.Ordinal, i) : priorRank = rank
        Next
        For i = 0 To d.Groups.Length - 1
            Dim group = d.Groups(i)
            If group Is Nothing OrElse group.Members Is Nothing OrElse group.Members.Length < 2 OrElse group.Members.Length > d.Points.Length OrElse group.Lane <> i Then Throw Invalid("Invalid Friedman group shape/lane.")
            Dim start As Integer
            If Not byId.TryGetValue(group.Members(0), start) OrElse start + group.Members.Length > d.Points.Length Then Throw Invalid("Friedman group does not bind stored treatments.")
            For j = 0 To group.Members.Length - 1
                If d.Points(start + j).Ordinal <> group.Members(j) Then Throw Invalid("Friedman group members must retain contiguous stored rank order.")
            Next
            If group.LeftRank <> d.Points(start).MeanRank OrElse group.RightRank <> d.Points(start + group.Members.Length - 1).MeanRank Then Throw Invalid("Friedman group endpoints disagree with stored points.")
        Next
    End Sub

    Private Shared Function FriedmanShape(owner As String, member As String) As String
        Select Case owner
            Case "friedman-envelope"
                Select Case member
                    Case "schema", "textEncoding" : Return "string"
                    Case "version" : Return "number"
                    Case "spec" : Return "object:friedman-data"
                End Select
            Case "friedman-data"
                Select Case member
                    Case "sourceVersion", "treatmentCount", "blockCount", "sourceStatus" : Return "number"
                    Case "available", "pValueDecisionDisagreement" : Return "boolean"
                    Case "noWithinBlockDiscrimination", "hasTies" : Return "boolean?"
                    Case "diagnostic", "method", "sourceIdentity", "cd" : Return "string?"
                    Case "alpha", "domainMaximum" : Return "string"
                    Case "points" : Return "array:friedman-point"
                    Case "groups" : Return "array:friedman-group"
                End Select
            Case "friedman-point"
                Select Case member
                    Case "ordinal" : Return "number"
                    Case "label" : Return "string?"
                    Case "meanRank", "sumRank", "normalizedX" : Return "string"
                End Select
            Case "friedman-group"
                Select Case member
                    Case "members" : Return "array:number"
                    Case "leftRank", "rightRank" : Return "string"
                    Case "lane" : Return "number"
                End Select
        End Select
        Return Nothing
    End Function

    <DataContract(Name:="friedman-envelope", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireFriedmanEnvelope
        <DataMember(Name:="schema", Order:=0, IsRequired:=True)> Public Property Schema As String
        <DataMember(Name:="version", Order:=1, IsRequired:=True)> Public Property Version As Integer
        <DataMember(Name:="textEncoding", Order:=2, IsRequired:=True)> Public Property TextEncoding As String
        <DataMember(Name:="spec", Order:=3, IsRequired:=True)> Public Property Spec As WireFriedman
    End Class

    <DataContract(Name:="friedman-data", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireFriedman
        <DataMember(Name:="sourceVersion", Order:=0, IsRequired:=True)> Public Property SourceVersion As Integer
        <DataMember(Name:="available", Order:=1, IsRequired:=True)> Public Property Available As Boolean
        <DataMember(Name:="diagnostic", Order:=2, IsRequired:=True)> Public Property Diagnostic As String
        <DataMember(Name:="method", Order:=3, IsRequired:=True)> Public Property Method As String
        <DataMember(Name:="sourceIdentity", Order:=4, IsRequired:=True)> Public Property SourceIdentity As String
        <DataMember(Name:="alpha", Order:=5, IsRequired:=True)> Public Property Alpha As String
        <DataMember(Name:="cd", Order:=6, IsRequired:=True)> Public Property Cd As String
        <DataMember(Name:="treatmentCount", Order:=7, IsRequired:=True)> Public Property TreatmentCount As Integer
        <DataMember(Name:="blockCount", Order:=8, IsRequired:=True)> Public Property BlockCount As Integer
        <DataMember(Name:="domainMaximum", Order:=9, IsRequired:=True)> Public Property DomainMaximum As String
        <DataMember(Name:="points", Order:=10, IsRequired:=True)> Public Property Points As WireFriedmanPoint()
        <DataMember(Name:="groups", Order:=11, IsRequired:=True)> Public Property Groups As WireFriedmanGroup()
        <DataMember(Name:="noWithinBlockDiscrimination", Order:=12, IsRequired:=True)> Public Property NoDiscrimination As Boolean?
        <DataMember(Name:="hasTies", Order:=13, IsRequired:=True)> Public Property HasTies As Boolean?
        <DataMember(Name:="pValueDecisionDisagreement", Order:=14, IsRequired:=True)> Public Property DecisionDisagreement As Boolean
        <DataMember(Name:="sourceStatus", Order:=15, IsRequired:=True)> Public Property SourceStatus As Integer
    End Class

    <DataContract(Name:="friedman-point", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireFriedmanPoint
        <DataMember(Name:="ordinal", Order:=0, IsRequired:=True)> Public Property Ordinal As Integer
        <DataMember(Name:="label", Order:=1, IsRequired:=True)> Public Property Label As String
        <DataMember(Name:="meanRank", Order:=2, IsRequired:=True)> Public Property MeanRank As String
        <DataMember(Name:="sumRank", Order:=3, IsRequired:=True)> Public Property SumRank As String
        <DataMember(Name:="normalizedX", Order:=4, IsRequired:=True)> Public Property NormalizedX As String
    End Class

    <DataContract(Name:="friedman-group", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireFriedmanGroup
        <DataMember(Name:="members", Order:=0, IsRequired:=True)> Public Property Members As Integer()
        <DataMember(Name:="leftRank", Order:=1, IsRequired:=True)> Public Property LeftRank As String
        <DataMember(Name:="rightRank", Order:=2, IsRequired:=True)> Public Property RightRank As String
        <DataMember(Name:="lane", Order:=3, IsRequired:=True)> Public Property Lane As Integer
    End Class

End Class
