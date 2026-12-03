Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Runtime.Serialization
Imports BESHStatNG.Core

Partial Public NotInheritable Class PortableOutputCodec
    Private Const ViolinConnectionsSchema As String = "beshstat.plot.violin-connections"
    Private Const PairedDifferencesSchema As String = "beshstat.plot.paired-differences"

    Public Shared Function WriteViolinConnections(spec As ViolinConnectionSpec) As String
        If spec Is Nothing Then Throw New ArgumentNullException(NameOf(spec))
        Dim b As New Budget(), series = spec.Series
        If spec.Version <> 1 OrElse series.Length > 3 Then Throw Invalid("Unsupported violin connection version or series count.")
        Dim captured(series.Length - 1) As WireViolinSeries
        For i = 0 To series.Length - 1
            Dim item = series(i)
            If item Is Nothing Then Throw Invalid("Null violin connection series.")
            Dim points = item.Points
            b.AddValues(points.Length)
            Dim data(points.Length - 1) As WireViolinPoint
            For j = 0 To points.Length - 1
                Dim point = points(j)
                If point Is Nothing Then Throw Invalid("Null violin point.")
                Dim ordinals = point.SourceObservationOrdinals
                If ordinals IsNot Nothing Then b.AddMetadata(ordinals.Length)
                data(j) = New WireViolinPoint With {.GroupOrdinal = point.GroupOrdinal, .GroupName = DistText(point.GroupName, b),
                    .GroupValueType = DistText(point.GroupValueType, b), .GroupValueText = DistText(point.GroupValueText, b),
                    .SourceOrdinals = ordinals, .X = DoubleBits(point.X), .Y = If(point.Y.HasValue, DoubleBits(point.Y.GetValueOrDefault()), Nothing),
                    .StartsSegment = point.StartsSegment}
            Next
            captured(i) = New WireViolinSeries With {.Role = item.Role, .Name = DistText(item.Name, b), .Points = data}
        Next
        Dim wire As New WireViolin With {.SourceVersion = spec.Version, .Series = captured}
        ValidateViolin(wire)
        Return Serialize(New WireViolinEnvelope With {.Schema = ViolinConnectionsSchema, .Version = 1, .TextEncoding = TextEncoding, .Spec = wire})
    End Function

    Public Shared Function ReadViolinConnections(json As String) As ViolinConnectionSpec
        If json Is Nothing Then Throw New ArgumentNullException(NameOf(json))
        Try
            Dim e = Deserialize(Of WireViolinEnvelope)(json, "violin-envelope", AddressOf DistributionShape)
            ValidateEnvelope(e.Schema, e.Version, e.TextEncoding, ViolinConnectionsSchema)
            ValidateViolin(e.Spec)
            Dim b As New Budget(), restored As New List(Of ViolinConnectionSeries)()
            For Each item In e.Spec.Series
                b.AddValues(item.Points.Length)
                Dim points As New List(Of ViolinConnectionPoint)()
                For Each p In item.Points
                    If p.SourceOrdinals IsNot Nothing Then b.AddMetadata(p.SourceOrdinals.Length)
                    Dim y As Double? = Nothing
                    If p.Y IsNot Nothing Then y = ReadDouble(p.Y)
                    points.Add(New ViolinConnectionPoint(p.GroupOrdinal, DistReadText(p.GroupName, b), DistReadText(p.GroupValueType, b),
                        DistReadText(p.GroupValueText, b), p.SourceOrdinals, ReadDouble(p.X), y, p.StartsSegment))
                Next
                restored.Add(New ViolinConnectionSeries(item.Role, DistReadText(item.Name, b), points.ToArray()))
            Next
            Return New ViolinConnectionSpec(restored.ToArray())
        Catch ex As ArgumentException
            Throw New FormatException("Invalid portable violin connections.", ex)
        End Try
    End Function

    Private Shared Sub ValidateViolin(spec As WireViolin)
        If spec Is Nothing OrElse spec.SourceVersion <> 1 OrElse spec.Series Is Nothing OrElse spec.Series.Length > 3 Then Throw Invalid("Invalid violin connection snapshot.")
        Dim roles = New String() {"mean", "minimum", "maximum"}, priorRole As Integer = -1
        For Each item In spec.Series
            If item Is Nothing OrElse item.Points Is Nothing Then Throw Invalid("Missing violin point array.")
            Dim role = Array.IndexOf(roles, item.Role)
            If role <= priorRole Then Throw Invalid("Unknown, duplicate or reordered violin role.")
            priorRole = role
            For i = 0 To item.Points.Length - 1
                Dim point = item.Points(i)
                If point Is Nothing OrElse point.GroupOrdinal <> i OrElse Not NormalFinite(ReadDouble(point.X)) Then Throw Invalid("Invalid violin group coordinate/identity.")
                If point.SourceOrdinals IsNot Nothing Then
                    Dim seen As New HashSet(Of Integer)()
                    For Each ordinal In point.SourceOrdinals
                        If ordinal < 0 OrElse Not seen.Add(ordinal) Then Throw Invalid("Invalid violin source observation ordinal.")
                    Next
                End If
                If point.Y IsNot Nothing AndAlso Not NormalFinite(ReadDouble(point.Y)) Then Throw Invalid("Unavailable violin summary must retain nullable Y.")
                Dim starts = i = 0 OrElse point.Y Is Nothing OrElse item.Points(i - 1).Y Is Nothing
                If point.StartsSegment <> starts Then Throw Invalid("Violin segment break disagrees with stored nullable anchors.")
            Next
        Next
    End Sub

    Public Shared Function WritePairedDifferences(data As PairedDifferencePlotData) As String
        If data Is Nothing Then Throw New ArgumentNullException(NameOf(data))
        Dim b As New Budget(), values = data.Differences, rows = data.SourceRows
        b.AddValues(values.Length)
        If rows IsNot Nothing Then b.AddMetadata(rows.Length)
        Dim wire As New WirePaired With {.Differences = EncodeDoubles(values), .SourceRows = rows, .Label = EncodeText(data.Label, b),
            .Available = data.Available, .Diagnostic = EncodeText(data.Diagnostic, b), .Axis = DistAxis(data.Axis),
            .Series = If(data.Series Is Nothing, Nothing, CaptureBoxSeries(data.Series, b))}
        ValidatePaired(wire)
        Return Serialize(New WirePairedEnvelope With {.Schema = PairedDifferencesSchema, .Version = 1, .TextEncoding = TextEncoding, .Data = wire})
    End Function

    Public Shared Function ReadPairedDifferences(json As String) As PairedDifferencePlotData
        If json Is Nothing Then Throw New ArgumentNullException(NameOf(json))
        Try
            Dim e = Deserialize(Of WirePairedEnvelope)(json, "paired-envelope", AddressOf DistributionShape)
            ValidateEnvelope(e.Schema, e.Version, e.TextEncoding, PairedDifferencesSchema)
            ValidatePaired(e.Data)
            Dim b As New Budget(), d = e.Data
            b.AddValues(d.Differences.Length)
            If d.SourceRows IsNot Nothing Then b.AddMetadata(d.SourceRows.Length)
            Dim series As BoxPlotSeriesData = Nothing
            If d.Series IsNot Nothing Then series = RestoreBoxSeries(d.Series, b)
            Return New PairedDifferencePlotData(DecodeDoubles(d.Differences), d.SourceRows, DecodeText(d.Label, b), d.Available,
                DecodeText(d.Diagnostic, b), series, DistReadAxis(d.Axis))
        Catch ex As ArgumentException
            Throw New FormatException("Invalid portable paired differences.", ex)
        End Try
    End Function

    Private Shared Function DistAxis(axis As ChartAxisScaleResult) As WireDistAxis
        If axis Is Nothing Then Return Nothing
        Return New WireDistAxis With {.Min = DoubleBits(axis.Min), .Max = DoubleBits(axis.Max), .Scale = DoubleBits(axis.Scale)}
    End Function
    Private Shared Function DistReadAxis(axis As WireDistAxis) As ChartAxisScaleResult
        If axis Is Nothing Then Return Nothing
        Return New ChartAxisScaleResult(ReadDouble(axis.Min), ReadDouble(axis.Max), ReadDouble(axis.Scale))
    End Function
    Private Shared Function DistText(value As String, b As Budget) As String
        Return If(value Is Nothing, Nothing, EncodeText(value, b))
    End Function
    Private Shared Function DistReadText(value As String, b As Budget) As String
        Return If(value Is Nothing, Nothing, DecodeText(value, b))
    End Function
    Private Shared Function DistNumbers(values As Double(), b As Budget) As String()
        If values Is Nothing Then Throw Invalid("Missing distribution numeric vector.")
        b.AddValues(values.Length) : Return EncodeDoubles(values)
    End Function
    Private Shared Function CaptureBoxSeries(series As BoxPlotSeriesData, b As Budget) As WireBoxSeries
        Dim groups = series.Groups, labels = series.Labels, positions = series.GroupPositions
        b.AddMetadata(groups.Length)
        Dim captured(groups.Length - 1) As WireBoxGroup
        For i = 0 To groups.Length - 1
            Dim g = groups(i), a = g.Aggregate
            Dim flags1 = a.SmallOutlierFlags, flags2 = a.LargeOutlierFlags, order = a.SortedToInput
            b.AddMetadata(flags1.Length) : b.AddMetadata(flags2.Length) : b.AddMetadata(order.Length)
            captured(i) = New WireBoxGroup With {.Ordinal = g.GroupOrdinal, .X = DistNumbers(g.ObservationX, b), .LowerWhisker = DoubleBits(g.LowerWhiskerLength),
                .UpperWhisker = DoubleBits(g.UpperWhiskerLength), .Segments = New WireBoxSegments With {.Blank = DoubleBits(g.Segments.Blank),
                    .Median = DoubleBits(g.Segments.Median), .Q3 = DoubleBits(g.Segments.Q3), .Q3Minus = DoubleBits(g.Segments.Q3Minus), .MedianMinus = DoubleBits(g.Segments.MedianMinus)},
                .Aggregate = New WireBoxAggregate With {.N = a.N, .Raw = DistNumbers(a.RawValues, b), .Sorted = DistNumbers(a.SortedValues, b),
                    .Small = DistNumbers(a.SmallOutliers, b), .Large = DistNumbers(a.LargeOutliers, b), .SmallFlags = flags1, .LargeFlags = flags2,
                    .SortedToInput = order, .Q1 = DoubleBits(a.LQuartile), .Median = DoubleBits(a.Median), .Q3 = DoubleBits(a.UQuartile),
                    .Iqr = DoubleBits(a.IQR), .Mean = DoubleBits(a.Mean), .Min = DoubleBits(a.Minimum), .Max = DoubleBits(a.Maximum)}}
        Next
        If labels IsNot Nothing Then b.AddMetadata(labels.Length)
        Return New WireBoxSeries With {.Groups = captured, .Labels = If(labels Is Nothing, Nothing, labels.Select(Function(label) New WireDistText With {.Value = DistText(label, b)}).ToArray()),
            .Positions = DistNumbers(positions, b), .Axis = DistAxis(series.Axis)}
    End Function
    Private Shared Function RestoreBoxSeries(wire As WireBoxSeries, b As Budget) As BoxPlotSeriesData
        If wire.Groups Is Nothing OrElse wire.Axis Is Nothing OrElse wire.Positions Is Nothing Then Throw Invalid("Incomplete stored box series.")
        b.AddMetadata(wire.Groups.Length) : b.AddValues(wire.Positions.Length)
        Dim groups As New List(Of BoxGroupPlotData)()
        For Each g In wire.Groups
            If g Is Nothing OrElse g.Aggregate Is Nothing OrElse g.Segments Is Nothing Then Throw Invalid("Incomplete box group.")
            Dim a = g.Aggregate
            b.AddValues(CLng(a.Raw.Length) + a.Sorted.Length + a.Small.Length + a.Large.Length + g.X.Length)
            b.AddMetadata(a.SmallFlags.Length) : b.AddMetadata(a.LargeFlags.Length) : b.AddMetadata(a.SortedToInput.Length)
            Dim inverse(a.N - 1) As Integer
            For i = 0 To a.N - 1 : inverse(a.SortedToInput(i)) = i : Next
            Dim sorted = DecodeDoubles(a.Sorted), order As New NormalPlotObservationOrder(sorted, a.SortedToInput, inverse)
            Dim aggregate As New BoxGroupAggregateData(DecodeDoubles(a.Raw), sorted, DecodeDoubles(a.Small), DecodeDoubles(a.Large), a.SmallFlags, a.LargeFlags,
                order, ReadDouble(a.Q1), ReadDouble(a.Median), ReadDouble(a.Q3), ReadDouble(a.Iqr), ReadDouble(a.Mean), ReadDouble(a.Min), ReadDouble(a.Max))
            Dim s = g.Segments, segments As New BoxSegmentData(ReadDouble(s.Blank), ReadDouble(s.Median), ReadDouble(s.Q3), ReadDouble(s.Q3Minus), ReadDouble(s.MedianMinus))
            groups.Add(New BoxGroupPlotData(aggregate, segments, ReadDouble(g.LowerWhisker), ReadDouble(g.UpperWhisker), g.Ordinal, DecodeDoubles(g.X)))
        Next
        Dim labels As String() = Nothing
        If wire.Labels IsNot Nothing Then
            b.AddMetadata(wire.Labels.Length)
            labels = wire.Labels.Select(Function(label)
                If label Is Nothing Then Throw Invalid("Null box label wrapper.")
                Return DistReadText(label.Value, b)
            End Function).ToArray()
        End If
        'The copy constructor retains the captured Axis. Its getter never runs axis scaling on decoded instances.
        Return New BoxPlotSeriesData(groups.ToArray(), labels, DistReadAxis(wire.Axis))
    End Function

    Private Shared Sub ValidatePaired(d As WirePaired)
        If d Is Nothing OrElse d.Differences Is Nothing OrElse d.Differences.Length > MaximumValues Then Throw Invalid("Invalid paired differences.")
        If Not d.Available Then
            If d.Axis IsNot Nothing OrElse d.Series IsNot Nothing Then Throw Invalid("Unavailable paired plot contains geometry.")
            Return
        End If
        If d.Differences.Length = 0 OrElse d.Series Is Nothing OrElse d.Axis Is Nothing OrElse
            (d.SourceRows IsNot Nothing AndAlso d.SourceRows.Length <> d.Differences.Length) Then Throw Invalid("Incomplete available paired plot.")
        Dim s = d.Series
        If s.Groups Is Nothing OrElse s.Groups.Length <> 1 OrElse s.Labels Is Nothing OrElse s.Labels.Length <> 1 OrElse s.Labels(0) Is Nothing OrElse
            s.Labels(0).Value <> d.Label OrElse s.Positions Is Nothing OrElse s.Positions.Length <> 1 OrElse s.Positions(0) <> DoubleBits(1.0R) OrElse s.Axis Is Nothing Then Throw Invalid("Invalid one-group paired box shape.")
        Dim g = s.Groups(0)
        If g Is Nothing OrElse g.Aggregate Is Nothing OrElse g.Segments Is Nothing OrElse g.X Is Nothing OrElse g.Ordinal <> 0 Then Throw Invalid("Invalid paired box group.")
        Dim a = g.Aggregate, n = d.Differences.Length
        If a.N <> n OrElse a.Raw Is Nothing OrElse a.Sorted Is Nothing OrElse a.Small Is Nothing OrElse a.Large Is Nothing OrElse
            a.SmallFlags Is Nothing OrElse a.LargeFlags Is Nothing OrElse a.SortedToInput Is Nothing OrElse a.Raw.Length <> n OrElse a.Sorted.Length <> n OrElse
            a.SmallFlags.Length <> n OrElse a.LargeFlags.Length <> n OrElse a.SortedToInput.Length <> n OrElse g.X.Length <> n OrElse Not a.Raw.SequenceEqual(d.Differences) Then Throw Invalid("Invalid paired box observation shapes.")
        Dim seen(n - 1) As Boolean, prior As Double = Double.NegativeInfinity
        For i = 0 To n - 1
            Dim ordinal = a.SortedToInput(i), value = ReadDouble(a.Sorted(i))
            If ordinal < 0 OrElse ordinal >= n OrElse seen(ordinal) OrElse a.Sorted(i) <> a.Raw(ordinal) OrElse Not NormalFinite(value) OrElse value < prior OrElse Not NormalFinite(ReadDouble(g.X(i))) Then Throw Invalid("Invalid paired sorted values/permutation/coordinates.")
            seen(ordinal) = True : prior = value
        Next
        If Not a.Sorted.Where(Function(token, index) a.SmallFlags(index)).SequenceEqual(a.Small) OrElse
            Not a.Sorted.Where(Function(token, index) a.LargeFlags(index)).SequenceEqual(a.Large) Then Throw Invalid("Paired outlier arrays disagree with stored flags.")
        For Each token In {a.Q1, a.Median, a.Q3, a.Iqr, a.Mean, a.Min, a.Max, g.LowerWhisker, g.UpperWhisker,
            g.Segments.Blank, g.Segments.Median, g.Segments.Q3, g.Segments.Q3Minus, g.Segments.MedianMinus}
            If Not NormalFinite(ReadDouble(token)) Then Throw Invalid("Unavailable paired box statistic is not finite geometry.")
        Next
        ValidateDistAxis(d.Axis, Math.Min(0.0R, ReadDouble(a.Min)), Math.Max(0.0R, ReadDouble(a.Max)))
        ValidateDistAxis(s.Axis, ReadDouble(a.Min), ReadDouble(a.Max))
    End Sub
    Private Shared Sub ValidateDistAxis(axis As WireDistAxis, minimum As Double, maximum As Double)
        Dim lo = ReadDouble(axis.Min), hi = ReadDouble(axis.Max), scale = ReadDouble(axis.Scale)
        If Not NormalFinite(lo) OrElse Not NormalFinite(hi) OrElse Not NormalFinite(scale) OrElse scale <= 0 OrElse lo >= hi OrElse lo > minimum OrElse hi < maximum Then Throw Invalid("Invalid stored distribution axis.")
    End Sub

    Private Shared Function DistributionShape(owner As String, member As String) As String
        Select Case owner
            Case "violin-envelope", "paired-envelope"
                Select Case member
                    Case "schema", "textEncoding" : Return "string"
                    Case "version" : Return "number"
                    Case "spec" : If owner = "violin-envelope" Then Return "object:violin-data"
                    Case "data" : If owner = "paired-envelope" Then Return "object:paired-data"
                End Select
            Case "violin-data"
                If member = "sourceVersion" Then Return "number"
                If member = "series" Then Return "array:violin-series"
            Case "violin-series"
                If member = "role" Then Return "string"
                If member = "name" Then Return "string?"
                If member = "points" Then Return "array:violin-point"
            Case "violin-point"
                Select Case member
                    Case "groupOrdinal" : Return "number"
                    Case "groupName", "groupValueType", "groupValueText", "y" : Return "string?"
                    Case "sourceObservationOrdinals" : Return "array:number?"
                    Case "x" : Return "string"
                    Case "startsSegment" : Return "boolean"
                End Select
            Case "paired-data"
                Select Case member
                    Case "differences" : Return "array:string"
                    Case "sourceRows" : Return "array:number?"
                    Case "label", "diagnostic" : Return "string"
                    Case "available" : Return "boolean"
                    Case "axis" : Return "object:dist-axis?"
                    Case "series" : Return "object:box-series?"
                End Select
            Case "dist-axis"
                If {"min", "max", "scale"}.Contains(member) Then Return "string"
            Case "box-series"
                Select Case member
                    Case "groups" : Return "array:box-group"
                    Case "labels" : Return "array:dist-text?"
                    Case "positions" : Return "array:string"
                    Case "axis" : Return "object:dist-axis"
                End Select
            Case "dist-text"
                If member = "value" Then Return "string?"
            Case "box-group"
                Select Case member
                    Case "ordinal" : Return "number"
                    Case "x" : Return "array:string"
                    Case "lowerWhisker", "upperWhisker" : Return "string"
                    Case "segments" : Return "object:box-segments"
                    Case "aggregate" : Return "object:box-aggregate"
                End Select
            Case "box-segments"
                If {"blank", "median", "q3", "q3Minus", "medianMinus"}.Contains(member) Then Return "string"
            Case "box-aggregate"
                Select Case member
                    Case "n" : Return "number"
                    Case "raw", "sorted", "small", "large" : Return "array:string"
                    Case "smallFlags", "largeFlags" : Return "array:boolean"
                    Case "sortedToInput" : Return "array:number"
                    Case "q1", "median", "q3", "iqr", "mean", "min", "max" : Return "string"
                End Select
        End Select
        Return Nothing
    End Function

    <DataContract(Name:="violin-envelope", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireViolinEnvelope
        <DataMember(Name:="schema", Order:=0, IsRequired:=True)> Public Property Schema As String
        <DataMember(Name:="version", Order:=1, IsRequired:=True)> Public Property Version As Integer
        <DataMember(Name:="textEncoding", Order:=2, IsRequired:=True)> Public Property TextEncoding As String
        <DataMember(Name:="spec", Order:=3, IsRequired:=True)> Public Property Spec As WireViolin
    End Class

    <DataContract(Name:="violin-data", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireViolin
        <DataMember(Name:="sourceVersion", Order:=0, IsRequired:=True)> Public Property SourceVersion As Integer
        <DataMember(Name:="series", Order:=1, IsRequired:=True)> Public Property Series As WireViolinSeries()
    End Class

    <DataContract(Name:="violin-series", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireViolinSeries
        <DataMember(Name:="role", Order:=0, IsRequired:=True)> Public Property Role As String
        <DataMember(Name:="name", Order:=1, IsRequired:=True)> Public Property Name As String
        <DataMember(Name:="points", Order:=2, IsRequired:=True)> Public Property Points As WireViolinPoint()
    End Class

    <DataContract(Name:="violin-point", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireViolinPoint
        <DataMember(Name:="groupOrdinal", Order:=0, IsRequired:=True)> Public Property GroupOrdinal As Integer
        <DataMember(Name:="groupName", Order:=1, IsRequired:=True)> Public Property GroupName As String
        <DataMember(Name:="groupValueType", Order:=2, IsRequired:=True)> Public Property GroupValueType As String
        <DataMember(Name:="groupValueText", Order:=3, IsRequired:=True)> Public Property GroupValueText As String
        <DataMember(Name:="sourceObservationOrdinals", Order:=4, IsRequired:=True)> Public Property SourceOrdinals As Integer()
        <DataMember(Name:="x", Order:=5, IsRequired:=True)> Public Property X As String
        <DataMember(Name:="y", Order:=6, IsRequired:=True)> Public Property Y As String
        <DataMember(Name:="startsSegment", Order:=7, IsRequired:=True)> Public Property StartsSegment As Boolean
    End Class

    <DataContract(Name:="paired-envelope", Namespace:=ContractNamespace)>
    Private NotInheritable Class WirePairedEnvelope
        <DataMember(Name:="schema", Order:=0, IsRequired:=True)> Public Property Schema As String
        <DataMember(Name:="version", Order:=1, IsRequired:=True)> Public Property Version As Integer
        <DataMember(Name:="textEncoding", Order:=2, IsRequired:=True)> Public Property TextEncoding As String
        <DataMember(Name:="data", Order:=3, IsRequired:=True)> Public Property Data As WirePaired
    End Class

    <DataContract(Name:="paired-data", Namespace:=ContractNamespace)>
    Private NotInheritable Class WirePaired
        <DataMember(Name:="differences", Order:=0, IsRequired:=True)> Public Property Differences As String()
        <DataMember(Name:="sourceRows", Order:=1, IsRequired:=True)> Public Property SourceRows As Integer()
        <DataMember(Name:="label", Order:=2, IsRequired:=True)> Public Property Label As String
        <DataMember(Name:="available", Order:=3, IsRequired:=True)> Public Property Available As Boolean
        <DataMember(Name:="diagnostic", Order:=4, IsRequired:=True)> Public Property Diagnostic As String
        <DataMember(Name:="axis", Order:=5, IsRequired:=True)> Public Property Axis As WireDistAxis
        <DataMember(Name:="series", Order:=6, IsRequired:=True)> Public Property Series As WireBoxSeries
    End Class

    <DataContract(Name:="dist-axis", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireDistAxis
        <DataMember(Name:="min", Order:=0, IsRequired:=True)> Public Property Min As String
        <DataMember(Name:="max", Order:=1, IsRequired:=True)> Public Property Max As String
        <DataMember(Name:="scale", Order:=2, IsRequired:=True)> Public Property Scale As String
    End Class

    <DataContract(Name:="box-series", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireBoxSeries
        <DataMember(Name:="groups", Order:=0, IsRequired:=True)> Public Property Groups As WireBoxGroup()
        <DataMember(Name:="labels", Order:=1, IsRequired:=True)> Public Property Labels As WireDistText()
        <DataMember(Name:="positions", Order:=2, IsRequired:=True)> Public Property Positions As String()
        <DataMember(Name:="axis", Order:=3, IsRequired:=True)> Public Property Axis As WireDistAxis
    End Class

    <DataContract(Name:="dist-text", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireDistText
        <DataMember(Name:="value", Order:=0, IsRequired:=True)> Public Property Value As String
    End Class

    <DataContract(Name:="box-group", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireBoxGroup
        <DataMember(Name:="ordinal", Order:=0, IsRequired:=True)> Public Property Ordinal As Integer
        <DataMember(Name:="x", Order:=1, IsRequired:=True)> Public Property X As String()
        <DataMember(Name:="lowerWhisker", Order:=2, IsRequired:=True)> Public Property LowerWhisker As String
        <DataMember(Name:="upperWhisker", Order:=3, IsRequired:=True)> Public Property UpperWhisker As String
        <DataMember(Name:="segments", Order:=4, IsRequired:=True)> Public Property Segments As WireBoxSegments
        <DataMember(Name:="aggregate", Order:=5, IsRequired:=True)> Public Property Aggregate As WireBoxAggregate
    End Class

    <DataContract(Name:="box-segments", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireBoxSegments
        <DataMember(Name:="blank", Order:=0, IsRequired:=True)> Public Property Blank As String
        <DataMember(Name:="median", Order:=1, IsRequired:=True)> Public Property Median As String
        <DataMember(Name:="q3", Order:=2, IsRequired:=True)> Public Property Q3 As String
        <DataMember(Name:="q3Minus", Order:=3, IsRequired:=True)> Public Property Q3Minus As String
        <DataMember(Name:="medianMinus", Order:=4, IsRequired:=True)> Public Property MedianMinus As String
    End Class

    <DataContract(Name:="box-aggregate", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireBoxAggregate
        <DataMember(Name:="n", Order:=0, IsRequired:=True)> Public Property N As Integer
        <DataMember(Name:="raw", Order:=1, IsRequired:=True)> Public Property Raw As String()
        <DataMember(Name:="sorted", Order:=2, IsRequired:=True)> Public Property Sorted As String()
        <DataMember(Name:="small", Order:=3, IsRequired:=True)> Public Property Small As String()
        <DataMember(Name:="large", Order:=4, IsRequired:=True)> Public Property Large As String()
        <DataMember(Name:="smallFlags", Order:=5, IsRequired:=True)> Public Property SmallFlags As Boolean()
        <DataMember(Name:="largeFlags", Order:=6, IsRequired:=True)> Public Property LargeFlags As Boolean()
        <DataMember(Name:="sortedToInput", Order:=7, IsRequired:=True)> Public Property SortedToInput As Integer()
        <DataMember(Name:="q1", Order:=8, IsRequired:=True)> Public Property Q1 As String
        <DataMember(Name:="median", Order:=9, IsRequired:=True)> Public Property Median As String
        <DataMember(Name:="q3", Order:=10, IsRequired:=True)> Public Property Q3 As String
        <DataMember(Name:="iqr", Order:=11, IsRequired:=True)> Public Property Iqr As String
        <DataMember(Name:="mean", Order:=12, IsRequired:=True)> Public Property Mean As String
        <DataMember(Name:="min", Order:=13, IsRequired:=True)> Public Property Min As String
        <DataMember(Name:="max", Order:=14, IsRequired:=True)> Public Property Max As String
    End Class

End Class
