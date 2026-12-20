Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Runtime.Serialization
Imports BESHStatNG.Core.survival

Partial Public NotInheritable Class PortableOutputCodec
    Private Const KaplanMeierSchema As String = "beshstat.plot.kaplan-meier"
    Private Const SpcPanelSchema As String = "beshstat.plot.spc-panel"

    ''' <summary>Copies all ten existing mutable payload properties, including independent empty/missing arrays. Does not certify phase drawability.</summary>
    Public Shared Function WriteKaplanMeier(data As KaplanMeierPlotData) As String
        If data Is Nothing Then Throw New ArgumentNullException(NameOf(data))
        Dim budget As New Budget()
        budget.AddValues(1)
        Dim labels As WireSurvivalText() = Nothing
        If data.GroupLabels IsNot Nothing Then
            budget.AddMetadata(data.GroupLabels.Length)
            labels = data.GroupLabels.Select(Function(label) New WireSurvivalText With {.Value = SurvivalEncodeText(label, budget)}).ToArray()
        End If
        If data.CensoredCountByGroup IsNot Nothing Then budget.AddMetadata(data.CensoredCountByGroup.Length)
        Dim wire As New WireKaplanMeier With {.Alpha = DoubleBits(data.Alpha), .GroupLabels = labels,
            .MaximumTime = CaptureSurvivalVector(data.MaximumTimeByGroup, budget),
            .CensoredCount = If(data.CensoredCountByGroup Is Nothing, Nothing, DirectCast(data.CensoredCountByGroup.Clone(), Integer())),
            .CensorProbability = CaptureSurvivalMatrix(data.CensorMarkerProbability, budget), .CensorTime = CaptureSurvivalMatrix(data.CensorMarkerTime, budget),
            .Lower = CaptureSurvivalMatrix(data.LowerConfidenceLimit, budget), .Upper = CaptureSurvivalMatrix(data.UpperConfidenceLimit, budget),
            .SurvivalTime = CaptureSurvivalVector(data.SurvivalTime, budget), .SurvivalProbability = CaptureSurvivalMatrix(data.SurvivalProbability, budget)}
        Return Serialize(New WireKaplanMeierEnvelope With {.Schema = KaplanMeierSchema, .Version = 1, .TextEncoding = TextEncoding, .Data = wire})
    End Function

    Public Shared Function ReadKaplanMeier(json As String) As KaplanMeierPlotData
        If json Is Nothing Then Throw New ArgumentNullException(NameOf(json))
        Try
            Dim envelope = Deserialize(Of WireKaplanMeierEnvelope)(json, "km-envelope", AddressOf SurvivalControlShape)
            ValidateEnvelope(envelope.Schema, envelope.Version, envelope.TextEncoding, KaplanMeierSchema)
            Dim data = envelope.Data
            If data Is Nothing Then Throw Invalid("Missing Kaplan-Meier payload.")
            Dim budget As New Budget(), labels As String() = Nothing
            budget.AddValues(1)
            If data.GroupLabels IsNot Nothing Then
                budget.AddMetadata(data.GroupLabels.Length)
                labels = data.GroupLabels.Select(Function(label) RestoreSurvivalLabel(label, budget)).ToArray()
            End If
            If data.CensoredCount IsNot Nothing Then budget.AddMetadata(data.CensoredCount.Length)
            'This mutable legacy container intentionally imposes no cross-property shape,
            'finite-value or group-count inference. Original phase consumers own those rules.
            Return New KaplanMeierPlotData With {.Alpha = ReadDouble(data.Alpha), .GroupLabels = labels,
                .MaximumTimeByGroup = RestoreSurvivalVector(data.MaximumTime, budget),
                .CensoredCountByGroup = If(data.CensoredCount Is Nothing, Nothing, DirectCast(data.CensoredCount.Clone(), Integer())),
                .CensorMarkerProbability = RestoreSurvivalMatrix(data.CensorProbability, budget), .CensorMarkerTime = RestoreSurvivalMatrix(data.CensorTime, budget),
                .LowerConfidenceLimit = RestoreSurvivalMatrix(data.Lower, budget), .UpperConfidenceLimit = RestoreSurvivalMatrix(data.Upper, budget),
                .SurvivalTime = RestoreSurvivalVector(data.SurvivalTime, budget), .SurvivalProbability = RestoreSurvivalMatrix(data.SurvivalProbability, budget)}
        Catch ex As ArgumentException
            Throw New FormatException("Invalid portable Kaplan-Meier payload.", ex)
        End Try
    End Function

    Friend Shared Function WriteKaplanMeierPresentation(options As SurvivalOptions, stratified As Boolean) As String
        Dim flags = If(options.DisplayTitle, "1", "0") & If(options.ShowLegend, "1", "0") &
            If(options.PlotConfidenceIntervals, "1", "0") & If(stratified, "1", "0")
        Dim budget As New Budget()
        Return String.Join(":", "1", flags, EncodeText(If(options.Title, ""), budget), EncodeText(If(options.XUnits, ""), budget))
    End Function

    Friend Shared Function ReadKaplanMeierArtifact(payload As String, presentation As String) As KaplanMeierPlotArtifactData
        Dim fields = presentation.Split(":"c)
        If fields.Length <> 4 OrElse fields(0) <> "1" OrElse fields(1).Length <> 4 OrElse
            fields(1).Any(Function(flag) flag <> "0"c AndAlso flag <> "1"c) Then Throw Invalid("Invalid Kaplan-Meier presentation.")
        Dim data = ReadKaplanMeier(payload)
        Dim labels = data.GroupLabels
        Dim times = data.SurvivalTime
        If Not SurvivalWorkflowPolicy.Finite(data.Alpha) OrElse data.Alpha <= 0 OrElse data.Alpha >= 1 OrElse
            labels Is Nothing OrElse labels.Length = 0 OrElse labels.Any(Function(label) String.IsNullOrWhiteSpace(label)) OrElse
            labels.Distinct(StringComparer.Ordinal).Count() <> labels.Length OrElse times Is Nothing OrElse times.Length = 0 OrElse
            times.Length Mod 2 <> 0 OrElse times.Any(Function(time) Not SurvivalWorkflowPolicy.Finite(time) OrElse time < 0) OrElse
            data.MaximumTimeByGroup Is Nothing OrElse data.MaximumTimeByGroup.Length <> labels.Length OrElse
            data.CensoredCountByGroup Is Nothing OrElse data.CensoredCountByGroup.Length <> labels.Length OrElse
            data.CensoredCountByGroup.Any(Function(count) count < 0) Then Throw Invalid("Invalid Kaplan-Meier group or time axes.")
        Dim timeSet As New HashSet(Of Double)(times)
        If data.MaximumTimeByGroup.Any(Function(time) Not timeSet.Contains(time)) Then Throw Invalid("Invalid Kaplan-Meier terminal times.")
        For i = 0 To times.Length - 1 Step 2
            If times(i) <> times(i + 1) OrElse (i > 0 AndAlso times(i) < times(i - 1)) Then Throw Invalid("Invalid Kaplan-Meier step order.")
        Next
        Dim censorRows = Math.Max(1, data.CensoredCountByGroup.Max())
        For Each matrix In {data.CensorMarkerProbability, data.CensorMarkerTime}
            If matrix Is Nothing OrElse matrix.GetLength(0) <> censorRows OrElse matrix.GetLength(1) <> labels.Length Then
                Throw Invalid("Invalid Kaplan-Meier censor matrix.")
            End If
        Next
        For Each matrix In {data.SurvivalProbability, data.LowerConfidenceLimit, data.UpperConfidenceLimit}
            If matrix Is Nothing OrElse matrix.GetLength(0) <> times.Length OrElse matrix.GetLength(1) <> labels.Length Then
                Throw Invalid("Invalid Kaplan-Meier curve matrix.")
            End If
        Next
        For group = 0 To labels.Length - 1
            For i = 0 To times.Length - 1
                Dim probability = data.SurvivalProbability(i, group)
                If Not SurvivalWorkflowPolicy.Finite(probability) OrElse probability < 0 OrElse probability > 1 Then
                    Throw Invalid("Invalid Kaplan-Meier survival probability.")
                End If
            Next
            For i = 0 To data.CensoredCountByGroup(group) - 1
                Dim time = data.CensorMarkerTime(i, group)
                Dim probability = data.CensorMarkerProbability(i, group)
                If Not timeSet.Contains(time) OrElse time > data.MaximumTimeByGroup(group) OrElse
                    Not SurvivalWorkflowPolicy.Finite(probability) OrElse probability < 0 OrElse probability > 1 Then
                    Throw Invalid("Invalid Kaplan-Meier censor marker.")
                End If
            Next
        Next
        Dim budget As New Budget()
        Dim options As New SurvivalOptions With {.Alpha = data.Alpha, .DisplayTitle = fields(1)(0) = "1"c,
            .ShowLegend = fields(1)(1) = "1"c, .PlotConfidenceIntervals = fields(1)(2) = "1"c,
            .Title = DecodeText(fields(2), budget), .XUnits = DecodeText(fields(3), budget)}
        Return New KaplanMeierPlotArtifactData(data, options, fields(1)(3) = "1"c)
    End Function

    Public Shared Function WriteSpcPanel(panel As SpcPanelPresentation) As String
        If panel Is Nothing Then Throw New ArgumentNullException(NameOf(panel))
        If panel.Series.Count = 0 OrElse panel.Series.Count > MaximumArtifacts Then Throw Invalid("Invalid SPC series count.")
        Dim budget As New Budget(), captured As New List(Of WireSpcSeries)()
        For i = 0 To panel.Series.Count - 1
            Dim item = panel.Series(i)
            If item Is Nothing Then Throw Invalid("Null SPC series.")
            Dim values = item.Values
            budget.AddValues(values.Length)
            Dim role = SpcRoleToken(item.Role)
            ValidateSpcRoleOrder(role, i)
            captured.Add(New WireSpcSeries With {.Role = role, .Name = SurvivalEncodeText(item.Name, budget),
                .Values = values.Select(Function(value) New WireSpcValue With {.Bits = If(value.HasValue, DoubleBits(value.GetValueOrDefault()), Nothing)}).ToArray(),
                .LastValueOrdinal = item.LastValueOrdinal, .ShowLimitLabel = item.ShowLimitLabel, .HideLegend = item.HideLegend})
        Next
        Return Serialize(New WireSpcEnvelope With {.Schema = SpcPanelSchema, .Version = 1, .TextEncoding = TextEncoding,
            .Panel = New WireSpcPanel With {.IncludesBands = panel.IncludesBands, .Series = captured.ToArray()}})
    End Function

    Public Shared Function ReadSpcPanel(json As String) As SpcPanelPresentation
        If json Is Nothing Then Throw New ArgumentNullException(NameOf(json))
        Try
            Dim envelope = Deserialize(Of WireSpcEnvelope)(json, "spc-envelope", AddressOf SurvivalControlShape)
            ValidateEnvelope(envelope.Schema, envelope.Version, envelope.TextEncoding, SpcPanelSchema)
            Dim panel = envelope.Panel
            If panel Is Nothing OrElse panel.Series Is Nothing OrElse panel.Series.Length = 0 OrElse panel.Series.Length > MaximumArtifacts Then Throw Invalid("Invalid SPC series array.")
            Dim budget As New Budget(), restored As New List(Of SpcSeriesIntent)()
            For i = 0 To panel.Series.Length - 1
                Dim item = panel.Series(i)
                If item Is Nothing OrElse item.Values Is Nothing Then Throw Invalid("Null SPC series data.")
                budget.AddValues(item.Values.Length)
                ValidateSpcRoleOrder(item.Role, i)
                Dim values(item.Values.Length - 1) As Double?
                For j = 0 To values.Length - 1
                    If item.Values(j) Is Nothing Then Throw Invalid("Null SPC value wrapper.")
                    If item.Values(j).Bits IsNot Nothing Then values(j) = ReadDouble(item.Values(j).Bits)
                Next
                Dim series As New SpcSeriesIntent(SpcRoleFromToken(item.Role), SurvivalDecodeText(item.Name, budget), values, item.ShowLimitLabel, item.HideLegend)
                If series.LastValueOrdinal <> item.LastValueOrdinal Then Throw Invalid("SPC last-finite ordinal disagrees with stored values.")
                restored.Add(series)
            Next
            Return New SpcPanelPresentation(restored, panel.IncludesBands)
        Catch ex As ArgumentException
            Throw New FormatException("Invalid portable SPC panel.", ex)
        End Try
    End Function

    Private Shared Sub ValidateSpcRoleOrder(role As String, index As Integer)
        If (index = 0) <> (role = "statistic") Then Throw Invalid("SPC rendering intent must start with exactly one statistic series.")
    End Sub

    Private Shared Function SpcRoleToken(role As SpcSeriesRole) As String
        Select Case role
            Case SpcSeriesRole.Statistic : Return "statistic"
            Case SpcSeriesRole.Center : Return "center"
            Case SpcSeriesRole.Control : Return "control"
            Case SpcSeriesRole.Zone : Return "zone"
            Case SpcSeriesRole.Specification : Return "specification"
            Case SpcSeriesRole.Target : Return "target"
            Case SpcSeriesRole.Excluded : Return "excluded"
            Case SpcSeriesRole.Signal : Return "signal"
            Case Else : Throw Invalid("Unsupported SPC series role.")
        End Select
    End Function

    Private Shared Function SpcRoleFromToken(role As String) As SpcSeriesRole
        Select Case role
            Case "statistic" : Return SpcSeriesRole.Statistic
            Case "center" : Return SpcSeriesRole.Center
            Case "control" : Return SpcSeriesRole.Control
            Case "zone" : Return SpcSeriesRole.Zone
            Case "specification" : Return SpcSeriesRole.Specification
            Case "target" : Return SpcSeriesRole.Target
            Case "excluded" : Return SpcSeriesRole.Excluded
            Case "signal" : Return SpcSeriesRole.Signal
            Case Else : Throw Invalid("Unsupported SPC series role.")
        End Select
    End Function

    Private Shared Function SurvivalEncodeText(value As String, budget As Budget) As String
        Return If(value Is Nothing, Nothing, EncodeText(value, budget))
    End Function
    Private Shared Function SurvivalDecodeText(value As String, budget As Budget) As String
        Return If(value Is Nothing, Nothing, DecodeText(value, budget))
    End Function
    Private Shared Function RestoreSurvivalLabel(value As WireSurvivalText, budget As Budget) As String
        If value Is Nothing Then Throw Invalid("Null survival label wrapper.")
        Return SurvivalDecodeText(value.Value, budget)
    End Function
    Private Shared Function CaptureSurvivalVector(values As Double(), budget As Budget) As String()
        If values Is Nothing Then Return Nothing
        budget.AddValues(values.Length)
        Return EncodeDoubles(values)
    End Function
    Private Shared Function RestoreSurvivalVector(values As String(), budget As Budget) As Double()
        If values Is Nothing Then Return Nothing
        budget.AddValues(values.Length)
        Return DecodeDoubles(values)
    End Function
    Private Shared Function CaptureSurvivalMatrix(values As Double(,), budget As Budget) As WireSurvivalMatrix
        If values Is Nothing Then Return Nothing
        If values.GetLowerBound(0) <> 0 OrElse values.GetLowerBound(1) <> 0 Then Throw Invalid("Portable survival matrices require zero-based bounds.")
        ValidateDimensions(values.GetLength(0), values.GetLength(1))
        budget.AddValues(values.LongLength)
        Dim tokens(values.Length - 1) As String, index As Integer = 0
        For row = 0 To values.GetLength(0) - 1
            For column = 0 To values.GetLength(1) - 1
                tokens(index) = DoubleBits(values(row, column)) : index += 1
            Next
        Next
        Return New WireSurvivalMatrix With {.Rows = values.GetLength(0), .Columns = values.GetLength(1), .Values = tokens}
    End Function
    Private Shared Function RestoreSurvivalMatrix(data As WireSurvivalMatrix, budget As Budget) As Double(,)
        If data Is Nothing Then Return Nothing
        ValidateDimensions(data.Rows, data.Columns)
        If data.Values Is Nothing OrElse CLng(data.Rows) * data.Columns <> data.Values.LongLength Then Throw Invalid("Invalid survival rectangular matrix shape.")
        budget.AddValues(data.Values.LongLength)
        Dim values(data.Rows - 1, data.Columns - 1) As Double, index As Integer = 0
        For row = 0 To data.Rows - 1
            For column = 0 To data.Columns - 1
                values(row, column) = ReadDouble(data.Values(index)) : index += 1
            Next
        Next
        Return values
    End Function

    Private Shared Function SurvivalControlShape(owner As String, member As String) As String
        Select Case owner
            Case "km-envelope", "spc-envelope"
                Select Case member
                    Case "schema", "textEncoding" : Return "string"
                    Case "version" : Return "number"
                    Case "data" : If owner = "km-envelope" Then Return "object:km-data"
                    Case "panel" : If owner = "spc-envelope" Then Return "object:spc-panel"
                End Select
            Case "km-data"
                Select Case member
                    Case "alpha" : Return "string"
                    Case "groupLabels" : Return "array:survival-text?"
                    Case "maximumTimeByGroup", "survivalTime" : Return "array:string?"
                    Case "censoredCountByGroup" : Return "array:number?"
                    Case "censorMarkerProbability", "censorMarkerTime", "lowerConfidenceLimit", "upperConfidenceLimit", "survivalProbability" : Return "object:survival-matrix?"
                End Select
            Case "survival-text"
                If member = "value" Then Return "string?"
            Case "survival-matrix"
                If member = "rows" OrElse member = "columns" Then Return "number"
                If member = "values" Then Return "array:string"
            Case "spc-panel"
                If member = "includesBands" Then Return "boolean"
                If member = "series" Then Return "array:spc-series"
            Case "spc-series"
                Select Case member
                    Case "role" : Return "string"
                    Case "name" : Return "string?"
                    Case "values" : Return "array:spc-value"
                    Case "lastValueOrdinal" : Return "number"
                    Case "showLimitLabel", "hideLegend" : Return "boolean"
                End Select
            Case "spc-value"
                If member = "bits" Then Return "string?"
        End Select
        Return Nothing
    End Function

    <DataContract(Name:="km-envelope", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireKaplanMeierEnvelope
        <DataMember(Name:="schema", Order:=0, IsRequired:=True)> Public Property Schema As String
        <DataMember(Name:="version", Order:=1, IsRequired:=True)> Public Property Version As Integer
        <DataMember(Name:="textEncoding", Order:=2, IsRequired:=True)> Public Property TextEncoding As String
        <DataMember(Name:="data", Order:=3, IsRequired:=True)> Public Property Data As WireKaplanMeier
    End Class

    <DataContract(Name:="km-data", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireKaplanMeier
        <DataMember(Name:="alpha", Order:=0, IsRequired:=True)> Public Property Alpha As String
        <DataMember(Name:="groupLabels", Order:=1, IsRequired:=True)> Public Property GroupLabels As WireSurvivalText()
        <DataMember(Name:="maximumTimeByGroup", Order:=2, IsRequired:=True)> Public Property MaximumTime As String()
        <DataMember(Name:="censoredCountByGroup", Order:=3, IsRequired:=True)> Public Property CensoredCount As Integer()
        <DataMember(Name:="censorMarkerProbability", Order:=4, IsRequired:=True)> Public Property CensorProbability As WireSurvivalMatrix
        <DataMember(Name:="censorMarkerTime", Order:=5, IsRequired:=True)> Public Property CensorTime As WireSurvivalMatrix
        <DataMember(Name:="lowerConfidenceLimit", Order:=6, IsRequired:=True)> Public Property Lower As WireSurvivalMatrix
        <DataMember(Name:="upperConfidenceLimit", Order:=7, IsRequired:=True)> Public Property Upper As WireSurvivalMatrix
        <DataMember(Name:="survivalTime", Order:=8, IsRequired:=True)> Public Property SurvivalTime As String()
        <DataMember(Name:="survivalProbability", Order:=9, IsRequired:=True)> Public Property SurvivalProbability As WireSurvivalMatrix
    End Class

    <DataContract(Name:="survival-text", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireSurvivalText
        <DataMember(Name:="value", Order:=0, IsRequired:=True)> Public Property Value As String
    End Class

    <DataContract(Name:="survival-matrix", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireSurvivalMatrix
        <DataMember(Name:="rows", Order:=0, IsRequired:=True)> Public Property Rows As Integer
        <DataMember(Name:="columns", Order:=1, IsRequired:=True)> Public Property Columns As Integer
        <DataMember(Name:="values", Order:=2, IsRequired:=True)> Public Property Values As String()
    End Class

    <DataContract(Name:="spc-envelope", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireSpcEnvelope
        <DataMember(Name:="schema", Order:=0, IsRequired:=True)> Public Property Schema As String
        <DataMember(Name:="version", Order:=1, IsRequired:=True)> Public Property Version As Integer
        <DataMember(Name:="textEncoding", Order:=2, IsRequired:=True)> Public Property TextEncoding As String
        <DataMember(Name:="panel", Order:=3, IsRequired:=True)> Public Property Panel As WireSpcPanel
    End Class

    <DataContract(Name:="spc-panel", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireSpcPanel
        <DataMember(Name:="includesBands", Order:=0, IsRequired:=True)> Public Property IncludesBands As Boolean
        <DataMember(Name:="series", Order:=1, IsRequired:=True)> Public Property Series As WireSpcSeries()
    End Class

    <DataContract(Name:="spc-series", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireSpcSeries
        <DataMember(Name:="role", Order:=0, IsRequired:=True)> Public Property Role As String
        <DataMember(Name:="name", Order:=1, IsRequired:=True)> Public Property Name As String
        <DataMember(Name:="values", Order:=2, IsRequired:=True)> Public Property Values As WireSpcValue()
        <DataMember(Name:="lastValueOrdinal", Order:=3, IsRequired:=True)> Public Property LastValueOrdinal As Integer
        <DataMember(Name:="showLimitLabel", Order:=4, IsRequired:=True)> Public Property ShowLimitLabel As Boolean
        <DataMember(Name:="hideLegend", Order:=5, IsRequired:=True)> Public Property HideLegend As Boolean
    End Class

    <DataContract(Name:="spc-value", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireSpcValue
        <DataMember(Name:="bits", Order:=0, IsRequired:=True)> Public Property Bits As String
    End Class

End Class
