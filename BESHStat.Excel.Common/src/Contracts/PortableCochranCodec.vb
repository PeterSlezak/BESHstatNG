Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Runtime.Serialization
Imports BESHStatNG.Core
Imports BESHStatNG.Core.parametric

Partial Public NotInheritable Class PortableOutputCodec
    Private Const CochranSchema As String = "beshstat.plot.cochran"

    ''' <summary>Copies the stored inference and variance specification; no calibration or geometry is recalculated.</summary>
    Public Shared Function WriteCochranPlot(plot As CochranVarianceSpec) As String
        If plot Is Nothing Then Throw New ArgumentNullException(NameOf(plot))
        ValidateCochranPlot(plot)
        Dim budget As New Budget(), labels = plot.Labels.ToArray()
        budget.AddMetadata(labels.Length)
        Dim rows As WireCochranResult = Nothing
        If plot.Source IsNot Nothing Then
            Dim s = plot.Source
            budget.AddValues(s.Groups.Count)
            rows = New WireCochranResult With {
                .Alpha = DoubleBits(s.Alpha), .Diagnostic = EncodeText(s.Diagnostic, budget), .Identity = EncodeText(s.SourceIdentity, budget),
                .Statistic = DoubleBits(s.Statistic), .Critical = DoubleBits(s.Critical), .Probability = DoubleBits(s.ProbabilityBound),
                .SumVariance = DoubleBits(s.SumVariance), .OverallVariance = DoubleBits(s.OverallVariance),
                .Complement = DoubleBits(s.StatisticComplement), .CriticalVariance = DoubleBits(s.CriticalVariance),
                .PooledVariance = DoubleBits(s.PooledVariance), .VarianceScale = DoubleBits(s.VarianceScale), .ScaledVarianceSum = DoubleBits(s.ScaledVarianceSum),
                .Unresolved = s.BoundaryUnresolved,
                .Groups = s.Groups.Select(Function(g) New WireCochranGroup With {.Id = EncodeText(g.Id, budget), .Label = EncodeText(g.Label, budget),
                    .Count = g.Count, .Variance = DoubleBits(g.Variance), .Share = DoubleBits(g.Share), .Maximum = g.IsObservedMaximum, .Flagged = g.IsFlagged}).ToArray()}
        End If
        Dim scale = If(plot.Scale Is Nothing, Nothing, New String() {DoubleBits(plot.Scale.Min), DoubleBits(plot.Scale.Max), DoubleBits(plot.Scale.Scale)})
        Dim data As New WireCochranPlot With {.Result = rows, .Labels = labels.Select(Function(s) EncodeText(s, budget)).ToArray(),
            .Scale = scale, .Width = DoubleBits(plot.Width), .Height = DoubleBits(plot.Height), .Diagnostic = EncodeText(plot.Diagnostic, budget),
            .Title = If(plot.Source Is Nothing, Nothing, EncodeText(plot.Title, budget)),
            .CriticalLabel = If(plot.Source Is Nothing, Nothing, EncodeText(plot.CriticalLabel, budget)), .Description = EncodeText(plot.AccessibleDescription(), budget)}
        Return Serialize(New WireCochranEnvelope With {.Schema = CochranSchema, .Version = 1, .TextEncoding = TextEncoding, .Plot = data})
    End Function

    Public Shared Function ReadCochranPlot(json As String) As CochranVarianceSpec
        If json Is Nothing Then Throw New ArgumentNullException(NameOf(json))
        Try
            Dim wire = Deserialize(Of WireCochranEnvelope)(json, "cochran-envelope", AddressOf CochranShape)
            ValidateEnvelope(wire.Schema, wire.Version, wire.TextEncoding, CochranSchema)
            Dim p = wire.Plot
            If p Is Nothing OrElse p.Labels Is Nothing Then Throw Invalid("Missing Cochran specification.")
            Dim budget As New Budget()
            budget.AddMetadata(p.Labels.Length)
            Dim labels = p.Labels.Select(Function(s) DecodeText(s, budget)).ToArray(), source As CochranCResult = Nothing
            If p.Result IsNot Nothing Then
                Dim s = p.Result
                If s.Groups Is Nothing Then Throw Invalid("Missing Cochran group array.")
                budget.AddValues(s.Groups.Length)
                Dim groups As New List(Of CochranGroup)()
                Dim ids As New HashSet(Of String)(StringComparer.Ordinal)
                For Each g In s.Groups
                    If g Is Nothing OrElse g.Count < 0 Then Throw Invalid("Invalid Cochran group.")
                    Dim id = DecodeText(g.Id, budget)
                    If Not ids.Add(id) Then Throw Invalid("Duplicate Cochran group identity.")
                    groups.Add(New CochranGroup(id, DecodeText(g.Label, budget), g.Count, ReadDouble(g.Variance), ReadDouble(g.Share), g.Maximum, g.Flagged))
                Next
                source = New CochranCResult(ReadDouble(s.Alpha), DecodeText(s.Diagnostic, budget), groups.ToArray(), ReadDouble(s.Statistic),
                    ReadDouble(s.Critical), ReadDouble(s.Probability), ReadDouble(s.SumVariance), ReadDouble(s.OverallVariance),
                    ReadDouble(s.Complement), s.Unresolved, DecodeText(s.Identity, budget), ReadDouble(s.CriticalVariance),
                    ReadDouble(s.PooledVariance), ReadDouble(s.VarianceScale), ReadDouble(s.ScaledVarianceSum))
            End If
            Dim scale As ChartAxisScaleResult = Nothing
            If p.Scale IsNot Nothing Then
                If p.Scale.Length <> 3 Then Throw Invalid("Cochran scale needs exactly three stored values.")
                scale = New ChartAxisScaleResult(ReadDouble(p.Scale(0)), ReadDouble(p.Scale(1)), ReadDouble(p.Scale(2)))
            End If
            Dim diagnostic = DecodeText(p.Diagnostic, budget)
            If diagnostic = "" AndAlso (source Is Nothing OrElse Not source.Available OrElse labels.Length <> source.GroupCount OrElse scale Is Nothing) Then Throw Invalid("Available Cochran geometry is incomplete.")
            Dim restored As New CochranVarianceSpec(source, labels, scale, ReadDouble(p.Width), ReadDouble(p.Height), diagnostic)
            ValidateCochranPlot(restored)
            If source Is Nothing Then
                If p.Title IsNot Nothing OrElse p.CriticalLabel IsNot Nothing Then Throw Invalid("A missing Cochran source has no derived captions.")
            ElseIf DecodeText(p.Title, budget) <> restored.Title OrElse DecodeText(p.CriticalLabel, budget) <> restored.CriticalLabel Then
                Throw Invalid("Inconsistent Cochran captions.")
            End If
            If DecodeText(p.Description, budget) <> restored.AccessibleDescription() Then Throw Invalid("Inconsistent Cochran description.")
            Return restored
        Catch ex As ArgumentException
            Throw New FormatException("Invalid portable Cochran plot.", ex)
        End Try
    End Function

    ''' <summary>Bind the named prepared report to its stored Cochran result without recalibration.</summary>
    Private Shared Sub ValidateCochranOutput(document As OutputDocument)
        Dim ranked = document.Artifacts.OfType(Of OutputPlotArtifact)().Where(
            Function(plot) (plot.Id = "plot-cochran" OrElse plot.ReferenceKey = "cochran-variance") AndAlso
                plot.Data IsNot Nothing AndAlso plot.Data.TransportAvailable AndAlso plot.Data.Kind = "cochran").ToArray()
        If ranked.Length = 0 Then Return
        If ranked.Length <> 1 OrElse ranked(0).Id <> "plot-cochran" OrElse ranked(0).ReferenceKey <> "cochran-variance" Then
            Throw Invalid("Invalid Cochran report plot identity.")
        End If
        Dim result = ranked(0).Data.CochranPlot.Source
        If result Is Nothing Then Throw Invalid("Missing stored Cochran report result.")
        Dim reports = document.Artifacts.OfType(Of OutputTableArtifact)().Select(Function(artifact) artifact.Model).ToArray()
        Dim storedReport = New CochranCPrepared(result).Tables
        For Each table In storedReport
            Dim expected = table.ToArtifact(0).Model
            Dim title = expected.Values(0, 0)
            Dim matches = reports.Where(Function(model) model.RowCount > 0 AndAlso model.ColumnCount > 0 AndAlso
                Object.Equals(model.Values(0, 0), title)).ToArray()
            If matches.Length <> 1 Then Throw Invalid("Missing or repeated table for the stored Cochran result.")
            Dim actual = matches(0)
            If actual.RowCount <> expected.RowCount OrElse actual.ColumnCount <> expected.ColumnCount OrElse
                actual.TitleRows <> expected.TitleRows OrElse actual.HeaderTopRows <> expected.HeaderTopRows OrElse
                actual.HeaderLeftColumns <> expected.HeaderLeftColumns OrElse actual.FooterRows <> expected.FooterRows OrElse
                actual.IsResultTable <> expected.IsResultTable OrElse Not actual.PvalueColumns.SequenceEqual(expected.PvalueColumns) OrElse
                Not actual.PvalueCells.SequenceEqual(expected.PvalueCells) Then
                Throw Invalid("Cochran report layout or p-value role disagrees with the stored result.")
            End If
            For r = 0 To expected.RowCount - expected.FooterRows - 1
                For c = 0 To expected.ColumnCount - 1
                    Dim wanted = expected.Values(r, c), supplied = actual.Values(r, c)
                    Dim equal As Boolean
                    If TypeOf wanted Is Double Then
                        equal = TypeOf supplied Is Double AndAlso DoubleBits(CDbl(supplied)) = DoubleBits(CDbl(wanted))
                    Else
                        equal = Object.Equals(supplied, wanted)
                    End If
                    If Not equal Then Throw Invalid("Cochran table value or flag disagrees with the stored result.")
                Next
            Next
        Next
        If Not result.Available AndAlso reports.Any(Function(model) model.RowCount > 0 AndAlso model.ColumnCount > 0 AndAlso
            Object.Equals(model.Values(0, 0), "Cochran group [identity]")) Then
            Throw Invalid("Unavailable Cochran inference cannot supply a group flags table.")
        End If
    End Sub

    Private Shared Sub ValidateCochranPlot(plot As CochranVarianceSpec)
        If plot.Source IsNot Nothing AndAlso plot.Source.Available Then
            Dim s = plot.Source
            If s.GroupCount > 200 OrElse Double.IsNaN(s.Alpha) OrElse Double.IsInfinity(s.Alpha) OrElse s.Alpha < 0.000001R OrElse s.Alpha > 0.5R OrElse
                s.Groups.Any(Function(g) String.IsNullOrWhiteSpace(g.Id) OrElse g.Count < 2 OrElse g.Count <> s.Replicates) OrElse
                s.Groups.Select(Function(g) g.Id).Distinct(StringComparer.Ordinal).Count() <> s.GroupCount OrElse
                CLng(s.Replicates) * s.GroupCount > 10000 Then Throw Invalid("Cochran source is outside the owning finite equal-replication domain.")
        End If
        If Not plot.Available Then Return
        If plot.Source Is Nothing OrElse Not plot.Source.Available OrElse plot.Scale Is Nothing OrElse plot.Labels.Count <> plot.Source.GroupCount Then Throw Invalid("Incomplete available Cochran specification.")
        Dim finite As Func(Of Double, Boolean) = Function(v) Not Double.IsNaN(v) AndAlso Not Double.IsInfinity(v)
        Dim values = plot.Source.Groups.Select(Function(g) g.Variance).Concat({plot.Source.OverallVariance, plot.Source.CriticalVariance}).ToArray()
        If values.Any(Function(v) Not finite(v) OrElse v < 0) OrElse Not finite(plot.Scale.Min) OrElse plot.Scale.Min <> 0 OrElse
            Not finite(plot.Scale.Max) OrElse plot.Scale.Max < values.Max() OrElse Not finite(plot.Scale.Scale) OrElse plot.Scale.Scale <= 0 OrElse
            Not finite(plot.Width) OrElse Not finite(plot.Height) OrElse plot.Width <= 0 OrElse plot.Height <= 0 OrElse plot.Width > 6000 OrElse plot.Height > 6000 Then Throw Invalid("Invalid available Cochran variance geometry.")
    End Sub

    Private Shared Function CochranShape(owner As String, name As String) As String
        Select Case owner
            Case "cochran-envelope"
                Select Case name
                    Case "schema", "textEncoding" : Return "string"
                    Case "version" : Return "number"
                    Case "plot" : Return "object:cochran-plot"
                End Select
            Case "cochran-plot"
                Select Case name
                    Case "result" : Return "object:cochran-result?"
                    Case "labels" : Return "array:string"
                    Case "scale" : Return "array:string?"
                    Case "width", "height", "diagnostic", "description" : Return "string"
                    Case "title", "criticalLabel" : Return "string?"
                End Select
            Case "cochran-result"
                If name = "groups" Then Return "array:cochran-group"
                If name = "unresolved" Then Return "boolean"
                If {"alpha", "diagnostic", "identity", "statistic", "critical", "probability", "sumVariance", "overallVariance", "complement", "criticalVariance", "pooledVariance", "varianceScale", "scaledVarianceSum"}.Contains(name) Then Return "string"
            Case "cochran-group"
                If name = "count" Then Return "number"
                If name = "maximum" OrElse name = "flagged" Then Return "boolean"
                If {"id", "label", "variance", "share"}.Contains(name) Then Return "string"
        End Select
        Return Nothing
    End Function

    <DataContract(Name:="cochran-envelope", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireCochranEnvelope
        <DataMember(Name:="schema", Order:=0, IsRequired:=True)> Public Property Schema As String
        <DataMember(Name:="version", Order:=1, IsRequired:=True)> Public Property Version As Integer
        <DataMember(Name:="textEncoding", Order:=2, IsRequired:=True)> Public Property TextEncoding As String
        <DataMember(Name:="plot", Order:=3, IsRequired:=True)> Public Property Plot As WireCochranPlot
    End Class
    <DataContract(Name:="cochran-plot", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireCochranPlot
        <DataMember(Name:="result", Order:=0, IsRequired:=True)> Public Property Result As WireCochranResult
        <DataMember(Name:="labels", Order:=1, IsRequired:=True)> Public Property Labels As String()
        <DataMember(Name:="scale", Order:=2, IsRequired:=True)> Public Property Scale As String()
        <DataMember(Name:="width", Order:=3, IsRequired:=True)> Public Property Width As String
        <DataMember(Name:="height", Order:=4, IsRequired:=True)> Public Property Height As String
        <DataMember(Name:="diagnostic", Order:=5, IsRequired:=True)> Public Property Diagnostic As String
        <DataMember(Name:="title", Order:=6, IsRequired:=True)> Public Property Title As String
        <DataMember(Name:="criticalLabel", Order:=7, IsRequired:=True)> Public Property CriticalLabel As String
        <DataMember(Name:="description", Order:=8, IsRequired:=True)> Public Property Description As String
    End Class
    <DataContract(Name:="cochran-result", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireCochranResult
        <DataMember(Name:="alpha", Order:=0, IsRequired:=True)> Public Property Alpha As String
        <DataMember(Name:="diagnostic", Order:=1, IsRequired:=True)> Public Property Diagnostic As String
        <DataMember(Name:="identity", Order:=2, IsRequired:=True)> Public Property Identity As String
        <DataMember(Name:="statistic", Order:=3, IsRequired:=True)> Public Property Statistic As String
        <DataMember(Name:="critical", Order:=4, IsRequired:=True)> Public Property Critical As String
        <DataMember(Name:="probability", Order:=5, IsRequired:=True)> Public Property Probability As String
        <DataMember(Name:="sumVariance", Order:=6, IsRequired:=True)> Public Property SumVariance As String
        <DataMember(Name:="overallVariance", Order:=7, IsRequired:=True)> Public Property OverallVariance As String
        <DataMember(Name:="complement", Order:=8, IsRequired:=True)> Public Property Complement As String
        <DataMember(Name:="criticalVariance", Order:=9, IsRequired:=True)> Public Property CriticalVariance As String
        <DataMember(Name:="pooledVariance", Order:=10, IsRequired:=True)> Public Property PooledVariance As String
        <DataMember(Name:="varianceScale", Order:=11, IsRequired:=True)> Public Property VarianceScale As String
        <DataMember(Name:="scaledVarianceSum", Order:=12, IsRequired:=True)> Public Property ScaledVarianceSum As String
        <DataMember(Name:="unresolved", Order:=13, IsRequired:=True)> Public Property Unresolved As Boolean
        <DataMember(Name:="groups", Order:=14, IsRequired:=True)> Public Property Groups As WireCochranGroup()
    End Class
    <DataContract(Name:="cochran-group", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireCochranGroup
        <DataMember(Name:="id", Order:=0, IsRequired:=True)> Public Property Id As String
        <DataMember(Name:="label", Order:=1, IsRequired:=True)> Public Property Label As String
        <DataMember(Name:="count", Order:=2, IsRequired:=True)> Public Property Count As Integer
        <DataMember(Name:="variance", Order:=3, IsRequired:=True)> Public Property Variance As String
        <DataMember(Name:="share", Order:=4, IsRequired:=True)> Public Property Share As String
        <DataMember(Name:="maximum", Order:=5, IsRequired:=True)> Public Property Maximum As Boolean
        <DataMember(Name:="flagged", Order:=6, IsRequired:=True)> Public Property Flagged As Boolean
    End Class
End Class
