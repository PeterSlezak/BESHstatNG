Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Runtime.Serialization
Imports BESHStatNG.Core

Partial Public NotInheritable Class PortableOutputCodec
    Private Const GrubbsSchema As String = "beshstat.plot.grubbs"

    ''' <summary>
    ''' Captures the existing Grubbs result, original-order source sidecar and
    ''' scatter geometry. The nested plotJson is the unchanged scatter v1 profile,
    ''' carried as lossless UTF-16 text. No fitting, identity selection or rendering occurs.
    ''' </summary>
    Public Shared Function WriteGrubbs(spec As GrubbsPlotSpec) As String
        If spec Is Nothing Then Throw New ArgumentNullException(NameOf(spec))
        GrubbsValidateGraph(spec.Result, spec.Sources, spec.Plot)
        Dim budget As New Budget(), sources As New List(Of WireGrubbsSource)()
        budget.AddMetadata(spec.Sources.Count)
        For Each source In spec.Sources
            Dim captured As WireGrubbsSourceData = Nothing
            If source IsNot Nothing Then
                captured = New WireGrubbsSourceData With {
                    .GroupIndex = source.GroupIndex, .ObservationIndex = source.ObservationIndex,
                    .SelectedRow = source.SelectedRow, .SelectedColumn = source.SelectedColumn,
                    .WorksheetRow = source.WorksheetRow, .WorksheetColumn = source.WorksheetColumn,
                    .WorkbookId = EncodeText(source.WorkbookId, budget), .WorksheetId = EncodeText(source.WorksheetId, budget),
                    .WorksheetName = EncodeText(source.WorksheetName, budget), .Address = EncodeText(source.Address, budget)}
            End If
            sources.Add(New WireGrubbsSource With {.Data = captured})
        Next
        Dim result As WireGrubbsResult = Nothing
        If spec.Result IsNot Nothing Then
            Dim source = spec.Result, values = source.Values, candidates = source.MaximumCandidateIndices, considered = source.ConsideredIndices
            budget.AddValues(values.Length) : budget.AddMetadata(candidates.Length) : budget.AddMetadata(considered.Length)
            result = New WireGrubbsResult With {
                .N = source.N, .Values = EncodeDoubles(values), .Considered = considered, .Candidates = candidates,
                .Mean = DoubleBits(source.Mean), .StandardDeviation = DoubleBits(source.StandardDeviation),
                .Observed = DoubleBits(source.ObservedStatistic), .Critical = DoubleBits(source.CriticalStatistic), .Alpha = DoubleBits(source.Alpha),
                .Conclusion = GrubbsEncodeNullable(source.LegacyConclusion, budget), .Extreme = GrubbsEncodeNullable(source.SelectedExtreme, budget),
                .StatisticAvailable = source.StatisticAvailable, .Rejected = source.Rejected, .SelectedIndex = source.SelectedIndex,
                .IdentityDiagnostic = EncodeText(source.IdentityDiagnostic, budget), .Status = EncodeText(source.Status, budget)}
        End If
        GrubbsAddPlotBudget(spec.Plot, budget)
        Return Serialize(New WireGrubbsEnvelope With {.Schema = GrubbsSchema, .Version = 1, .TextEncoding = TextEncoding,
            .Result = result, .Sources = sources.ToArray(), .PlotJson = EncodeText(WritePlot(spec.Plot), budget)})
    End Function

    ''' <summary>
    ''' Restores the existing immutable owners through their constructors. The
    ''' GrubbsResult constructor only restores stored facts and their derived flags;
    ''' no Grubbs calculation, source sorting or chart Build path is invoked here.
    ''' </summary>
    Public Shared Function ReadGrubbs(json As String) As GrubbsPlotSpec
        If json Is Nothing Then Throw New ArgumentNullException(NameOf(json))
        Try
            Dim envelope = Deserialize(Of WireGrubbsEnvelope)(json, "grubbs-envelope", AddressOf GrubbsMemberShape)
            ValidateEnvelope(envelope.Schema, envelope.Version, envelope.TextEncoding, GrubbsSchema)
            If envelope.Sources Is Nothing OrElse envelope.Sources.Length > MaximumValues Then Throw Invalid("Invalid Grubbs source array.")
            Dim budget As New Budget(), sources As New List(Of UnivariateObservationSource)()
            budget.AddMetadata(envelope.Sources.Length)
            For Each source In envelope.Sources
                If source Is Nothing Then Throw Invalid("Null Grubbs source wrapper.")
                If source.Data Is Nothing Then
                    sources.Add(Nothing)
                Else
                    Dim item = source.Data
                    sources.Add(New UnivariateObservationSource(item.GroupIndex, item.ObservationIndex, item.SelectedRow,
                        item.SelectedColumn, item.WorksheetRow, item.WorksheetColumn, DecodeText(item.WorkbookId, budget),
                        DecodeText(item.WorksheetId, budget), DecodeText(item.WorksheetName, budget), DecodeText(item.Address, budget)))
                End If
            Next
            Dim result As GrubbsResult = Nothing
            If envelope.Result IsNot Nothing Then
                Dim source = envelope.Result
                If source.Values Is Nothing OrElse source.Considered Is Nothing OrElse source.Candidates Is Nothing OrElse
                   source.N <> source.Values.Length Then Throw Invalid("Invalid Grubbs result array shape.")
                budget.AddValues(source.Values.Length)
                budget.AddMetadata(source.Considered.Length) : budget.AddMetadata(source.Candidates.Length)
                GrubbsValidateCandidates(source.N, source.Candidates)
                result = New GrubbsResult(DecodeDoubles(source.Values), ReadDouble(source.Mean), ReadDouble(source.StandardDeviation),
                    ReadDouble(source.Observed), ReadDouble(source.Critical), ReadDouble(source.Alpha), source.Candidates,
                    GrubbsDecodeNullable(source.Conclusion, budget), GrubbsDecodeNullable(source.Extreme, budget))
                If Not result.ConsideredIndices.SequenceEqual(source.Considered) OrElse result.StatisticAvailable <> source.StatisticAvailable OrElse
                   result.Rejected <> source.Rejected OrElse Not Nullable.Equals(result.SelectedIndex, source.SelectedIndex) OrElse
                   result.IdentityDiagnostic <> DecodeText(source.IdentityDiagnostic, budget) OrElse result.Status <> DecodeText(source.Status, budget) Then
                    Throw Invalid("Stored Grubbs flags, status or observation identities disagree with their owning result.")
                End If
            End If
            Dim plot = ReadPlot(DecodeText(envelope.PlotJson, budget))
            GrubbsAddPlotBudget(plot, budget)
            GrubbsValidateGraph(result, sources, plot)
            Return New GrubbsPlotSpec(result, sources, plot)
        Catch ex As ArgumentException
            Throw New FormatException("Invalid portable Grubbs payload.", ex)
        End Try
    End Function

    Private Shared Function GrubbsEncodeNullable(value As String, budget As Budget) As String
        Return If(value Is Nothing, Nothing, EncodeText(value, budget))
    End Function

    Private Shared Function GrubbsDecodeNullable(value As String, budget As Budget) As String
        Return If(value Is Nothing, Nothing, DecodeText(value, budget))
    End Function

    Private Shared Sub GrubbsAddPlotBudget(plot As StatisticalPlotSpec, budget As Budget)
        If plot Is Nothing Then Throw Invalid("Missing Grubbs scatter geometry.")
        For Each series In plot.Series
            budget.AddValues(series.XValues.Length)
        Next
    End Sub

    Private Shared Sub GrubbsValidateCandidates(count As Integer, candidates As Integer())
        If candidates Is Nothing OrElse candidates.Length > MaximumValues Then Throw Invalid("Invalid Grubbs candidate array.")
        Dim seen As New HashSet(Of Integer)()
        For Each candidate In candidates
            If candidate < 0 OrElse candidate >= count OrElse Not seen.Add(candidate) Then Throw Invalid("Invalid or duplicate Grubbs candidate index.")
        Next
    End Sub

    Private Shared Sub GrubbsValidateGraph(result As GrubbsResult, sources As IEnumerable(Of UnivariateObservationSource), plot As StatisticalPlotSpec)
        If sources Is Nothing OrElse plot Is Nothing Then Throw Invalid("Missing Grubbs sources or scatter geometry.")
        If result IsNot Nothing Then GrubbsValidateCandidates(result.N, result.MaximumCandidateIndices)
        If Not plot.Available Then Return 'Preserve the actual diagnostic and invalid/unavailable source facts.
        If result Is Nothing OrElse Not result.StatisticAvailable Then Throw Invalid("Available Grubbs geometry has no available owning result.")
        If result.MaximumCandidateIndices.Length = 0 OrElse result.CriticalStatistic <= 0 OrElse result.ObservedStatistic < 0 Then
            Throw Invalid("Available Grubbs geometry violates its owning candidate or statistic domain.")
        End If
        Dim indices As New HashSet(Of Integer)(), groups As New HashSet(Of Integer)()
        For Each source In sources
            If source Is Nothing OrElse source.GroupIndex < 0 OrElse source.ObservationIndex < 0 OrElse source.ObservationIndex >= result.N OrElse
               source.SelectedRow < 0 OrElse source.SelectedColumn < 0 OrElse source.WorksheetRow < 0 OrElse source.WorksheetColumn < 0 OrElse
               Not indices.Add(source.ObservationIndex) Then Throw Invalid("Available Grubbs geometry has invalid source identities.")
            groups.Add(source.GroupIndex)
        Next
        If groups.Count > 1 Then Throw Invalid("Available Grubbs geometry has mixed-group source identities.")
    End Sub

    Private Shared Function GrubbsMemberShape(owner As String, member As String) As String
        Select Case owner
            Case "grubbs-envelope"
                Select Case member
                    Case "schema", "textEncoding", "plotJson" : Return "string"
                    Case "version" : Return "number"
                    Case "result" : Return "object:grubbs-result?"
                    Case "sources" : Return "array:grubbs-source"
                End Select
            Case "grubbs-result"
                Select Case member
                    Case "n" : Return "number"
                    Case "values" : Return "array:string"
                    Case "considered", "candidates" : Return "array:number"
                    Case "mean", "sd", "observed", "critical", "alpha", "identityDiagnostic", "status" : Return "string"
                    Case "legacyConclusion", "selectedExtreme" : Return "string?"
                    Case "statisticAvailable", "rejected" : Return "boolean"
                    Case "selectedIndex" : Return "number?"
                End Select
            Case "grubbs-source"
                If member = "data" Then Return "object:grubbs-source-data?"
            Case "grubbs-source-data"
                Select Case member
                    Case "groupIndex", "observationIndex", "selectedRow", "selectedColumn", "worksheetRow", "worksheetColumn" : Return "number"
                    Case "workbookId", "worksheetId", "worksheetName", "address" : Return "string"
                End Select
        End Select
        Return Nothing
    End Function

    <DataContract(Name:="grubbs-envelope", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireGrubbsEnvelope
        <DataMember(Name:="schema", Order:=0, IsRequired:=True)> Public Property Schema As String
        <DataMember(Name:="version", Order:=1, IsRequired:=True)> Public Property Version As Integer
        <DataMember(Name:="textEncoding", Order:=2, IsRequired:=True)> Public Property TextEncoding As String
        <DataMember(Name:="result", Order:=3, IsRequired:=True)> Public Property Result As WireGrubbsResult
        <DataMember(Name:="sources", Order:=4, IsRequired:=True)> Public Property Sources As WireGrubbsSource()
        <DataMember(Name:="plotJson", Order:=5, IsRequired:=True)> Public Property PlotJson As String
    End Class

    <DataContract(Name:="grubbs-result", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireGrubbsResult
        <DataMember(Name:="n", Order:=0, IsRequired:=True)> Public Property N As Integer
        <DataMember(Name:="values", Order:=1, IsRequired:=True)> Public Property Values As String()
        <DataMember(Name:="considered", Order:=2, IsRequired:=True)> Public Property Considered As Integer()
        <DataMember(Name:="candidates", Order:=3, IsRequired:=True)> Public Property Candidates As Integer()
        <DataMember(Name:="mean", Order:=4, IsRequired:=True)> Public Property Mean As String
        <DataMember(Name:="sd", Order:=5, IsRequired:=True)> Public Property StandardDeviation As String
        <DataMember(Name:="observed", Order:=6, IsRequired:=True)> Public Property Observed As String
        <DataMember(Name:="critical", Order:=7, IsRequired:=True)> Public Property Critical As String
        <DataMember(Name:="alpha", Order:=8, IsRequired:=True)> Public Property Alpha As String
        <DataMember(Name:="legacyConclusion", Order:=9, IsRequired:=True)> Public Property Conclusion As String
        <DataMember(Name:="selectedExtreme", Order:=10, IsRequired:=True)> Public Property Extreme As String
        <DataMember(Name:="statisticAvailable", Order:=11, IsRequired:=True)> Public Property StatisticAvailable As Boolean
        <DataMember(Name:="rejected", Order:=12, IsRequired:=True)> Public Property Rejected As Boolean
        <DataMember(Name:="selectedIndex", Order:=13, IsRequired:=True)> Public Property SelectedIndex As Integer?
        <DataMember(Name:="identityDiagnostic", Order:=14, IsRequired:=True)> Public Property IdentityDiagnostic As String
        <DataMember(Name:="status", Order:=15, IsRequired:=True)> Public Property Status As String
    End Class

    <DataContract(Name:="grubbs-source", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireGrubbsSource
        <DataMember(Name:="data", Order:=0, IsRequired:=True)> Public Property Data As WireGrubbsSourceData
    End Class

    <DataContract(Name:="grubbs-source-data", Namespace:=ContractNamespace)>
    Private NotInheritable Class WireGrubbsSourceData
        <DataMember(Name:="groupIndex", Order:=0, IsRequired:=True)> Public Property GroupIndex As Integer
        <DataMember(Name:="observationIndex", Order:=1, IsRequired:=True)> Public Property ObservationIndex As Integer
        <DataMember(Name:="selectedRow", Order:=2, IsRequired:=True)> Public Property SelectedRow As Integer
        <DataMember(Name:="selectedColumn", Order:=3, IsRequired:=True)> Public Property SelectedColumn As Integer
        <DataMember(Name:="worksheetRow", Order:=4, IsRequired:=True)> Public Property WorksheetRow As Integer
        <DataMember(Name:="worksheetColumn", Order:=5, IsRequired:=True)> Public Property WorksheetColumn As Integer
        <DataMember(Name:="workbookId", Order:=6, IsRequired:=True)> Public Property WorkbookId As String
        <DataMember(Name:="worksheetId", Order:=7, IsRequired:=True)> Public Property WorksheetId As String
        <DataMember(Name:="worksheetName", Order:=8, IsRequired:=True)> Public Property WorksheetName As String
        <DataMember(Name:="address", Order:=9, IsRequired:=True)> Public Property Address As String
    End Class
End Class
