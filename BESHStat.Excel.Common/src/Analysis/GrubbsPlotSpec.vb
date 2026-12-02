Option Explicit On
Option Strict On
Imports BESHStatNG.Core

Imports System
Imports System.Collections.Generic
Imports System.Collections.ObjectModel
Imports System.Globalization
Imports System.Linq


    ''' <summary>Original-order observation geometry from one stored Grubbs calculation.</summary>
    Public NotInheritable Class GrubbsPlotSpec
        Private Sub New(result As GrubbsResult, sources As IEnumerable(Of UnivariateObservationSource), plot As StatisticalPlotSpec)
            Me.Result = result
            Me.Sources = New ReadOnlyCollection(Of UnivariateObservationSource)(sources.ToArray())
            Me.Plot = plot
        End Sub

        Public ReadOnly Property Result As GrubbsResult
        Public ReadOnly Property Sources As IReadOnlyList(Of UnivariateObservationSource)
        Public ReadOnly Property Plot As StatisticalPlotSpec
        Public ReadOnly Property Available As Boolean
            Get
                Return Plot.Available
            End Get
        End Property
        Public ReadOnly Property Diagnostic As String
            Get
                Return Plot.Diagnostic
            End Get
        End Property

        Public Shared Function Build(result As GrubbsResult, groupId As String, groupLabel As String,
                                     Optional sources As IEnumerable(Of UnivariateObservationSource) = Nothing) As GrubbsPlotSpec
            Dim key = "grubbs:" & If(groupId, String.Empty)
            Dim caption = If(String.IsNullOrWhiteSpace(groupLabel), If(String.IsNullOrWhiteSpace(groupId), "Sample", groupId), groupLabel)
            Dim title = "Grubbs outlier plot / " & caption & " [" & If(groupId, String.Empty) & "]"
            Dim supplied = If(sources, Array.Empty(Of UnivariateObservationSource)()).ToArray()
            Dim unavailable As Func(Of String, GrubbsPlotSpec) = Function(reason) New GrubbsPlotSpec(result, supplied, StatisticalPlotSpec.Unavailable(key, title, reason))
            If result Is Nothing Then Return unavailable("Grubbs plot unavailable: no stored result was supplied.")
            If Not result.StatisticAvailable Then Return unavailable("Grubbs plot unavailable: the stored result has insufficient, constant, nonfinite or unresolved data/parameters. " & result.IdentityDiagnostic)

            Dim values = result.Values, count = result.N
            If values Is Nothing OrElse values.Length <> count OrElse count < 3 OrElse values.Any(Function(value) Not IsFinite(value)) Then Return unavailable("Grubbs plot unavailable: original admitted observation snapshot is incomplete or nonfinite.")
            Dim considered = result.ConsideredIndices
            If considered Is Nothing OrElse Not considered.SequenceEqual(Enumerable.Range(0, count)) Then Return unavailable("Grubbs plot unavailable: the stored calculation does not identify every admitted observation as considered.")
            If Not IsFinite(result.Mean) OrElse Not IsFinite(result.StandardDeviation) OrElse result.StandardDeviation <= 0 OrElse
               Not IsFinite(result.CriticalStatistic) OrElse result.CriticalStatistic <= 0 OrElse
               Not IsFinite(result.ObservedStatistic) OrElse result.ObservedStatistic < 0 OrElse
               Not IsFinite(result.Alpha) OrElse result.Alpha <= 0 OrElse result.Alpha >= 1 Then Return unavailable("Grubbs plot unavailable: mean, sample SD, statistic, critical value or alpha is unresolved.")

            Dim candidates = result.MaximumCandidateIndices
            If candidates Is Nothing OrElse candidates.Length = 0 OrElse candidates.Any(Function(index) index < 0 OrElse index >= count) OrElse candidates.Distinct().Count() <> candidates.Length Then Return unavailable("Grubbs plot unavailable: stored extreme observation identity is inconsistent.")
            If supplied.Any(Function(source) source Is Nothing OrElse source.GroupIndex < 0 OrElse source.ObservationIndex < 0 OrElse source.ObservationIndex >= count OrElse
                                                 source.SelectedRow < 0 OrElse source.SelectedColumn < 0 OrElse source.WorksheetRow < 0 OrElse source.WorksheetColumn < 0) Then Return unavailable("Grubbs plot unavailable: supplied source mapping is outside the stored admitted observations.")
            If supplied.GroupBy(Function(source) source.ObservationIndex).Any(Function(group) group.Count() <> 1) OrElse supplied.Select(Function(source) source.GroupIndex).Distinct().Count() > 1 Then Return unavailable("Grubbs plot unavailable: duplicate or mixed-group source identities cannot identify an observation uniquely.")
            Dim sourceMap = supplied.ToDictionary(Function(source) source.ObservationIndex)

            Dim selected As Integer? = result.SelectedIndex
            If selected.HasValue AndAlso (Not result.Rejected OrElse selected.Value < 0 OrElse selected.Value >= count OrElse candidates.Length <> 1 OrElse candidates(0) <> selected.Value) Then Return unavailable("Grubbs plot unavailable: the stored flagged identity does not agree with the stored decision/extreme candidates.")
            If result.Rejected AndAlso candidates.Length = 1 AndAlso Not selected.HasValue Then Return unavailable("Grubbs plot unavailable: a rejected unique extreme has no stored observation identity.")

            Dim distance = result.CriticalStatistic * result.StandardDeviation
            Dim lower = result.Mean - distance, upper = result.Mean + distance
            If Not IsFinite(distance) OrElse Not IsFinite(lower) OrElse Not IsFinite(upper) OrElse Not (lower < result.Mean AndAlso result.Mean < upper) Then Return unavailable("Grubbs plot unavailable: stored Grubbs critical measurement thresholds are not finitely representable.")
            Dim xmin As Double, xmax As Double, xmajor As Double
            If Not TryAxis(Math.Min(values.Min(), lower), Math.Max(values.Max(), upper), xmin, xmax, xmajor) Then Return unavailable("Grubbs plot unavailable: finite enclosing measurement-axis bounds cannot be represented.")

            Dim notes As New List(Of String)
            If Not String.IsNullOrWhiteSpace(result.IdentityDiagnostic) Then notes.Add(result.IdentityDiagnostic)
            If Not result.Rejected Then notes.Add("The stored strict Grubbs decision does not reject; no observation is flagged.")
            If candidates.Length > 1 Then notes.Add("Multiple observations attain the exact maximum deviation; no unique observation is flagged. The legacy textual extreme preference does not resolve identity.")
            If supplied.Length <> count OrElse supplied.Any(Function(source) source.WorksheetRow = 0 OrElse source.WorksheetColumn = 0) Then notes.Add("Some physical worksheet coordinates are unavailable; admitted observation ordinals are shown without inventing rows or columns.")

            Dim lines As New List(Of StatisticalPlotSeries)
            Dim candidateSet As New HashSet(Of Integer)(candidates)
            Dim ordinary = Enumerable.Range(0, count).Where(Function(index) Not candidateSet.Contains(index)).ToArray()
            If ordinary.Length>0 Then lines.Add(New StatisticalPlotSeries("Other admitted observations (not stored extreme candidates)",
                ordinary.Select(Function(index) values(index)),ordinary.Select(Function(index) CDbl(index+1)),True,False,color:=&HD59B5B))
            Dim unflaggedCandidates=candidates.Where(Function(index) Not selected.HasValue OrElse index<>selected.Value).ToArray()
            If unflaggedCandidates.Length>0 Then
                Dim labels As String()=Nothing
                If count<=64 Then
                    labels=Enumerable.Repeat(String.Empty,unflaggedCandidates.Length).ToArray()
                    Dim spacing=Math.Max(1,CInt(Math.Ceiling(count/12.0R))),last=-spacing,shown=0
                    For i=0 To unflaggedCandidates.Length-1
                        Dim index=unflaggedCandidates(i)
                        If shown=8 OrElse index-last<spacing Then Continue For
                        labels(i)="Candidate; not flagged; admitted ordinal=" & (index+1).ToString(CultureInfo.InvariantCulture)
                        Dim source As UnivariateObservationSource=Nothing
                        If sourceMap.TryGetValue(index,source) AndAlso source.WorksheetRow>0 Then labels(i) &= "; row=" & source.WorksheetRow.ToString(CultureInfo.InvariantCulture)
                        last=index : shown+=1
                    Next
                End If
                lines.Add(New StatisticalPlotSeries("Stored extreme candidates (not flagged)",unflaggedCandidates.Select(Function(index) values(index)),
                    unflaggedCandidates.Select(Function(index) CDbl(index+1)),True,False,labels,&HD59B5B,False,True))
                notes.Add("Stored extreme candidates, not flagged: admitted ordinal(s) " & CandidateOrdinals(unflaggedCandidates) & ". Candidate status is distinct from a confirmed uniquely flagged observation.")
            End If
            If selected.HasValue Then
                Dim index = selected.Value
                lines.Add(New StatisticalPlotSeries("Flagged observation (stored Grubbs decision)", {values(index)}, {CDbl(index + 1)},
                                                    True, False, {ObservationLabel(index, values(index), sourceMap)}, &H3333CC, False, True))
            End If
            Dim ymin = 0.5, ymax = count + 0.5
            lines.Add(New StatisticalPlotSeries("Mean", {result.Mean, result.Mean}, {ymin, ymax}, False, True,
                                                {String.Empty, "Mean=" & Number(result.Mean)}, &H606060, True))
            lines.Add(New StatisticalPlotSeries("Grubbs lower critical threshold", {lower, lower}, {ymin, ymax}, False, True,
                                                {String.Empty, "Grubbs lower=" & Number(lower)}, &H408000, True))
            lines.Add(New StatisticalPlotSeries("Grubbs upper critical threshold", {upper, upper}, {ymin, ymax}, False, True,
                                                {String.Empty, "Grubbs upper=" & Number(upper)}, &H408000, True))
            title &= String.Format(CultureInfo.InvariantCulture, "; N={0}; alpha={1:G6}; G={2:G8}; Gcrit={3:G8}", count, result.Alpha, result.ObservedStatistic, result.CriticalStatistic)
            If Not result.Rejected Then title &= "; no rejected outlier"
            If candidates.Length > 1 Then title &= "; ambiguous extreme identity"
            Dim plot As New StatisticalPlotSpec(key, title, "Original measurement (Grubbs critical thresholds)", "Admitted observation ordinal (original order)",
                                                xmin, xmax, xmajor, ymin, ymax, Math.Max(1.0, Math.Ceiling(count / 10.0)), False, lines, String.Join(" ", notes))
            Return New GrubbsPlotSpec(result, supplied, plot)
        End Function

        Private Shared Function CandidateOrdinals(indices As IEnumerable(Of Integer)) As String
            Dim ordered=indices.OrderBy(Function(index) index).ToArray(),parts As New List(Of String),first=ordered(0),last=first
            For i=1 To ordered.Length-1
                If ordered(i)=last+1 Then
                    last=ordered(i)
                Else
                    parts.Add(OrdinalRange(first,last)) : first=ordered(i) : last=first
                End If
            Next
            parts.Add(OrdinalRange(first,last))
            Return String.Join(", ",parts)
        End Function
        Private Shared Function OrdinalRange(first As Integer,last As Integer) As String
            Return (first+1).ToString(CultureInfo.InvariantCulture) & If(first=last,"","-" & (last+1).ToString(CultureInfo.InvariantCulture))
        End Function
        Private Shared Function ObservationLabel(index As Integer, value As Double, sources As IReadOnlyDictionary(Of Integer, UnivariateObservationSource)) As String
            Dim label = "Value=" & Number(value) & "; admitted ordinal=" & (index + 1).ToString(CultureInfo.InvariantCulture)
            Dim source As UnivariateObservationSource = Nothing
            If Not sources.TryGetValue(index, source) Then Return label & "; physical source unavailable"
            If source.WorksheetRow > 0 Then label &= "; row=" & source.WorksheetRow.ToString(CultureInfo.InvariantCulture)
            If source.WorksheetColumn > 0 Then label &= "; column=" & source.WorksheetColumn.ToString(CultureInfo.InvariantCulture)
            If Not String.IsNullOrEmpty(source.WorksheetName) Then
                label &= "; sheet=" & source.WorksheetName
            ElseIf Not String.IsNullOrEmpty(source.WorksheetId) Then
                label &= "; sheet identity=" & source.WorksheetId
            End If
            If Not String.IsNullOrEmpty(source.WorkbookId) Then label &= "; workbook identity=" & source.WorkbookId
            Return label
        End Function
        Private Shared Function Number(value As Double) As String
            Return value.ToString("G17", CultureInfo.InvariantCulture)
        End Function
        Private Shared Function IsFinite(value As Double) As Boolean
            Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
        End Function
        Private Shared Function TryAxis(minimum As Double, maximum As Double, ByRef lower As Double, ByRef upper As Double, ByRef major As Double) As Boolean
            If Not IsFinite(minimum) OrElse Not IsFinite(maximum) OrElse minimum >= maximum Then Return False
            Dim span = maximum - minimum
            If Not IsFinite(span) OrElse span <= 0 Then Return False
            Dim padding = span * 0.05
            lower = If(IsFinite(minimum - padding) AndAlso minimum - padding < minimum, minimum - padding, minimum)
            upper = If(IsFinite(maximum + padding) AndAlso maximum + padding > maximum, maximum + padding, maximum)
            If Not IsFinite(upper - lower) Then lower = minimum : upper = maximum
            major = (upper - lower) / 5
            If major <= 0 Then major = span
            Return IsFinite(major) AndAlso major > 0 AndAlso lower < upper AndAlso lower <= minimum AndAlso upper >= maximum
        End Function
    End Class
