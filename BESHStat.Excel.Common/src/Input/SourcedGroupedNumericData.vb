Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Linq

''' <summary>Additive admitted-input contract. Existing GroupedNumericData and the
''' original legacy parser retain their exact authored source and public ABI.</summary>
Public NotInheritable Class SourcedGroupedNumericData
    Inherits GroupedNumericData
    Public Sub New(names As String(), groups As Double()(), sources As IEnumerable(Of UnivariateObservationSource))
        Me.New(names, groups, sources, Nothing)
    End Sub
    Public Sub New(names As String(), groups As Double()(), sources As IEnumerable(Of UnivariateObservationSource),
                   groupKeys As IEnumerable(Of String))
        MyBase.New(If(names Is Nothing, Nothing, DirectCast(names.Clone(), String())), AssumptionReportInput.CopyGroups(groups))
        Me.Sources = Array.AsReadOnly(If(sources, Array.Empty(Of UnivariateObservationSource)()).ToArray())
        Dim keys = If(groupKeys, Array.Empty(Of String)()).ToArray()
        If keys.Length <> 0 AndAlso (keys.Length <> GroupNames.Length OrElse keys.Any(Function(key) String.IsNullOrEmpty(key)) OrElse
            keys.Distinct(StringComparer.Ordinal).Count() <> keys.Length) Then
            Throw New ArgumentException("Expected a distinct key for each admitted group.", NameOf(groupKeys))
        End If
        Me.GroupKeys = Array.AsReadOnly(keys)
    End Sub
    Public ReadOnly Property Sources As IReadOnlyList(Of UnivariateObservationSource)
    ''' <summary>Canonical keys from typed long-format admission in admitted order, when available.</summary>
    Public ReadOnly Property GroupKeys As IReadOnlyList(Of String)
    Public Shared Function SourcesOf(input As GroupedNumericData) As IReadOnlyList(Of UnivariateObservationSource)
        Dim sourced = TryCast(input, SourcedGroupedNumericData)
        Return If(sourced Is Nothing, Array.Empty(Of UnivariateObservationSource)(), sourced.Sources)
    End Function
    ''' <summary>The unchanged legacy parser remains admission authority. Existing
    ''' configurable parsing supplies provenance only after exact agreement of names,
    ''' counts and all IEEE observation bits. No second interpretation is substituted.</summary>
    Public Shared Function FromLegacyRange(input As SpreadsheetRangeData) As SourcedGroupedNumericData
        Dim admitted = GroupedNumericRangeParser.Parse(input)
        Dim mapped = GroupedNumericRangeParser.ParseWithDiagnostics(input, SpreadsheetGroupedParseOptions.LegacyWideHeaders())
        If Not mapped.Success OrElse Not admitted.GroupNames.SequenceEqual(mapped.Data.GroupNames) OrElse Not admitted.GroupCounts.SequenceEqual(mapped.Data.GroupCounts) Then
            Throw New ArgumentException("Grouped provenance does not match legacy admitted groups.")
        End If
        For g = 0 To admitted.Groups.Length - 1
            If Not admitted.Groups(g).Select(Function(v) BitConverter.DoubleToInt64Bits(v)).SequenceEqual(mapped.Data.Groups(g).Select(Function(v) BitConverter.DoubleToInt64Bits(v))) Then
                Throw New ArgumentException("Grouped provenance does not match legacy admitted observation bits.")
            End If
        Next
        Return New SourcedGroupedNumericData(admitted.GroupNames, admitted.Groups, mapped.ObservationSources)
    End Function
End Class
