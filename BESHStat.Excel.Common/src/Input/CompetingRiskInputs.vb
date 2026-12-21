Option Explicit On
Option Strict On

Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG.Core.survival

''' <summary>One reversible status identity and its separately supplied display label.</summary>
Public NotInheritable Class CompetingRiskStatusDefinition
    Public Sub New(code As SpreadsheetCellValue, label As String)
        Me.Code = ReadCode(code)
        If String.IsNullOrWhiteSpace(label) OrElse label.Length > 128 Then
            Throw New ArgumentException("Supply a nonblank label of at most 128 characters.", NameOf(label))
        End If
        Me.Label = label
    End Sub

    Public ReadOnly Property Code As SpreadsheetCategoryValue
    Public ReadOnly Property Label As String

    Friend Shared Function ReadCode(cell As SpreadsheetCellValue) As SpreadsheetCategoryValue
        If cell IsNot Nothing Then
            If cell.Kind = SpreadsheetCellKind.Number Then
                Dim number = cell.NumberValue
                If Math.Abs(number) <= 9007199254740991.0 AndAlso number = Math.Truncate(number) Then
                    Return New SpreadsheetCategoryValue(SpreadsheetCellValue.NumberCell(If(number = 0.0, 0.0, number)))
                End If
            ElseIf cell.Kind = SpreadsheetCellKind.Text AndAlso Not String.IsNullOrWhiteSpace(cell.TextValue) AndAlso
                    cell.TextValue.Length <= 128 Then
                Return New SpreadsheetCategoryValue(cell)
            End If
        End If
        Throw New ArgumentException("Status codes must be exact safe integers or nonblank text of at most 128 characters.")
    End Function
End Class

''' <summary>Exhaustive shared censor/cause dictionary. Display selection is independent of this map.</summary>
Public NotInheritable Class CompetingRiskStatusMap
    Private ReadOnly _indices As Dictionary(Of String, Integer)

    Public Sub New(censor As CompetingRiskStatusDefinition, causes As IEnumerable(Of CompetingRiskStatusDefinition))
        If censor Is Nothing Then Throw New ArgumentNullException(NameOf(censor))
        If causes Is Nothing Then Throw New ArgumentNullException(NameOf(causes))
        Me.Censor = censor
        Dim ordered As New List(Of CompetingRiskStatusDefinition)
        _indices = New Dictionary(Of String, Integer)(StringComparer.Ordinal) From {{censor.Code.Key, -1}}
        Dim labels As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase) From {censor.Label.Trim()}
        For Each cause In causes
            If ordered.Count >= (AalenJohansen.MaximumAuditValues - 6) \ 3 Then
                Throw New ArgumentException("The cause dictionary exceeds the Core audit width.", NameOf(causes))
            End If
            If cause Is Nothing OrElse cause.Code.Kind <> censor.Code.Kind OrElse _indices.ContainsKey(cause.Code.Key) Then
                Throw New ArgumentException("Use one status encoding and distinct censor and cause identities.", NameOf(causes))
            End If
            If Not labels.Add(cause.Label.Trim()) Then
                Throw New ArgumentException("Censor and cause display labels must be distinct.", NameOf(causes))
            End If
            _indices.Add(cause.Code.Key, ordered.Count)
            ordered.Add(cause)
        Next
        If ordered.Count = 0 Then Throw New ArgumentException("Declare at least one cause to define a cumulative incidence curve.", NameOf(causes))
        Me.Causes = ordered.AsReadOnly()
    End Sub

    Public ReadOnly Property Censor As CompetingRiskStatusDefinition
    Public ReadOnly Property Causes As IReadOnlyList(Of CompetingRiskStatusDefinition)

    Friend Function IndexOf(cell As SpreadsheetCellValue) As Integer
        Dim code = CompetingRiskStatusDefinition.ReadCode(cell)
        Dim index As Integer
        If Not _indices.TryGetValue(code.Key, index) Then Throw New ArgumentException("The status code is absent from the declared map.")
        Return index
    End Function

    Friend Function DisplayIndices(codes As IEnumerable(Of SpreadsheetCellValue)) As IReadOnlyList(Of Integer)
        If codes Is Nothing Then Return Array.AsReadOnly(Enumerable.Range(0, Causes.Count).ToArray())
        Dim selected As New List(Of Integer)
        Dim seen As New HashSet(Of Integer)
        For Each code In codes
            Dim index = IndexOf(code)
            If index < 0 OrElse Not seen.Add(index) Then
                Throw New ArgumentException("Display causes must be distinct declared event codes.", NameOf(codes))
            End If
            selected.Add(index)
        Next
        If selected.Count = 0 Then Throw New ArgumentException("Select at least one display cause.", NameOf(codes))
        Return selected.AsReadOnly()
    End Function
End Class

Public Enum CompetingRiskObservationDesign
    FirstEventRightCensored = 0
    DelayedEntry = 1
    IntervalRecords = 2
    RepeatedEvents = 3
    OtherCensoring = 4
    Weighted = 5
    Imputed = 6
    Multistate = 7
End Enum

''' <summary>Role columns are zero-based. An absent optional ID or group column is -1.</summary>
Public NotInheritable Class CompetingRiskAnalysisOptions
    Public Sub New(statusMap As CompetingRiskStatusMap, timeColumn As Integer, statusColumn As Integer,
                   Optional idColumn As Integer = -1, Optional groupColumn As Integer = -1,
                   Optional header As SpreadsheetHeaderMode = SpreadsheetHeaderMode.Required,
                   Optional missing As SpreadsheetIncompleteObservationPolicy = SpreadsheetIncompleteObservationPolicy.Skip,
                   Optional design As CompetingRiskObservationDesign = CompetingRiskObservationDesign.FirstEventRightCensored,
                   Optional timeUnit As String = "input units")
        Me.StatusMap = statusMap
        Me.TimeColumn = timeColumn
        Me.StatusColumn = statusColumn
        Me.IdColumn = idColumn
        Me.GroupColumn = groupColumn
        Me.Header = header
        Me.Missing = missing
        Me.Design = design
        Me.TimeUnit = timeUnit
    End Sub

    Public ReadOnly Property StatusMap As CompetingRiskStatusMap
    Public ReadOnly Property TimeColumn As Integer
    Public ReadOnly Property StatusColumn As Integer
    Public ReadOnly Property IdColumn As Integer
    Public ReadOnly Property GroupColumn As Integer
    Public ReadOnly Property Header As SpreadsheetHeaderMode
    Public ReadOnly Property Missing As SpreadsheetIncompleteObservationPolicy
    Public ReadOnly Property Design As CompetingRiskObservationDesign
    Public ReadOnly Property TimeUnit As String
End Class

Public NotInheritable Class CompetingRiskSourceRow
    Friend Sub New(observation As CompetingRiskObservation, id As SpreadsheetCategoryValue, group As SpreadsheetCategoryValue,
                   sources As SpreadsheetTransportCoordinate())
        Me.Observation = observation
        Me.Id = id
        Me.Group = group
        TimeSource = sources(0)
        StatusSource = sources(1)
        IdSource = sources(2)
        GroupSource = sources(3)
    End Sub

    Public ReadOnly Property Observation As CompetingRiskObservation
    Public ReadOnly Property Id As SpreadsheetCategoryValue
    Public ReadOnly Property Group As SpreadsheetCategoryValue
    Public ReadOnly Property TimeSource As SpreadsheetTransportCoordinate
    Public ReadOnly Property StatusSource As SpreadsheetTransportCoordinate
    Public ReadOnly Property IdSource As SpreadsheetTransportCoordinate
    Public ReadOnly Property GroupSource As SpreadsheetTransportCoordinate
End Class

Public NotInheritable Class CompetingRiskExcludedRow
    Friend Sub New(source As SpreadsheetTransportCoordinate, fields As List(Of SpreadsheetValidationIssue))
        Me.Source = source
        MissingFields = fields.AsReadOnly()
    End Sub

    Public ReadOnly Property Source As SpreadsheetTransportCoordinate
    Public ReadOnly Property MissingFields As IReadOnlyList(Of SpreadsheetValidationIssue)
End Class

Public NotInheritable Class PreparedCompetingRiskInput
    Inherits SpreadsheetAnalysisInput

    Friend Sub New(options As CompetingRiskAnalysisOptions, rows As List(Of CompetingRiskSourceRow),
                   excluded As List(Of CompetingRiskExcludedRow), validation As SpreadsheetValidationReport)
        Me.Options = options
        Me.Rows = rows.AsReadOnly()
        Me.ExcludedRows = excluded.AsReadOnly()
        Me.Validation = validation
    End Sub

    Public ReadOnly Property Options As CompetingRiskAnalysisOptions
    Public ReadOnly Property Rows As IReadOnlyList(Of CompetingRiskSourceRow)
    Public ReadOnly Property ExcludedRows As IReadOnlyList(Of CompetingRiskExcludedRow)
    Public ReadOnly Property Validation As SpreadsheetValidationReport
End Class
