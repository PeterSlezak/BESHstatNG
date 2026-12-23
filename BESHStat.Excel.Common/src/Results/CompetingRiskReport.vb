Option Explicit On
Option Strict On

Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core

Friend NotInheritable Class CompetingRiskReport
    Private Const MethodName As String = "Aalen–Johansen cumulative incidence"
    Private Const AuditColumns As Integer = 7
    Private Const SummaryCells As Integer = 16
    Private Const LegendColumns As Integer = 5
    Private Const GroupColumns As Integer = 6
    Private Const ExclusionColumns As Integer = 3

    Private Sub New()
    End Sub

    Friend Shared Function Fits(input As PreparedCompetingRiskInput, displayCount As Integer, blocks As Long,
                               identities As List(Of SpreadsheetCategoryValue), labels As String(), worksheetReport As Boolean, gray As Boolean) As Boolean
        Dim width = AuditColumns + 3L * displayCount
        Dim statuses = input.Options.StatusMap.Causes.Count + 1L
        Dim cells = (blocks + 1) * width + (statuses + 1) * LegendColumns + (labels.Length + 1L) * GroupColumns + SummaryCells
        If input.ExcludedRows.Count > 0 Then cells += (input.ExcludedRows.Count + 1L) * ExclusionColumns
        If gray Then cells += (displayCount + 1L) * 6L + (CLng(displayCount) * labels.Length + 1L) * 7L
        Dim stagedCells = If(worksheetReport, OfficeOutputPlanAdapter.MaximumPreparedCells, PortableOutputCodec.MaximumValues)
        If (Not worksheetReport AndAlso (blocks + 1) * width > PortableOutputCodec.MaximumValues) OrElse
           cells > stagedCells OrElse width > New OutputLayoutOptions().MaxColumns Then Return False

        ' Wire cells have a fixed envelope and encode semantic text as UTF-16LE base64.
        ' Bound the variable fields too, even when a large number of long labels is supplied.
        Dim statusMap = input.Options.StatusMap
        Dim textLength = 2000L + width * 32L + input.ExcludedRows.Count * 32L + input.Options.TimeUnit.Length
        For Each status In statusMap.Causes.Prepend(statusMap.Censor)
            textLength += status.Label.Length + If(status.Code.TextValue?.Length, 0)
        Next
        For i = 0 To labels.Length - 1
            textLength += labels(i).Length + If(identities(i)?.Key.Length, 0)
        Next
        Return 50L * cells + 6L * textLength <= If(worksheetReport, 2L, 1L) * PortableOutputCodec.MaximumCharacters
    End Function

    Friend Shared Function Compose(input As PreparedCompetingRiskInput, groups As List(Of CompetingRiskGroupResult),
                                   displayCauses As IReadOnlyList(Of Integer), blocks As Integer,
                                   cancellation As CancellationToken) As OutputDocument
        Dim summary(7, 1) As Object
        Row(summary, 0, "Measure", "Value")
        Row(summary, 1, "Selected data rows", input.Rows.Count + input.ExcludedRows.Count)
        Row(summary, 2, "Retained subjects", input.Rows.Count)
        Row(summary, 3, "Excluded rows", input.ExcludedRows.Count)
        Row(summary, 4, "Time unit", input.Options.TimeUnit)
        Row(summary, 5, "Uncertainty", "Unsupported (point estimates only)")
        Row(summary, 6, "Initial state before any observed time has survival 1 and all incidences 0.")
        Row(summary, 7, "At a tied time, failures and censors share the risk set before any removals.")
        Dim statusMap = input.Options.StatusMap
        Dim statusTotals(statusMap.Causes.Count) As Integer
        For Each sourceRow In input.Rows
            cancellation.ThrowIfCancellationRequested()
            statusTotals(sourceRow.Observation.CauseIndex + 1) += 1
        Next
        Dim legend(statusTotals.Length, LegendColumns - 1) As Object
        Row(legend, 0, "Status index (0 = censor)", "Source code", "Label", "Display position", "Observed subjects")
        Row(legend, 1, 0, CodeValue(statusMap.Censor.Code), statusMap.Censor.Label, Nothing, statusTotals(0))
        Dim displayOrder As New Dictionary(Of Integer, Integer)
        For i = 0 To displayCauses.Count - 1
            displayOrder.Add(displayCauses(i), i + 1)
        Next
        For i = 0 To statusMap.Causes.Count - 1
            cancellation.ThrowIfCancellationRequested()
            Dim cause = statusMap.Causes(i), position As Integer
            Dim display As Object = If(displayOrder.TryGetValue(i, position), CObj(position), Nothing)
            Row(legend, i + 2, i + 1, CodeValue(cause.Code), cause.Label, display, statusTotals(i + 1))
        Next

        Dim groupTable(groups.Count, GroupColumns - 1) As Object
        Row(groupTable, 0, "Group index", "Group", "Typed group key", "Subjects", "Failures", "Censors")
        Dim audit(blocks, AuditColumns + 3 * displayCauses.Count - 1) As Object
        Row(audit, 0, "Group index", "Time", "At risk", "Failures", "Censors", "Survival before", "Survival after")
        For i = 0 To displayCauses.Count - 1
            Dim column = AuditColumns + 3 * i
            Dim name = "Cause " & (displayCauses(i) + 1).ToString(CultureInfo.InvariantCulture)
            audit(0, column) = name & " failures"
            audit(0, column + 1) = name & " increment"
            audit(0, column + 2) = name & " incidence"
        Next
        Dim tableRow = 1
        For i = 0 To groups.Count - 1
            Dim group = groups(i), groupEvents = 0, groupCensors = 0
            For Each point In group.Curve.Steps
                cancellation.ThrowIfCancellationRequested()
                Row(audit, tableRow, i + 1, point.Time, point.AtRisk, point.Events, point.Censors, point.SurvivalBefore, point.SurvivalAfter)
                For j = 0 To displayCauses.Count - 1
                    Dim cause = point.Causes(displayCauses(j)), column = AuditColumns + 3 * j
                    audit(tableRow, column) = cause.Events
                    audit(tableRow, column + 1) = cause.Increment
                    audit(tableRow, column + 2) = cause.Probability
                Next
                groupEvents += point.Events
                groupCensors += point.Censors
                tableRow += 1
            Next
            Row(groupTable, i + 1, i + 1, group.Label, group.Identity?.Key, group.Curve.Observations.Count, groupEvents, groupCensors)
        Next

        Dim artifacts As New List(Of OutputArtifact) From {
            Table("competing-risk-summary", MethodName, summary, footerRows:=2),
            Table("competing-risk-statuses", "Censor and cause codes", legend),
            Table("competing-risk-groups", "Samples by group", groupTable),
            Table("competing-risk-incidence", "Risk sets and right-continuous probabilities", audit)}
        If input.ExcludedRows.Count > 0 Then
            Dim exclusions(input.ExcludedRows.Count, ExclusionColumns - 1) As Object
            Row(exclusions, 0, "Worksheet row", "Selected time row", "Missing roles")
            For i = 0 To input.ExcludedRows.Count - 1
                cancellation.ThrowIfCancellationRequested()
                Dim excluded = input.ExcludedRows(i)
                Row(exclusions, i + 1, excluded.Source.WorksheetRow, excluded.Source.SelectedRow,
                    String.Join(", ", excluded.MissingFields.Select(Function(field) field.FieldPath)))
            Next
            artifacts.Add(Table("competing-risk-exclusions", "Rows excluded for missing input", exclusions))
            artifacts.Add(New OutputDiagnosticArtifact("competing-risk-excluded-warning", OutputDiagnosticSeverity.Warning,
                "competing-risk.rows-excluded", "Rows with blank selected roles were excluded. See the exclusions table.", "input"))
        End If
        Return New OutputDocument(artifacts)
    End Function

    Private Shared Function Table(id As String, caption As String, values As Object(,), Optional footerRows As Integer = 0) As OutputTableArtifact
        Return New OutputTableArtifact(id, New ResultTableOutputModel(values, headerTopRows:=1, headerLeftColumns:=1, footerRows:=footerRows), caption)
    End Function

    Private Shared Sub Row(matrix As Object(,), index As Integer, ParamArray values As Object())
        For column = 0 To values.Length - 1
            matrix(index, column) = values(column)
        Next
    End Sub

    Private Shared Function CodeValue(code As SpreadsheetCategoryValue) As Object
        Return If(code.Kind = SpreadsheetCellKind.Number, CObj(code.NumberValue), code.TextValue)
    End Function
End Class
