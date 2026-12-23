Option Explicit On
Option Strict On

Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.survival

Public NotInheritable Class CompetingRiskGroupResult
    Friend Sub New(identity As SpreadsheetCategoryValue, label As String, curve As CompetingRiskCurve)
        Me.Identity = identity
        Me.Label = label
        Me.Curve = curve
    End Sub

    ''' <summary>Nothing denotes pooled data fitted as one risk process.</summary>
    Public ReadOnly Property Identity As SpreadsheetCategoryValue
    Public ReadOnly Property Label As String
    Public ReadOnly Property Curve As CompetingRiskCurve
End Class

''' <summary>Published to the caller only after all calculations and projection succeed.</summary>
Public NotInheritable Class CompetingRiskAnalysisResult
    Friend Sub New(input As PreparedCompetingRiskInput, groups As List(Of CompetingRiskGroupResult),
                   displayCauses As IReadOnlyList(Of Integer), output As OutputDocument, plot As CumulativeIncidencePlot)
        Me.Input = input
        Me.Groups = groups.AsReadOnly()
        Me.DisplayCauseIndices = displayCauses
        Me.Output = output
        Me.Plot = plot
    End Sub

    Public ReadOnly Property Input As PreparedCompetingRiskInput
    Public ReadOnly Property Groups As IReadOnlyList(Of CompetingRiskGroupResult)
    Public ReadOnly Property DisplayCauseIndices As IReadOnlyList(Of Integer)
    Public ReadOnly Property Output As OutputDocument
    Public ReadOnly Property Plot As CumulativeIncidencePlot
    Public ReadOnly Property Status As AnalysisDocumentStatus
        Get
            Return AnalysisDocumentStatus.Succeeded
        End Get
    End Property
    Public ReadOnly Property UncertaintyAvailable As Boolean
        Get
            Return False
        End Get
    End Property
End Class

Public NotInheritable Class CompetingRiskApplicationService
    Private Sub New()
    End Sub

    ''' <summary>Run the completed preparation. An absent display list selects all declared causes.</summary>
    Public Shared Function Run(input As PreparedCompetingRiskInput, Optional displayCodes As IEnumerable(Of SpreadsheetCellValue) = Nothing,
                               Optional cancellation As CancellationToken = Nothing) As CompetingRiskAnalysisResult
        Return RunCore(input, displayCodes, False, False, False, cancellation)
    End Function

    Public Shared Function Run(input As PreparedCompetingRiskInput, displayCodes As IEnumerable(Of SpreadsheetCellValue),
                               gray As Boolean, observedPlot As Boolean, Optional cancellation As CancellationToken = Nothing) As CompetingRiskAnalysisResult
        Return RunCore(input, displayCodes, gray, observedPlot, True, cancellation)
    End Function

    Private Shared Function RunCore(input As PreparedCompetingRiskInput, displayCodes As IEnumerable(Of SpreadsheetCellValue),
                                    gray As Boolean, observedPlot As Boolean, worksheetReport As Boolean,
                                    cancellation As CancellationToken) As CompetingRiskAnalysisResult
        cancellation.ThrowIfCancellationRequested()
        If input Is Nothing Then Throw New ArgumentNullException(NameOf(input))
        Dim displayCauses As IReadOnlyList(Of Integer)
        Try
            displayCauses = input.Options.StatusMap.DisplayIndices(displayCodes)
        Catch ex As ArgumentException
            Throw ValidationFault("display", ex.Message)
        End Try

        Dim groups As New SortedDictionary(Of String, List(Of CompetingRiskSourceRow))(StringComparer.Ordinal)
        For Each row In input.Rows
            cancellation.ThrowIfCancellationRequested()
            Dim key = If(row.Group?.Key, String.Empty)
            Dim groupRows As List(Of CompetingRiskSourceRow) = Nothing
            If Not groups.TryGetValue(key, groupRows) Then
                groupRows = New List(Of CompetingRiskSourceRow)
                groups.Add(key, groupRows)
            End If
            groupRows.Add(row)
        Next
        Dim groupIdentities = groups.Values.Select(Function(rows) rows(0).Group).ToList()
        Dim labels = If(input.Options.GroupColumn = -1, {"Pooled"}, SurvivalApplicationService.CategoryLabels(groupIdentities))
        Dim blocks As Long = 0
        For Each groupRows In groups.Values
            Dim times As New HashSet(Of Double)
            For Each row In groupRows
                cancellation.ThrowIfCancellationRequested()
                times.Add(row.Observation.Time)
            Next
            blocks += times.Count
        Next
        Dim causeCount = input.Options.StatusMap.Causes.Count
        If blocks * (6L + 3L * causeCount) > AalenJohansen.MaximumAuditValues OrElse
           Not CompetingRiskReport.Fits(input, displayCauses.Count, blocks, groupIdentities, labels, worksheetReport, gray) Then
            Throw ValidationFault("output-budget", "The complete competing-risk audit or projected tables exceed their capacity.")
        End If

        Dim results As New List(Of CompetingRiskGroupResult)(groups.Count)
        For Each groupRows In groups.Values
            cancellation.ThrowIfCancellationRequested()
            Dim observations = groupRows.Select(Function(row) row.Observation).ToArray()
            Dim curve = AalenJohansen.Estimate(observations, causeCount, cancellation)
            results.Add(New CompetingRiskGroupResult(groupIdentities(results.Count), labels(results.Count), curve))
        Next
        Dim output = CompetingRiskReport.Compose(input, results, displayCauses, CInt(blocks), cancellation)
        If gray Then output = CompetingRiskComparison.AppendTests(output, results, displayCauses, input.Options,
            "Retained Aalen–Johansen cohort", cancellation)
        Dim plot = If(observedPlot, CompetingRiskComparison.ObservedPlot(results, displayCauses, input.Options, cancellation), Nothing)
        cancellation.ThrowIfCancellationRequested()
        Return New CompetingRiskAnalysisResult(input, results, displayCauses, output, plot)
    End Function

    Private Shared Function ValidationFault(code As String, message As String) As SpreadsheetInputValidationException
        Return New SpreadsheetInputValidationException(New SpreadsheetValidationReport(
            {New SpreadsheetValidationIssue("competing-risk." & code, SpreadsheetValidationSeverity.Error, message, code)}))
    End Function
End Class
