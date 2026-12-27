Option Explicit On
Option Strict On

Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.survival

Friend NotInheritable Class CompetingRiskChartProjection
    Friend Const AalenJohansenId As String = "aalen-johansen-cif"
    Friend Const FineGrayObservedId As String = "fine-gray-observed-cif"
    Friend Const FineGrayPredictedId As String = "fine-gray-predicted-cif"
    Friend Const Capacity As String = "The complete CIF chart exceeds the portable transport limits. Select fewer causes, groups or profiles."
    Friend Const UnavailableProfile As String = "The complete predicted CIF is unavailable for one or more requested profiles."

    Private Sub New()
    End Sub

    Friend Shared Function Observed(id As String, groups As IReadOnlyList(Of CompetingRiskGroupResult), causes As IReadOnlyList(Of Integer),
                                    options As CompetingRiskAnalysisOptions, token As CancellationToken) As OutputPlotArtifact
        If CLng(groups.Count) * causes.Count > ChartDocument.MaximumItems Then
            Return Artifact(id, options.TimeUnit, Nothing, token, Capacity, ChartAvailability.TransportUnavailable)
        End If
        Dim curves As New List(Of ChartSeries)
        Dim count = 0
        Try
            For groupOrdinal = 0 To groups.Count - 1
                Dim group = groups(groupOrdinal)
                Dim key = If(group.Identity Is Nothing, "pooled", "group." & group.Identity.Key)
                For Each cause In causes
                    token.ThrowIfCancellationRequested()
                    Dim label = group.Label & " | " & options.StatusMap.Causes(cause).Label
                    Dim steps = group.Curve.Steps
                    Dim curve = CumulativeIncidenceSeries.CreatePortable(label, steps(steps.Count - 1).Time,
                        steps.Select(Function(stepRow) New KeyValuePair(Of Double, Double)(stepRow.Time, stepRow.Causes(cause).Probability)),
                        False, ChartDocument.MaximumPoints, token)
                    count += curve.Times.Count
                    If count > ChartDocument.MaximumPoints Then
                        Return Artifact(id, options.TimeUnit, Nothing, token, Capacity, ChartAvailability.TransportUnavailable)
                    End If
                    Dim seriesId = "group-" & Number(groupOrdinal + 1) & ".cause-" & Number(cause + 1)
                    curves.Add(Series(seriesId, key, group.Label, curve, ChartSeriesRole.Observation, token))
                Next
            Next
        Catch ex As ArgumentException When IsCurveLimit(ex)
            Return Artifact(id, options.TimeUnit, Nothing, token, Capacity, ChartAvailability.TransportUnavailable)
        End Try
        Return Artifact(id, options.TimeUnit, curves, token)
    End Function

    Friend Shared Function PredictedSeries(identity As String, source As SpreadsheetFrameCell, cause As Integer, curve As CumulativeIncidenceSeries,
                                           token As CancellationToken) As ChartSeries
        Dim row = If(source.WorksheetRow > 0, source.WorksheetRow, source.SelectedRow)
        Dim key = "profile-row-" & Number(row)
        Return Series(key & ".cause-" & Number(cause + 1), key, identity, curve, ChartSeriesRole.Fit, token)
    End Function

    Private Shared Function Series(id As String, group As String, label As String, curve As CumulativeIncidenceSeries,
                                   role As ChartSeriesRole, token As CancellationToken) As ChartSeries
        Dim detached = curve.Times.Count = 1
        Dim points = Enumerable.Range(0, curve.Times.Count).
            Select(Function(i) New ChartPoint(curve.Times(i), curve.Probabilities(i)))
        Return New ChartSeries(id, curve.Label, role, If(detached, ChartConnection.Disconnected, ChartConnection.Straight),
            If(detached, ChartMarker.Point, ChartMarker.NoMarker), points, groupKey:=group, groupLabel:=label, emphasis:=True,
            colorKey:=id, cancellation:=token)
    End Function

    Friend Shared Function Artifact(id As String, units As String, curves As IEnumerable(Of ChartSeries),
                                    token As CancellationToken, Optional diagnostic As String = "",
                                    Optional availability As ChartAvailability = ChartAvailability.Available) As OutputPlotArtifact
        Dim predicted = id = FineGrayPredictedId
        Dim title = If(predicted, "Fine–Gray predicted CIF by profile", "Observed CIF by group")
        Dim description = If(predicted, "Fine–Gray model predictions for the selected cause and profiles through observed follow-up.",
            "Observed Aalen–Johansen step curves by group and cause, through each group's observed follow-up.")
        Const Purpose As String = "Cumulative incidence"
        Dim chart As ChartDescription
        If availability = ChartAvailability.Available Then
            chart = New ChartDescription(id, id, id, title, title, Purpose, description, ChartKind.XY, availability,
                New ChartAxis(ChartScale.Linear, "Time", units, minimum:=0),
                New ChartAxis(ChartScale.Linear, "Cumulative incidence probability", minimum:=0, maximum:=1, majorUnit:=0.2),
                curves, showLegend:=True, legend:=curves.Select(Function(s) New ChartLabel(s.Id, s.Name)))
        Else
            chart = New ChartDescription(id, id, id, title, title, Purpose, description, ChartKind.XY, availability,
                Nothing, Nothing, Nothing, diagnostic:=diagnostic)
        End If
        Return New OutputPlotArtifact(id, id, Purpose, OutputPlotData.FromPreparedXY(chart, token), title, description)
    End Function

    Friend Shared Function IsCurveLimit(ex As ArgumentException) As Boolean
        Return ex.Message = "One CIF curve exceeds the chart point budget. Run tables only."
    End Function

    Private Shared Function Number(value As Integer) As String
        Return value.ToString(CultureInfo.InvariantCulture)
    End Function
End Class
