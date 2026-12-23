Option Explicit On
Option Strict On

Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.survival

Public NotInheritable Class CumulativeIncidencePlot
    Public Const MaximumSeries As Integer = 255

    Public Sub New(title As String, timeUnit As String, series As IEnumerable(Of CumulativeIncidenceSeries))
        Dim curves = series.Take(MaximumSeries + 1).ToArray()
        If curves.Length = 0 OrElse curves.Length > MaximumSeries Then
            Throw New ArgumentException("The selected causes and groups exceed the CIF chart series budget. Select fewer causes or groups.")
        End If
        If curves.Sum(Function(curve) CLng(curve.Times.Count)) > 200000L Then
            Throw New ArgumentException("The selected CIF curves exceed the chart point budget. Select fewer causes or groups, or run tables only.")
        End If
        If curves.Any(Function(curve) curve.Label.Length + Enumerable.Count(curve.Label, Function(ch) ch = """"c) > 250) Then
            Throw New ArgumentException("A CIF legend label is too long for the native chart. Shorten the group, profile or cause label.")
        End If
        Me.Title = title
        Me.TimeUnit = timeUnit
        Me.Series = Array.AsReadOnly(curves)
    End Sub

    Public ReadOnly Property Title As String
    Public ReadOnly Property TimeUnit As String
    Public ReadOnly Property Series As IReadOnlyList(Of CumulativeIncidenceSeries)
End Class

''' <summary>One captured group column, in its original physical row coordinates.</summary>
Public NotInheritable Class FineGrayComparisonColumn
    Private ReadOnly source As SpreadsheetRangeData
    Private ReadOnly column As Integer

    Public Sub New(source As SpreadsheetRangeData, column As Integer)
        If source Is Nothing Then Throw New ArgumentNullException(NameOf(source))
        If column < 0 OrElse column >= source.ColumnCount Then Throw New ArgumentOutOfRangeException(NameOf(column))
        Me.source = source
        Me.column = column
    End Sub

    Friend Function Read(row As CompetingRiskSourceRow) As SpreadsheetCategoryValue
        Dim position = row.TimeSource
        If Not String.Equals(If(source.WorkbookId, ""), position.WorkbookId, StringComparison.Ordinal) OrElse
           Not String.Equals(If(source.WorksheetId, ""), position.WorksheetId, StringComparison.Ordinal) OrElse
           Not String.Equals(If(source.WorkbookName, ""), position.WorkbookName, StringComparison.OrdinalIgnoreCase) OrElse
           Not String.Equals(If(source.WorksheetName, ""), position.WorksheetName, StringComparison.OrdinalIgnoreCase) Then
            Throw New ArgumentException("The comparison group must come from the training worksheet.")
        End If
        Dim offset = If(source.StartRow > 0, row.TimeSource.WorksheetRow - source.StartRow, row.TimeSource.SelectedRow - 1)
        If offset < 0 OrElse offset >= source.RowCount Then Return Nothing
        Dim cell = source.Rows(offset)(column)
        If cell Is Nothing OrElse cell.Kind = SpreadsheetCellKind.Blank OrElse
           (cell.Kind = SpreadsheetCellKind.Text AndAlso String.IsNullOrWhiteSpace(cell.TextValue)) Then Return Nothing
        Return New SpreadsheetCategoryValue(cell)
    End Function
End Class

Friend NotInheritable Class CompetingRiskComparison
    Private Sub New()
    End Sub

    Friend Shared Function ObservedPlot(groups As IEnumerable(Of CompetingRiskGroupResult), causes As IReadOnlyList(Of Integer),
                                        options As CompetingRiskAnalysisOptions, token As CancellationToken) As CumulativeIncidencePlot
        Dim series As New List(Of CumulativeIncidenceSeries)
        For Each group In groups
            For Each cause In causes
                If series.Count >= CumulativeIncidencePlot.MaximumSeries Then Throw New ArgumentException("Select fewer groups or causes for the chart.")
                Dim causeLabel = options.StatusMap.Causes(cause).Label
                Dim label = group.Label & " | " & causeLabel
                Dim steps = group.Curve.Steps
                series.Add(CumulativeIncidenceSeries.Create(label, steps(steps.Count - 1).Time,
                    steps.Select(Function(stepRow) New KeyValuePair(Of Double, Double)(stepRow.Time, stepRow.Causes(cause).Probability)), token))
            Next
        Next
        Return New CumulativeIncidencePlot("Observed CIF by group", options.TimeUnit, series)
    End Function

    Friend Shared Function GroupCurves(rows As IReadOnlyList(Of CompetingRiskSourceRow), identities As IReadOnlyList(Of SpreadsheetCategoryValue),
                                       causeCount As Integer, token As CancellationToken, ByRef reason As String) As List(Of CompetingRiskGroupResult)
        Dim result As New List(Of CompetingRiskGroupResult)
        If identities IsNot Nothing AndAlso identities.Any(Function(identity) identity Is Nothing) Then
            reason = "The fitted cohort has missing comparison groups. Supply a group for every fitted row."
            Return result
        End If
        Dim partitions = Enumerable.Range(0, rows.Count).
            GroupBy(Function(i) If(identities Is Nothing, String.Empty, identities(i).Key), StringComparer.Ordinal).
            OrderBy(Function(partition) partition.Key, StringComparer.Ordinal).ToArray()
        If partitions.Length > GrayTest.MaximumGroups Then
            reason = "Select a comparison column with at most " & GrayTest.MaximumGroups.ToString() & " observed groups."
            Return result
        End If
        Dim levels = partitions.Select(Function(partition) If(identities Is Nothing, Nothing, identities(partition.First()))).ToList()
        Dim labels = If(identities Is Nothing, {"Pooled"}, SurvivalApplicationService.CategoryLabels(levels))
        Dim auditCells = CLng(partitions.Sum(Function(partition) partition.Select(Function(i) rows(i).Observation.Time).Distinct().Count())) *
            (6L + 3L * causeCount)
        If auditCells > AalenJohansen.MaximumAuditValues Then
            reason = "The cohort and cause dictionary exceed the observed CIF audit budget."
            Return result
        End If
        For i = 0 To partitions.Length - 1
            token.ThrowIfCancellationRequested()
            result.Add(New CompetingRiskGroupResult(levels(i), labels(i), AalenJohansen.Estimate(
                partitions(i).Select(Function(row) rows(row).Observation).ToArray(), causeCount, token)))
        Next
        Return result
    End Function

    Friend Shared Function AppendTests(document As OutputDocument, groups As IReadOnlyList(Of CompetingRiskGroupResult),
                                       causes As IReadOnlyList(Of Integer), options As CompetingRiskAnalysisOptions, cohort As String,
                                       token As CancellationToken, Optional unavailable As String = Nothing) As OutputDocument
        Dim artifacts = document.Artifacts.ToList()
        Dim tests(causes.Count, 5) As Object
        Fill(tests, 0, "Cause", "Cohort", "Chi-square", "df", "Unadjusted p", "Availability")
        Dim observations = groups.SelectMany(Function(group) group.Curve.Observations).ToArray()
        Dim groupCodes = groups.SelectMany(Function(group, i) Enumerable.Repeat(i, group.Curve.Observations.Count)).ToArray()
        Dim rows As New List(Of Object()) From {New Object() {"Cause", "Comparison group", "Typed identity", "Subjects", "Target events", "Competing events", "Censored"}}
        Dim remaining = GrayTest.MaximumWork
        Dim blockCost = CLng(observations.Select(Function(row) row.Time).Distinct().Count()) * groups.Count * groups.Count * groups.Count
        For i = 0 To causes.Count - 1
            token.ThrowIfCancellationRequested()
            Dim cause = causes(i)
            Dim label = options.StatusMap.Causes(cause).Label
            Dim evaluation As GrayTestResult = Nothing
            Dim reason = unavailable
            If reason Is Nothing Then
                If remaining >= blockCost Then
                    remaining -= blockCost
                    evaluation = GrayTest.Compare(observations, groupCodes, cause, token)
                    reason = evaluation.Reason
                Else
                    reason = "The selected tests exceed the Gray comparison work budget. Select fewer causes or groups."
                End If
            End If
            Fill(tests, i + 1, label, cohort, evaluation?.Statistic, evaluation?.DegreesOfFreedom, evaluation?.PValue, reason)
            For Each group In groups
                Dim members = group.Curve.Observations
                rows.Add(New Object() {label, group.Label, group.Identity?.Key, members.Count,
                         Enumerable.Count(members, Function(row) row.CauseIndex = cause),
                         Enumerable.Count(members, Function(row) row.CauseIndex >= 0 AndAlso row.CauseIndex <> cause),
                         Enumerable.Count(members, Function(row) row.CauseIndex < 0)})
            Next
        Next
        Dim probabilities As New List(Of ResultTableCellAddress)
        For row = 1 To tests.GetUpperBound(0)
            If tests(row, 4) IsNot Nothing Then probabilities.Add(New ResultTableCellAddress(row, 5))
        Next
        artifacts.Add(New OutputTableArtifact("competing-risk-gray-tests",
            New ResultTableOutputModel(tests, headerTopRows:=1, pvalueCells:=probabilities), GrayTest.Method))
        If rows.Count > 1 Then
            Dim counts(rows.Count - 1, 6) As Object
            For i = 0 To rows.Count - 1
                Fill(counts, i, rows(i))
            Next
            artifacts.Add(New OutputTableArtifact("competing-risk-gray-groups", New ResultTableOutputModel(counts, headerTopRows:=1),
                "Observed comparison groups and counts"))
        End If
        Return New OutputDocument(artifacts)
    End Function

    Private Shared Sub Fill(values As Object(,), row As Integer, ParamArray cells As Object())
        For col = 0 To cells.Length - 1
            values(row, col) = cells(col)
        Next
    End Sub
End Class
