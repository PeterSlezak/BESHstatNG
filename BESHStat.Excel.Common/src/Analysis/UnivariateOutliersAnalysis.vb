Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core

Public NotInheritable Class UnivariateOutliersOptions
    Inherits SpreadsheetAnalysisOptions

    Public Sub New(Optional method As AssumptionOutlierMethod = AssumptionOutlierMethod.Grubbs,
                   Optional alpha As Double = 0.05R, Optional includeDescriptive As Boolean = True,
                   Optional includeBoxPlot As Boolean = True, Optional header As SpreadsheetHeaderMode = SpreadsheetHeaderMode.Auto,
                   Optional orientation As SpreadsheetGroupedOrientation = SpreadsheetGroupedOrientation.GroupsInColumns,
                   Optional categoryColumnIndex As Integer = 0, Optional valueColumnIndex As Integer = 1)
        If Not [Enum].IsDefined(GetType(AssumptionOutlierMethod), method) Then
            Throw New ArgumentOutOfRangeException(NameOf(method))
        End If
        If method <> AssumptionOutlierMethod.None AndAlso Not (alpha >= 0.001R AndAlso alpha <= 0.999R) Then
            Throw New ArgumentOutOfRangeException(NameOf(alpha), "Alpha must be between 0.001 and 0.999.")
        End If
        If Not [Enum].IsDefined(GetType(SpreadsheetHeaderMode), header) Then Throw New ArgumentOutOfRangeException(NameOf(header))
        If Not [Enum].IsDefined(GetType(SpreadsheetGroupedOrientation), orientation) Then Throw New ArgumentOutOfRangeException(NameOf(orientation))
        If orientation = SpreadsheetGroupedOrientation.LongFormat AndAlso
            (categoryColumnIndex < 0 OrElse valueColumnIndex < 0 OrElse categoryColumnIndex = valueColumnIndex) Then
            Throw New ArgumentException("Long format requires distinct category and response columns.")
        End If
        Me.Method = method
        Me.Alpha = If(method = AssumptionOutlierMethod.None, 0.05R, alpha)
        Me.IncludeDescriptive = includeDescriptive
        Me.IncludeBoxPlot = includeBoxPlot
        Me.Header = header
        Me.Orientation = orientation
        Me.CategoryColumnIndex = If(orientation = SpreadsheetGroupedOrientation.LongFormat, categoryColumnIndex, 0)
        Me.ValueColumnIndex = If(orientation = SpreadsheetGroupedOrientation.LongFormat, valueColumnIndex, 1)
    End Sub

    Public ReadOnly Property Method As AssumptionOutlierMethod
    Public ReadOnly Property Alpha As Double
    Public ReadOnly Property IncludeDescriptive As Boolean
    Public ReadOnly Property IncludeBoxPlot As Boolean
    Public ReadOnly Property Header As SpreadsheetHeaderMode
    Public ReadOnly Property Orientation As SpreadsheetGroupedOrientation
    Public ReadOnly Property CategoryColumnIndex As Integer
    Public ReadOnly Property ValueColumnIndex As Integer
End Class

Public Enum OutlierObservationStatus
    NotTested
    Unavailable
    Ordinary
    CandidateNotFlagged
    AmbiguousCandidate
    Confirmed
End Enum

Public Enum OutlierGroupDecision
    NotTested
    Unavailable
    NoRejection
    Rejected
End Enum

Public NotInheritable Class OutlierObservation
    Friend Sub New(index As Integer, value As Double, source As UnivariateObservationSource,
                   status As OutlierObservationStatus, Optional stepIndex As Integer? = Nothing,
                   Optional statistic As Double? = Nothing, Optional critical As Double? = Nothing)
        Me.ObservationIndex = index
        Me.Value = value
        Me.Source = source
        Me.Status = status
        Me.StepIndex = stepIndex
        Me.Statistic = statistic
        Me.Critical = critical
    End Sub

    Public ReadOnly Property ObservationIndex As Integer
    Public ReadOnly Property Value As Double
    Public ReadOnly Property Source As UnivariateObservationSource
    Public ReadOnly Property Status As OutlierObservationStatus
    Public ReadOnly Property StepIndex As Integer?
    Public ReadOnly Property Statistic As Double?
    Public ReadOnly Property Critical As Double?
End Class

Public NotInheritable Class OutlierGroup
    Friend Sub New(index As Integer, label As String, decision As OutlierGroupDecision, reportedRejections As Integer,
                   observations As IEnumerable(Of OutlierObservation))
        Me.GroupIndex = index
        Me.GroupId = "group-" & (index + 1).ToString(CultureInfo.InvariantCulture)
        Me.Label = label
        Me.Decision = decision
        Me.ReportedRejections = reportedRejections
        Me.Observations = Array.AsReadOnly(observations.ToArray())
        Me.ConfirmedCount = Enumerable.Count(Me.Observations, Function(value) value.Status = OutlierObservationStatus.Confirmed)
        Me.CandidateCount = Enumerable.Count(Me.Observations, Function(value) value.Status >= OutlierObservationStatus.CandidateNotFlagged)
    End Sub

    Public ReadOnly Property GroupIndex As Integer
    Public ReadOnly Property GroupId As String
    Public ReadOnly Property Label As String
    Public ReadOnly Property Decision As OutlierGroupDecision
    Public ReadOnly Property ReportedRejections As Integer
    Public ReadOnly Property ConfirmedCount As Integer
    Public ReadOnly Property CandidateCount As Integer
    Public ReadOnly Property Observations As IReadOnlyList(Of OutlierObservation)
End Class

Public NotInheritable Class UnivariateOutliersResult
    Friend Sub New(input As AssumptionReportInput, options As UnivariateOutliersOptions, report As AssumptionReportResult,
                   groups As List(Of OutlierGroup), tables As List(Of AnalysisTableArtifact),
                   plots As List(Of OutputPlotArtifact), warnings As List(Of AnalysisWarning))
        Me.Input = input
        Me.Options = options
        Me.Report = report
        Me.Groups = groups.AsReadOnly()
        Me.Tables = tables.AsReadOnly()
        Me.PlotArtifacts = plots.AsReadOnly()
        Me.Warnings = warnings.AsReadOnly()
    End Sub

    Public ReadOnly Property Input As AssumptionReportInput
    Public ReadOnly Property Options As UnivariateOutliersOptions
    Public ReadOnly Property Report As AssumptionReportResult
    Public ReadOnly Property Groups As IReadOnlyList(Of OutlierGroup)
    Public ReadOnly Property Tables As IReadOnlyList(Of AnalysisTableArtifact)
    Public ReadOnly Property PlotArtifacts As IReadOnlyList(Of OutputPlotArtifact)
    Public ReadOnly Property Warnings As IReadOnlyList(Of AnalysisWarning)
End Class

Public NotInheritable Class UnivariateOutliersApplicationService
    Private Const MaximumGrubbsPlots As Integer = 20
    Private Const MaximumGrubbsPoints As Integer = 50000
    Private Const GrubbsReferencePoints As Integer = 6

    Private Sub New()
    End Sub

    Public Shared Function Run(input As SpreadsheetRangeData, Optional options As UnivariateOutliersOptions = Nothing,
                               Optional cancellation As CancellationToken = Nothing) As UnivariateOutliersResult
        Dim selected = If(options, New UnivariateOutliersOptions())
        cancellation.ThrowIfCancellationRequested()
        Dim parsed = ConfigurableGroupedNumericParser.Parse(input, New SpreadsheetGroupedParseOptions With {
            .Header = selected.Header, .Orientation = selected.Orientation,
            .CategoryColumnIndex = selected.CategoryColumnIndex, .ValueColumnIndex = selected.ValueColumnIndex,
            .MinimumGroups = 1, .MinimumObservationsPerGroup = 1, .PreserveTypedCategoryIdentity = True})
        If Not parsed.Success Then Throw New SpreadsheetInputValidationException(parsed.Validation)
        NormalityApplicationService.VerifyEvaluatedObservations(input, parsed.Data, parsed.ObservationSources, parsed)
        Return Prepare(New AssumptionReportInput(parsed.Data.Groups, parsed.Data.GroupNames, parsed.ObservationSources),
                       selected, parsed.Validation.Issues, cancellation)
    End Function

    Public Shared Function Run(input As GroupedNumericData, Optional options As UnivariateOutliersOptions = Nothing,
                               Optional cancellation As CancellationToken = Nothing) As UnivariateOutliersResult
        If input Is Nothing Then Throw New ArgumentNullException(NameOf(input))
        Return Prepare(New AssumptionReportInput(input.Groups, input.GroupNames, SourcedGroupedNumericData.SourcesOf(input)),
                       If(options, New UnivariateOutliersOptions()), Array.Empty(Of SpreadsheetValidationIssue)(), cancellation)
    End Function

    Private Shared Function SourceMap(input As AssumptionReportInput, groups As Double()()) As Dictionary(Of (Integer, Integer), UnivariateObservationSource)
        Dim mapped As New Dictionary(Of (Integer, Integer), UnivariateObservationSource)
        Dim physical As New HashSet(Of (String, String, Integer, Integer))
        For Each source In input.Sources
            If source Is Nothing OrElse source.GroupIndex < 0 OrElse source.GroupIndex >= groups.Length OrElse
                groups(source.GroupIndex) Is Nothing OrElse source.ObservationIndex < 0 OrElse source.ObservationIndex >= groups(source.GroupIndex).Length OrElse
                source.SelectedRow < 0 OrElse source.SelectedRow > SpreadsheetRangeAddress.ExcelMaxRows OrElse
                source.SelectedColumn < 0 OrElse source.SelectedColumn > SpreadsheetRangeAddress.ExcelMaxColumns OrElse
                source.WorksheetRow < 0 OrElse source.WorksheetRow > SpreadsheetRangeAddress.ExcelMaxRows OrElse
                source.WorksheetColumn < 0 OrElse source.WorksheetColumn > SpreadsheetRangeAddress.ExcelMaxColumns Then
                Throw New ArgumentException("An outlier observation has an invalid source coordinate or identity.")
            End If
            Dim key = (source.GroupIndex, source.ObservationIndex)
            If mapped.ContainsKey(key) Then Throw New ArgumentException("An outlier observation has duplicate sources.")
            If source.WorksheetRow > 0 AndAlso source.WorksheetColumn > 0 AndAlso
                Not physical.Add((source.WorkbookId, If(source.WorksheetId.Length > 0, source.WorksheetId, source.WorksheetName),
                                 source.WorksheetRow, source.WorksheetColumn)) Then
                Throw New ArgumentException("Two outlier observations refer to the same worksheet cell.")
            End If
            mapped.Add(key, source)
        Next
        Return mapped
    End Function

    Private Shared Function Prepare(input As AssumptionReportInput, options As UnivariateOutliersOptions,
                                    parserIssues As IEnumerable(Of SpreadsheetValidationIssue),
                                    cancellation As CancellationToken) As UnivariateOutliersResult
        cancellation.ThrowIfCancellationRequested()
        Dim values = input.Groups, names = input.Names
        Dim sources = SourceMap(input, values)
        Dim reportOptions As New AssumptionReportOptions(AssumptionReportKind.Outliers, outlierMethod:=options.Method,
            descriptive:=options.IncludeDescriptive)
        Dim report = AssumptionReportPolicy.BuildPortableOutliers(input, reportOptions, cancellation, options.Alpha)
        report.ThrowIfFailed()
        Dim warnings = parserIssues.Concat(report.Validation.Issues).
            Select(Function(issue) New AnalysisWarning(issue.Code, issue.Message, issue.FieldPath)).ToList()
        Dim tables = report.Tables.Skip(If(options.Method = AssumptionOutlierMethod.None, 1, 0)).
            Select(Function(table, index) table.ToArtifact(index)).ToList()
        Dim groups As New List(Of OutlierGroup)
        Dim plots As New List(Of OutputPlotArtifact)
        Dim overPlotQuota = options.Method = AssumptionOutlierMethod.Grubbs AndAlso values.Length > MaximumGrubbsPlots
        If overPlotQuota Then
            warnings.Add(New AnalysisWarning("OUTLIERS_GRUBBS_PLOT_QUOTA", "Grubbs geometry is unavailable above 20 groups. All results and annotations are retained.", "plots"))
        End If
        For g = 0 To values.Length - 1
            cancellation.ThrowIfCancellationRequested()
            If options.Method = AssumptionOutlierMethod.Grubbs Then
                Dim detailed = report.GrubbsResults(g)
                groups.Add(ProjectGrubbs(g, names(g), values(g), sources, detailed.Result))
                If Not overPlotQuota Then
                    If detailed.Result.N > MaximumGrubbsPoints - GrubbsReferencePoints Then
                        warnings.Add(New AnalysisWarning("OUTLIERS_GRUBBS_PLOT_POINTS",
                            "Grubbs geometry exceeds the 50,000-point limit. The complete result and annotations are retained.", detailed.GroupId))
                    Else
                        Dim spec = detailed.PreparePlot()
                        plots.Add(New OutputPlotArtifact("plot-grubbs-" & detailed.GroupId, "grubbs", "Stored Grubbs result and observation geometry",
                            OutputPlotData.FromGrubbs(spec), detailed.GroupLabel, "Admitted observation order, stored extreme candidates and critical thresholds."))
                    End If
                End If
            ElseIf options.Method = AssumptionOutlierMethod.Rosner Then
                groups.Add(ProjectRosner(g, names(g), values(g), sources, report.RosnerResults(g).Result))
            Else
                Dim index = g
                groups.Add(New OutlierGroup(g, names(g), OutlierGroupDecision.NotTested, 0,
                    values(g).Select(Function(value, i) New OutlierObservation(i, value, FindSource(sources, index, i), OutlierObservationStatus.NotTested))))
            End If
        Next
        If options.IncludeBoxPlot Then AddBox(input, tables, plots, warnings, cancellation)
        tables.Add(BuildAnnotations(groups, options.Method, tables, cancellation))
        Return New UnivariateOutliersResult(input, options, report, groups, tables, plots, warnings)
    End Function

    Private Shared Function FindSource(sources As Dictionary(Of (Integer, Integer), UnivariateObservationSource),
                                       group As Integer, observation As Integer) As UnivariateObservationSource
        Dim source As UnivariateObservationSource = Nothing
        sources.TryGetValue((group, observation), source)
        Return source
    End Function

    Private Shared Function ProjectGrubbs(group As Integer, label As String, values As Double(),
                                          sources As Dictionary(Of (Integer, Integer), UnivariateObservationSource),
                                          result As GrubbsResult) As OutlierGroup
        Dim status = If(result.StatisticAvailable, OutlierObservationStatus.Ordinary, OutlierObservationStatus.Unavailable)
        Dim decision = If(Not result.StatisticAvailable, OutlierGroupDecision.Unavailable,
            If(result.Rejected, OutlierGroupDecision.Rejected, OutlierGroupDecision.NoRejection))
        Dim candidates As New HashSet(Of Integer)(result.MaximumCandidateIndices)
        Dim rows As New List(Of OutlierObservation)
        For i = 0 To values.Length - 1
            Dim source = FindSource(sources, group, i)
            If result.StatisticAvailable AndAlso candidates.Contains(i) Then
                Dim candidateStatus = If(result.SelectedIndex.HasValue AndAlso result.SelectedIndex.Value = i, OutlierObservationStatus.Confirmed,
                    If(result.Rejected, OutlierObservationStatus.AmbiguousCandidate, OutlierObservationStatus.CandidateNotFlagged))
                rows.Add(New OutlierObservation(i, values(i), source, candidateStatus, 1, result.ObservedStatistic, result.CriticalStatistic))
            Else
                rows.Add(New OutlierObservation(i, values(i), source, status))
            End If
        Next
        Return New OutlierGroup(group, label, decision, If(decision = OutlierGroupDecision.Rejected, 1, 0), rows)
    End Function

    Private Shared Function ProjectRosner(group As Integer, label As String, values As Double(),
                                          sources As Dictionary(Of (Integer, Integer), UnivariateObservationSource),
                                          result As RosnerResult) As OutlierGroup
        Dim defaultStatus = If(result.StatisticAvailable, OutlierObservationStatus.Ordinary, OutlierObservationStatus.Unavailable)
        Dim decision = If(Not result.StatisticAvailable, OutlierGroupDecision.Unavailable,
            If(result.RejectedCount > 0, OutlierGroupDecision.Rejected, OutlierGroupDecision.NoRejection))
        Dim witnesses As New Dictionary(Of Integer, RosnerRemovalStep)
        For Each stepResult In result.Steps
            For Each candidate In stepResult.CandidateIndices
                If Not witnesses.ContainsKey(candidate) Then witnesses.Add(candidate, stepResult)
            Next
            If result.IsConfirmed(stepResult.ObservationIndex) Then witnesses(stepResult.ObservationIndex) = stepResult
        Next
        Dim rows As New List(Of OutlierObservation)(values.Length)
        For i = 0 To values.Length - 1
            Dim source = FindSource(sources, group, i)
            Dim witness As RosnerRemovalStep = Nothing
            If witnesses.TryGetValue(i, witness) Then
                Dim status = If(result.IsConfirmed(i), OutlierObservationStatus.Confirmed,
                    If(result.IsAmbiguous(i), OutlierObservationStatus.AmbiguousCandidate, OutlierObservationStatus.CandidateNotFlagged))
                rows.Add(New OutlierObservation(i, values(i), source, status, witness.Iteration, witness.ObservedStatistic, witness.CriticalStatistic))
            Else
                rows.Add(New OutlierObservation(i, values(i), source, defaultStatus))
            End If
        Next
        Return New OutlierGroup(group, label, decision, result.RejectedCount, rows)
    End Function

    Private Shared Sub AddBox(input As AssumptionReportInput, tables As List(Of AnalysisTableArtifact),
                              plots As List(Of OutputPlotArtifact), warnings As List(Of AnalysisWarning), cancellation As CancellationToken)
        Try
            Dim box = AssumptionReportPolicy.PrepareDescriptiveBox(input, cancellation)
            Dim groups = box.Groups
            tables.Add(AssumptionReportPolicy.BoxSummary(input.Names,
                groups.Select(Function(g) g.Aggregate.LQuartile).ToArray(),
                groups.Select(Function(g) g.Aggregate.Median).ToArray(),
                groups.Select(Function(g) g.Aggregate.UQuartile).ToArray(),
                groups.Select(Function(g) CLng(g.Aggregate.SmallOutliers.Length)).ToArray(),
                groups.Select(Function(g) CLng(g.Aggregate.LargeOutliers.Length)).ToArray()).ToArtifact(tables.Count))
            plots.Add(New OutputPlotArtifact("plot-box", "grouped-box", "Box plot geometry",
                OutputPlotData.FromBox(box).WithSources(input.Sources), "Box plot", "Descriptive quartiles, whiskers and Tukey outliers."))
        Catch ex As Exception When TypeOf ex Is ArgumentException OrElse TypeOf ex Is ArithmeticException
            warnings.Add(New AnalysisWarning("OUTLIERS_BOX_UNAVAILABLE", "The descriptive box summary or geometry is unavailable.", "options.box"))
        End Try
    End Sub

    Private Shared Function BuildAnnotations(groups As List(Of OutlierGroup), method As AssumptionOutlierMethod,
                                              tables As List(Of AnalysisTableArtifact),
                                              cancellation As CancellationToken) As AnalysisTableArtifact
        Dim columns = {"Group ID", "Group", "Method", "Group decision", "Reported rejections", "Confirmed rows",
                       "Candidate rows", "Admitted ordinal", "Raw value", "Status", "Workbook ID", "Worksheet ID",
                       "Worksheet", "Worksheet row", "Worksheet column", "Cell", "Step", "Statistic", "Critical"}
        Dim rows = groups.Sum(Function(g) CLng(g.CandidateCount) + 1L)
        Dim occupied = tables.Sum(Function(table) CLng(table.Model.RowCount) * table.Model.ColumnCount)
        If (rows + 2L) * columns.Length + occupied > PortableOutputCodec.MaximumValues Then
            Throw New ArgumentException("The complete outlier report exceeds the existing output cell limit. No annotation rows were omitted.")
        End If
        Dim body(CInt(rows) - 1, columns.Length - 1) As Object
        Dim index As Integer = 0
        For Each group In groups
            cancellation.ThrowIfCancellationRequested()
            WriteGroup(body, index, group, method)
            body(index, 9) = "Group summary"
            index += 1
            For Each sample In group.Observations
                If sample.Status < OutlierObservationStatus.CandidateNotFlagged Then Continue For
                WriteGroup(body, index, group, method)
                body(index, 7) = sample.ObservationIndex + 1
                body(index, 8) = sample.Value
                body(index, 9) = ObservationLabel(sample.Status)
                Dim source = sample.Source
                If source IsNot Nothing Then
                    body(index, 10) = source.WorkbookId
                    body(index, 11) = source.WorksheetId
                    body(index, 12) = source.WorksheetName
                    If source.WorksheetRow > 0 Then body(index, 13) = source.WorksheetRow
                    If source.WorksheetColumn > 0 Then body(index, 14) = source.WorksheetColumn
                    If source.WorksheetRow > 0 AndAlso source.WorksheetColumn > 0 Then
                        body(index, 15) = SpreadsheetRangeAddress.ColumnLetters(source.WorksheetColumn) &
                            source.WorksheetRow.ToString(CultureInfo.InvariantCulture)
                    End If
                End If
                body(index, 16) = sample.StepIndex
                body(index, 17) = sample.Statistic
                body(index, 18) = sample.Critical
                index += 1
            Next
        Next
        Return New AssumptionTableSpecification(body, {columns}, title:="Outlier row annotations").ToArtifact(tables.Count)
    End Function

    Private Shared Sub WriteGroup(body As Object(,), row As Integer, group As OutlierGroup, method As AssumptionOutlierMethod)
        body(row, 0) = group.GroupId
        body(row, 1) = group.Label
        body(row, 2) = method.ToString()
        Select Case group.Decision
            Case OutlierGroupDecision.NotTested : body(row, 3) = "Not tested"
            Case OutlierGroupDecision.Unavailable : body(row, 3) = "Inference unavailable"
            Case OutlierGroupDecision.NoRejection : body(row, 3) = "No rejection"
            Case OutlierGroupDecision.Rejected : body(row, 3) = "Rejected"
        End Select
        body(row, 4) = group.ReportedRejections
        body(row, 5) = group.ConfirmedCount
        body(row, 6) = group.CandidateCount
    End Sub

    Private Shared Function ObservationLabel(status As OutlierObservationStatus) As String
        Select Case status
            Case OutlierObservationStatus.Confirmed : Return "Confirmed outlier"
            Case OutlierObservationStatus.AmbiguousCandidate : Return "Ambiguous candidate"
            Case Else : Return "Candidate, not flagged"
        End Select
    End Function
End Class
