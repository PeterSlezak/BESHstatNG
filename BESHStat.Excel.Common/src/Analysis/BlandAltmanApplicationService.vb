Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.Agreement

Public NotInheritable Class BlandAltmanAnalysisOptions
    Inherits SpreadsheetAnalysisOptions

    Public Sub New(Optional mode As RepeatedBlandAltmanMode = RepeatedBlandAltmanMode.Auto,
                   Optional scale As BlandAltmanScale = BlandAltmanScale.RawDifference,
                   Optional ciMethod As AgreementCiMethod = AgreementCiMethod.Analytical, Optional alpha As Double = 0.05R,
                   Optional xAxisMode As BlandAltmanXAxisMode = BlandAltmanXAxisMode.MeanOfMethods,
                   Optional plotMode As RepeatedBlandAltmanPlotMode = RepeatedBlandAltmanPlotMode.AllObservationsAndSubjectMeans,
                   Optional useTDistribution As Boolean = True, Optional bootstrapReplicates As Integer = 2000,
                   Optional excludeSingletonSubjects As Boolean = True, Optional minSubjects As Integer = 2,
                   Optional minPairsPerSubject As Integer = 2, Optional checkProportionalBias As Boolean = True,
                   Optional allowFallbackToSimple As Boolean = True, Optional decisionLimits As BlandAgreementDecisionLimits = Nothing)
        If Not [Enum].IsDefined(GetType(RepeatedBlandAltmanMode), mode) Then Throw New ArgumentOutOfRangeException(NameOf(mode))
        If Not [Enum].IsDefined(GetType(BlandAltmanScale), scale) Then Throw New ArgumentOutOfRangeException(NameOf(scale))
        If Not [Enum].IsDefined(GetType(AgreementCiMethod), ciMethod) Then Throw New ArgumentOutOfRangeException(NameOf(ciMethod))
        If Not [Enum].IsDefined(GetType(BlandAltmanXAxisMode), xAxisMode) Then Throw New ArgumentOutOfRangeException(NameOf(xAxisMode))
        If Not [Enum].IsDefined(GetType(RepeatedBlandAltmanPlotMode), plotMode) Then Throw New ArgumentOutOfRangeException(NameOf(plotMode))
        If Not AgreementPairPreparation.Finite(alpha) OrElse alpha <= 0.0R OrElse alpha >= 1.0R Then Throw New ArgumentOutOfRangeException(NameOf(alpha))
        If IsBootstrap(ciMethod) AndAlso (bootstrapReplicates < 200 OrElse bootstrapReplicates > 10000000) Then
            Throw New ArgumentOutOfRangeException(NameOf(bootstrapReplicates))
        End If
        If minSubjects < 1 Then Throw New ArgumentOutOfRangeException(NameOf(minSubjects))
        If minPairsPerSubject < 1 Then Throw New ArgumentOutOfRangeException(NameOf(minPairsPerSubject))
        Me.Mode = mode
        Me.Scale = scale
        Me.CiMethod = ciMethod
        Me.Alpha = alpha
        Me.XAxisMode = xAxisMode
        Me.PlotMode = plotMode
        Me.UseTDistribution = useTDistribution
        Me.BootstrapReplicates = If(IsBootstrap(ciMethod), bootstrapReplicates, 2000)
        Me.ExcludeSingletonSubjects = excludeSingletonSubjects
        Me.MinSubjects = minSubjects
        Me.MinPairsPerSubject = minPairsPerSubject
        Me.CheckProportionalBias = checkProportionalBias
        Me.AllowFallbackToSimple = allowFallbackToSimple
        Me.DecisionLimits = decisionLimits
    End Sub

    Public ReadOnly Property Mode As RepeatedBlandAltmanMode
    Public ReadOnly Property Scale As BlandAltmanScale
    Public ReadOnly Property CiMethod As AgreementCiMethod
    Public ReadOnly Property Alpha As Double
    Public ReadOnly Property XAxisMode As BlandAltmanXAxisMode
    Public ReadOnly Property PlotMode As RepeatedBlandAltmanPlotMode
    Public ReadOnly Property UseTDistribution As Boolean
    Public ReadOnly Property BootstrapReplicates As Integer
    Public ReadOnly Property ExcludeSingletonSubjects As Boolean
    Public ReadOnly Property MinSubjects As Integer
    Public ReadOnly Property MinPairsPerSubject As Integer
    Public ReadOnly Property CheckProportionalBias As Boolean
    Public ReadOnly Property AllowFallbackToSimple As Boolean
    Public ReadOnly Property DecisionLimits As BlandAgreementDecisionLimits

    Friend Shared Function IsBootstrap(method As AgreementCiMethod) As Boolean
        Return method = AgreementCiMethod.BootstrapPercentile OrElse method = AgreementCiMethod.BootstrapBCa
    End Function

    Friend Function Selection() As BlandRequestSelection
        Dim parsed As New BlandAltmanOptions With {.Mode = Mode, .Scale = Scale, .CiMethod = CiMethod, .Alpha = Alpha,
            .UseTDistribution = UseTDistribution, .BootstrapReplicates = BootstrapReplicates,
            .ExcludeSingletonSubjects = ExcludeSingletonSubjects, .MinSubjects = MinSubjects, .MinPairsPerSubject = MinPairsPerSubject,
            .CheckProportionalBias = CheckProportionalBias, .AllowFallbackToSimple = AllowFallbackToSimple}
        Return New BlandRequestSelection(parsed, CInt(XAxisMode), CInt(PlotMode))
    End Function
End Class

Public NotInheritable Class BlandAltmanAnalysisResult
    Friend Sub New(fit As AgreementPreparedReport, options As BlandAltmanAnalysisOptions,
                   tables As IEnumerable(Of AnalysisTableArtifact), warnings As IEnumerable(Of AnalysisWarning), plotArtifact As OutputPlotArtifact,
                   writeBlockReason As String)
        Me.Fit = fit
        Me.Options = options
        Me.Tables = Array.AsReadOnly(tables.ToArray())
        Me.Warnings = Array.AsReadOnly(warnings.ToArray())
        Me.PlotArtifact = plotArtifact
        Me.WriteBlockReason = writeBlockReason
    End Sub

    Public ReadOnly Property Fit As AgreementPreparedReport
    Public ReadOnly Property Options As BlandAltmanAnalysisOptions
    Public ReadOnly Property Tables As IReadOnlyList(Of AnalysisTableArtifact)
    Public ReadOnly Property Warnings As IReadOnlyList(Of AnalysisWarning)
    Public ReadOnly Property PlotArtifact As OutputPlotArtifact
    Public ReadOnly Property WriteBlockReason As String
End Class

Public NotInheritable Class BlandAltmanApplicationService
    Private Const PlotKey As String = "bland-altman-limits"

    Private Sub New()
    End Sub

    Public Shared Function RunRange(input As SpreadsheetRangeData, options As BlandAltmanAnalysisOptions,
                                    cancellation As CancellationToken) As BlandAltmanAnalysisResult
        cancellation.ThrowIfCancellationRequested()
        Dim capture = SpreadsheetSelectionTransport.Capture(input)
        If Not capture.Success Then Throw New SpreadsheetInputValidationException(capture.Validation)
        Dim count = capture.Data.Data.ColumnCount
        If count < 2 OrElse count > 3 Then Throw New ArgumentException("Select the reference and test columns with an optional subject ID column.", NameOf(input))
        Dim selected = If(options, New BlandAltmanAnalysisOptions())
        Dim pairs = AgreementPairPreparation.PrepareBlandAltman(capture.Data,
            New AgreementPairRoles(0, 1, If(count = 3, CType(2, Integer?), Nothing)), SpreadsheetHeaderMode.None,
            UnexpectedNumericCellPolicy.Warn, selected.Mode, cancellation)
        If Not pairs.Success Then Throw New SpreadsheetInputValidationException(pairs.Validation)
        Return Run(pairs.Data, selected, cancellation)
    End Function

    Public Shared Function Run(input As PreparedAgreementPairs, options As BlandAltmanAnalysisOptions,
                               cancellation As CancellationToken) As BlandAltmanAnalysisResult
        Dim selected = If(options, New BlandAltmanAnalysisOptions())
        ValidateDesign(input, selected, cancellation)
        Dim fit As AgreementPreparedReport
        Try
            fit = AgreementExecution.BlandAltman(input, selected.Selection(), cancellation:=cancellation, decisionLimits:=selected.DecisionLimits)
        Catch ex As InvalidOperationException
            Throw New ArgumentException("The selected Bland–Altman analysis could not be completed. " & ex.Message &
                " Review the scale, subject IDs, repeated design, or interval options.", NameOf(input), ex)
        End Try
        If fit.Intervals.Any(Function(interval) Not interval.Estimate.HasValue) Then
            Throw New ArgumentException("A bias or agreement limit is outside the supported numeric range. Verify the input values and analysis scale.", NameOf(input))
        End If

        Dim warnings = AgreementOfficeProjection.Warnings(fit)
        Dim repeated = fit.UsedRepeatedModel.GetValueOrDefault()
        Dim limitsUnavailable = fit.Intervals.Skip(1).Any(Function(interval) Not interval.IntervalAvailable)
        Dim intervalNote As String = Nothing
        If repeated AndAlso limitsUnavailable Then
            intervalNote = If(selected.CiMethod = AgreementCiMethod.Analytical,
                "Analytical uncertainty for the within-subject limits is unavailable. An estimable whole-subject resampling interval can assess it.",
                "Within-subject limit uncertainty is unavailable. Every applicable whole-subject omission must estimate the limit for jackknife inference or BCa acceleration.")
            warnings.Add(New AnalysisWarning("agreement.bland-altman.limit-interval-unavailable", intervalNote))
        End If
        Dim writeBlock As String = Nothing
        If selected.DecisionLimits IsNot Nothing AndAlso fit.Intervals.Any(Function(interval) Not interval.IntervalAvailable) Then
            writeBlock = "The requested decision-limit assessment needs confidence intervals that this result cannot estimate. Remove the decision limits or select an estimable interval and rerun before writing."
            warnings.Add(New AnalysisWarning("agreement.bland-altman.decision-unavailable", writeBlock))
        End If
        If fit.Notes.StartsWith("Automatic mode", StringComparison.Ordinal) OrElse
           fit.Notes.IndexOf("no subject ID range was supplied", StringComparison.OrdinalIgnoreCase) >= 0 Then
            warnings.Add(New AnalysisWarning("agreement.bland-altman.simple-without-ids", "Automatic mode used ordinary Bland–Altman because no subject ID range was supplied."))
        ElseIf fit.Notes.IndexOf("ordinary Bland", StringComparison.OrdinalIgnoreCase) >= 0 AndAlso selected.Mode <> RepeatedBlandAltmanMode.SimplePairs Then
            warnings.Add(New AnalysisWarning("agreement.bland-altman.fallback", "The repeated-measures design did not meet the requirements. The ordinary model was used."))
        End If
        If selected.CheckProportionalBias AndAlso repeated Then warnings.Add(New AnalysisWarning("agreement.bland-altman.trend-descriptive",
            "The repeated-design trend is descriptive. Independent-observation trend inference is unavailable."))
        Dim tables = PrepareTables(fit, selected, repeated, intervalNote)
        Dim plot = PreparePlot(fit, selected, warnings, intervalNote)
        Return New BlandAltmanAnalysisResult(fit, selected, tables, warnings, plot, writeBlock)
    End Function

    Public Shared Sub ValidateDesign(input As PreparedAgreementPairs, options As BlandAltmanAnalysisOptions,
                                     Optional cancellation As CancellationToken = Nothing)
        cancellation.ThrowIfCancellationRequested()
        If options Is Nothing Then Throw New ArgumentNullException(NameOf(options))
        If input Is Nothing OrElse Not input.IsNumeric Then Throw New ArgumentException("Select numeric measurement pairs.", NameOf(input))
        If input.Pairs.Count < 3 Then Throw New ArgumentException("At least three complete pairs are required.", NameOf(input))
        If input.Roles IsNot Nothing AndAlso input.Roles.ReferenceSdColumn.HasValue Then
            Throw New ArgumentException("Bland–Altman uses measurement pairs with an optional subject ID column.", NameOf(input))
        End If
        Dim coreOptions = options.Selection().CreateOptions()
        If (input.Roles IsNot Nothing AndAlso input.Roles.KeyColumn.HasValue) OrElse input.Pairs.Any(Function(pair) pair.Key IsNot Nothing) Then
            coreOptions.SubjectIds = input.Pairs.Select(Function(pair) pair.Key?.Value).ToArray()
        End If
        If options.Mode = RepeatedBlandAltmanMode.RepeatedBySubject AndAlso coreOptions.SubjectIds Is Nothing Then
            Throw New ArgumentException("Select a subject ID column for explicit repeated mode. Choose Automatic or Simple for observations without subject IDs.", NameOf(input))
        End If
        Dim reference = input.Pairs.Select(Function(pair) CDbl(pair.Reference.Value)).ToArray()
        Dim test = input.Pairs.Select(Function(pair) CDbl(pair.Test.Value)).ToArray()
        Dim validation = PairedOptionPolicy.ValidateBland(coreOptions, reference, test)
        If validation.HasErrors Then
            Dim issues = validation.Issues.Select(Function(issue) SourceIssue(issue, input))
            Throw New SpreadsheetInputValidationException(New SpreadsheetValidationReport(issues))
        End If
        cancellation.ThrowIfCancellationRequested()
    End Sub

    Private Shared Function SourceIssue(issue As SpreadsheetValidationIssue, input As PreparedAgreementPairs) As SpreadsheetValidationIssue
        If issue.SelectedRow <= 0 OrElse issue.SelectedRow > input.Pairs.Count Then Return issue
        Dim origin = input.Pairs(issue.SelectedRow - 1).Reference.Origin
        If origin Is Nothing Then Return issue
        Return New SpreadsheetValidationIssue(issue.Code, issue.Severity, issue.Message, issue.FieldPath,
            origin.SelectedRow, origin.SelectedColumn, origin.WorksheetRow, origin.WorksheetColumn)
    End Function

    Private Shared Function PrepareTables(fit As AgreementPreparedReport, options As BlandAltmanAnalysisOptions,
                                          repeated As Boolean, intervalNote As String) As IReadOnlyList(Of AnalysisTableArtifact)
        Dim tables As New List(Of AnalysisTableArtifact)
        Dim summary = AgreementOfficeProjection.WithoutNonfinite(fit.Tables(0)).Model
        For row = 0 To summary.RowCount - 1
            If String.Equals(TryCast(summary.Values(row, 0), String), "Complete finite pairs", StringComparison.Ordinal) Then
                summary.Values(row, 1) = fit.AnalyzedPairs.Count
            End If
        Next
        tables.Add(New AnalysisTableArtifact(0, summary))

        Dim body(6, 6) As Object
        body(0, 0) = If(repeated, "Bland–Altman within-subject limits of agreement", "Bland–Altman agreement")
        AgreementOfficeProjection.IntervalHeaders(body, "Statistic")
        Dim meanings = {"Average signed difference (test relative to reference).",
            If(repeated, "Lower within-subject limit of agreement.", "Lower limit of agreement."),
            If(repeated, "Upper within-subject limit of agreement.", "Upper limit of agreement.")}
        For index = 0 To fit.Intervals.Count - 1
            Dim interval = fit.Intervals(index)
            AgreementOfficeProjection.IntervalRow(body, index + 2, interval.Name, interval, meanings(index))
            If index > 0 AndAlso Not interval.IntervalAvailable AndAlso intervalNote IsNot Nothing Then body(index + 2, 6) = intervalNote
        Next
        body(5, 0) = "SD of differences"
        body(5, 1) = AgreementInterval.Finite(fit.Metrics.Single(Function(metric) metric.Name = "SD of differences").Value)
        body(5, 5) = If(repeated, "Pooled within-subject SD.", "Sample SD of differences.")
        body(6, 0) = "Repeatability coefficient"
        body(6, 1) = AgreementInterval.Finite(fit.Metrics.Single(Function(metric) metric.Name = "Repeatability coefficient").Value)
        body(6, 5) = "Half-width of the agreement limits (1.96 × SD)."
        tables.Add(New AnalysisTableArtifact(1, New ResultTableOutputModel(body, headerTopRows:=1, headerLeftColumns:=1, titleRows:=1)))

        For Each table In fit.Tables.Skip(2)
            Dim model = AgreementOfficeProjection.WithoutNonfinite(table).Model
            Dim title = TryCast(model.Values(0, 0), String)
            If title = "Proportional bias (descriptive)" Then
                Dim trendBody As Object(,) = {{"Proportional bias (descriptive)", Nothing},
                    {"Slope", If(fit.BlandTrend.HasValue, CType(fit.BlandTrend.Value.Slope, Double?), Nothing)},
                    {"Inference", "Unavailable for this repeated design."}}
                model = New ResultTableOutputModel(trendBody, headerLeftColumns:=1, titleRows:=1)
            ElseIf title = "Proportional Bias Check" Then
                WithholdDegenerateTrendProbability(model)
            End If
            tables.Add(New AnalysisTableArtifact(tables.Count, model))
        Next
        If fit.Plot.Availability = AgreementPlotAvailability.Available Then
            If options.CheckProportionalBias AndAlso fit.BlandTrend.HasValue Then
                Dim trend = fit.BlandTrend.Value
                Dim anchor As Object(,) = {{"Proportional-bias line", Nothing},
                    {"Anchor horizontal coordinate", trend.MeanX}, {"Fitted difference at anchor", trend.MeanY}, {"Slope", trend.Slope}}
                tables.Add(New AnalysisTableArtifact(tables.Count,
                    New ResultTableOutputModel(anchor, headerLeftColumns:=1, titleRows:=1)))
            End If
            tables.Add(PlottedObservations(tables.Count, fit))
        End If
        Return tables.AsReadOnly()
    End Function

    Private Shared Sub WithholdDegenerateTrendProbability(model As ResultTableOutputModel)
        Dim cells = model.Values
        For row = 1 To model.RowCount - 1
            If TryCast(cells(row, 0), String) <> "t statistic" OrElse cells(row, 1) IsNot Nothing Then Continue For
            For probabilityRow = row + 1 To model.RowCount - 1
                If TryCast(cells(probabilityRow, 0), String) <> "Two-sided p-value" Then Continue For
                cells(probabilityRow, 1) = Nothing
                cells(probabilityRow, 2) = "Unavailable because the trend t statistic is not finite."
                Return
            Next
        Next
    End Sub

    Private Shared Function PlottedObservations(index As Integer, fit As AgreementPreparedReport) As AnalysisTableArtifact
        Dim observations = fit.Plot.Series.Where(Function(series) series.Contributors IsNot Nothing).ToArray()
        Dim body(observations.Sum(Function(series) series.XValues.Count) + 1, 3) As Object
        body(0, 0) = "Plotted observations"
        body(1, 0) = "Level"
        body(1, 1) = "Source"
        body(1, 2) = "Horizontal coordinate"
        body(1, 3) = "Difference"
        Dim row = 2
        For Each series In observations
            Dim level = If(series.Role = AgreementPlotSeriesRole.SubjectMeans, "Subject mean", "Observed pair")
            For point = 0 To series.XValues.Count - 1
                body(row, 0) = level
                body(row, 1) = AgreementOfficeProjection.ObservationLabel(fit.PairInput, series.Contributors(point))
                body(row, 2) = series.XValues(point)
                body(row, 3) = series.YValues(point)
                row += 1
            Next
        Next
        Return New AnalysisTableArtifact(index, New ResultTableOutputModel(body, headerTopRows:=1, headerLeftColumns:=2, titleRows:=1))
    End Function

    Private Shared Function PreparePlot(fit As AgreementPreparedReport, options As BlandAltmanAnalysisOptions,
                                       warnings As ICollection(Of AnalysisWarning), intervalNote As String) As OutputPlotArtifact
        If fit.Plot.Availability <> AgreementPlotAvailability.Available Then Return Nothing
        Dim series As New List(Of StatisticalPlotSeries)
        For Each item In fit.Plot.Series
            Select Case item.Role
                Case AgreementPlotSeriesRole.Observations
                    series.Add(AgreementOfficeProjection.CapturedSeries(fit.PairInput, item, &H646464))
                Case AgreementPlotSeriesRole.SubjectMeans
                    series.Add(AgreementOfficeProjection.CapturedSeries(fit.PairInput, item, &H0072B2))
                Case AgreementPlotSeriesRole.Bias
                    series.Add(AgreementOfficeProjection.CapturedSeries(fit.PairInput, item, &HD55E00))
                Case Else
                    series.Add(AgreementOfficeProjection.CapturedSeries(fit.PairInput, item, &H0072B2, True))
            End Select
        Next
        Dim domain = fit.Plot.Series.First(Function(item) item.Role = AgreementPlotSeriesRole.Bias).XValues.ToArray()
        Dim description = fit.Plot.Title & ". Horizontal axis: " & fit.Plot.XLabel &
            ". Vertical axis: " & fit.Plot.YLabel & ". Solid orange marks bias and dashed blue lines mark the agreement limits."
        If fit.Plot.Series.Any(Function(item) item.Role = AgreementPlotSeriesRole.Observations) Then description &= " Gray points are observed pairs."
        If fit.Plot.Series.Any(Function(item) item.Role = AgreementPlotSeriesRole.SubjectMeans) Then description &= " Blue points are subject means."
        For Each interval In fit.Intervals.Where(Function(item) item.IntervalAvailable AndAlso item.Lower.Value <= item.Upper.Value)
            series.Add(Horizontal(interval.Name & " CI lower", domain, interval.Lower.Value, &H929292))
            series.Add(Horizontal(interval.Name & " CI upper", domain, interval.Upper.Value, &H929292))
        Next
        If fit.Intervals.Any(Function(item) item.IntervalAvailable AndAlso item.Lower.Value <= item.Upper.Value) Then
            description &= " Dashed gray lines mark available confidence bounds."
        End If
        If fit.UsedRepeatedModel.GetValueOrDefault() Then description &= " The limits describe within-subject agreement."
        If intervalNote IsNot Nothing Then description &= " Confidence bounds for the within-subject limits are unavailable."
        If options.CheckProportionalBias AndAlso fit.BlandTrend.HasValue Then
            Dim trend = fit.BlandTrend.Value
            Dim y = domain.Select(Function(x) trend.MeanY + trend.Slope * (x - trend.MeanX)).ToArray()
            If y.All(AddressOf AgreementPairPreparation.Finite) Then
                series.Add(New StatisticalPlotSeries("Proportional-bias trend", domain, y, False, True, color:=&H009E73))
                description &= " The green line shows the proportional-bias trend."
            End If
        End If
        If options.DecisionLimits IsNot Nothing Then
            series.Add(Horizontal("Lower decision limit", domain, options.DecisionLimits.Lower, &H7A4782))
            series.Add(Horizontal("Upper decision limit", domain, options.DecisionLimits.Upper, &H7A4782))
            description &= " Purple lines mark the user-supplied decision limits."
        End If
        Return AgreementOfficeProjection.Plot(fit, PlotKey, "Bland–Altman agreement", series, warnings, description)
    End Function

    Private Shared Function Horizontal(name As String, domain As Double(), value As Double, color As Integer) As StatisticalPlotSeries
        Return New StatisticalPlotSeries(name, domain, {value, value}, False, True, color:=color, dashed:=True)
    End Function
End Class
