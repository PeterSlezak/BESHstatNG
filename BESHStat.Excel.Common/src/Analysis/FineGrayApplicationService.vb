Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.survival

Public NotInheritable Class FineGrayPredictionRequest
    Friend Const MaximumHorizons As Integer = 20000

    Public Sub New(profiles As RegressionPredictionRequest, identities As IEnumerable(Of String),
                   Optional horizons As IEnumerable(Of Double) = Nothing)
        Me.New(profiles, identities, horizons, False)
    End Sub

    Friend Sub New(profiles As RegressionPredictionRequest, identities As IEnumerable(Of String),
                   horizons As IEnumerable(Of Double), allowRepeatedLabels As Boolean)
        If profiles Is Nothing OrElse identities Is Nothing Then Throw New ArgumentNullException(NameOf(profiles))
        Me.Profiles = profiles
        Dim ids = identities.Take(RegressionPredictionRequest.MaximumRows + 1).ToArray()
        If ids.Length <> profiles.Input.RowCount - 1 OrElse
           (Not allowRepeatedLabels AndAlso ids.Distinct(StringComparer.Ordinal).Count() <> ids.Length) OrElse
           ids.Any(Function(id) String.IsNullOrWhiteSpace(id) OrElse id.Length > 128) Then
            Throw New ArgumentException(If(allowRepeatedLabels, "Supply a nonblank label for each profile.",
                "Supply a distinct nonblank identity for each profile."), NameOf(identities))
        End If
        Me.Identities = Array.AsReadOnly(ids)
        If horizons Is Nothing Then Return
        Dim times = horizons.Take(MaximumHorizons + 1).ToArray()
        If times.Length = 0 OrElse times.Length > MaximumHorizons OrElse
           times.Any(Function(t) Double.IsInfinity(t) OrElse Double.IsNaN(t) OrElse t < 0) Then
            Throw New ArgumentException("Supply finite nonnegative prediction horizons within the portable row budget.", NameOf(horizons))
        End If
        Me.Horizons = Array.AsReadOnly(times)
    End Sub

    Public ReadOnly Property Profiles As RegressionPredictionRequest
    Public ReadOnly Property Identities As IReadOnlyList(Of String)
    ''' <summary>Nothing selects the complete fitted target-time grid.</summary>
    Public ReadOnly Property Horizons As IReadOnlyList(Of Double)
End Class

Public Structure FineGrayPrediction
    Friend Sub New(identity As String, worksheetRow As Integer, horizon As Double, cif As Double?, availability As String)
        Me.Identity = identity
        Me.WorksheetRow = worksheetRow
        Me.Horizon = horizon
        Me.Cif = cif
        Me.Availability = availability
    End Sub

    Public ReadOnly Property Identity As String
    Public ReadOnly Property WorksheetRow As Integer
    Public ReadOnly Property Horizon As Double
    Public ReadOnly Property Cif As Double?
    Public ReadOnly Property Availability As String
End Structure

''' <summary>A completed or refused fit with its detached source. Repeated projections reuse this fit.</summary>
Public NotInheritable Class FineGrayFittedModel
    Friend Sub New(input As PreparedFineGrayInput, fit As FineGrayFit)
        Me.Input = input
        Me.Fit = fit
    End Sub
    Public ReadOnly Property Input As PreparedFineGrayInput
    Public ReadOnly Property Fit As FineGrayFit
End Class

Public NotInheritable Class FineGrayAnalysisResult
    Friend Sub New(model As FineGrayFittedModel, predictions As IReadOnlyList(Of FineGrayPrediction), output As OutputDocument,
                   confidenceLevel As Double, plots As IReadOnlyList(Of CumulativeIncidencePlot))
        Me.Model = model
        Me.Predictions = predictions
        Me.Output = output
        Me.ConfidenceLevel = confidenceLevel
        Me.Plots = plots
    End Sub
    Public ReadOnly Property Model As FineGrayFittedModel
    Public ReadOnly Property Predictions As IReadOnlyList(Of FineGrayPrediction)
    Public ReadOnly Property Output As OutputDocument
    Public ReadOnly Property ConfidenceLevel As Double
    Public ReadOnly Property Plots As IReadOnlyList(Of CumulativeIncidencePlot)
    Public ReadOnly Property Status As AnalysisDocumentStatus
        Get
            Return If(Model.Fit.Status = FineGrayFitStatus.Completed, AnalysisDocumentStatus.Succeeded, AnalysisDocumentStatus.Failed)
        End Get
    End Property
    Public ReadOnly Property CoefficientInferenceAvailable As Boolean
        Get
            Return Model.Fit.CoefficientInferenceAvailable
        End Get
    End Property
End Class

Public NotInheritable Class FineGrayApplicationService
    Private Sub New()
    End Sub

    Public Shared Function Fit(input As PreparedFineGrayInput, Optional maximumIterations As Integer = 64,
                               Optional cancellation As CancellationToken = Nothing,
                               Optional progress As IProgressReporter = Nothing) As FineGrayFittedModel
        cancellation.ThrowIfCancellationRequested()
        If input Is Nothing Then Throw New ArgumentNullException(NameOf(input))
        Dim observations(input.Rows.Count - 1) As CompetingRiskObservation
        Dim groups(input.Rows.Count - 1) As Integer
        Dim codes As New Dictionary(Of String, Integer)(StringComparer.Ordinal)
        Dim targetTimes As New HashSet(Of Double)
        For i = 0 To input.Rows.Count - 1
            cancellation.ThrowIfCancellationRequested()
            Dim row = input.Rows(i)
            observations(i) = row.Observation
            If row.Observation.CauseIndex = input.TargetIndex Then targetTimes.Add(row.Observation.Time)
            Dim key = If(row.Group?.Key, String.Empty)
            Dim index As Integer
            If Not codes.TryGetValue(key, index) Then
                index = codes.Count
                codes.Add(key, index)
            End If
            groups(i) = index
        Next
        FineGrayReport.CheckSize(input, targetTimes.Count, Nothing, worksheetReport:=True)
        Dim computed = FineGrayModel.Fit(observations, input.Design.DesignMatrix, input.TargetIndex, groups, maximumIterations, cancellation, progress)
        cancellation.ThrowIfCancellationRequested()
        Return New FineGrayFittedModel(input, computed)
    End Function

    Public Shared Function Run(input As PreparedFineGrayInput, Optional prediction As FineGrayPredictionRequest = Nothing,
                               Optional maximumIterations As Integer = 64, Optional cancellation As CancellationToken = Nothing,
                               Optional progress As IProgressReporter = Nothing) As FineGrayAnalysisResult
        If input Is Nothing Then Throw New ArgumentNullException(NameOf(input))
        cancellation.ThrowIfCancellationRequested()
        If prediction IsNot Nothing Then FineGrayReport.CheckSize(input, input.Rows.Where(Function(row) row.Observation.CauseIndex = input.TargetIndex).
            Select(Function(row) row.Observation.Time).Distinct().Count(), prediction)
        Return Project(Fit(input, maximumIterations, cancellation, progress), prediction, cancellation, progress)
    End Function

    Public Shared Function Project(model As FineGrayFittedModel, Optional prediction As FineGrayPredictionRequest = Nothing,
                                   Optional cancellation As CancellationToken = Nothing, Optional progress As IProgressReporter = Nothing) As FineGrayAnalysisResult
        Return Project(model, prediction, 0.95, Nothing, False, False, False, cancellation, progress, worksheetReport:=False)
    End Function

    Public Shared Function Project(model As FineGrayFittedModel, prediction As FineGrayPredictionRequest, confidenceLevel As Double,
                                   comparison As FineGrayComparisonColumn, gray As Boolean, observedPlot As Boolean, predictedPlot As Boolean,
                                   Optional cancellation As CancellationToken = Nothing, Optional progress As IProgressReporter = Nothing,
                                   Optional worksheetReport As Boolean = True) As FineGrayAnalysisResult
        Return ProjectCore(model, prediction, confidenceLevel, comparison, gray, observedPlot, predictedPlot,
            False, False, cancellation, progress, worksheetReport)
    End Function

    Friend Shared Function ProjectWorksheet(model As FineGrayFittedModel, prediction As FineGrayPredictionRequest,
                                            confidenceLevel As Double, comparison As FineGrayComparisonColumn,
                                            gray As Boolean, observedCif As Boolean, predictedCif As Boolean,
                                            cancellation As CancellationToken) As OutputDocument
        Return ProjectCore(model, prediction, confidenceLevel, comparison, gray, False, False, observedCif, predictedCif,
            cancellation, Nothing, True).Output
    End Function

    Private Shared Function ProjectCore(model As FineGrayFittedModel, prediction As FineGrayPredictionRequest, confidenceLevel As Double,
                                        comparison As FineGrayComparisonColumn, gray As Boolean, observedPlot As Boolean, predictedPlot As Boolean,
                                        observedCif As Boolean, predictedCif As Boolean, cancellation As CancellationToken,
                                        progress As IProgressReporter, worksheetReport As Boolean) As FineGrayAnalysisResult
        cancellation.ThrowIfCancellationRequested()
        If model Is Nothing Then Throw New ArgumentNullException(NameOf(model))
        If Not (confidenceLevel > 0 AndAlso confidenceLevel < 1) Then Throw New ArgumentException("Enter a confidence level between 0 and 100 percent.")
        If (predictedPlot OrElse predictedCif) AndAlso prediction Is Nothing Then Throw New ArgumentException("Select the profile ID and predictor range for the Fine–Gray predicted CIF chart.")
        Dim points As New List(Of FineGrayPrediction)
        Dim profiles As New List(Of CumulativeIncidenceSeries)
        Dim plots As New List(Of CumulativeIncidencePlot)
        Dim portableProfiles As New List(Of ChartSeries)
        Dim portablePlots As New List(Of OutputPlotArtifact)
        Dim profileDiagnostic As String = ""
        Dim profileAvailability = ChartAvailability.Available
        Dim portablePointCount = 0
        Dim fit = model.Fit
        If fit.Status = FineGrayFitStatus.Completed AndAlso prediction IsNot Nothing Then
            FineGrayReport.CheckSize(model.Input, fit.Baseline.Count, prediction, worksheetReport)
            If predictedPlot AndAlso (prediction.Identities.Count > CumulativeIncidencePlot.MaximumSeries OrElse
                CLng(prediction.Identities.Count) * (2L * fit.Baseline.Count + 2) > 200000L) Then
                Throw New ArgumentException("The selected profiles and target times exceed the CIF chart budget. Select fewer profiles or run tables only.")
            End If
            progress?.Report(85, "Predicting cumulative incidence from the completed fit")
            Dim design = RegressionPredictionDesign.Prepare(model.Input.Design, prediction.Profiles, cancellation)
            Dim horizons = If(prediction.Horizons, fit.Baseline.Select(Function(row) row.Time).ToArray())
            For i = 0 To design.Expanded.GetLength(0) - 1
                Dim values(fit.Coefficients.Count - 1) As Double
                For j = 0 To values.Length - 1
                    values(j) = design.Expanded(i, j)
                Next
                If predictedPlot Then
                    Dim label = prediction.Identities(i) & " | " & model.Input.Options.FirstEvent.StatusMap.Causes(model.Input.TargetIndex).Label
                    profiles.Add(CumulativeIncidenceSeries.Create(label, fit.EndOfFollowUp.Value,
                        FitSteps(fit, values), cancellation))
                End If
                If predictedCif AndAlso profileAvailability = ChartAvailability.Available Then
                    Dim identity = prediction.Identities(i)
                    Dim label = identity & " | " & model.Input.Options.FirstEvent.StatusMap.Causes(model.Input.TargetIndex).Label
                    Try
                        Dim curve = CumulativeIncidenceSeries.CreatePortable(label, fit.EndOfFollowUp.Value, FitSteps(fit, values),
                            True, ChartDocument.MaximumPoints, cancellation)
                        portablePointCount += curve.Times.Count
                        If portablePointCount > ChartDocument.MaximumPoints Then
                            profileDiagnostic = CompetingRiskChartProjection.Capacity
                            profileAvailability = ChartAvailability.TransportUnavailable
                            portableProfiles.Clear()
                        Else
                            portableProfiles.Add(CompetingRiskChartProjection.PredictedSeries(identity, design.Source.Cell(i, 0),
                                model.Input.TargetIndex, curve, cancellation))
                        End If
                    Catch ex As ArgumentException
                        Dim capacity = CompetingRiskChartProjection.IsCurveLimit(ex)
                        profileDiagnostic = If(capacity, CompetingRiskChartProjection.Capacity, CompetingRiskChartProjection.UnavailableProfile)
                        profileAvailability = If(capacity, ChartAvailability.TransportUnavailable, ChartAvailability.ScientificUnavailable)
                        portableProfiles.Clear()
                    End Try
                End If
                For Each horizon In horizons
                    cancellation.ThrowIfCancellationRequested()
                    Dim probability As Double?
                    Try
                        probability = fit.Predict(values, horizon)
                    Catch ex As ArgumentException
                        Throw New SpreadsheetInputValidationException(RegressionPredictionDesign.Report("fine-gray.prediction.numeric", ex.Message, "prediction"))
                    End Try
                    Dim availability = If(probability.HasValue, "Available",
                        If(horizon > fit.EndOfFollowUp.Value, "Beyond observed follow-up", "Probability below numeric range"))
                    points.Add(New FineGrayPrediction(prediction.Identities(i), design.Source.Cell(i, 0).WorksheetRow, horizon, probability, availability))
                Next
            Next
        End If
        progress?.Report(95, "Projecting portable Fine–Gray tables")
        Dim output = FineGrayReport.Compose(model, points, confidenceLevel, cancellation)
        If fit.Status = FineGrayFitStatus.Completed Then
            Dim first = model.Input.Options.FirstEvent, target = {model.Input.TargetIndex}
            If gray OrElse observedPlot OrElse observedCif Then
                Dim reason As String = If(gray AndAlso comparison Is Nothing, "Select a comparison group for Gray's test.", Nothing)
                Dim identities As SpreadsheetCategoryValue() = Nothing
                If comparison IsNot Nothing Then
                    Try
                        identities = model.Input.Rows.Select(Function(row) comparison.Read(row)).ToArray()
                    Catch ex As ArgumentException
                        reason = "The fitted cohort has invalid comparison groups. Supply a typed group for every fitted row."
                    End Try
                End If
                Dim groups As New List(Of CompetingRiskGroupResult)
                If reason Is Nothing Then
                    groups = CompetingRiskComparison.GroupCurves(model.Input.Rows, identities, first.StatusMap.Causes.Count, cancellation, reason)
                End If
                If gray Then output = CompetingRiskComparison.AppendTests(output, groups, target, first,
                    "Retained Fine–Gray regression cohort", cancellation, reason)
                If observedPlot Then
                    If reason Is Nothing Then
                        plots.Add(CompetingRiskComparison.ObservedPlot(groups, target, first, cancellation))
                    Else
                        output = New OutputDocument(output.Artifacts.Append(New OutputDiagnosticArtifact(
                            "fine-gray-observed-plot-unavailable", OutputDiagnosticSeverity.Warning,
                            "fine-gray.comparison-incomplete", "Observed CIF chart omitted. " & reason, "comparison")))
                    End If
                End If
                If observedCif Then
                    Dim id = CompetingRiskChartProjection.FineGrayObservedId
                    portablePlots.Add(If(reason Is Nothing,
                        CompetingRiskChartProjection.Observed(id, groups, target, first, cancellation),
                        CompetingRiskChartProjection.Artifact(id, first.TimeUnit, Nothing, cancellation, reason, ChartAvailability.ScientificUnavailable)))
                End If
            End If
            If predictedPlot Then plots.Add(New CumulativeIncidencePlot("Fine–Gray predicted CIF by profile", first.TimeUnit, profiles))
            If predictedCif Then portablePlots.Add(CompetingRiskChartProjection.Artifact(CompetingRiskChartProjection.FineGrayPredictedId,
                first.TimeUnit, portableProfiles, cancellation, profileDiagnostic, profileAvailability))
        End If
        progress?.Report(100, If(fit.Status = FineGrayFitStatus.Completed, "Fine–Gray calculation completed", "Fine–Gray fit refused"))
        cancellation.ThrowIfCancellationRequested()
        If portablePlots.Count > 0 Then output = New OutputDocument(output.Artifacts.Concat(portablePlots))
        Return New FineGrayAnalysisResult(model, points.AsReadOnly(), output, confidenceLevel, plots.AsReadOnly())
    End Function

    Private Shared Iterator Function FitSteps(fit As FineGrayFit, profile As Double()) As IEnumerable(Of KeyValuePair(Of Double, Double))
        For Each stepRow In fit.Baseline
            Dim value = fit.Predict(profile, stepRow.Time)
            If Not value.HasValue Then Throw New ArgumentException("A profile CIF is below the numeric range at a fitted target time.")
            Yield New KeyValuePair(Of Double, Double)(stepRow.Time, value.Value)
        Next
    End Function
End Class
