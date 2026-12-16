Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.Agreement

Public Enum DemingIntervalMethod
    Jackknife
    AnalyticalClosedForm
    AnalyticalLinnet
    BootstrapPercentile
    BootstrapBCa
End Enum

Public NotInheritable Class DemingAnalysisOptions
    Inherits SpreadsheetAnalysisOptions

    Public Sub New(Optional varianceModel As DemingVarianceModel = DemingVarianceModel.ConstantLambda,
                   Optional interval As DemingIntervalMethod = DemingIntervalMethod.Jackknife,
                   Optional fitIntercept As Boolean = True, Optional alpha As Double = 0.05R,
                   Optional lambda As Double = 1.0R, Optional cvX As Double = 0.05R, Optional cvY As Double = 0.05R,
                   Optional bootstrapReplicates As Integer = 2000)
        If Not [Enum].IsDefined(GetType(DemingVarianceModel), varianceModel) Then Throw New ArgumentOutOfRangeException(NameOf(varianceModel))
        If Not [Enum].IsDefined(GetType(DemingIntervalMethod), interval) Then Throw New ArgumentOutOfRangeException(NameOf(interval))
        If Not AgreementPairPreparation.Finite(alpha) OrElse alpha <= 0.0R OrElse alpha >= 1.0R Then Throw New ArgumentOutOfRangeException(NameOf(alpha))
        If IsAnalytical(interval) AndAlso (varianceModel <> DemingVarianceModel.ConstantLambda OrElse Not fitIntercept) Then
            Throw New ArgumentException("Analytical intervals require a constant error ratio and an estimated intercept.", NameOf(interval))
        End If
        If varianceModel = DemingVarianceModel.ConstantLambda AndAlso Not Positive(lambda) Then Throw New ArgumentOutOfRangeException(NameOf(lambda))
        If varianceModel = DemingVarianceModel.ConstantCV AndAlso (Not Positive(cvX) OrElse Not Positive(cvY)) Then
            Throw New ArgumentException("Both coefficients of variation must be finite and positive.")
        End If
        If IsBootstrap(interval) AndAlso (bootstrapReplicates < 200 OrElse bootstrapReplicates > 1000000) Then
            Throw New ArgumentOutOfRangeException(NameOf(bootstrapReplicates), "Deming bootstrap requires 200 to 1,000,000 requested attempts.")
        End If
        Me.VarianceModel = varianceModel
        Me.Interval = interval
        Me.FitIntercept = fitIntercept
        Me.Alpha = alpha
        Me.Lambda = If(varianceModel = DemingVarianceModel.ConstantLambda, lambda, 1.0R)
        Me.CvX = If(varianceModel = DemingVarianceModel.ConstantCV, cvX, Double.NaN)
        Me.CvY = If(varianceModel = DemingVarianceModel.ConstantCV, cvY, Double.NaN)
        Me.BootstrapReplicates = If(IsBootstrap(interval), bootstrapReplicates, 2000)
    End Sub

    Public ReadOnly Property VarianceModel As DemingVarianceModel
    Public ReadOnly Property Interval As DemingIntervalMethod
    Public ReadOnly Property FitIntercept As Boolean
    Public ReadOnly Property Alpha As Double
    Public ReadOnly Property Lambda As Double
    Public ReadOnly Property CvX As Double
    Public ReadOnly Property CvY As Double
    Public ReadOnly Property BootstrapReplicates As Integer

    Friend Shared Function IsAnalytical(interval As DemingIntervalMethod) As Boolean
        Return interval = DemingIntervalMethod.AnalyticalClosedForm OrElse interval = DemingIntervalMethod.AnalyticalLinnet
    End Function

    Friend Shared Function IsBootstrap(interval As DemingIntervalMethod) As Boolean
        Return interval = DemingIntervalMethod.BootstrapPercentile OrElse interval = DemingIntervalMethod.BootstrapBCa
    End Function

    Private Shared Function Positive(value As Double) As Boolean
        Return AgreementPairPreparation.Finite(value) AndAlso value > 0.0R
    End Function

    Friend Function Selection() As DemingRequestSelection
        Dim parsed As New DemingOptions With {.VarianceModel = VarianceModel, .FitIntercept = FitIntercept, .Alpha = Alpha,
            .Lambda = Lambda, .CVx = CvX, .CVy = CvY, .BootstrapReplicates = BootstrapReplicates}
        Return New DemingRequestSelection(parsed, Interval = DemingIntervalMethod.BootstrapPercentile,
            Interval = DemingIntervalMethod.BootstrapBCa, Interval = DemingIntervalMethod.AnalyticalClosedForm,
            Interval = DemingIntervalMethod.AnalyticalLinnet)
    End Function
End Class

Public NotInheritable Class DemingAnalysisResult
    Friend Sub New(fit As AgreementPreparedReport, options As DemingAnalysisOptions,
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
    Public ReadOnly Property Options As DemingAnalysisOptions
    Public ReadOnly Property Tables As IReadOnlyList(Of AnalysisTableArtifact)
    Public ReadOnly Property Warnings As IReadOnlyList(Of AnalysisWarning)
    Public ReadOnly Property PlotArtifact As OutputPlotArtifact
    Public ReadOnly Property WriteBlockReason As String
End Class

Public NotInheritable Class DemingApplicationService
    Private Const PlotKey As String = "deming-fit"

    Private Sub New()
    End Sub

    Public Shared Function RunRange(input As SpreadsheetRangeData, options As DemingAnalysisOptions,
                                    cancellation As CancellationToken) As DemingAnalysisResult
        cancellation.ThrowIfCancellationRequested()
        Dim selected = If(options, New DemingAnalysisOptions())
        Dim capture = SpreadsheetSelectionTransport.Capture(input)
        If Not capture.Success Then Throw New SpreadsheetInputValidationException(capture.Validation)
        Dim pointwise = selected.VarianceModel = DemingVarianceModel.KnownPointwiseSD
        If capture.Data.Data.ColumnCount <> If(pointwise, 4, 2) Then
            Throw New ArgumentException(If(pointwise,
                "Select reference, test, reference SD and test SD columns in that order.",
                "Select the reference and test columns."), NameOf(input))
        End If
        Dim roles As New AgreementPairRoles(0, 1, referenceSdColumn:=If(pointwise, CType(2, Integer?), Nothing),
            testSdColumn:=If(pointwise, CType(3, Integer?), Nothing))
        Dim pairs = AgreementPairPreparation.PrepareNumeric(capture.Data, roles, SpreadsheetHeaderMode.None,
            SpreadsheetIncompleteObservationPolicy.Skip, UnexpectedNumericCellPolicy.Warn, cancellation:=cancellation)
        If Not pairs.Success Then Throw New SpreadsheetInputValidationException(pairs.Validation)
        Return Run(pairs.Data, selected, cancellation)
    End Function

    Public Shared Function Run(input As PreparedAgreementPairs, options As DemingAnalysisOptions,
                               cancellation As CancellationToken) As DemingAnalysisResult
        Dim selected = If(options, New DemingAnalysisOptions())
        ValidateDesign(input, selected, cancellation)
        Dim fit As AgreementPreparedReport
        Try
            fit = AgreementExecution.Deming(input, selected.Selection(), cancellation:=cancellation)
        Catch ex As InvalidOperationException
            Throw New ArgumentException("The selected regression or confidence interval could not be completed. " &
                ex.Message & " Check the spread and uncertainty of the captured pairs or choose another supported interval method.", NameOf(input), ex)
        End Try
        Dim slope = fit.Intervals.Single(Function(interval) interval.Name = "Slope")
        Dim intercept = fit.Intervals.Single(Function(interval) interval.Name = "Intercept")
        If Not slope.Estimate.HasValue OrElse Not intercept.Estimate.HasValue Then
            Throw New ArgumentException("The fitted coefficients are outside the supported numeric range. Check the spread and units.", NameOf(input))
        End If
        Dim uncertaintyHold = fit.IntervalUnavailableReason
        If DemingAnalysisOptions.IsBootstrap(selected.Interval) AndAlso
           (Not slope.IntervalAvailable OrElse (selected.FitIntercept AndAlso Not intercept.IntervalAvailable)) AndAlso
           String.IsNullOrWhiteSpace(uncertaintyHold) Then
            uncertaintyHold = "The selected bootstrap did not produce the requested coefficient intervals. Review the resampling diagnostics or choose another interval method."
        End If

        Dim warnings = AgreementOfficeProjection.Warnings(fit)
        If uncertaintyHold IsNot Nothing Then warnings.Add(New AnalysisWarning("agreement.deming.uncertainty-unavailable", uncertaintyHold))
        Dim tables = fit.Tables.Select(AddressOf AgreementOfficeProjection.WithoutNonfinite).ToList()
        Dim body(3, 6) As Object
        body(0, 0) = fit.Settings.Estimator
        AgreementOfficeProjection.IntervalHeaders(body, "Coefficient")
        AgreementOfficeProjection.IntervalRow(body, 2, slope.Name, slope, "Proportional differences")
        AgreementOfficeProjection.IntervalRow(body, 3, intercept.Name, intercept, "Systematic differences", Not selected.FitIntercept)
        If uncertaintyHold IsNot Nothing Then
            If Not slope.IntervalAvailable Then body(2, 6) = uncertaintyHold
            If selected.FitIntercept AndAlso Not intercept.IntervalAvailable Then body(3, 6) = uncertaintyHold
        End If
        tables(1) = New AnalysisTableArtifact(1, New ResultTableOutputModel(body, headerTopRows:=1, headerLeftColumns:=1, titleRows:=1))
        Dim plot As OutputPlotArtifact = Nothing
        If fit.Plot.Availability = AgreementPlotAvailability.Available Then
            Dim series = fit.Plot.Series
            tables.Add(FittedValues(tables.Count, input, series(0), intercept.Estimate.Value, slope.Estimate.Value))
            plot = AgreementOfficeProjection.Plot(fit, PlotKey, "Deming regression",
                {AgreementOfficeProjection.CapturedSeries(input, series(0), &H646464),
                 AgreementOfficeProjection.CapturedSeries(input, series(1), &HFF0000),
                 AgreementOfficeProjection.CapturedSeries(input, series(2), &H0000FF, True)}, warnings)
        End If
        Return New DemingAnalysisResult(fit, selected, tables, warnings, plot,
            If(DemingAnalysisOptions.IsBootstrap(selected.Interval), uncertaintyHold, Nothing))
    End Function

    Private Shared Function FittedValues(index As Integer, input As PreparedAgreementPairs, observed As AgreementPlotPayloadSeries,
                                         intercept As Double, slope As Double) As AnalysisTableArtifact
        Dim body(observed.XValues.Count + 1, 4) As Object
        body(0, 0) = "Fitted values and residuals"
        body(1, 0) = "Source"
        body(1, 1) = "Reference"
        body(1, 2) = "Test"
        body(1, 3) = "Fitted test"
        body(1, 4) = "Vertical residual"
        For point = 0 To observed.XValues.Count - 1
            Dim x = observed.XValues(point), y = observed.YValues(point)
            Dim fitted = intercept + slope * x
            body(point + 2, 0) = AgreementOfficeProjection.ObservationLabel(input, observed.Contributors(point))
            body(point + 2, 1) = x
            body(point + 2, 2) = y
            body(point + 2, 3) = AgreementInterval.Finite(fitted)
            body(point + 2, 4) = AgreementInterval.Finite(y - fitted)
        Next
        Return New AnalysisTableArtifact(index, New ResultTableOutputModel(body, headerTopRows:=1, headerLeftColumns:=1, titleRows:=1))
    End Function

    Public Shared Sub ValidateDesign(input As PreparedAgreementPairs, options As DemingAnalysisOptions,
                                     Optional cancellation As CancellationToken = Nothing)
        cancellation.ThrowIfCancellationRequested()
        If options Is Nothing Then Throw New ArgumentNullException(NameOf(options))
        If input Is Nothing OrElse Not input.IsNumeric Then Throw New ArgumentException("Select numeric measurement pairs.", NameOf(input))
        Dim roles = input.Roles
        Dim pointwise = options.VarianceModel = DemingVarianceModel.KnownPointwiseSD
        If (roles IsNot Nothing AndAlso roles.KeyColumn.HasValue) OrElse
           pointwise <> (roles IsNot Nothing AndAlso roles.ReferenceSdColumn.HasValue AndAlso roles.TestSdColumn.HasValue) Then
            Throw New ArgumentException("The captured roles do not match the selected uncertainty model.", NameOf(input))
        End If
        If input.Pairs.Count < 3 Then Throw New ArgumentException("At least three complete pairs are required for coefficient intervals.", NameOf(input))
    End Sub
End Class
