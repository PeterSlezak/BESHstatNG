Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.Agreement
Imports BESHStatNG.Core.AppInfrastructure

Public NotInheritable Class LinAnalysisOptions
    Inherits SpreadsheetAnalysisOptions

    Public Sub New(Optional ciMethod As AgreementCiMethod = AgreementCiMethod.Analytical,
                   Optional alpha As Double = 0.05, Optional nullConcordance As Double = 0.0,
                   Optional bootstrapReplicates As Integer = 2000)
        If ciMethod <> AgreementCiMethod.Analytical AndAlso Not UsesBootstrap(ciMethod) Then
            Throw New ArgumentException("Select analytical, percentile bootstrap or BCa.", NameOf(ciMethod))
        End If
        If Not AgreementPairPreparation.Finite(alpha) OrElse alpha <= 0.0 OrElse alpha >= 1.0 Then Throw New ArgumentOutOfRangeException(NameOf(alpha))
        If Not AgreementPairPreparation.Finite(nullConcordance) OrElse nullConcordance <= -1.0 OrElse nullConcordance >= 1.0 Then
            Throw New ArgumentOutOfRangeException(NameOf(nullConcordance))
        End If
        If UsesBootstrap(ciMethod) AndAlso (bootstrapReplicates < 200 OrElse bootstrapReplicates > 10000000) Then
            Throw New ArgumentOutOfRangeException(NameOf(bootstrapReplicates), "Select 200 to 10,000,000 bootstrap replicates.")
        End If
        Me.CiMethod = ciMethod
        Me.Alpha = alpha
        Me.NullConcordance = nullConcordance
        Me.BootstrapReplicates = If(UsesBootstrap(ciMethod), bootstrapReplicates, 2000)
    End Sub

    Public ReadOnly Property CiMethod As AgreementCiMethod
    Public ReadOnly Property Alpha As Double
    Public ReadOnly Property NullConcordance As Double
    Public ReadOnly Property BootstrapReplicates As Integer

    Friend Shared Function UsesBootstrap(method As AgreementCiMethod) As Boolean
        Return method = AgreementCiMethod.BootstrapPercentile OrElse method = AgreementCiMethod.BootstrapBCa
    End Function

    Friend Function Selection() As LinRequestSelection
        Return New LinRequestSelection(New LinConcordanceOptions With {.Alpha = Alpha, .NullConcordance = NullConcordance,
            .BootstrapReplicates = BootstrapReplicates}, CiMethod = AgreementCiMethod.Analytical,
            CiMethod = AgreementCiMethod.BootstrapPercentile, CiMethod = AgreementCiMethod.BootstrapBCa)
    End Function
End Class

Public NotInheritable Class LinAnalysisResult
    Friend Sub New(fit As AgreementPreparedReport, options As LinAnalysisOptions, tables As IEnumerable(Of AnalysisTableArtifact),
                   warnings As IEnumerable(Of AnalysisWarning), plot As OutputPlotArtifact, writeBlockReason As String)
        Me.Fit = fit
        Me.Options = options
        Me.Tables = Array.AsReadOnly(tables.ToArray())
        Me.Warnings = Array.AsReadOnly(warnings.ToArray())
        Me.PlotArtifact = plot
        Me.WriteBlockReason = writeBlockReason
    End Sub

    Public ReadOnly Property Fit As AgreementPreparedReport
    Public ReadOnly Property Options As LinAnalysisOptions
    Public ReadOnly Property Tables As IReadOnlyList(Of AnalysisTableArtifact)
    Public ReadOnly Property Warnings As IReadOnlyList(Of AnalysisWarning)
    Public ReadOnly Property PlotArtifact As OutputPlotArtifact
    Public ReadOnly Property WriteBlockReason As String
End Class

Public NotInheritable Class LinApplicationService
    Friend Const PlotKey As String = "lin-concordance"

    Private Sub New()
    End Sub

    Public Shared Function RunRange(input As SpreadsheetRangeData, options As LinAnalysisOptions,
                                    cancellation As CancellationToken) As LinAnalysisResult
        cancellation.ThrowIfCancellationRequested()
        Dim capture = SpreadsheetSelectionTransport.Capture(input)
        If Not capture.Success Then Throw New SpreadsheetInputValidationException(capture.Validation)
        If capture.Data.Data.ColumnCount <> 2 Then Throw New ArgumentException("Select two aligned measurement columns.", NameOf(input))
        Dim pairs = AgreementPairPreparation.PrepareNumeric(capture.Data, New AgreementPairRoles(0, 1),
            SpreadsheetHeaderMode.None, SpreadsheetIncompleteObservationPolicy.Skip, UnexpectedNumericCellPolicy.Warn,
            cancellation:=cancellation)
        If Not pairs.Success Then Throw New SpreadsheetInputValidationException(pairs.Validation)
        Return Run(pairs.Data, options, cancellation)
    End Function

    Public Shared Sub ValidateDesign(input As PreparedAgreementPairs, cancellation As CancellationToken)
        cancellation.ThrowIfCancellationRequested()
        If input Is Nothing OrElse Not input.IsNumeric OrElse input.Pairs.Count < 3 Then
            Throw New ArgumentException("Select at least three complete numeric measurement pairs.", NameOf(input))
        End If
        If input.Roles IsNot Nothing AndAlso (input.Roles.KeyColumn.HasValue OrElse input.Roles.ReferenceSdColumn.HasValue) Then
            Throw New ArgumentException("Select only the reference and test measurements.", NameOf(input))
        End If
        ValidateSpread(input.Pairs.Select(Function(pair) CDbl(pair.Reference.Value)))
        ValidateSpread(input.Pairs.Select(Function(pair) CDbl(pair.Test.Value)))
    End Sub

    Private Shared Sub ValidateSpread(values As IEnumerable(Of Double))
        If values.Min() = values.Max() Then Throw New ArgumentException("Lin concordance requires variation in both measurement columns.")
    End Sub

    Public Shared Function Run(input As PreparedAgreementPairs, options As LinAnalysisOptions,
                               cancellation As CancellationToken) As LinAnalysisResult
        Dim selected = If(options, New LinAnalysisOptions())
        ValidateDesign(input, cancellation)
        Dim fit As AgreementPreparedReport
        Try
            fit = AgreementExecution.LinConcordance(input, selected.Selection(), progress:=New CancellationProgress(cancellation),
                cancellation:=cancellation)
        Catch ex As InvalidOperationException
            Throw New ArgumentException("Lin concordance could not complete the requested analysis. " & ex.Message, NameOf(input), ex)
        End Try
        Dim warnings = AgreementOfficeProjection.Warnings(fit)
        If fit.IntervalUnavailableReason IsNot Nothing Then
            warnings.Add(New AnalysisWarning("agreement.lin-concordance.interval-unavailable", fit.IntervalUnavailableReason))
        End If
        Dim tables = PrepareTables(fit, selected)
        Dim plot = PreparePlot(fit, warnings)
        Return New LinAnalysisResult(fit, selected, tables, warnings, plot, Nothing)
    End Function

    Private Shared Function PrepareTables(fit As AgreementPreparedReport, options As LinAnalysisOptions) As List(Of AnalysisTableArtifact)
        Dim result = fit.Tables.Select(AddressOf AgreementOfficeProjection.WithoutNonfinite).ToList()
        Dim summary As Object(,) = {{"Lin Concordance Correlation Coefficient", Nothing},
            {"Reference method", fit.PairInput.ReferenceName}, {"Test method", fit.PairInput.TestName},
            {"Number of valid data pairs", fit.PairInput.Pairs.Count}, {"Excluded pairs", fit.PairInput.Records.Count - fit.PairInput.Pairs.Count},
            {"Requested interval", options.CiMethod.ToString()}, {"Alpha", options.Alpha},
            {"Effective bootstrap seed", fit.Settings.EffectiveBootstrapSeed}}
        result(0) = New AnalysisTableArtifact(0, New ResultTableOutputModel(summary, headerLeftColumns:=1, titleRows:=1))
        Dim estimates(4, 6) As Object
        estimates(0, 0) = "Concordance Summary"
        AgreementOfficeProjection.IntervalHeaders(estimates, "Statistic")
        AgreementOfficeProjection.IntervalRow(estimates, 2, "Lin CCC", fit.Intervals(0), "Agreement in both precision and accuracy.")
        estimates(2, 4) = fit.Intervals(0).StandardError
        estimates(2, 6) = If(fit.IntervalUnavailableReason, estimates(2, 6))
        estimates(3, 0) = "Pearson r"
        estimates(3, 1) = AgreementInterval.Finite(fit.Metrics.Single(Function(metric) metric.Name = "Pearson correlation").Value)
        estimates(4, 0) = "Bias-correction factor"
        estimates(4, 1) = AgreementInterval.Finite(fit.Metrics.Single(Function(metric) metric.Name = "Bias correction factor").Value)
        result(1) = New AnalysisTableArtifact(1, New ResultTableOutputModel(estimates, headerTopRows:=1, headerLeftColumns:=1, titleRows:=1))
        Dim nativeHypothesis = result(3).Model.Values
        Dim probability = nativeHypothesis(2, 2)
        Dim hypothesis As Object(,) = {{"Approximate Hypothesis Test", Nothing, Nothing},
            {"Null concordance", "z statistic", "Two-sided p-value"}, {options.NullConcordance, nativeHypothesis(2, 1), probability}}
        result(3) = New AnalysisTableArtifact(3, New ResultTableOutputModel(hypothesis, headerTopRows:=1, titleRows:=1,
            pvalueColumns:=If(probability Is Nothing, Nothing, {3})))
        If fit.Plot.Availability = AgreementPlotAvailability.Available Then
            Dim observed = fit.Plot.Series(0)
            Dim points(observed.XValues.Count + 1, 2) As Object
            points(0, 0) = "Plotted measurement pairs"
            points(1, 0) = "Source"
            points(1, 1) = "Reference"
            points(1, 2) = "Test"
            For i = 0 To observed.XValues.Count - 1
                points(i + 2, 0) = AgreementOfficeProjection.ObservationLabel(fit.PairInput, observed.Contributors(i))
                points(i + 2, 1) = observed.XValues(i)
                points(i + 2, 2) = observed.YValues(i)
            Next
            result.Add(New AnalysisTableArtifact(result.Count, New ResultTableOutputModel(points, headerTopRows:=1, headerLeftColumns:=1, titleRows:=1)))
        End If
        Return result
    End Function

    Private Shared Function PreparePlot(fit As AgreementPreparedReport, warnings As List(Of AnalysisWarning)) As OutputPlotArtifact
        If fit.Plot.Availability <> AgreementPlotAvailability.Available Then Return Nothing
        Dim data = fit.Plot
        Try
            Dim axis = ChartAxisScalingCore.Compute(data.CommonMinimum.Value, data.CommonMaximum.Value)
            Dim low = Math.Min(axis.Min, data.CommonMinimum.Value)
            Dim high = Math.Max(axis.Max, data.CommonMaximum.Value)
            Dim majorUnit = axis.Scale
            If Not AgreementPairPreparation.Finite(low) OrElse Not AgreementPairPreparation.Finite(high) OrElse
                Not AgreementPairPreparation.Finite(majorUnit) OrElse majorUnit <= 0.0R Then
                low = data.CommonMinimum.Value
                high = data.CommonMaximum.Value
                Dim scale = Math.Max(Math.Abs(low), Math.Abs(high))
                majorUnit = Math.Max(Double.Epsilon, ((high / scale - low / scale) / 5.0R) * scale)
            End If
            Dim plot As New StatisticalPlotSpec(PlotKey, data.Title, data.XLabel, data.YLabel, low, high, majorUnit,
                low, high, majorUnit, False, {AgreementOfficeProjection.CapturedSeries(fit.PairInput, data.Series(0), &H646464),
                AgreementOfficeProjection.CapturedSeries(fit.PairInput, data.Series(1), &H0072B2, True)})
            Return New OutputPlotArtifact("plot-" & PlotKey, PlotKey, "Lin concordance plot",
                OutputPlotData.FromAgreementPlot(plot), data.Title, data.AccessibleDescription)
        Catch ex As ArgumentException
            warnings.Add(New AnalysisWarning("agreement.plot-unavailable", "The shared plot axes are outside supported limits."))
            Return Nothing
        End Try
    End Function

    Friend NotInheritable Class CancellationProgress
        Implements IProgressReporter

        Private ReadOnly token As CancellationToken
        Friend Sub New(token As CancellationToken)
            Me.token = token
        End Sub
        Public Sub Report(percent As Integer, Optional message As String = Nothing) Implements IProgressReporter.Report
            token.ThrowIfCancellationRequested()
        End Sub
    End Class
End Class
