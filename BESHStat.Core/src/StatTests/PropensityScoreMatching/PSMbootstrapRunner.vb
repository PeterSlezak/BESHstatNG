Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.Resampling

Namespace CausalInference

    ''' <summary>
    ''' Simple non-parametric bootstrap wrapper for backend effect estimates.
    ''' The bootstrap refits the score model in each replicate when options.ScoreMethod is logistic regression.
    ''' </summary>
    Public NotInheritable Class PsmBootstrapRunner
        Public Const MinimumSuccessfulReplications As Integer = 100
        Public Const MinimumSuccessPercent As Integer = 80
        Public Const MaximumRowDraws As Long = 1000000L

        Private Sub New()
        End Sub

        Public Shared Function BootstrapEffect(input As PsmInputData, options As PsmOptions, target As PsmBootstrapTarget, Optional replications As Integer = 200, Optional seed As Integer = 12345) As PsmBootstrapResult
            If input Is Nothing Then Throw New ArgumentNullException("input")
            If options Is Nothing Then options = New PsmOptions()
            If replications < 2 Then Throw New ArgumentOutOfRangeException("replications", "At least two bootstrap replications are required.")

            Dim original As Double = EstimateTarget(input, options, target)
            Return RunReplicates(input, options, target, replications, seed, original, Nothing, Nothing)
        End Function

        ''' <summary>Case-resampled percentile summary for a previously fitted weighting design.
        ''' The original estimate is retained. Each resample repeats the configured score and weighting steps.</summary>
        Public Shared Function BootstrapRetainedWeighting(input As PsmInputData, options As PsmOptions, original As Double,
                                                          replications As Integer, seed As Integer, cancellation As CancellationToken,
                                                          Optional progress As Action(Of Integer) = Nothing) As PsmBootstrapResult
            cancellation.ThrowIfCancellationRequested()
            If input Is Nothing Then Throw New ArgumentNullException(NameOf(input))
            If options Is Nothing OrElse options.MatchingMethod <> PsmMatchingMethod.None Then
                Throw New ArgumentException("Weighting options are required.", NameOf(options))
            End If
            If replications < 2 Then Throw New ArgumentOutOfRangeException(NameOf(replications))
            Return RunReplicates(input, options, PsmBootstrapTarget.WeightedEffect, replications, seed, original, cancellation, progress)
        End Function

        Private Shared Function RunReplicates(input As PsmInputData, options As PsmOptions, target As PsmBootstrapTarget,
                                              replications As Integer, seed As Integer, original As Double, cancellation As CancellationToken,
                                              progress As Action(Of Integer)) As PsmBootstrapResult
            Dim rng As New Random(seed)
            Dim estimates As New List(Of Double)()
            Dim warnings As New List(Of String)()
            Dim failures As New Dictionary(Of PsmBootstrapFailure, Integer)
            Dim draws As New List(Of PsmBootstrapDraw)(replications)

            Dim replicateNumber As Integer = 0
            For Each indices As Integer() In ResamplingBootstrap.BootstrapIndices(input.RowCount, replications, rng)
                cancellation.ThrowIfCancellationRequested()
                replicateNumber += 1
                Dim bootInput As PsmInputData = ResampleInput(input, indices)
                If Not bootInput.Treatment.Any(Function(t) t = 0.0R) OrElse Not bootInput.Treatment.Any(Function(t) t = 1.0R) Then
                    draws.Add(RecordFailure(PsmBootstrapFailure.MissingArm, "one treatment arm is absent", replicateNumber, failures, warnings))
                Else
                    Try
                        Dim estimate As Double = EstimateTarget(bootInput, options, target, cancellation)
                        If Global.BESHStatNG.Core.AppInfrastructure.IsFinite(estimate) Then
                            estimates.Add(estimate)
                            draws.Add(New PsmBootstrapDraw(replicateNumber, estimate, Nothing))
                        Else
                            draws.Add(RecordFailure(PsmBootstrapFailure.UnqualifiedEffect, "no qualified score or effect", replicateNumber, failures, warnings))
                        End If
                    Catch ex As Exception When TypeOf ex Is ArgumentException OrElse TypeOf ex Is InvalidOperationException
                        draws.Add(RecordFailure(PsmBootstrapFailure.UnsupportedResample, ex.Message, replicateNumber, failures, warnings))
                    End Try
                End If
                cancellation.ThrowIfCancellationRequested()
                progress?.Invoke(replicateNumber)
            Next
            cancellation.ThrowIfCancellationRequested()

            Dim arr As Double() = estimates.ToArray()
            Dim result As New PsmBootstrapResult With {
                .Target = target,
                .ReplicationsRequested = replications,
                .ReplicationsAttempted = replicateNumber,
                .ReplicationsUsed = arr.Length,
                .Seed = seed,
                .RefitsLogisticScore = options.ScoreMethod = PsmScoreMethod.LogisticRegression,
                .EstimateOriginal = original,
                .ReplicateEstimates = arr,
                .Draws = draws.AsReadOnly(),
                .Warnings = warnings,
                .FailureCounts = failures
            }

            If arr.Length > 0 Then
                result.BootstrapMean = arr.Average()
                result.BootstrapStandardError = If(arr.Length > 1, Math.Sqrt(PsmMath.Variance(arr, True)), Double.NaN)
            Else
                result.Warnings.Add("No valid bootstrap estimates were produced.")
            End If
            result.IntervalStatus = QualifyInterval(arr, replications,
                target = PsmBootstrapTarget.WeightedEffect AndAlso options.MatchingMethod = PsmMatchingMethod.None)
            If result.IntervalStatus = PsmBootstrapIntervalStatus.Qualified Then
                Dim lower = PsmMath.Quantile(arr, 0.025)
                Dim upper = PsmMath.Quantile(arr, 0.975)
                If lower < upper Then
                    result.PercentileLower95 = lower
                    result.PercentileUpper95 = upper
                Else
                    result.IntervalStatus = PsmBootstrapIntervalStatus.Degenerate
                End If
            End If
            Return result
        End Function

        Friend Shared Function QualifyInterval(estimates As Double(), requested As Integer, supportsInference As Boolean) As PsmBootstrapIntervalStatus
            If Not supportsInference Then Return PsmBootstrapIntervalStatus.UnsupportedTarget
            If estimates.Length < MinimumSuccessfulReplications Then Return PsmBootstrapIntervalStatus.InsufficientSuccesses
            If CLng(estimates.Length) * 100L < CLng(requested) * MinimumSuccessPercent Then Return PsmBootstrapIntervalStatus.LowSuccessRate
            If estimates.All(Function(value) value = estimates(0)) Then Return PsmBootstrapIntervalStatus.Degenerate
            Return PsmBootstrapIntervalStatus.Qualified
        End Function

        Public Shared Function IntervalStatusMessage(status As PsmBootstrapIntervalStatus) As String
            Select Case status
                Case PsmBootstrapIntervalStatus.Qualified
                    Return "Qualified 95% case-resampling percentile interval."
                Case PsmBootstrapIntervalStatus.UnsupportedTarget
                    Return "This design is supported for diagnostic resampling only."
                Case PsmBootstrapIntervalStatus.InsufficientSuccesses
                    Return "Too few successful resamples for a percentile interval."
                Case PsmBootstrapIntervalStatus.LowSuccessRate
                    Return "The proportion of successful resamples is too low for a percentile interval."
                Case PsmBootstrapIntervalStatus.Degenerate
                    Return "The resample distribution does not provide distinct percentile endpoints."
                Case Else
                    Return "Percentile interval unavailable."
            End Select
        End Function

        Private Shared Function RecordFailure(reason As PsmBootstrapFailure, detail As String, number As Integer,
                                              failures As Dictionary(Of PsmBootstrapFailure, Integer), warnings As List(Of String)) As PsmBootstrapDraw
            Dim n As Integer
            failures.TryGetValue(reason, n)
            failures(reason) = n + 1
            If warnings.Count < 10 Then warnings.Add("Bootstrap replicate " & number.ToString() & " failed: " & detail)
            Return New PsmBootstrapDraw(number, Nothing, reason)
        End Function

        Private Shared Function EstimateTarget(input As PsmInputData, options As PsmOptions, target As PsmBootstrapTarget,
                                               Optional cancellation As CancellationToken = Nothing) As Double
            Dim fit As PsmResult = PsmBackend.Fit(input, options, cancellation)
            If Not fit.ScoreModel.Converged OrElse fit.ScoreModel.SeparationDetected Then Return Double.NaN
            Select Case target
                Case PsmBootstrapTarget.WeightedEffect
                    Return If(fit.WeightedEffect Is Nothing, Double.NaN, fit.WeightedEffect.Estimate)
                Case PsmBootstrapTarget.MatchedEffect
                    Return If(fit.MatchedEffect Is Nothing, Double.NaN, fit.MatchedEffect.Estimate)
                Case PsmBootstrapTarget.SubclassificationEffect
                    Return If(fit.SubclassificationEffect Is Nothing, Double.NaN, fit.SubclassificationEffect.Estimate)
                Case PsmBootstrapTarget.DoublyRobustAipw
                    Dim dr As PsmDoublyRobustResult = PsmDoublyRobustEstimator.EstimateAipw(input, fit.ScoreModel.Scores, options)
                    Return If(dr Is Nothing OrElse dr.Effect Is Nothing, Double.NaN, dr.Effect.Estimate)
                Case Else
                    Return Double.NaN
            End Select
        End Function

        Private Shared Function ResampleInput(input As PsmInputData, indices As Integer()) As PsmInputData
            If indices Is Nothing Then Throw New ArgumentNullException("indices")
            Dim n As Integer = indices.Length
            Dim p As Integer = input.CovariateCount
            Dim ids(n - 1) As String
            Dim treatment(n - 1) As Double
            Dim outcome As Double() = Nothing
            If input.Outcome IsNot Nothing Then outcome = New Double(n - 1) {}
            Dim covariates(n - 1, p - 1) As Double
            Dim scores As Double() = Nothing
            If input.SuppliedPropensityScores IsNot Nothing Then scores = New Double(n - 1) {}
            Dim groups As String() = Nothing
            If input.ExactGroupLabels IsNot Nothing Then groups = New String(n - 1) {}

            For i As Integer = 0 To n - 1
                Dim src As Integer = indices(i)
                ids(i) = input.GetId(src) & ":b" & (i + 1).ToString()
                treatment(i) = input.Treatment(src)
                If outcome IsNot Nothing Then outcome(i) = input.Outcome(src)
                For j As Integer = 0 To p - 1
                    covariates(i, j) = input.Covariates(src, j)
                Next
                If scores IsNot Nothing Then scores(i) = input.SuppliedPropensityScores(src)
                If groups IsNot Nothing Then groups(i) = If(input.ExactGroupLabels(src), "")
            Next

            Return New PsmInputData With {
                .Ids = ids,
                .Treatment = treatment,
                .Outcome = outcome,
                .Covariates = covariates,
                .CovariateNames = input.CovariateNames,
                .SuppliedPropensityScores = scores,
                .ExactGroupLabels = groups,
                .ExactGroupKeys = If(input.ExactGroupKeys Is Nothing, Nothing,
                    indices.Select(Function(row) input.ExactGroupKeys(row)).ToArray())
            }
        End Function
    End Class

End Namespace
