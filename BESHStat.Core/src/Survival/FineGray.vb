Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.Matrix
Imports BESHStatNG.Core.AppInfrastructure

Namespace survival
    Public Enum FineGrayFitStatus
        Completed
        InvalidInput
        NoTargetEvents
        UnsupportedCensoringSupport
        RankOrConditioning
        MonotoneLikelihood
        IterationLimit
        NumericalFailure
        WorkLimit
    End Enum

    Public Structure FineGrayRiskMember
        Friend Sub New(sourceIndex As Integer, weight As Double, ordinaryRisk As Boolean, targetEvent As Boolean)
            Me.SourceIndex = sourceIndex
            Me.Weight = weight
            Me.OrdinaryRisk = ordinaryRisk
            Me.TargetEvent = targetEvent
        End Sub

        Public ReadOnly Property SourceIndex As Integer
        Public ReadOnly Property Weight As Double
        Public ReadOnly Property OrdinaryRisk As Boolean
        Public ReadOnly Property TargetEvent As Boolean
    End Structure

    Public Structure FineGrayBaselineStep
        Friend Sub New(time As Double, events As Integer, atRisk As Integer, denominator As Double,
                       jump As Double, cumulativeHazard As Double, logContribution As Double)
            Me.Time = time
            Me.Events = events
            Me.AtRisk = atRisk
            Me.Denominator = denominator
            Me.Jump = jump
            Me.CumulativeHazard = cumulativeHazard
            Me.LogContribution = logContribution
        End Sub

        Public ReadOnly Property Time As Double
        Public ReadOnly Property Events As Integer
        Public ReadOnly Property AtRisk As Integer
        Public ReadOnly Property Denominator As Double
        Public ReadOnly Property Jump As Double
        Public ReadOnly Property CumulativeHazard As Double
        Public ReadOnly Property LogContribution As Double
    End Structure

    ''' <summary>A completed point fit or a refusal with diagnostics and no fitted tables.</summary>
    Public NotInheritable Class FineGrayFit
        Private ReadOnly _information As Double(,)
        Private ReadOnly _coefficientCovariance As Double(,)
        Private ReadOnly _center As Double()
        Private ReadOnly _scale As Double()
        Private ReadOnly _internalCoefficients As Double()
        Private ReadOnly _logCenteredCumulative As Double()

        Friend Sub New(status As FineGrayFitStatus, reason As String, iterations As Integer, scoreNorm As Double?,
                       reciprocalCondition As Double?, rank As Integer?, Optional coefficients As Double() = Nothing,
                       Optional ratios As Double() = Nothing, Optional score As Double() = Nothing,
                       Optional information As Double(,) = Nothing, Optional steps As FineGrayBaselineStep() = Nothing,
                       Optional logLikelihood As Double? = Nothing, Optional nullLogLikelihood As Double? = Nothing,
                       Optional endOfFollowUp As Double? = Nothing, Optional center As Double() = Nothing,
                       Optional scale As Double() = Nothing, Optional internalCoefficients As Double() = Nothing,
                       Optional logCenteredCumulative As Double() = Nothing,
                       Optional coefficientCovariance As Double(,) = Nothing, Optional covarianceReason As String = Nothing)
            Me.Status = status
            Me.Reason = reason
            Me.Iterations = iterations
            Me.ScoreNorm = scoreNorm
            Me.ReciprocalCondition = reciprocalCondition
            Me.Rank = rank
            Me.LogLikelihood = logLikelihood
            Me.NullLogLikelihood = nullLogLikelihood
            Me.EndOfFollowUp = endOfFollowUp
            Me.Coefficients = Array.AsReadOnly(If(coefficients, Array.Empty(Of Double)()))
            Me.HazardRatios = Array.AsReadOnly(If(ratios, Array.Empty(Of Double)()))
            Me.Score = Array.AsReadOnly(If(score, Array.Empty(Of Double)()))
            Me.Baseline = Array.AsReadOnly(If(steps, Array.Empty(Of FineGrayBaselineStep)()))
            _information = information
            _coefficientCovariance = coefficientCovariance
            Me.CovarianceReason = If(covarianceReason, reason)
            _center = center
            _scale = scale
            _internalCoefficients = internalCoefficients
            _logCenteredCumulative = logCenteredCumulative
        End Sub

        Public ReadOnly Property Status As FineGrayFitStatus
        Public ReadOnly Property Reason As String
        Public ReadOnly Property Iterations As Integer
        Public ReadOnly Property ScoreNorm As Double?
        Public ReadOnly Property ReciprocalCondition As Double?
        Public ReadOnly Property Rank As Integer?
        Public ReadOnly Property EndOfFollowUp As Double?
        Public ReadOnly Property Coefficients As IReadOnlyList(Of Double)
        Public ReadOnly Property HazardRatios As IReadOnlyList(Of Double)
        Public ReadOnly Property Score As IReadOnlyList(Of Double)
        Public ReadOnly Property Baseline As IReadOnlyList(Of FineGrayBaselineStep)
        Public ReadOnly Property LogLikelihood As Double?
        Public ReadOnly Property NullLogLikelihood As Double?
        Public ReadOnly Property CovarianceReason As String
        Public ReadOnly Property CoefficientInferenceAvailable As Boolean
            Get
                Return _coefficientCovariance IsNot Nothing
            End Get
        End Property

        Public Function CopyCoefficientCovariance() As Double(,)
            Return If(_coefficientCovariance Is Nothing, Nothing, DirectCast(_coefficientCovariance.Clone(), Double(,)))
        End Function

        Public Function CopyInformation() As Double(,)
            Return If(_information Is Nothing, Nothing, DirectCast(_information.Clone(), Double(,)))
        End Function

        ''' <summary>Right-continuous CIF. A horizon past the observed follow-up is unavailable.</summary>
        Public Function Predict(profile As IReadOnlyList(Of Double), horizon As Double) As Double?
            If Status <> FineGrayFitStatus.Completed Then Throw New InvalidOperationException("A completed fit is required.")
            If profile Is Nothing OrElse profile.Count <> Coefficients.Count OrElse
               Not FineGrayModel.Finite(horizon) OrElse horizon < 0 Then Throw New ArgumentException("Supply a matching profile and finite nonnegative horizon.")
            Dim eta As Double = 0, etaCorrection As Double = 0
            For j = 0 To profile.Count - 1
                Dim value = profile(j)
                If Not FineGrayModel.Finite(value) Then Throw New ArgumentException("Profile covariates must be finite.")
                If _internalCoefficients(j) = 0 Then Continue For
                Dim delta = value - _center(j)
                Dim term = (delta / _scale(j)) * _internalCoefficients(j)
                If Not FineGrayModel.Finite(term) Then
                    ' A distant profile can overflow the normalized coordinate before multiplication.
                    term = If(FineGrayModel.Finite(delta), delta * Coefficients(j),
                        value * Coefficients(j) - _center(j) * Coefficients(j))
                End If
                FineGrayModel.AddWithCorrection(eta, etaCorrection, term)
            Next
            eta += etaCorrection
            If Not FineGrayModel.Finite(eta) Then Throw New ArgumentException("The profile linear predictor is outside numeric range.")
            If horizon > EndOfFollowUp.GetValueOrDefault() Then Return Nothing
            Dim lo = 0, hi = Baseline.Count
            While lo < hi
                Dim mid = lo + (hi - lo) \ 2
                If Baseline(mid).Time <= horizon Then
                    lo = mid + 1
                Else
                    hi = mid
                End If
            End While
            If lo = 0 Then Return 0
            Dim logHazard = _logCenteredCumulative(lo - 1) + eta
            ' At cumulative hazard 38, the complement is below half a binary64 ulp at one.
            If logHazard > Math.Log(38.0) Then Return 1
            Dim hazard = Math.Exp(logHazard)
            If hazard = 0 Then Return Nothing
            If hazard < 0.001 Then
                Return hazard * (1 - hazard * (0.5 - hazard * (1.0 / 6 - hazard * (1.0 / 24 - hazard / 120))))
            End If
            Return 1 - Math.Exp(-hazard)
        End Function
    End Class

    ''' <summary>Fixed-parameter evaluation of the same weighted estimating equation used by the fitter.</summary>
    Public NotInheritable Class FineGrayEquation
        Private ReadOnly _information As Double(,)

        Friend Sub New(logLikelihood As Double, score As Double(), information As Double(,), steps As FineGrayBaselineStep())
            Me.LogLikelihood = logLikelihood
            Me.Score = Array.AsReadOnly(score)
            Me.Baseline = Array.AsReadOnly(steps)
            _information = information
        End Sub

        Public ReadOnly Property LogLikelihood As Double
        Public ReadOnly Property Score As IReadOnlyList(Of Double)
        Public ReadOnly Property Baseline As IReadOnlyList(Of FineGrayBaselineStep)

        Public Function CopyInformation() As Double(,)
            Return DirectCast(_information.Clone(), Double(,))
        End Function
    End Class

    Public NotInheritable Partial Class FineGrayModel
        Public Const MaximumColumns As Integer = 32
        Public Const MaximumSubjects As Integer = 10000
        Public Const MaximumBlockWork As Long = 12000000
        Public Const MaximumFitWork As Long = 240000000
        Private Const ConditionFloor As Double = 0.000000000001
        Private Const Roundoff As Double = 2.2204460492503131E-16

        Private Sub New()
        End Sub

        Private NotInheritable Class Refusal
            Inherits Exception
            Friend ReadOnly Status As FineGrayFitStatus

            Friend Sub New(status As FineGrayFitStatus, message As String)
                MyBase.New(message)
                Me.Status = status
            End Sub
        End Class

        Private NotInheritable Class CensoringCurve
            Friend ReadOnly Times As New List(Of Double)
            Friend ReadOnly After As New List(Of Double)
            Friend Last As Double

            Friend Function Left(time As Double) As Double
                Dim lo = 0, hi = Times.Count
                While lo < hi
                    Dim mid = lo + (hi - lo) \ 2
                    If Times(mid) < time Then
                        lo = mid + 1
                    Else
                        hi = mid
                    End If
                End While
                Return If(lo = 0, 1, After(lo - 1))
            End Function
        End Class

        Private NotInheritable Class TargetBlock
            Friend Time As Double
            Friend Events As Integer()
            Friend AtRisk As Integer
        End Class

        Private NotInheritable Class Cohort
            Friend Observations As CompetingRiskObservation()
            Friend Censoring As CensoringCurve()
            Friend CensoringAtObservation As Double()
            Friend Blocks As TargetBlock()
            Friend Target As Integer
            Friend Last As Double
            Friend EvaluationWork As Long

            Friend Function Weight(i As Integer, time As Double) As Double
                Dim row = Observations(i)
                If row.Time >= time Then Return 1
                If row.CauseIndex = -1 OrElse row.CauseIndex = Target Then Return 0
                Dim top = Censoring(i).Left(time), bottom = CensoringAtObservation(i)
                If bottom <= 0 OrElse top > bottom OrElse (top > 0 AndAlso time > Censoring(i).Last) Then
                    Throw New Refusal(FineGrayFitStatus.UnsupportedCensoringSupport,
                                      "The retained competing-event weight exceeds known censoring support.")
                End If
                Return top / bottom
            End Function
        End Class

        Private NotInheritable Class Evaluation
            Friend Value As Double
            Friend Score As Double()
            Friend Information As Double(,)
            Friend Steps As FineGrayBaselineStep()
            Friend LogCenteredCumulative As Double()
            Friend LowerScore As Double
            Friend UpperScore As Double
        End Class

        Public Shared Function Fit(observations As IReadOnlyList(Of CompetingRiskObservation), design As Double(,), target As Integer,
                                   Optional groups As IReadOnlyList(Of Integer) = Nothing, Optional maximumIterations As Integer = 64,
                                   Optional cancellation As CancellationToken = Nothing, Optional progress As IProgressReporter = Nothing) As FineGrayFit
            cancellation.ThrowIfCancellationRequested()
            Dim iterations = 0, scoreNorm As Double? = Nothing, condition As Double? = Nothing, rank As Integer? = Nothing
            Try
                If maximumIterations < 0 OrElse maximumIterations > 128 Then
                    Throw New Refusal(FineGrayFitStatus.InvalidInput, "Maximum iterations must be between zero and 128.")
                End If
                progress?.Report(15, "Constructing censoring risk sets")
                Dim data = Prepare(observations, design, target, groups, cancellation)
                Dim columns = design.GetLength(1)
                Dim scaled(data.Observations.Length - 1, columns - 1) As Double
                Dim scale(columns - 1), center(columns - 1) As Double
                For j = 0 To columns - 1
                    cancellation.ThrowIfCancellationRequested()
                    Dim low = Double.PositiveInfinity, high = Double.NegativeInfinity
                    For i = 0 To data.Observations.Length - 1
                        low = Math.Min(low, design(i, j))
                        high = Math.Max(high, design(i, j))
                    Next
                    If high = low Then Throw New Refusal(FineGrayFitStatus.RankOrConditioning, "The design includes a constant column.")
                    ' Use the finite span for endpoints of the same sign. Halving first
                    ' avoids overflow for opposite signs and preserves nearby same-sign values.
                    center(j) = If(low < 0 AndAlso high > 0, low / 2 + high / 2, low + (high - low) / 2)
                    scale(j) = Math.Max(center(j) - low, high - center(j))
                    For i = 0 To data.Observations.Length - 1
                        scaled(i, j) = (design(i, j) - center(j)) / scale(j)
                    Next
                Next
                Dim beta(columns - 1) As Double
                Dim current = Accumulate(data, scaled, beta, cancellation, normalizedDesign:=True)
                Dim remainingWork = MaximumFitWork - 2 * data.EvaluationWork
                Dim nullLikelihood = current.Value
                Dim initialInformation As Double = Norm(current.Information)
                Dim converged = False
                Do
                    progress?.Report(Math.Min(79, 25 + iterations), "Optimizing the subdistribution-hazard model")
                    cancellation.ThrowIfCancellationRequested()
                    scoreNorm = current.Score.Max(Function(x) Math.Abs(x))
                    Dim fault = 0
                    Dim lower = Cholesky(current.Information, fault, errorRaise:=False)
                    If fault = 0 Then
                        Dim inverse = CholeskyInverse(lower)
                        condition = 1 / (Norm(current.Information) * Norm(inverse))
                    Else
                        condition = 0
                    End If
                    If Not Finite(condition.Value) OrElse condition.Value < ConditionFloor Then
                        Throw New Refusal(FineGrayFitStatus.RankOrConditioning, "The event-weighted information is rank deficient or ill conditioned.")
                    End If
                    rank = columns
                    If columns = 1 AndAlso (current.LowerScore >= 0 OrElse current.UpperScore <= 0) Then
                        Throw New Refusal(FineGrayFitStatus.MonotoneLikelihood, "The score has no finite interior root.")
                    End If
                    If iterations > 0 AndAlso (Norm(current.Information) < initialInformation * ConditionFloor OrElse
                       IsSeparating(data, scaled, beta, cancellation)) Then
                        Throw New Refusal(FineGrayFitStatus.MonotoneLikelihood, "A separating direction or near loss of information prevents a finite fit.")
                    End If
                    Dim direction = CholeskySolve(lower, current.Score)
                    Dim stepNorm = direction.Max(Function(x) Math.Abs(x))
                    If scoreNorm.GetValueOrDefault() <= 32 * Roundoff * data.Observations.Length AndAlso
                       stepNorm <= 2.0E-12 * (1 + beta.Max(Function(x) Math.Abs(x))) Then
                        converged = True
                        Exit Do
                    End If
                    If iterations = maximumIterations Then Exit Do
                    Dim ascent = 0.0
                    For j = 0 To columns - 1
                        ascent += direction(j) * current.Score(j)
                    Next
                    If Not Finite(ascent) OrElse ascent <= 0 Then Exit Do
                    Dim factor = 1.0
                    Dim accepted = False
                    For attempt = 0 To 25
                        Dim candidate(columns - 1) As Double
                        For j = 0 To columns - 1
                            candidate(j) = beta(j) + factor * direction(j)
                        Next
                        If candidate.All(Function(x) Finite(x) AndAlso Math.Abs(x) <= 64) Then
                            If remainingWork < data.EvaluationWork Then
                                Throw New Refusal(FineGrayFitStatus.WorkLimit, "The optimizer reached the portable total work budget.")
                            End If
                            remainingWork -= data.EvaluationWork
                            Dim test = Accumulate(data, scaled, candidate, cancellation, normalizedDesign:=True)
                            Dim rounding = 16 * Roundoff * Math.Max(1, Math.Abs(current.Value))
                            If test.Value >= current.Value + 0.0001 * factor * ascent OrElse
                               (test.Value >= current.Value - rounding AndAlso test.Score.Max(Function(x) Math.Abs(x)) < scoreNorm.Value) Then
                                beta = candidate
                                current = test
                                accepted = True
                                Exit For
                            End If
                        End If
                        factor *= 0.5
                    Next
                    If Not accepted Then
                        Throw New Refusal(FineGrayFitStatus.NumericalFailure, "No improving finite Newton step within the coefficient guard.")
                    End If
                    iterations += 1
                Loop
                If Not converged Then Throw New Refusal(FineGrayFitStatus.IterationLimit, "The optimizer did not reach a stationary finite fit within the iteration limit.")
                Dim restored(columns - 1), ratios(columns - 1), reportedInternal(columns - 1) As Double
                Dim logOrigin As Double = 0, originCorrection As Double = 0
                For j = 0 To columns - 1
                    restored(j) = beta(j) / scale(j)
                    ratios(j) = Math.Exp(restored(j))
                    reportedInternal(j) = restored(j) * scale(j)
                    If Not Finite(restored(j)) OrElse Not Finite(ratios(j)) OrElse ratios(j) <= 0 OrElse
                       Math.Abs(reportedInternal(j) - beta(j)) > 8 * Roundoff * Math.Abs(beta(j)) Then
                        Throw New Refusal(FineGrayFitStatus.NumericalFailure, "A coefficient or hazard ratio is outside numeric range.")
                    End If
                    AddWithCorrection(logOrigin, originCorrection, center(j) * restored(j))
                Next
                progress?.Report(80, "Calculating the zero-design baseline")
                Dim answer = Accumulate(data, scaled, reportedInternal, cancellation, includeBaseline:=True,
                                        logOrigin:=logOrigin + originCorrection, normalizedDesign:=True)
                scoreNorm = answer.Score.Max(Function(x) Math.Abs(x))
                If scoreNorm.Value > 32 * Roundoff * data.Observations.Length Then
                    Throw New Refusal(FineGrayFitStatus.NumericalFailure, "The restored coefficients fail the stationary score check.")
                End If
                progress?.Report(82, "Calculating the coefficient sandwich")
                Dim covarianceReason As String = Nothing
                Dim covariance = CoefficientCovariance(data, scaled, reportedInternal, answer.Information, scale, cancellation, covarianceReason)
                RestoreDerivatives(answer, scale)
                cancellation.ThrowIfCancellationRequested()
                Return New FineGrayFit(FineGrayFitStatus.Completed, "Finite stationary solution.", iterations, scoreNorm,
                                       condition, rank, restored, ratios, answer.Score, answer.Information, answer.Steps,
                                       answer.Value, nullLikelihood, data.Last, center, scale, reportedInternal, answer.LogCenteredCumulative,
                                       covariance, covarianceReason)
            Catch ex As Refusal
                Return New FineGrayFit(ex.Status, ex.Message, iterations, scoreNorm, condition, rank)
            End Try
        End Function

        Public Shared Function Evaluate(observations As IReadOnlyList(Of CompetingRiskObservation), design As Double(,), target As Integer,
                                        coefficients As IReadOnlyList(Of Double), Optional groups As IReadOnlyList(Of Integer) = Nothing,
                                        Optional cancellation As CancellationToken = Nothing,
                                        Optional audit As Action(Of Double, IReadOnlyList(Of FineGrayRiskMember)) = Nothing) As FineGrayEquation
            Try
                Dim data = Prepare(observations, design, target, groups, cancellation)
                If coefficients Is Nothing OrElse coefficients.Count <> design.GetLength(1) OrElse
                   Not coefficients.All(Function(x) Finite(x)) Then Throw New ArgumentException("Supply finite coefficients for the complete design.")
                Dim result = Accumulate(data, design, coefficients.ToArray(), cancellation, includeBaseline:=True, audit:=audit)
                Return New FineGrayEquation(result.Value, result.Score, result.Information, result.Steps)
            Catch ex As Refusal
                Throw New ArgumentException(ex.Message, ex)
            End Try
        End Function

        Private Shared Function Prepare(observations As IReadOnlyList(Of CompetingRiskObservation), design As Double(,), target As Integer,
                                        groups As IReadOnlyList(Of Integer), cancellation As CancellationToken) As Cohort
            cancellation.ThrowIfCancellationRequested()
            If observations Is Nothing OrElse design Is Nothing OrElse observations.Count = 0 OrElse target < 0 OrElse
               observations.Count <> design.GetLength(0) OrElse design.GetLength(1) = 0 OrElse
               (groups IsNot Nothing AndAlso groups.Count <> observations.Count) Then
                Throw New Refusal(FineGrayFitStatus.InvalidInput, "Aligned first-event rows, a target cause and a nonempty design are required.")
            End If
            Dim n = observations.Count, p = design.GetLength(1)
            If n > MaximumSubjects OrElse p > MaximumColumns Then
                Throw New Refusal(FineGrayFitStatus.WorkLimit, "The cohort or design exceeds the portable fit dimensions.")
            End If
            Dim data As New Cohort With {.Observations = observations.ToArray(), .Target = target,
                                        .Censoring = New CensoringCurve(n - 1) {}, .CensoringAtObservation = New Double(n - 1) {}}
            Dim ids As New HashSet(Of Integer)
            Dim groupRows As New Dictionary(Of Integer, List(Of Integer))
            Dim times As New SortedDictionary(Of Double, List(Of Integer))
            For i = 0 To n - 1
                cancellation.ThrowIfCancellationRequested()
                Dim row = data.Observations(i)
                If Not Finite(row.Time) OrElse row.Time < 0 OrElse row.CauseIndex < -1 OrElse
                   row.SourceIndex < 0 OrElse Not ids.Add(row.SourceIndex) Then
                    Throw New Refusal(FineGrayFitStatus.InvalidInput, "Each row needs a finite nonnegative time, a valid status and a unique source index.")
                End If
                For j = 0 To p - 1
                    If Not Finite(design(i, j)) Then Throw New Refusal(FineGrayFitStatus.InvalidInput, "Covariates must be finite.")
                Next
                Dim key = If(groups Is Nothing, 0, groups(i))
                Dim bucket As List(Of Integer) = Nothing
                If Not groupRows.TryGetValue(key, bucket) Then
                    bucket = New List(Of Integer)
                    groupRows.Add(key, bucket)
                End If
                bucket.Add(i)
                If row.CauseIndex = target Then
                    If Not times.TryGetValue(row.Time, bucket) Then
                        bucket = New List(Of Integer)
                        times.Add(row.Time, bucket)
                    End If
                    bucket.Add(i)
                End If
                data.Last = Math.Max(data.Last, row.Time)
            Next
            If times.Count = 0 Then Throw New Refusal(FineGrayFitStatus.NoTargetEvents, "The admitted cohort has no target failures.")
            data.EvaluationWork = CLng(n) * times.Count * (CLng(p) * (p + 1) \ 2 + 3L * p + 1)
            If data.EvaluationWork > MaximumBlockWork Then
                Throw New Refusal(FineGrayFitStatus.WorkLimit, "The target-time blocks and design exceed the portable fit work budget.")
            End If
            For Each group In groupRows.Values
                cancellation.ThrowIfCancellationRequested()
                Dim curve As New CensoringCurve
                Dim risk = group.Count, g = 1.0
                For Each block In group.GroupBy(Function(i) data.Observations(i).Time).OrderBy(Function(b) b.Key)
                    Dim censors = 0, count = 0
                    For Each i In block
                        data.Censoring(i) = curve
                        data.CensoringAtObservation(i) = g
                        If data.Observations(i).CauseIndex = -1 Then censors += 1
                        count += 1
                    Next
                    If censors > 0 Then
                        g *= CDbl(risk - censors) / risk
                        curve.Times.Add(block.Key)
                        curve.After.Add(g)
                    End If
                    risk -= count
                    curve.Last = block.Key
                Next
            Next
            Dim orderedTimes = data.Observations.Select(Function(row) row.Time).OrderBy(Function(t) t).ToArray()
            Dim blocks As New List(Of TargetBlock)(times.Count)
            Dim before = 0
            For Each entry In times
                cancellation.ThrowIfCancellationRequested()
                While before < n AndAlso orderedTimes(before) < entry.Key
                    before += 1
                End While
                blocks.Add(New TargetBlock With {.Time = entry.Key, .Events = entry.Value.ToArray(), .AtRisk = n - before})
            Next
            data.Blocks = blocks.ToArray()
            Return data
        End Function

        Private Shared Function Accumulate(data As Cohort, x As Double(,), beta As Double(), cancellation As CancellationToken,
                                           Optional includeBaseline As Boolean = False,
                                           Optional audit As Action(Of Double, IReadOnlyList(Of FineGrayRiskMember)) = Nothing,
                                           Optional logOrigin As Double = 0, Optional normalizedDesign As Boolean = False) As Evaluation
            Dim n = data.Observations.Length, p = beta.Length
            Dim eta(n - 1), weights(n - 1), mean(p - 1), meanCorrection(p - 1), scoreCorrection(p - 1), informationCorrection(p - 1, p - 1) As Double
            Dim result As New Evaluation With {.Score = New Double(p - 1) {}, .Information = New Double(p - 1, p - 1) {}}
            If includeBaseline Then result.Steps = New FineGrayBaselineStep(data.Blocks.Length - 1) {}
            Dim retainCenteredBaseline = normalizedDesign AndAlso includeBaseline
            If retainCenteredBaseline Then result.LogCenteredCumulative = New Double(data.Blocks.Length - 1) {}
            Dim eventSum(p - 1), eventCorrection(p - 1) As Double
            For i = 0 To n - 1
                For j = 0 To p - 1
                    eta(i) += x(i, j) * beta(j)
                Next
                If Not Finite(eta(i)) Then Throw New Refusal(FineGrayFitStatus.NumericalFailure, "A training linear predictor is outside numeric range.")
            Next
            Dim cumulative = 0.0, massCorrection = 0.0, objectiveCorrection = 0.0
            Dim centeredPeak = Double.NegativeInfinity, centeredSum = 0.0, centeredCorrection = 0.0
            For b = 0 To data.Blocks.Length - 1
                cancellation.ThrowIfCancellationRequested()
                Dim block = data.Blocks(b), d = block.Events.Length
                Dim maximum = Double.NegativeInfinity
                Dim minCovariate = Double.PositiveInfinity, maxCovariate = Double.NegativeInfinity
                Dim members = If(audit Is Nothing, Nothing, New List(Of FineGrayRiskMember))
                For i = 0 To n - 1
                    Dim weight = data.Weight(i, block.Time)
                    If members IsNot Nothing Then
                        Dim row = data.Observations(i)
                        If row.Time >= block.Time OrElse (row.CauseIndex <> -1 AndAlso row.CauseIndex <> data.Target) Then
                            members.Add(New FineGrayRiskMember(row.SourceIndex, weight, row.Time >= block.Time,
                                                               row.Time = block.Time AndAlso row.CauseIndex = data.Target))
                        End If
                    End If
                    weights(i) = If(weight > 0, Math.Log(weight) + eta(i), Double.NegativeInfinity)
                    maximum = Math.Max(maximum, weights(i))
                    If p = 1 AndAlso weight > 0 Then
                        minCovariate = Math.Min(minCovariate, x(i, 0))
                        maxCovariate = Math.Max(maxCovariate, x(i, 0))
                    End If
                Next
                If members IsNot Nothing Then audit(block.Time, members.AsReadOnly())
                Array.Clear(mean, 0, mean.Length)
                Array.Clear(meanCorrection, 0, meanCorrection.Length)
                Dim sum = 0.0, correction = 0.0
                For i = 0 To n - 1
                    Dim w = Math.Exp(weights(i) - maximum)
                    weights(i) = w
                    If w = 0 Then Continue For
                    AddCompensated(sum, correction, w)
                    For j = 0 To p - 1
                        AddCompensated(mean(j), meanCorrection(j), w * x(i, j))
                    Next
                Next
                If normalizedDesign Then
                    Array.Clear(eventSum, 0, p)
                    Array.Clear(eventCorrection, 0, p)
                Else
                    For j = 0 To p - 1
                        mean(j) /= sum
                    Next
                End If
                Dim contribution = -d * Math.Log(sum)
                For Each e In block.Events
                    contribution += eta(e) - maximum
                    For j = 0 To p - 1
                        If normalizedDesign Then
                            AddCompensated(eventSum(j), eventCorrection(j), x(e, j))
                        Else
                            AddCompensated(result.Score(j), scoreCorrection(j), x(e, j) - mean(j))
                        End If
                    Next
                    If p = 1 Then
                        result.LowerScore += x(e, 0) - maxCovariate
                        result.UpperScore += x(e, 0) - minCovariate
                    End If
                Next
                If normalizedDesign Then
                    For j = 0 To p - 1
                        ' Subtract the bounded block moments before dividing. This keeps equal
                        ' event and risk moments equal without rounding the shared mean first.
                        Dim score = (eventSum(j) * sum - d * mean(j)) / sum
                        AddCompensated(result.Score(j), scoreCorrection(j), score)
                        mean(j) /= sum
                    Next
                End If
                AddCompensated(result.Value, objectiveCorrection, contribution)
                For i = 0 To n - 1
                    If weights(i) = 0 Then Continue For
                    Dim frequency = d * weights(i) / sum
                    For j = 0 To p - 1
                        Dim contrast = frequency * (x(i, j) - mean(j))
                        For k = 0 To j
                            AddCompensated(result.Information(j, k), informationCorrection(j, k), contrast * (x(i, k) - mean(k)))
                        Next
                    Next
                Next
                If includeBaseline Then
                    Dim centeredLogDenominator = maximum + Math.Log(sum)
                    Dim logDenominator = centeredLogDenominator + logOrigin
                    Dim denominator = Math.Exp(logDenominator)
                    Dim jump = Math.Exp(Math.Log(d) - logDenominator)
                    AddCompensated(cumulative, massCorrection, jump)
                    If Not Finite(denominator) OrElse denominator <= 0 OrElse jump <= 0 OrElse Not Finite(cumulative) Then
                        Throw New Refusal(FineGrayFitStatus.NumericalFailure, "The zero-design baseline or denominator is outside numeric range.")
                    End If
                    result.Steps(b) = New FineGrayBaselineStep(block.Time, d, block.AtRisk, denominator, jump, cumulative, contribution)
                    If retainCenteredBaseline Then
                        ' Carry the centered baseline independently of the rounded original-scale table.
                        Dim centeredLogJump = Math.Log(d) - centeredLogDenominator
                        If centeredLogJump > centeredPeak Then
                            Dim multiplier = Math.Exp(centeredPeak - centeredLogJump)
                            centeredSum *= multiplier
                            centeredCorrection *= multiplier
                            centeredPeak = centeredLogJump
                        End If
                        AddCompensated(centeredSum, centeredCorrection, Math.Exp(centeredLogJump - centeredPeak))
                        result.LogCenteredCumulative(b) = centeredPeak + Math.Log(centeredSum)
                    End If
                End If
            Next
            If Not Finite(result.Value) OrElse Not result.Score.All(Function(v) Finite(v)) Then
                Throw New Refusal(FineGrayFitStatus.NumericalFailure, "The pseudo-likelihood or score is outside numeric range.")
            End If
            For j = 0 To p - 1
                For k = 0 To j
                    If Not Finite(result.Information(j, k)) Then Throw New Refusal(FineGrayFitStatus.NumericalFailure, "The information is outside numeric range.")
                    result.Information(k, j) = result.Information(j, k)
                Next
            Next
            Return result
        End Function

        Private Shared Sub RestoreDerivatives(answer As Evaluation, scale As Double())
            For j = 0 To scale.Length - 1
                answer.Score(j) *= scale(j)
                If Not Finite(answer.Score(j)) Then
                    Throw New Refusal(FineGrayFitStatus.NumericalFailure, "The original-unit score is outside numeric range.")
                End If
                For k = 0 To j
                    Dim normalized = answer.Information(j, k)
                    ' Multiplying reciprocal scales first avoids a spurious overflow or underflow.
                    Dim information = If((scale(j) < 1) <> (scale(k) < 1),
                        normalized * (scale(j) * scale(k)), (normalized * scale(j)) * scale(k))
                    If Not Finite(information) OrElse (information = 0 AndAlso normalized <> 0) Then
                        Throw New Refusal(FineGrayFitStatus.NumericalFailure, "The original-unit information is outside numeric range.")
                    End If
                    answer.Information(j, k) = information
                    answer.Information(k, j) = information
                Next
            Next
        End Sub

        Private Shared Function IsSeparating(data As Cohort, x As Double(,), direction As Double(), cancellation As CancellationToken) As Boolean
            If direction.Length = 1 Then Return False
            Dim n = data.Observations.Length, p = direction.Length
            Dim projected(n - 1) As Double
            Dim bound = 0.0
            For j = 0 To p - 1
                bound += Math.Abs(direction(j))
                For i = 0 To n - 1
                    projected(i) += x(i, j) * direction(j)
                Next
            Next
            Dim tolerance = 8 * Roundoff * bound
            Dim strict = False
            For Each block In data.Blocks
                cancellation.ThrowIfCancellationRequested()
                Dim maximum = Double.NegativeInfinity, minimum = Double.PositiveInfinity
                For i = 0 To n - 1
                    If data.Weight(i, block.Time) <= 0 Then Continue For
                    maximum = Math.Max(maximum, projected(i))
                    minimum = Math.Min(minimum, projected(i))
                Next
                For Each i In block.Events
                    If maximum - projected(i) > tolerance Then Return False
                    strict = strict OrElse projected(i) - minimum > tolerance
                Next
            Next
            Return strict
        End Function

        Friend Shared Function Norm(matrix As Double(,)) As Double
            Dim normValue = 0.0
            For j = 0 To matrix.GetLength(0) - 1
                Dim rowNorm = 0.0
                For k = 0 To matrix.GetLength(1) - 1
                    rowNorm += Math.Abs(matrix(j, k))
                Next
                normValue = Math.Max(normValue, rowNorm)
            Next
            Return normValue
        End Function

        Private Shared Sub AddCompensated(ByRef sum As Double, ByRef correction As Double, value As Double)
            Dim adjusted = value - correction
            Dim updated = sum + adjusted
            correction = (updated - sum) - adjusted
            sum = updated
        End Sub

        Friend Shared Sub AddWithCorrection(ByRef sum As Double, ByRef correction As Double, term As Double)
            Dim updated = sum + term
            correction += If(Math.Abs(sum) >= Math.Abs(term), (sum - updated) + term, (term - updated) + sum)
            sum = updated
        End Sub

        Friend Shared Function Finite(value As Double) As Boolean
            Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
        End Function
    End Class
End Namespace
