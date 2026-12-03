Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Threading
Imports BESHStatNG.Core.AppInfrastructure

''' <summary>Explicit, reproducible presets. This is a refitted Monte Carlo test,
''' never the fully specified KS probability with estimated parameters substituted.</summary>
Public NotInheritable Class FittedNormalKsOptions
    Public Const DefaultSeed As UInteger = 2731263UI
    Public Const AlgorithmVersion As String = "KS63-Xorshift32-13-17-5-BoxMuller-1"
    Public Sub New(Optional replicates As Integer = 9999, Optional seed As UInteger = DefaultSeed)
        If replicates <> 1999 AndAlso replicates <> 9999 Then Throw New ArgumentOutOfRangeException(NameOf(replicates), "Select the explicit 1999 or 9999 replicate preset.")
        If seed = 0UI Then Throw New ArgumentOutOfRangeException(NameOf(seed), "The versioned xorshift generator requires a nonzero seed.")
        Me.B = replicates
        Me.Seed = seed
    End Sub
    Public ReadOnly Property B As Integer
    Public ReadOnly Property Seed As UInteger
    Public ReadOnly Property Version As String
        Get
            Return AlgorithmVersion
        End Get
    End Property
End Class

''' <summary>Request-owned deterministic generator. Uniforms are open-interval
''' (UInt32+0.5)/2^32. Standard Box-Muller returns cosine then cached sine.
''' Version and known vectors are part of the calibration contract.</summary>
Public NotInheritable Class KsNormalGenerator
    Private _state As UInteger
    Private _hasSpare As Boolean
    Private _spare As Double
    Public Sub New(seed As UInteger)
        If seed = 0UI Then Throw New ArgumentOutOfRangeException(NameOf(seed))
        _state = seed
    End Sub
    Public Function NextUInt32() As UInteger
        _state = _state Xor (_state << 13)
        _state = _state Xor (_state >> 17)
        _state = _state Xor (_state << 5)
        Return _state
    End Function
    Public Function NextStandardNormal() As Double
        If _hasSpare Then
            _hasSpare = False
            Return _spare
        End If
        Dim u1 = (CDbl(NextUInt32()) + 0.5R) / 4294967296.0R
        Dim u2 = (CDbl(NextUInt32()) + 0.5R) / 4294967296.0R
        Dim radius = Math.Sqrt(-2.0R * Math.Log(u1))
        Dim angle = (2.0R * Math.PI) * u2
        _spare = radius * Math.Sin(angle)
        _hasSpare = True
        Return radius * Math.Cos(angle)
    End Function
End Class

''' <summary>One immutable observed fit, including compensated location/scale parts.
''' These parts avoid discarding representable spread at a large common offset.
''' The chart must evaluate this same stored fit, not refit or reconstruct from a
''' rounded displayed mean. This class intentionally does not implement the fixed-null interface.</summary>
Public NotInheritable Class FittedNormalParameters
    Friend Sub New(origin As Double, scale As Double, scaledMean As Double, scaledStandardDeviation As Double)
        Me.Origin = origin
        Me.Scale = scale
        Me.ScaledMean = scaledMean
        Me.ScaledStandardDeviation = scaledStandardDeviation
        Me.Mean = origin + scale * scaledMean
        Me.StandardDeviation = scale * scaledStandardDeviation
    End Sub
    Public ReadOnly Property Origin As Double
    Public ReadOnly Property Scale As Double
    Public ReadOnly Property ScaledMean As Double
    Public ReadOnly Property ScaledStandardDeviation As Double
    Public ReadOnly Property Mean As Double
    Public ReadOnly Property StandardDeviation As Double
    Public Function Evaluate(x As Double) As Double
        If Double.IsNaN(x) Then Return Double.NaN
        Dim delta = x - Origin
        If Double.IsInfinity(delta) Then Return If(x < Origin, 0.0R, 1.0R)
        Dim z = (delta / Scale - ScaledMean) / ScaledStandardDeviation
        Return Global.BESHStatNG.Core.distributions.PNorm(z)
    End Function
End Class

''' <summary>Separate fitted-null calibration and decision state. Statistic contains
''' no ordinary fixed-null p-value. Wilson bounds concern the binomial exceedance
''' probability b/B, and do not make a near-alpha Monte Carlo decision stable.</summary>
Public NotInheritable Class FittedNormalKsResult
    Friend Sub New(n As Integer, statistic As KsResult, fit As FittedNormalParameters,
                   options As FittedNormalKsOptions, alpha As Double, diagnostic As String,
                   Optional summary As FittedNormalKsSummary = Nothing)
        Me.N = n
        Me.Statistic = statistic
        Me.Fit = fit
        Me.B = options.B
        Me.Seed = options.Seed
        Me.Version = options.Version
        Me.Alpha = alpha
        Me.Diagnostic = diagnostic
        If summary IsNot Nothing Then
            Me.CalibrationAvailable = True
            Me.DecisionAvailable = True
            Me.PValue = summary.PValue
            Me.Reject = summary.PValue <= alpha
            Me.Exceedances = summary.Exceedances
            Me.UncertaintyLower = summary.Lower
            Me.UncertaintyUpper = summary.Upper
            Me.NearAlpha = summary.Lower <= alpha AndAlso alpha <= summary.Upper
        End If
    End Sub
    Public ReadOnly Property N As Integer
    Public ReadOnly Property Statistic As KsResult
    Public ReadOnly Property Fit As FittedNormalParameters
    Public ReadOnly Property Mean As Nullable(Of Double)
        Get
            If Fit Is Nothing Then Return Nothing
            Return Fit.Mean
        End Get
    End Property
    Public ReadOnly Property StandardDeviation As Nullable(Of Double)
        Get
            If Fit Is Nothing Then Return Nothing
            Return Fit.StandardDeviation
        End Get
    End Property
    Public ReadOnly Property StatisticAvailable As Boolean
        Get
            Return Statistic IsNot Nothing AndAlso Statistic.StatisticAvailable
        End Get
    End Property
    Public ReadOnly Property CalibrationAvailable As Boolean
    Public ReadOnly Property DecisionAvailable As Boolean
    Public ReadOnly Property PValue As Nullable(Of Double)
    Public ReadOnly Property Reject As Nullable(Of Boolean)
    Public ReadOnly Property B As Integer
    Public ReadOnly Property Exceedances As Nullable(Of Integer)
    Public ReadOnly Property Seed As UInteger
    Public ReadOnly Property Version As String
    Public ReadOnly Property Alpha As Double
    Public ReadOnly Property Diagnostic As String
    Public ReadOnly Property NearAlpha As Boolean
    Public ReadOnly Property UncertaintyLower As Nullable(Of Double)
    Public ReadOnly Property UncertaintyUpper As Nullable(Of Double)
    Public ReadOnly Property Resolution As Double
        Get
            Return 1.0R / (B + 1.0R)
        End Get
    End Property
    Public ReadOnly Property CalibrationMethod As String
        Get
            If Statistic IsNot Nothing AndAlso Statistic.HasTies Then
                Return If(CalibrationAvailable, "Approximate refitted-normal Monte Carlo (continuous reference; ties); inclusive exceedance; plus-one p", "Unavailable refitted-normal Monte Carlo (ties)")
            End If
            Return "Refitted normal parametric Monte Carlo; inclusive exceedance; plus-one p"
        End Get
    End Property
    Public ReadOnly Property UncertaintyMethod As String
        Get
            Return "95% Wilson score interval for binomial exceedance probability b/B"
        End Get
    End Property
    Public ReadOnly Property NullMode As String
        Get
            Return "Fitted normal (mean and unbiased sample SD estimated)"
        End Get
    End Property
End Class

Friend NotInheritable Class FittedNormalKsSummary
    ''' <summary>Restores stored calibration facts for the explicitly versioned portable contract; performs no calibration.</summary>
    Friend Sub New(exceedances As Integer, probability As Double, lowerBound As Double, upperBound As Double)
        Me.Exceedances = exceedances : Me.PValue = probability : Me.Lower = lowerBound : Me.Upper = upperBound
    End Sub
    Friend Sub New(b As Integer, total As Integer)
        Exceedances = b
        PValue = (b + 1.0R) / (total + 1.0R)
        Dim z = 1.959963984540054R, z2 = z * z, phat = CDbl(b) / total
        Dim denominator = 1.0R + z2 / total
        Dim centre = (phat + z2 / (2.0R * total)) / denominator
        Dim half = z * Math.Sqrt(phat * (1.0R - phat) / total + z2 / (4.0R * total * CDbl(total))) / denominator
        Lower = Math.Max(0.0R, centre - half)
        Upper = Math.Min(1.0R, centre + half)
    End Sub
    Friend ReadOnly Exceedances As Integer
    Friend ReadOnly PValue As Double
    Friend ReadOnly Lower As Double
    Friend ReadOnly Upper As Double
End Class

''' <summary>One Normality request owns one session. Equal n/B/seed/version groups
''' reuse the same completed simulation distribution. No sample/cache is global or
''' persistent. Total generated observations, not just the largest group, are capped.
''' At most one n-vector and B statistics per distinct completed calibration are held.</summary>
Public NotInheritable Class FittedNormalKsSession
    Public Const DefaultMaximumGeneratedObservations As Long = 20000000L
    Private ReadOnly _cache As New Dictionary(Of String, Double())(StringComparer.Ordinal)
    Private ReadOnly _progress As IProgressReporter
    Public Sub New(Optional maximumGeneratedObservations As Long = DefaultMaximumGeneratedObservations,
                   Optional progress As IProgressReporter = Nothing)
        If maximumGeneratedObservations < 0 OrElse maximumGeneratedObservations > DefaultMaximumGeneratedObservations Then Throw New ArgumentOutOfRangeException(NameOf(maximumGeneratedObservations), "The request budget may be reduced but cannot exceed 20000000 generated observations.")
        Me.MaximumGeneratedObservations = maximumGeneratedObservations
        _progress = progress
    End Sub
    Public ReadOnly Property MaximumGeneratedObservations As Long
    Public ReadOnly Property GeneratedObservationCount As Long
        Get
            Return _generated
        End Get
    End Property
    Private _generated As Long
    Public ReadOnly Property CachedCalibrationCount As Integer
        Get
            Return _cache.Count
        End Get
    End Property
    Friend Function TryCalibration(n As Integer, options As FittedNormalKsOptions, cancellation As CancellationToken,
                                   ByRef distribution As Double(), ByRef diagnostic As String) As Boolean
        cancellation.ThrowIfCancellationRequested()
        Dim key = n.ToString(CultureInfo.InvariantCulture) & ":" & options.B.ToString(CultureInfo.InvariantCulture) & ":" & options.Seed.ToString(CultureInfo.InvariantCulture) & ":" & options.Version
        If _cache.TryGetValue(key, distribution) Then Return True
        Dim required = CLng(n) * options.B
        If required > MaximumGeneratedObservations - _generated Then
            diagnostic = "Monte Carlo calibration unavailable: per-request budget of " & MaximumGeneratedObservations.ToString(CultureInfo.InvariantCulture) & " generated observations would be exceeded; no faster preset was substituted."
            Return False
        End If
        Dim rng As New KsNormalGenerator(options.Seed), sample(n - 1) As Double, distances(options.B - 1) As Double
        For replicate = 0 To options.B - 1
            cancellation.ThrowIfCancellationRequested()
            For i = 0 To n - 1
                sample(i) = rng.NextStandardNormal()
            Next
            _generated += n
            Dim fit = FittedNormalKs.FitSample(sample)
            If fit Is Nothing Then
                diagnostic = "Monte Carlo calibration unavailable: a replicate had unresolved fitted spread; no partial calibration was retained."
                Return False
            End If
            Array.Sort(sample)
            distances(replicate) = KolmogorovSmirnov.StatisticMagnitudeSorted(sample, New FittedNormalKs.SnapshotCdf(fit))
            If Double.IsNaN(distances(replicate)) OrElse Double.IsInfinity(distances(replicate)) OrElse distances(replicate) < 0 OrElse distances(replicate) > 1 Then
                diagnostic = "Monte Carlo calibration unavailable: unresolved replicate statistic; no partial calibration was retained."
                Return False
            End If
            If (replicate + 1) Mod 32 = 0 OrElse replicate = options.B - 1 Then _progress?.Report(CInt((replicate + 1L) * 100L \ options.B), "Refitted normal KS Monte Carlo")
        Next
        cancellation.ThrowIfCancellationRequested()
        Array.Sort(distances)
        cancellation.ThrowIfCancellationRequested()
        _cache.Add(key, distances)
        distribution = distances
        Return True
    End Function
End Class

Public NotInheritable Class FittedNormalKs
    Private Sub New()
    End Sub
    Public Shared Function Compute(values As Double(), Optional options As FittedNormalKsOptions = Nothing,
                                   Optional alpha As Double = 0.05R, Optional session As FittedNormalKsSession = Nothing,
                                   Optional cancellation As CancellationToken = Nothing) As FittedNormalKsResult
        cancellation.ThrowIfCancellationRequested()
        options = If(options, New FittedNormalKsOptions())
        Dim n = If(values Is Nothing, 0, values.Length)
        If Double.IsNaN(alpha) OrElse Double.IsInfinity(alpha) OrElse alpha <= 0 OrElse alpha >= 1 Then Return New FittedNormalKsResult(n, Nothing, Nothing, options, alpha, "Alpha must be finite and strictly between zero and one.")
        If n < 5 OrElse n > 10000 Then Return New FittedNormalKsResult(n, Nothing, Nothing, options, alpha, "Fitted normal KS requires 5 through 10000 admitted finite observations per group.")
        Dim snapshot = DirectCast(values.Clone(), Double())
        Dim fit = FitSample(snapshot)
        If fit Is Nothing Then Return New FittedNormalKsResult(n, Nothing, Nothing, options, alpha, "Fitted normal KS unavailable: observations are nonfinite, constant, or fitted spread/parameters are not finitely resolved.")
        Dim statistic = KolmogorovSmirnov.ComputeStatistic(snapshot, New SnapshotCdf(fit), alpha, cancellation)
        If Not statistic.StatisticAvailable Then Return New FittedNormalKsResult(n, statistic, fit, options, alpha, statistic.Diagnostic)
        Dim tieWarning = If(statistic.HasTies, " Exact repeated observations (ties) detected. Any p-value and nominal decision use an unrounded continuous reference and are approximate; measurement rounding or discreteness may materially affect validity. No rounding or discrete model has been fitted. Monte Carlo uncertainty measures simulation error, not the potentially larger model error from ties, rounding or discreteness.", "")
        session = If(session, New FittedNormalKsSession())
        Dim simulated As Double() = Nothing, diagnostic As String = Nothing
        If Not session.TryCalibration(n, options, cancellation, simulated, diagnostic) Then Return New FittedNormalKsResult(n, statistic, fit, options, alpha, diagnostic & tieWarning)
        Dim summary = Summarize(statistic.D, simulated)
        Dim note = "Independent identically distributed continuous normal observations assumed; mean and unbiased SD refitted in every replicate. Monte Carlo p is not an exact/classical KS or SPSS/nortest p."
        If summary.Lower <= alpha AndAlso alpha <= summary.Upper Then note &= " Monte Carlo uncertainty straddles alpha; the stored p decision is not claimed stable."
        Return New FittedNormalKsResult(n, statistic, fit, options, alpha, note & tieWarning, summary)
    End Function
    Friend Shared Function Summarize(observedD As Double, sortedDistances As Double()) As FittedNormalKsSummary
        Dim lo = 0, hi = sortedDistances.Length
        While lo < hi
            Dim middle = lo + (hi - lo) \ 2
            If sortedDistances(middle) < observedD Then lo = middle + 1 Else hi = middle
        End While
        Return New FittedNormalKsSummary(sortedDistances.Length - lo, sortedDistances.Length)
    End Function
    Friend Shared Function FitSample(values As Double()) As FittedNormalParameters
        If values Is Nothing OrElse values.Length < 2 Then Return Nothing
        Dim smallest = Double.PositiveInfinity, largest = Double.NegativeInfinity
        For Each x In values
            If Double.IsNaN(x) OrElse Double.IsInfinity(x) Then Return Nothing
            smallest = Math.Min(smallest, x)
            largest = Math.Max(largest, x)
        Next
        If smallest = largest Then Return Nothing
        Dim origin = smallest / 2.0R + largest / 2.0R
        Dim scale = Math.Max(Math.Abs(smallest - origin), Math.Abs(largest - origin))
        If scale <= 0 OrElse Double.IsInfinity(scale) Then Return Nothing
        Dim total = 0.0R, compensation = 0.0R
        For Each x In values
            AddCompensated(total, compensation, (x - origin) / scale)
        Next
        Dim mean = total / values.Length
        total = 0 : compensation = 0
        For Each x In values
            Dim d = (x - origin) / scale - mean
            AddCompensated(total, compensation, d * d)
        Next
        Dim sd = Math.Sqrt(total / (values.Length - 1.0R))
        If sd <= 0 OrElse Double.IsInfinity(sd) OrElse Double.IsNaN(sd) Then Return Nothing
        Dim result As New FittedNormalParameters(origin, scale, mean, sd)
        If Double.IsInfinity(result.Mean) OrElse Double.IsNaN(result.Mean) OrElse Double.IsInfinity(result.StandardDeviation) OrElse result.StandardDeviation <= 0 Then Return Nothing
        Return result
    End Function
    Private Shared Sub AddCompensated(ByRef sum As Double, ByRef compensation As Double, value As Double)
        Dim adjusted = value - compensation, nextSum = sum + adjusted
        compensation = (nextSum - sum) - adjusted
        sum = nextSum
    End Sub
    Friend NotInheritable Class SnapshotCdf
        Implements IFixedContinuousCdf
        Private ReadOnly _fit As FittedNormalParameters
        Friend Sub New(fit As FittedNormalParameters)
            _fit = fit
        End Sub
        Public ReadOnly Property Identity As String Implements IFixedContinuousCdf.Identity
            Get
                Return "Fitted normal; statistic only, separately refitted Monte Carlo calibration"
            End Get
        End Property
        Public ReadOnly Property ParameterDescription As String Implements IFixedContinuousCdf.ParameterDescription
            Get
                Return "mean=" & _fit.Mean.ToString("R", CultureInfo.InvariantCulture) & "; unbiased SD=" & _fit.StandardDeviation.ToString("R", CultureInfo.InvariantCulture)
            End Get
        End Property
        Public ReadOnly Property Provenance As String Implements IFixedContinuousCdf.Provenance
            Get
                Return "Observed sample fit once; stored compensated location/scale; no ordinary fixed-null p"
            End Get
        End Property
        Public ReadOnly Property IsContinuous As Boolean Implements IFixedContinuousCdf.IsContinuous
            Get
                Return True
            End Get
        End Property
        Public Function Evaluate(x As Double) As Double Implements IFixedContinuousCdf.Evaluate
            Return _fit.Evaluate(x)
        End Function
    End Class
End Class
