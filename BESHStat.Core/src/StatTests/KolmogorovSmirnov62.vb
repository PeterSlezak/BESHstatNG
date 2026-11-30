Option Explicit On
Option Strict On

Imports System
Imports System.Globalization
Imports System.Linq
Imports System.Threading

''' <summary>An independently specified, immutable continuous CDF. IsContinuous is a
''' caller attestation: checking finitely many sample points does not certify continuity
''' or that an arbitrary function is a distribution. Discrete/fitted nulls are unsupported.</summary>
Public Interface IFixedContinuousCdf62
    ReadOnly Property Identity As String
    ReadOnly Property ParameterDescription As String
    ReadOnly Property Provenance As String
    ReadOnly Property IsContinuous As Boolean
    Function Evaluate(x As Double) As Double
End Interface

Public NotInheritable Class FixedNormalCdf62
    Implements IFixedContinuousCdf62
    Public Sub New(mean As Double, standardDeviation As Double)
        Me.Mean = mean : Me.StandardDeviation = standardDeviation
    End Sub
    Public ReadOnly Property Mean As Double
    Public ReadOnly Property StandardDeviation As Double
    Public ReadOnly Property Identity As String Implements IFixedContinuousCdf62.Identity
        Get
            Return "Fixed normal"
        End Get
    End Property
    Public ReadOnly Property ParameterDescription As String Implements IFixedContinuousCdf62.ParameterDescription
        Get
            Return String.Format(CultureInfo.InvariantCulture, "mean={0:R}; SD={1:R}", Mean, StandardDeviation)
        End Get
    End Property
    Public ReadOnly Property Provenance As String Implements IFixedContinuousCdf62.Provenance
        Get
            Return "Parameters specified independently of the observations; iid continuous null."
        End Get
    End Property
    Public ReadOnly Property IsContinuous As Boolean Implements IFixedContinuousCdf62.IsContinuous
        Get
            Return KolmogorovSmirnov62.Finite(Mean) AndAlso KolmogorovSmirnov62.Finite(StandardDeviation) AndAlso StandardDeviation > 0
        End Get
    End Property
    Public Function Evaluate(x As Double) As Double Implements IFixedContinuousCdf62.Evaluate
        If Not IsContinuous OrElse Not KolmogorovSmirnov62.Finite(x) Then Return Double.NaN
        Dim difference = x - Mean
        Dim z = If(KolmogorovSmirnov62.Finite(difference), difference / StandardDeviation, x / StandardDeviation - Mean / StandardDeviation)
        Return Global.BESHStatNG.Core.distributions.PNorm(z)
    End Function
End Class

Public NotInheritable Class FixedUniformCdf62
    Implements IFixedContinuousCdf62
    Public Sub New(lower As Double, upper As Double)
        Me.Lower = lower : Me.Upper = upper
    End Sub
    Public ReadOnly Property Lower As Double
    Public ReadOnly Property Upper As Double
    Public ReadOnly Property Identity As String Implements IFixedContinuousCdf62.Identity
        Get
            Return "Fixed continuous uniform"
        End Get
    End Property
    Public ReadOnly Property ParameterDescription As String Implements IFixedContinuousCdf62.ParameterDescription
        Get
            Return String.Format(CultureInfo.InvariantCulture, "lower={0:R}; upper={1:R}", Lower, Upper)
        End Get
    End Property
    Public ReadOnly Property Provenance As String Implements IFixedContinuousCdf62.Provenance
        Get
            Return "Bounds specified independently of the observations; iid continuous null."
        End Get
    End Property
    Public ReadOnly Property IsContinuous As Boolean Implements IFixedContinuousCdf62.IsContinuous
        Get
            Return KolmogorovSmirnov62.Finite(Lower) AndAlso KolmogorovSmirnov62.Finite(Upper) AndAlso Upper > Lower
        End Get
    End Property
    Public Function Evaluate(x As Double) As Double Implements IFixedContinuousCdf62.Evaluate
        If Not IsContinuous OrElse Not KolmogorovSmirnov62.Finite(x) Then Return Double.NaN
        If x <= Lower Then Return 0
        If x >= Upper Then Return 1
        Dim width = Upper - Lower
        If KolmogorovSmirnov62.Finite(width) Then Return (x - Lower) / width
        Return (x / 2 - Lower / 2) / (Upper / 2 - Lower / 2)
    End Function
End Class

''' <summary>Owned observation snapshot and an independently specified immutable CDF.
''' Custom evaluator implementations must honor the interface's immutability contract.</summary>
Public NotInheritable Class KsRequest62
    Private ReadOnly _values As Double()
    Public Sub New(values As Double(), cdf As IFixedContinuousCdf62, Optional alpha As Double = 0.05)
        _values = If(values Is Nothing, Nothing, DirectCast(values.Clone(), Double()))
        Me.Cdf = cdf : Me.Alpha = alpha
    End Sub
    Public ReadOnly Property Values As Double()
        Get
            Return If(_values Is Nothing, Nothing, DirectCast(_values.Clone(), Double()))
        End Get
    End Property
    Public ReadOnly Property Cdf As IFixedContinuousCdf62
    Public ReadOnly Property Alpha As Double
End Class

Public NotInheritable Class KsWitness62
    Private ReadOnly _ordinals As Integer()
    Friend Sub New(x As Double, empirical As Double, reference As Double, direction As String, ordinals As Integer(), globalMaximum As Boolean)
        Me.X = x : Me.Empirical = empirical : Me.Reference = reference : Me.Direction = direction : Me.IsGlobalMaximum = globalMaximum
        _ordinals = DirectCast(ordinals.Clone(), Integer())
    End Sub
    Public ReadOnly Property X As Double
    Public ReadOnly Property Empirical As Double
    Public ReadOnly Property Reference As Double
    ''' <summary>"+": empirical right limit above reference; "-": reference above empirical left limit.</summary>
    Public ReadOnly Property Direction As String
    Public ReadOnly Property IsGlobalMaximum As Boolean
    ''' <summary>One-based positions in the original admitted vector, not source rows.</summary>
    Public ReadOnly Property Ordinals As Integer()
        Get
            Return DirectCast(_ordinals.Clone(), Integer())
        End Get
    End Property
End Class

Public NotInheritable Class KsResult62
    Private ReadOnly _original As Double(), _sorted As Double(), _cdf As Double(), _ordinals As Integer()
    Friend Sub New(original As Double(), sorted As Double(), ordinals As Integer(), cdf As Double(), alpha As Double,
                   descriptor As KsNullDescriptor62, positive As KsWitness62, negative As KsWitness62,
                   dplus As Double, dminus As Double, ties As Boolean, probability As Double?, method As String, diagnostic As String)
        _original = If(original Is Nothing, Array.Empty(Of Double)(), DirectCast(original.Clone(), Double()))
        _sorted = If(sorted Is Nothing, Array.Empty(Of Double)(), DirectCast(sorted.Clone(), Double()))
        _ordinals = If(ordinals Is Nothing, Array.Empty(Of Integer)(), DirectCast(ordinals.Clone(), Integer()))
        _cdf = If(cdf Is Nothing, Array.Empty(Of Double)(), DirectCast(cdf.Clone(), Double()))
        Me.Alpha = alpha : Me.PositiveWitness = positive : Me.NegativeWitness = negative
        Me.DPlus = dplus : Me.DMinus = dminus : Me.D = Math.Max(dplus, dminus) : Me.HasTies = ties
        Me.PValue = probability : Me.CalibrationMethod = method : Me.Diagnostic = diagnostic
        If descriptor IsNot Nothing Then
            Me.NullIdentity = descriptor.Identity : Me.NullParameters = descriptor.Parameters : Me.NullProvenance = descriptor.Provenance
            Me.Mean = descriptor.Mean : Me.StandardDeviation = descriptor.StandardDeviation
            Me.UniformLower = descriptor.UniformLower : Me.UniformUpper = descriptor.UniformUpper
        End If
        If probability.HasValue Then Me.Reject = probability.Value <= alpha
    End Sub
    Public ReadOnly Property N As Integer
        Get
            Return _original.Length
        End Get
    End Property
    Public ReadOnly Property OriginalValues As Double()
        Get
            Return DirectCast(_original.Clone(), Double())
        End Get
    End Property
    Public ReadOnly Property SortedValues As Double()
        Get
            Return DirectCast(_sorted.Clone(), Double())
        End Get
    End Property
    Public ReadOnly Property SortedOrdinals As Integer()
        Get
            Return DirectCast(_ordinals.Clone(), Integer())
        End Get
    End Property
    Public ReadOnly Property CdfValues As Double()
        Get
            Return DirectCast(_cdf.Clone(), Double())
        End Get
    End Property
    Public ReadOnly Property StatisticAvailable As Boolean
        Get
            Return PositiveWitness IsNot Nothing AndAlso NegativeWitness IsNot Nothing
        End Get
    End Property
    Public ReadOnly Property CalibrationAvailable As Boolean
        Get
            Return StatisticAvailable AndAlso PValue.HasValue
        End Get
    End Property
    Public ReadOnly Property DecisionAvailable As Boolean
        Get
            Return CalibrationAvailable AndAlso Reject.HasValue
        End Get
    End Property
    Public ReadOnly Property NullIdentity As String = ""
    Public ReadOnly Property NullParameters As String = ""
    Public ReadOnly Property NullProvenance As String = ""
    Public ReadOnly Property Mean As Double?
    Public ReadOnly Property StandardDeviation As Double?
    Public ReadOnly Property UniformLower As Double?
    Public ReadOnly Property UniformUpper As Double?
    Public ReadOnly Property Alpha As Double
    Public ReadOnly Property DPlus As Double
    Public ReadOnly Property DMinus As Double
    Public ReadOnly Property D As Double
    Public ReadOnly Property HasTies As Boolean
    Public ReadOnly Property PositiveWitness As KsWitness62
    Public ReadOnly Property NegativeWitness As KsWitness62
    Public ReadOnly Property PValue As Double?
    Public ReadOnly Property Reject As Boolean?
    Public ReadOnly Property CalibrationMethod As String
    Public ReadOnly Property Diagnostic As String
End Class

Friend NotInheritable Class KsNullDescriptor62
    Friend Identity As String = "", Parameters As String = "", Provenance As String = ""
    Friend Mean As Double?, StandardDeviation As Double?, UniformLower As Double?, UniformUpper As Double?
End Class

''' <summary>Two-sided one-sample KS against an independently specified continuous CDF.
''' Published MTW matrix equations are implemented independently, in local double-double
''' arithmetic for n<=99. This bounded domain needs no exponent scaling (H^n <= about e^99).
''' Disjoint positive Smirnov tails are used only when D>=1/2. n>=100 uses the limiting
''' Kolmogorov distribution, without a finite-n correction or fitted-null substitution.</summary>
Public NotInheritable Class KolmogorovSmirnov62
    Private Sub New()
    End Sub
    Public Const MaximumObservations As Integer = 10000
    Public Const MaximumExactN As Integer = 99
    Private Const MaximumMatrixProducts As Long = 12000000
    Private Const TieWarning As String = "Exact repeated observations (ties) detected. Any p-value and nominal decision use an unrounded continuous reference and are approximate; measurement rounding or discreteness may materially affect validity. No rounding or discrete model has been fitted. The limiting-law approximation can be inaccurate at small N and with all-equal or heavily rounded samples."
    Public Shared Function Compute(request As KsRequest62, Optional cancellation As CancellationToken = Nothing) As KsResult62
        cancellation.ThrowIfCancellationRequested()
        If request Is Nothing Then Return Invalid(Nothing, Double.NaN, Nothing, "A fixed continuous-CDF request is required.")
        Return Compute(request.Values, request.Cdf, request.Alpha, cancellation)
    End Function
    Public Shared Function Compute(values As Double(), cdf As IFixedContinuousCdf62, Optional alpha As Double = 0.05,
                                   Optional cancellation As CancellationToken = Nothing) As KsResult62
        Return Analyze(values, cdf, alpha, True, cancellation)
    End Function
    Public Shared Function ComputeStatistic(values As Double(), cdf As IFixedContinuousCdf62, Optional alpha As Double = 0.05,
                                            Optional cancellation As CancellationToken = Nothing) As KsResult62
        Return Analyze(values, cdf, alpha, False, cancellation)
    End Function
    Friend Shared Function Finite(value As Double) As Boolean
        Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
    End Function
    Private Shared Function Invalid(values As Double(), alpha As Double, descriptor As KsNullDescriptor62, diagnostic As String) As KsResult62
        Return New KsResult62(values, Nothing, Nothing, Nothing, alpha, descriptor, Nothing, Nothing, Double.NaN, Double.NaN, False, Nothing, "Unavailable", diagnostic)
    End Function
    Private Shared Function Analyze(values As Double(), cdf As IFixedContinuousCdf62, alpha As Double, calibrate As Boolean, cancellation As CancellationToken) As KsResult62
        cancellation.ThrowIfCancellationRequested()
        Dim original = If(values Is Nothing, Nothing, DirectCast(values.Clone(), Double()))
        If Not Finite(alpha) OrElse alpha <= 0 OrElse alpha >= 1 Then Return Invalid(original, alpha, Nothing, "Alpha must be finite and strictly between zero and one.")
        If original Is Nothing OrElse original.Length = 0 OrElse original.Length > MaximumObservations Then Return Invalid(original, alpha, Nothing, "KS requires 1 to 10000 admitted observations.")
        If original.Any(Function(x) Not Finite(x)) Then Return Invalid(original, alpha, Nothing, "Every admitted observation must be finite; no omission or jitter is performed.")
        Dim descriptor As KsNullDescriptor62 = Nothing
        Try
            If cdf Is Nothing OrElse Not cdf.IsContinuous Then Return Invalid(original, alpha, Nothing, "A valid independently specified continuous null is required; discrete nulls and invalid parameters are unsupported.")
            descriptor = New KsNullDescriptor62 With {.Identity = cdf.Identity, .Parameters = cdf.ParameterDescription, .Provenance = cdf.Provenance}
            If String.IsNullOrWhiteSpace(descriptor.Identity) OrElse String.IsNullOrWhiteSpace(descriptor.Provenance) Then Return Invalid(original, alpha, descriptor, "The fixed CDF must identify its distribution and independent parameter provenance.")
            Dim normal = TryCast(cdf, FixedNormalCdf62)
            If normal IsNot Nothing Then descriptor.Mean = normal.Mean : descriptor.StandardDeviation = normal.StandardDeviation
            Dim uniform = TryCast(cdf, FixedUniformCdf62)
            If uniform IsNot Nothing Then descriptor.UniformLower = uniform.Lower : descriptor.UniformUpper = uniform.Upper
            Dim ordinals = Enumerable.Range(0, original.Length).OrderBy(Function(i) original(i)).ThenBy(Function(i) i).Select(Function(i) i + 1).ToArray()
            Dim sorted = ordinals.Select(Function(i) original(i - 1)).ToArray()
            Dim f(sorted.Length - 1) As Double, ties = False, saturatedNormal = False
            For i = 0 To sorted.Length - 1
                cancellation.ThrowIfCancellationRequested()
                f(i) = cdf.Evaluate(sorted(i))
                If Not Finite(f(i)) OrElse f(i) < 0 OrElse f(i) > 1 Then Return Invalid(original, alpha, descriptor, "The fixed CDF returned a nonfinite or out-of-[0,1] probability.")
                If i > 0 Then
                    If f(i) < f(i - 1) OrElse (sorted(i) = sorted(i - 1) AndAlso f(i) <> f(i - 1)) Then Return Invalid(original, alpha, descriptor, "Observed fixed-CDF evaluations are nonmonotone or inconsistent at an identical value.")
                    If sorted(i) = sorted(i - 1) Then ties = True
                End If
                If normal IsNot Nothing AndAlso (f(i) = 0 OrElse f(i) = 1) Then saturatedNormal = True
            Next
            Dim plus = Double.NegativeInfinity, minus = Double.NegativeInfinity, positiveStart = 0, positiveEnd = 0, negativeStart = 0, negativeEnd = 0
            Dim first = 0
            While first < sorted.Length
                Dim last = first
                While last + 1 < sorted.Length AndAlso sorted(last + 1) = sorted(first)
                    last += 1
                End While
                Dim dp = (last + 1) / CDbl(sorted.Length) - f(first), dm = f(first) - first / CDbl(sorted.Length)
                If dp > plus Then plus = dp : positiveStart = first : positiveEnd = last
                If dm > minus Then minus = dm : negativeStart = first : negativeEnd = last
                first = last + 1
            End While
            Dim d = Math.Max(plus, minus)
            Dim positive = New KsWitness62(sorted(positiveStart), (positiveEnd + 1) / CDbl(sorted.Length), f(positiveStart), "+", ordinals.Skip(positiveStart).Take(positiveEnd - positiveStart + 1).ToArray(), plus = d)
            Dim negative = New KsWitness62(sorted(negativeStart), negativeStart / CDbl(sorted.Length), f(negativeStart), "-", ordinals.Skip(negativeStart).Take(negativeEnd - negativeStart + 1).ToArray(), minus = d)
            Dim probability As Double? = Nothing, method = "Statistic only", diagnostic = "Calibration was not requested; no ordinary KS p-value is attached to a fitted-null statistic."
            If calibrate Then
                If saturatedNormal Then
                    method = "Unavailable"
                    diagnostic = "The normal CDF saturated at zero or one for a finite observation; probability calibration is numerically unresolved."
                    If ties Then diagnostic &= " " & TieWarning
                ElseIf ties Then
                    probability = AsymptoticSurvival(Math.Sqrt(sorted.Length) * d)
                    method = If(probability.HasValue, "Approximate two-sided KS (continuous Kolmogorov limit; ties)", "Unavailable")
                    diagnostic = If(probability.HasValue, "The nominal decision uses stored unrounded p <= alpha. ", "Limiting-law probability is numerically unresolved; no p-value or decision is reported. ") & TieWarning
                Else
                    probability = SurvivalProbability(sorted.Length, d, cancellation)
                    method = If(sorted.Length <= MaximumExactN, "Finite-sample exact two-sided KS (MTW/direct disjoint tail)", "Asymptotic two-sided KS (Kolmogorov limit)")
                    diagnostic = If(probability.HasValue, "iid observations and a fully specified continuous null are assumed; nonrejection does not establish the null. Statistical exactness is not a binary64 error certificate.", "Probability calibration is numerically unresolved in the bounded method; no p-value or decision is reported.")
                End If
            End If
            cancellation.ThrowIfCancellationRequested()
            Return New KsResult62(original, sorted, ordinals, f, alpha, descriptor, positive, negative, plus, minus, ties, probability, method, diagnostic)
        Catch ex As OperationCanceledException
            Throw
        Catch ex As Exception
            Return Invalid(original, alpha, descriptor, "The supplied fixed-CDF contract or bounded numerical evaluation failed; no partial inference is reported.")
        End Try
    End Function
    ''' <summary>Allocation-free internal replicate statistic. Input is sorted and caller-owned.
    ''' The same right/left rank formula is used as for the observed tie-block endpoints.</summary>
    Friend Shared Function StatisticMagnitudeSorted(sortedValues As Double(), cdf As IFixedContinuousCdf62) As Double
        If sortedValues Is Nothing OrElse sortedValues.Length = 0 OrElse cdf Is Nothing Then Return Double.NaN
        Dim result = 0.0, previous = 0.0
        For i = 0 To sortedValues.Length - 1
            Dim f = cdf.Evaluate(sortedValues(i))
            If Not Finite(f) OrElse f < 0 OrElse f > 1 OrElse (i > 0 AndAlso f < previous) Then Return Double.NaN
            result = Math.Max(result, Math.Max((i + 1) / CDbl(sortedValues.Length) - f, f - i / CDbl(sortedValues.Length)))
            previous = f
        Next
        Return result
    End Function
    ''' <summary>Pure calibration seam for independent reference tests. n&lt;100 uses the
    ''' continuous finite-n law; n&gt;=100 uses the stated asymptotic law. Nothing means
    ''' unresolved positive probability, including representational underflow.</summary>
    Friend Shared Function SurvivalProbability(n As Integer, d As Double, Optional cancellation As CancellationToken = Nothing) As Double?
        cancellation.ThrowIfCancellationRequested()
        If n < 1 OrElse n > MaximumObservations OrElse Not Finite(d) OrElse d < 0 OrElse d > 1 Then Return Nothing
        If d >= 1 AndAlso n <= MaximumExactN Then Return 0.0 'Exact finite-n support, not a rounded tiny tail.
        If n <= MaximumExactN Then
            If d <= 0.5 / n Then Return 1.0
            If n = 1 Then Return 2 * (1 - d)
            If d >= 0.5 Then Return DisjointTail(n, d, cancellation)
            Dim cdf = MatrixCdf(n, d, cancellation)
            Dim sf = DD.Subtract(New DD(1), cdf)
            Dim value = sf.Hi + sf.Lo
            'The bounded <=99 matrix uses ~106-bit arithmetic; reserve a conservative
            'absolute 1e-27 complement floor instead of claiming arbitrary precision.
            If Not Finite(value) OrElse value <= 1.0E-27 OrElse value > 1 Then Return Nothing
            Return value
        End If
        Return AsymptoticSurvival(Math.Sqrt(n) * d)
    End Function
    Private Shared Function DisjointTail(n As Integer, d As Double, cancellation As CancellationToken) As Double?
        Dim terms = CInt(Math.Floor(n * (1 - d))), logs(terms) As Double, maximum = Double.NegativeInfinity
        Dim logChoose = 0.0
        For j = 0 To terms
            cancellation.ThrowIfCancellationRequested()
            Dim a = d + j / CDbl(n), b = 1 - d - j / CDbl(n)
            Dim term = Double.NegativeInfinity
            If b > 0 OrElse n = j Then
                term = Math.Log(d) + logChoose + (j - 1) * Math.Log(a)
                If n <> j Then term += (n - j) * Math.Log(b)
            End If
            logs(j) = term : maximum = Math.Max(maximum, term)
            If j < terms Then logChoose += Math.Log(n - j) - Math.Log(j + 1)
        Next
        If Double.IsNegativeInfinity(maximum) Then Return Nothing
        Dim total = 0.0
        For Each term In logs
            total += Math.Exp(term - maximum)
        Next
        Dim probability = Math.Exp(Math.Log(2) + maximum + Math.Log(total))
        If probability <= 0 OrElse Not Finite(probability) OrElse probability > 1 Then Return Nothing
        Return probability
    End Function
    Private Shared Function AsymptoticSurvival(z As Double) As Double?
        If z <= 0 Then Return 1.0
        If z < 0.82 Then
            'Jacobi theta transform: positive CDF terms avoid cancellation of the
            'alternating survival series at small z. Here SF is comfortably nonzero.
            Dim sum = 0.0, scale = Math.PI * Math.PI / (8 * z * z), converged = False
            For k = 1 To 10000
                Dim odd = 2.0 * k - 1, term = Math.Exp(-odd * odd * scale)
                sum += term
                If term = 0 OrElse term <= sum * 2.0E-16 Then converged = True : Exit For
            Next
            If Not converged Then Return Nothing
            Dim result = 1 - Math.Sqrt(2 * Math.PI) / z * sum
            If result <= 0 OrElse result > 1 OrElse Not Finite(result) Then Return Nothing
            Return result
        Else
            'Factor the first exponential so tiny representable tails are retained.
            Dim first = Math.Exp(-2 * z * z)
            If first = 0 Then Return Nothing
            Dim sum = 1.0, converged = False
            For k = 2 To 10000
                Dim term = Math.Exp(-2 * (CDbl(k) * k - 1) * z * z)
                sum += If((k Mod 2) = 0, -term, term)
                If term <= Math.Abs(sum) * 2.0E-16 Then converged = True : Exit For
            Next
            If Not converged Then Return Nothing
            Dim result = 2 * first * sum
            If result <= 0 OrElse result > 1 OrElse Not Finite(result) Then Return Nothing
            Return result
        End If
    End Function
    'Dekker/Knuth error-free transformations. No FMA/runtime-dependent intrinsic.
    'All products in this bounded MTW domain are safely below Double overflow.
    Private Structure DD
        Friend ReadOnly Hi As Double, Lo As Double
        Friend Sub New(high As Double, Optional low As Double = 0)
            Hi = high : Lo = low
        End Sub
        Friend Shared Function Add(a As DD, b As DD) As DD
            Dim s = a.Hi + b.Hi, v = s - a.Hi
            Dim e = (a.Hi - (s - v)) + (b.Hi - v) + a.Lo + b.Lo
            Dim high = s + e
            Return New DD(high, e - (high - s))
        End Function
        Friend Shared Function Subtract(a As DD, b As DD) As DD
            Return Add(a, New DD(-b.Hi, -b.Lo))
        End Function
        Friend Shared Function Multiply(a As DD, b As DD) As DD
            Const splitter As Double = 134217729.0
            Dim product = a.Hi * b.Hi, ca = splitter * a.Hi, cb = splitter * b.Hi
            Dim ah = ca - (ca - a.Hi), al = a.Hi - ah, bh = cb - (cb - b.Hi), bl = b.Hi - bh
            Dim errorValue = ((ah * bh - product) + ah * bl + al * bh) + al * bl
            errorValue += a.Hi * b.Lo + a.Lo * b.Hi + a.Lo * b.Lo
            Dim high = product + errorValue
            Return New DD(high, errorValue - (high - product))
        End Function
        Friend Shared Function Divide(a As DD, divisor As Double) As DD
            Dim quotient = a.Hi / divisor
            Dim residual = Subtract(a, Multiply(New DD(quotient), New DD(divisor)))
            Return Add(New DD(quotient), New DD((residual.Hi + residual.Lo) / divisor))
        End Function
    End Structure
    Private Shared Function MatrixCdf(n As Integer, d As Double, cancellation As CancellationToken) As DD
        Dim nd = DD.Multiply(New DD(n), New DD(d)), k = CInt(Math.Ceiling(nd.Hi))
        If nd.Hi = k AndAlso nd.Lo > 0 Then k += 1
        Dim m = 2 * k - 1, h = DD.Subtract(New DD(k), nd), matrix(m - 1, m - 1) As DD
        For i = 0 To m - 1
            For j = 0 To m - 1
                Dim exponent = i - j + 1
                If exponent >= 0 Then
                    Dim value As New DD(1)
                    For factorial = 2 To exponent
                        value = DD.Divide(value, factorial)
                    Next
                    matrix(i, j) = value
                End If
            Next
        Next
        Dim power As New DD(1), factorialPower As New DD(1)
        For i = 0 To m - 1
            power = DD.Multiply(power, h) : factorialPower = DD.Divide(power, 1)
            For factorial = 2 To i + 1
                factorialPower = DD.Divide(factorialPower, factorial)
            Next
            matrix(i, 0) = DD.Subtract(matrix(i, 0), factorialPower)
            matrix(m - 1, m - i - 1) = DD.Subtract(matrix(m - 1, m - i - 1), factorialPower)
        Next
        Dim corner = DD.Subtract(DD.Multiply(New DD(2), h), New DD(1))
        If corner.Hi > 0 OrElse (corner.Hi = 0 AndAlso corner.Lo > 0) Then
            Dim value As New DD(1)
            For i = 1 To m
                value = DD.Divide(DD.Multiply(value, corner), i)
            Next
            matrix(m - 1, 0) = DD.Add(matrix(m - 1, 0), value)
        End If
        Dim result(m - 1, m - 1) As DD
        For i = 0 To m - 1
            result(i, i) = New DD(1)
        Next
        Dim exponentN = n, work As Long = 0
        While exponentN > 0
            cancellation.ThrowIfCancellationRequested()
            If (exponentN Mod 2) = 1 Then result = MatrixMultiply(result, matrix, m, work, cancellation)
            exponentN = exponentN \ 2
            If exponentN > 0 Then matrix = MatrixMultiply(matrix, matrix, m, work, cancellation)
        End While
        Dim probability = result(k - 1, k - 1)
        For i = 1 To n
            probability = DD.Divide(DD.Multiply(probability, New DD(i)), n)
        Next
        Return probability
    End Function
    Private Shared Function MatrixMultiply(a As DD(,), b As DD(,), m As Integer, ByRef work As Long, cancellation As CancellationToken) As DD(,)
        Dim result(m - 1, m - 1) As DD
        For i = 0 To m - 1
            cancellation.ThrowIfCancellationRequested()
            For j = 0 To m - 1
                Dim sum As New DD(0)
                For k = 0 To m - 1
                    work += 1
                    If work > MaximumMatrixProducts Then Throw New InvalidOperationException("Bounded exact matrix work exceeded.")
                    If a(i, k).Hi <> 0 OrElse a(i, k).Lo <> 0 Then sum = DD.Add(sum, DD.Multiply(a(i, k), b(k, j)))
                Next
                result(i, j) = sum
            Next
        Next
        Return result
    End Function
End Class
