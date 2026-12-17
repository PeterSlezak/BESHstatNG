Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Numerics
Imports System.Threading
Imports BESHStatNG.Core.DataManagement

Namespace nonparametric
    Friend NotInheritable Class TheilSenNumerics
        Private Const MaximumObservations As Integer = 50000
        Private Const MaximumSlopeSlots As Long = 4000000L

        Private Sub New()
        End Sub

        Friend Shared Function Fit(data As Double(,), alpha As Double, cancellation As CancellationToken) As TheilSenResults
            cancellation.ThrowIfCancellationRequested()
            Dim result As New TheilSenResults With {.alpha = alpha}
            Dim n = data.GetLength(0)
            If n < 2 OrElse data.GetLength(1) <> 2 Then
                result.Diagnostic = "Select at least two complete predictor and response pairs."
                Return result
            End If
            If n > MaximumObservations Then
                result.Diagnostic = "The Theil-Sen observation budget has been exceeded."
                Return result
            End If

            Dim originalX = ArrayUtilities.GetColumn(data, 1), originalY = ArrayUtilities.GetColumn(data, 0)
            cancellation.ThrowIfCancellationRequested()
            If originalX.Any(Function(v) Not Finite(v)) OrElse originalY.Any(Function(v) Not Finite(v)) Then
                result.Diagnostic = "Theil-Sen requires finite admitted coordinates."
                Return result
            End If
            Dim ordered = Enumerable.Range(0, n).OrderBy(Function(i) originalX(i)).ToArray()
            Dim x = ordered.Select(Function(i) originalX(i)).ToArray(), y = ordered.Select(Function(i) originalY(i)).ToArray()
            Dim xGroups As New List(Of Integer), xEnds(n - 1) As Integer
            Dim first = 0
            While first < n
                cancellation.ThrowIfCancellationRequested()
                Dim last = first + 1
                While last < n AndAlso x(last) = x(first)
                    last += 1
                End While
                For i = first To last - 1
                    xEnds(i) = last
                Next
                xGroups.Add(last - first)
                result.lNoTies += CInt(CLng(last - first) * (last - first - 1L) \ 2L)
                first = last
            End While
            Dim count = CLng(n) * (n - 1L) \ 2L - result.lNoTies
            result.ValidSlopeCount = count
            If count = 0 Then
                result.Diagnostic = "Select at least two distinct predictor X measurements."
                Return result
            End If
            If count > MaximumSlopeSlots Then
                result.Diagnostic = "The Theil-Sen valid slope allocation budget has been exceeded."
                Return result
            End If

            Dim exactX = x.Select(AddressOf Fraction.FromDouble).ToArray()
            Dim exactY = y.Select(AddressOf Fraction.FromDouble).ToArray()
            Dim integral = x.All(AddressOf SmallInteger) AndAlso y.All(AddressOf SmallInteger)
            Dim slopes(CInt(count) - 1) As SlopePair
            Dim index = 0
            For i = 0 To n - 2
                cancellation.ThrowIfCancellationRequested()
                For j = xEnds(i) To n - 1
                    Dim dx = x(j) - x(i), dy = y(j) - y(i)
                    Dim estimate As Double
                    If Not Finite(dx) OrElse Not Finite(dy) OrElse
                        (dy <> 0.0R AndAlso (Math.Abs(dx) < 2.2250738585072014E-308R OrElse Math.Abs(dy) < 2.2250738585072014E-308R)) Then
                        estimate = ExactSlope(exactX, exactY, i, j).ToDouble()
                    Else
                        estimate = dy / dx
                    End If
                    slopes(index) = New SlopePair(i, j, estimate)
                    index += 1
                    If (index And 4095) = 0 Then cancellation.ThrowIfCancellationRequested()
                Next
            Next
            Dim comparisons As Integer = 0
            Dim slopeOrder = Comparer(Of SlopePair).Create(
                Function(a, b)
                    comparisons += 1
                    If (comparisons And 1023) = 0 Then cancellation.ThrowIfCancellationRequested()
                    If integral Then
                        Return ((y(a.J) - y(a.I)) * (x(b.J) - x(b.I))).CompareTo((y(b.J) - y(b.I)) * (x(a.J) - x(a.I)))
                    End If
                    Dim av = a.Estimate, bv = b.Estimate
                    ' Well-separated normal quotients retain exact order despite
                    ' rounding in the two subtractions and division. Resolve
                    ' adjacent, subnormal and infinite estimates as rationals.
                    Dim scale = Math.Max(Math.Abs(av), Math.Abs(bv))
                    If Finite(av) AndAlso Finite(bv) AndAlso scale >= 2.2250738585072014E-308R AndAlso
                        Math.Abs(av - bv) > Math.Max(8.0R * Double.Epsilon, scale * 1.8E-15R) Then Return av.CompareTo(bv)
                    If y(a.I) = y(a.J) AndAlso y(b.I) = y(b.J) Then Return 0
                    Return ExactSlope(exactX, exactY, a.I, a.J).CompareTo(ExactSlope(exactX, exactY, b.I, b.J))
                End Function)
            Try
                Array.Sort(slopes, slopeOrder)
            Catch ex As InvalidOperationException When cancellation.IsCancellationRequested AndAlso TypeOf ex.InnerException Is OperationCanceledException
                cancellation.ThrowIfCancellationRequested()
                Throw
            End Try
            cancellation.ThrowIfCancellationRequested()

            Dim lowerMiddle = slopes((slopes.Length - 1) \ 2), upperMiddle = slopes(slopes.Length \ 2)
            Dim slope = ExactSlope(exactX, exactY, lowerMiddle.I, lowerMiddle.J)
            If (slopes.Length And 1) = 0 Then
                slope = Fraction.Half(slope + ExactSlope(exactX, exactY, upperMiddle.I, upperMiddle.J))
            End If
            Dim ySorted = y.OrderBy(Function(v) v).ToArray()
            Dim xMedian = AxisMedian(x), yMedian = AxisMedian(ySorted)
            Dim intercept = yMedian - slope * xMedian
            result.MedianSlope = slope.Representable()
            result.Intercept = intercept.Representable()
            If Not result.HasPointFit Then result.Diagnostic = "A nonzero slope or intercept is outside the representable numeric range. Change measurement units."
            If result.HasPointFit Then
                result.FittedMinimum = (intercept + slope * exactX(0)).Representable()
                result.FittedMaximum = (intercept + slope * exactX(n - 1)).Representable()
            End If

            Dim m = CLng(n) * (n - 1L)
            Dim yGroups = y.GroupBy(Function(v) v).Select(Function(g) g.Count())
            Dim varianceNumerator = m * (2L * n + 5L) - TieSum(xGroups) - TieSum(yGroups)
            Dim variance = varianceNumerator / 18.0R
            result.SlopeVariance = variance
            If variance <= 0.0R OrElse Not Finite(alpha) OrElse alpha <= 0.0R OrElse alpha >= 1.0R OrElse alpha / 2.0R = 0.0R Then Return result
            Dim d = -Global.BESHStatNG.Core.distributions.NormSInv(alpha / 2.0R) * Math.Sqrt(variance)
            If Not Finite(d) Then Return result
            result.RawLowerRank = (count - d) / 2.0R
            result.RawUpperRank = (count + d) / 2.0R
            result.LowerRank = CInt(Math.Max(1L, Math.Min(count, RoundConfidenceRank(result.RawLowerRank, count, varianceNumerator, alpha, True))))
            result.UpperRank = CInt(Math.Max(1L, Math.Min(count, 1L + RoundConfidenceRank(result.RawUpperRank, count, varianceNumerator, alpha, False))))
            Dim lower = slopes(result.LowerRank - 1), upper = slopes(result.UpperRank - 1)
            result.LLslope = ExactSlope(exactX, exactY, lower.I, lower.J).Representable()
            result.ULslope = ExactSlope(exactX, exactY, upper.I, upper.J).Representable()
            Return result
        End Function

        Private Shared Function RoundConfidenceRank(raw As Double, count As Long, varianceNumerator As Long,
                                                     alpha As Double, lower As Boolean) As Long
            Dim rounded = CLng(Math.Round(raw, MidpointRounding.ToEven))
            Dim midpoint = Math.Floor(raw) + 0.5R
            Dim variance = varianceNumerator / 18.0R
            If alpha < 0.001R OrElse Math.Abs(raw - midpoint) > 1.0E-7R * Math.Sqrt(variance) Then Return rounded

            ' Compare alpha to the tail at the half-rank cutoff. Evaluating the
            ' normal integral in Decimal prevents loss of the rounding direction
            ' when forming (M ± d)/2 in binary64.
            Dim exactVariance = CDec(varianceNumerator) / 18D
            Dim root = CDec(Math.Sqrt(variance))
            root = (root + exactVariance / root) / 2D
            root = (root + exactVariance / root) / 2D
            Dim z = CDec(Math.Abs(count - 2.0R * midpoint)) / root
            Dim squared = z * z
            Dim term = z, integral = z
            For k = 1 To 64
                term *= -squared / (2D * k)
                Dim nextIntegral = integral + term / (2D * k + 1D)
                If nextIntegral = integral Then Exit For
                integral = nextIntegral
            Next
            Dim cutoff = 1D - 0.7978845608028653558798921199D * integral
            Dim captured = Fraction.FromDouble(alpha).ToDecimal()
            If captured = cutoff Then Return CLng(Math.Round(midpoint, MidpointRounding.ToEven))
            Dim above = If(lower, captured > cutoff, captured < cutoff)
            Return CLng(Math.Floor(midpoint)) + If(above, 1L, 0L)
        End Function

        Private Shared Function TieSum(groups As IEnumerable(Of Integer)) As Long
            Return groups.Sum(Function(g) CLng(g) * (g - 1L) * (2L * g + 5L))
        End Function

        Private Shared Function AxisMedian(values As Double()) As Fraction
            Dim lower = Fraction.FromDouble(values((values.Length - 1) \ 2))
            If (values.Length And 1) <> 0 Then Return lower
            Return Fraction.Half(lower + Fraction.FromDouble(values(values.Length \ 2)))
        End Function

        Private Shared Function ExactSlope(x As Fraction(), y As Fraction(), i As Integer, j As Integer) As Fraction
            Return (y(j) - y(i)) / (x(j) - x(i))
        End Function

        Private Shared Function SmallInteger(value As Double) As Boolean
            Return Math.Abs(value) <= 33554432.0R AndAlso value = Math.Truncate(value)
        End Function

        Friend Shared Function Finite(value As Double) As Boolean
            Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
        End Function

        Private Structure SlopePair
            Friend ReadOnly I As Integer
            Friend ReadOnly J As Integer
            Friend ReadOnly Estimate As Double

            Friend Sub New(first As Integer, last As Integer, value As Double)
                I = first
                J = last
                Estimate = value
            End Sub
        End Structure

        ' Original binary64 values become exact dyadic rationals. Slopes, the
        ' two central order statistics and the fitted values retain their exact
        ' intermediates until each public output is rounded once.
        Private Structure Fraction
            Private ReadOnly numerator As BigInteger
            Private ReadOnly denominator As BigInteger

            Private Sub New(top As BigInteger, bottom As BigInteger)
                If top.IsZero Then
                    numerator = BigInteger.Zero
                    denominator = BigInteger.One
                    Return
                End If
                If bottom.Sign < 0 Then
                    top = -top
                    bottom = -bottom
                End If
                Dim divisor = BigInteger.GreatestCommonDivisor(BigInteger.Abs(top), bottom)
                numerator = top / divisor
                denominator = bottom / divisor
            End Sub

            Friend Shared Function FromDouble(value As Double) As Fraction
                Dim bits = BitConverter.DoubleToInt64Bits(value)
                Dim e = CInt((bits >> 52) And &H7FFL)
                Dim significand = bits And &HFFFFFFFFFFFFFL
                If e <> 0 Then significand += &H10000000000000L
                If bits < 0L Then significand = -significand
                Dim power = If(e = 0, -1074, e - 1075)
                Dim top As New BigInteger(significand)
                Return If(power >= 0, New Fraction(top << power, BigInteger.One),
                    New Fraction(top, BigInteger.One << -power))
            End Function

            Public Shared Operator +(left As Fraction, right As Fraction) As Fraction
                Return New Fraction(left.numerator * right.denominator + right.numerator * left.denominator,
                    left.denominator * right.denominator)
            End Operator

            Public Shared Operator -(left As Fraction, right As Fraction) As Fraction
                Return New Fraction(left.numerator * right.denominator - right.numerator * left.denominator,
                    left.denominator * right.denominator)
            End Operator

            Public Shared Operator *(left As Fraction, right As Fraction) As Fraction
                Return New Fraction(left.numerator * right.numerator, left.denominator * right.denominator)
            End Operator

            Public Shared Operator /(left As Fraction, right As Fraction) As Fraction
                Return New Fraction(left.numerator * right.denominator, left.denominator * right.numerator)
            End Operator

            Friend Shared Function Half(value As Fraction) As Fraction
                Return New Fraction(value.numerator, value.denominator << 1)
            End Function

            Friend Function ToDecimal() As Decimal
                Return CDec(numerator) / CDec(denominator)
            End Function

            Friend Function CompareTo(other As Fraction) As Integer
                Return (numerator * other.denominator).CompareTo(other.numerator * denominator)
            End Function

            Friend Function Representable() As Double
                Dim value = ToDouble()
                If Not Finite(value) OrElse (value = 0.0R AndAlso Not numerator.IsZero) Then Return Double.NaN
                Return value
            End Function

            Friend Function ToDouble() As Double
                If numerator.IsZero Then Return 0.0R
                Dim top = BigInteger.Abs(numerator), bottom = denominator
                Dim exponent = BitLength(top) - BitLength(bottom)
                If If(exponent >= 0, top < (bottom << Math.Max(0, exponent)),
                    (top << Math.Max(0, -exponent)) < bottom) Then exponent -= 1
                If exponent > 1023 Then Return If(numerator.Sign < 0, Double.NegativeInfinity, Double.PositiveInfinity)
                Dim power = Math.Max(-1074, exponent - 52)
                If power < 0 Then
                    top <<= -power
                Else
                    bottom <<= power
                End If
                Dim remainder As BigInteger
                Dim significand = BigInteger.DivRem(top, bottom, remainder)
                Dim twice = remainder << 1
                If twice > bottom OrElse (twice = bottom AndAlso Not significand.IsEven) Then significand += BigInteger.One
                Dim value = CDbl(significand) * Math.Pow(2.0R, power)
                Return If(numerator.Sign < 0, -value, value)
            End Function

            Private Shared Function BitLength(value As BigInteger) As Integer
                Dim bytes = value.ToByteArray()
                Dim i = bytes.Length - 1
                While i > 0 AndAlso bytes(i) = 0
                    i -= 1
                End While
                Dim high = CInt(bytes(i)), length = i * 8
                While high > 0
                    length += 1
                    high >>= 1
                End While
                Return length
            End Function
        End Structure
    End Class
End Namespace
