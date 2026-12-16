Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Globalization
Imports System.Numerics

Namespace SampleSizeCalc
    ''' <summary>Numerical domain and integer decisions for the survival planning calculations.</summary>
    Friend Module SurvivalPlanningNumerics
        Private Const LogTwo As Double = 0.69314718055994530942R
        Private Const LogSqrtTwoPi As Double = 0.91893853320467274178R
        Private ReadOnly One As BinaryQuantity = BinaryQuantity.FromInteger(1)

        Friend Function SupportsDirectionalPower(alpha As Double, beta As Double, twoSided As Boolean) As Boolean
            Return DirectionalGap(alpha, beta, twoSided) > 0.0R
        End Function

        Friend Function DirectionalCriticalSum(alpha As Double, beta As Double, twoSided As Boolean) As Double
            Dim gap = DirectionalGap(alpha, beta, twoSided)
            If gap <= 0.0R Then
                Throw New ArgumentOutOfRangeException(NameOf(beta), "Target power must exceed the applicable alpha tail for survival event planning. Reduce beta.")
            End If

            Dim alphaTail = If(twoSided, alpha / 2.0R, alpha)
            Dim small = If(alphaTail >= 0.5R, beta, alphaTail)
            If small > 0.0R AndAlso gap <= 1.0E-8R * small Then
                ' Near cancellation, integrate the quantile derivative over the short probability interval.
                ' The midpoint error is quadratic in the relative interval width.
                Dim middle = UpperQuantile(small + gap / 2.0R, halve:=False)
                Return gap * Math.Exp(0.5R * middle * middle + LogSqrtTwoPi)
            End If
            Return UpperQuantile(alpha, twoSided) + UpperQuantile(beta, halve:=False)
        End Function

        Private Function DirectionalGap(alpha As Double, beta As Double, twoSided As Boolean) As Double
            Dim tail = If(twoSided, alpha / 2.0R, alpha)
            Dim gap As Double
            If tail >= 0.5R Then
                gap = (1.0R - tail) - beta
            ElseIf beta >= 0.5R Then
                gap = (1.0R - beta) - tail
            Else
                gap = (0.5R - tail) + (0.5R - beta)
            End If
            If beta <> 1.0R - tail Then Return gap

            ' Resolve only the rounded beta boundary on the displayed decimal inputs.
            ' Away from that tie keep the exact binary64 probability spacing.
            Dim a = DecimalCoordinate(alpha)
            Dim b = DecimalCoordinate(beta)
            Dim exponent = Math.Min(0, Math.Min(a.Exponent, b.Exponent))
            Dim divisor = If(twoSided, 2, 1)
            Dim offset = divisor * BigInteger.Pow(10, -exponent) -
                a.Digits * BigInteger.Pow(10, a.Exponent - exponent) -
                divisor * b.Digits * BigInteger.Pow(10, b.Exponent - exponent)
            Return Double.Parse(offset.ToString(CultureInfo.InvariantCulture) & "E" & exponent.ToString(CultureInfo.InvariantCulture),
                NumberStyles.Float, CultureInfo.InvariantCulture) / divisor
        End Function

        Private Function DecimalCoordinate(value As Double) As (Digits As BigInteger, Exponent As Integer)
            Dim culture = CultureInfo.InvariantCulture
            ' Legacy CLR round-trip formatting may skip a sufficient 16-digit representation.
            Dim text = value.ToString("G15", culture)
            If Double.Parse(text, NumberStyles.Float, culture) <> value Then
                text = value.ToString("G16", culture)
                If Double.Parse(text, NumberStyles.Float, culture) <> value Then text = value.ToString("G17", culture)
            End If
            Dim separator = text.IndexOf("E"c)
            Dim exponent = 0
            If separator >= 0 Then
                exponent = Integer.Parse(text.Substring(separator + 1), CultureInfo.InvariantCulture)
                text = text.Substring(0, separator)
            End If
            Dim point = text.IndexOf("."c)
            If point >= 0 Then
                exponent -= text.Length - point - 1
                text = text.Remove(point, 1)
            End If
            Return (BigInteger.Parse(text, CultureInfo.InvariantCulture), exponent)
        End Function

        Private Function UpperQuantile(tail As Double, halve As Boolean) As Double
            Dim logTail = Math.Log(tail) - If(halve, LogTwo, 0.0R)
            If logTail > -32.0R Then
                Dim probability = If(halve, tail / 2.0R, tail)
                If probability > 0.5R Then Return distributions.NormSInv(1.0R - probability)
                Return -distributions.NormSInv(probability)
            End If

            ' Retain the tail in log space even when alpha / 2 is below the positive Double range.
            Dim lower = 0.0R, upper = 40.0R
            For iteration = 1 To 58
                Dim middle = lower + (upper - lower) / 2.0R
                If LogUpperTail(middle) > logTail Then
                    lower = middle
                Else
                    upper = middle
                End If
            Next
            Return lower + (upper - lower) / 2.0R
        End Function

        Private Function LogUpperTail(z As Double) As Double
            If z < 8.0R Then Return Math.Log(distributions.Erfc(z / Math.Sqrt(2.0R))) - LogTwo
            ' The continued fraction evaluates the normal Mills ratio without forming a tiny probability.
            Dim denominator = z
            For numerator = 24 To 1 Step -1
                denominator = z + numerator / denominator
            Next
            Return -0.5R * z * z - LogSqrtTwoPi - Math.Log(denominator)
        End Function

        Friend Function RequiredBinaryEvents(criticalSum As Double, logHazardRatio As Double,
                                            ratio As Double, rSquared As Double) As Integer
            Dim controlFraction = ratio / (1.0R + ratio)
            Dim experimentalFraction = 1.0R / (1.0R + ratio)
            Dim information = (1.0R - rSquared) * (controlFraction * experimentalFraction) * logHazardRatio * logHazardRatio
            If NormalInformation(information) Then Return RoundPositiveCount(criticalSum * criticalSum / information)
            Dim allocation = BinaryQuantity.FromDouble(ratio)
            Dim total = allocation + One
            Dim effect = BinaryQuantity.FromDouble(Math.Abs(logHazardRatio))
            Dim retained = One - BinaryQuantity.FromDouble(rSquared)
            Dim critical = BinaryQuantity.FromDouble(criticalSum)
            Return CeilingQuotient(critical * critical * total * total, retained * allocation * effect * effect)
        End Function

        Friend Function RequiredContinuousEvents(criticalSum As Double, logHazardRatio As Double,
                                                covariateSd As Double, rSquared As Double) As Integer
            Dim information = (1.0R - rSquared) * (covariateSd * covariateSd) * logHazardRatio * logHazardRatio
            If NormalInformation(information) Then Return RoundPositiveCount(criticalSum * criticalSum / information)
            Dim standardized = BinaryQuantity.FromDouble(Math.Abs(logHazardRatio)) * BinaryQuantity.FromDouble(covariateSd)
            Dim retained = One - BinaryQuantity.FromDouble(rSquared)
            Dim critical = BinaryQuantity.FromDouble(criticalSum)
            Return CeilingQuotient(critical * critical, retained * standardized * standardized)
        End Function

        Friend Function DimensionalVariance(covariateSd As Double) As Double
            Dim variance = covariateSd * covariateSd
            Return If(Double.IsInfinity(variance) OrElse variance <= 0.0R, Double.NaN, variance)
        End Function

        Friend Function EnrollmentForEvents(events As Integer, overallEventProportion As Double) As Integer
            Return RoundPositiveCount(events / overallEventProportion)
        End Function

        Friend Function LogRankInitialEnrollment(requiredEvents As Integer, ratio As Double,
                                                  controlEventProportion As Double, experimentalEventProportion As Double) As Integer
            Dim controlFraction = ratio / (1.0R + ratio)
            Dim experimentalFraction = 1.0R / (1.0R + ratio)
            Dim average = controlFraction * controlEventProportion + experimentalFraction * experimentalEventProportion
            Return RoundPositiveCount(requiredEvents / average)
        End Function

        Friend Function LogRankControlCount(ratio As Double, experimental As Integer) As Integer
            Return RoundPositiveCount(ratio * experimental)
        End Function

        Friend Function AllocateLogRank(requiredEvents As Integer, ratio As Double,
                                        controlEventProportion As Double, experimentalEventProportion As Double,
                                        criticalSum As Double, logHazardRatio As Double) As (Control As Integer, Experimental As Integer, Total As Integer)
            Dim initial = LogRankInitialEnrollment(requiredEvents, ratio, controlEventProportion, experimentalEventProportion)
            Dim first = RoundPositiveCount(initial / (1.0R + ratio))
            Dim exactLimit = LogRankSearchUpperBound(requiredEvents, ratio, controlEventProportion,
                experimentalEventProportion, criticalSum, logHazardRatio)
            ' Within Int32 the positive nominal arithmetic can undershoot its exact
            ' continuous lower bound by much less than one subject. Its ceiling can
            ' therefore be one below the exact ceiling. Allow the two arm-rounding
            ' subjects in the exact bound and preserve a three-subject portable window.
            Dim last = Math.Min(CLng(first) + 3L, Math.Max(CLng(first), exactLimit))
            For current As Long = first To Math.Min(last, Integer.MaxValue)
                Dim experimental = CInt(current)
                Dim control = LogRankControlCount(ratio, experimental)
                Dim total = CLng(control) + experimental
                If total > Integer.MaxValue Then Exit For
                If LogRankAllocationMeetsTarget(requiredEvents, control, experimental, controlEventProportion,
                    experimentalEventProportion, criticalSum, logHazardRatio) Then
                    Return (control, experimental, CInt(total))
                End If
            Next
            Throw New OverflowException("No log-rank enrollment satisfying the target fits within the supported integer range.")
        End Function

        Private Function LogRankSearchUpperBound(requiredEvents As Integer, ratio As Double, controlEventProportion As Double,
                                                 experimentalEventProportion As Double, criticalSum As Double, logHazardRatio As Double) As Long
            ' I(E,C)=E*f(C/E), with f(t)=t(t*qC+qE)/(1+t)^2. For C >= r*E, the increase of
            ' (1+t)*f(t) bounds the loss below E*f(r) to less than (1+ulp(r*E))*f(r).
            ' If the control product rounded down to an integer, f(C/E)/f(r) is bounded
            ' below by (C/(r*E))^2, so the loss is less than one nominal subject in Int32.
            ' Two beyond both exact nominal requirements allow the integer arm rounding and
            ' the small binary64 rounding in the historical control product.
            Dim allocation = BinaryQuantity.FromDouble(ratio)
            Dim total = allocation + One
            Dim expected = allocation * BinaryQuantity.FromDouble(controlEventProportion) +
                BinaryQuantity.FromDouble(experimentalEventProportion)
            Dim critical = BinaryQuantity.FromDouble(criticalSum)
            Dim effect = BinaryQuantity.FromDouble(Math.Abs(logHazardRatio))
            Dim requiredByEvents = CeilingQuotient(BinaryQuantity.FromInteger(requiredEvents), expected, saturate:=True)
            Dim requiredByInformation = CeilingQuotient(critical * critical * total * total,
                effect * effect * allocation * expected, saturate:=True)
            Return CLng(Math.Max(requiredByEvents, requiredByInformation)) + 2L
        End Function

        Friend Function LogRankAllocationMeetsTarget(requiredEvents As Integer, control As Integer, experimental As Integer,
                                                     controlEventProportion As Double, experimentalEventProportion As Double,
                                                     criticalSum As Double, logHazardRatio As Double) As Boolean
            Dim c = BinaryQuantity.FromInteger(control), e = BinaryQuantity.FromInteger(experimental)
            Dim expectedEvents = c * BinaryQuantity.FromDouble(controlEventProportion) +
                e * BinaryQuantity.FromDouble(experimentalEventProportion)
            If BinaryQuantity.Compare(expectedEvents, BinaryQuantity.FromInteger(requiredEvents)) < 0 Then Return False
            Dim effect = BinaryQuantity.FromDouble(Math.Abs(logHazardRatio))
            Dim critical = BinaryQuantity.FromDouble(criticalSum)
            Dim total = c + e
            Return BinaryQuantity.Compare(expectedEvents * c * e * effect * effect, critical * critical * total * total) >= 0
        End Function

        Private Function NormalInformation(information As Double) As Boolean
            Return information >= 2.2250738585072014E-308R AndAlso Not Double.IsInfinity(information)
        End Function

        Private Function RoundPositiveCount(value As Double) As Integer
            ' A mathematically positive event requirement can underflow to zero before upward rounding.
            Dim rounded = Math.Max(1.0R, Math.Ceiling(value))
            If Double.IsNaN(rounded) OrElse rounded > Integer.MaxValue Then Throw New OverflowException("Required count exceeds the supported integer range.")
            Return CInt(rounded)
        End Function

        Private Function CeilingQuotient(numerator As BinaryQuantity, denominator As BinaryQuantity,
                                         Optional saturate As Boolean = False) As Integer
            Dim shift = numerator.Exponent - denominator.Exponent
            Dim top = numerator.Mantissa << Math.Max(0, shift)
            Dim bottom = denominator.Mantissa << Math.Max(0, -shift)
            Dim remainder As BigInteger
            Dim result = BigInteger.DivRem(top, bottom, remainder)
            If Not remainder.IsZero Then result += BigInteger.One
            If result > Integer.MaxValue Then
                If saturate Then Return Integer.MaxValue
                Throw New OverflowException("Required count exceeds the supported integer range.")
            End If
            If result.Sign <= 0 Then Throw New InvalidOperationException("The survival event criterion requires a positive count.")
            Return CInt(result)
        End Function

        ' Exact binary64 products keep integer decisions independent of intermediate overflow and rounding.
        Private Structure BinaryQuantity
            Public ReadOnly Mantissa As BigInteger
            Public ReadOnly Exponent As Integer

            Private Sub New(mantissa As BigInteger, exponent As Integer)
                Me.Mantissa = mantissa
                Me.Exponent = exponent
            End Sub

            Public Shared Function FromDouble(value As Double) As BinaryQuantity
                Dim bits = BitConverter.DoubleToInt64Bits(value)
                Dim biasedExponent = CInt((bits >> 52) And &H7FFL)
                Dim fraction = bits And &HFFFFFFFFFFFFFL
                If biasedExponent = 0 AndAlso fraction = 0 Then Return FromInteger(0)
                If biasedExponent = 0 Then Return New BinaryQuantity(fraction, -1074)
                Return New BinaryQuantity(fraction Or &H10000000000000L, biasedExponent - 1075)
            End Function

            Public Shared Function FromInteger(value As Integer) As BinaryQuantity
                Return New BinaryQuantity(value, 0)
            End Function

            Public Shared Operator +(left As BinaryQuantity, right As BinaryQuantity) As BinaryQuantity
                Dim exponent = Math.Min(left.Exponent, right.Exponent)
                Return New BinaryQuantity((left.Mantissa << (left.Exponent - exponent)) +
                    (right.Mantissa << (right.Exponent - exponent)), exponent)
            End Operator

            Public Shared Operator -(left As BinaryQuantity, right As BinaryQuantity) As BinaryQuantity
                Return left + New BinaryQuantity(-right.Mantissa, right.Exponent)
            End Operator

            Public Shared Operator *(left As BinaryQuantity, right As BinaryQuantity) As BinaryQuantity
                Return New BinaryQuantity(left.Mantissa * right.Mantissa, left.Exponent + right.Exponent)
            End Operator

            Public Shared Function Compare(left As BinaryQuantity, right As BinaryQuantity) As Integer
                Return (left - right).Mantissa.Sign
            End Function
        End Structure
    End Module
End Namespace
