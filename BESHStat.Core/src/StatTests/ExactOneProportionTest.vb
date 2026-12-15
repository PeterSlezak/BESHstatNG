Option Explicit On
Option Strict On

Imports System.Threading

Namespace contingencytable
    ''' <summary>Two-sided exact binomial test for a single proportion at the fixed symmetric null of 0.5.</summary>
    Public NotInheritable Class ExactOneProportionTest
        Private Const LogTwo As Double = 0.69314718055994530942
        Private Const HalfLogTwoPi As Double = 0.91893853320467274178
        Private Const RelativeRemainderLimit As Double = 2.7755575615628914E-17
        Private Const PreciseLogTwo As Decimal = 0.6931471805599453094172321215D
        Private Const PreciseHalfLogTwoPi As Decimal = 0.9189385332046727417803297364D

        Private Sub New()
        End Sub

        Public Shared Function PValue(responders As Integer, total As Integer,
                                      Optional cancellation As CancellationToken = Nothing) As Double
            If total <= 0 Then Throw New ArgumentOutOfRangeException(NameOf(total))
            If responders < 0 OrElse responders > total Then Throw New ArgumentOutOfRangeException(NameOf(responders))
            cancellation.ThrowIfCancellationRequested()

            Dim tail = Math.Min(responders, total - responders)
            If tail = total \ 2 Then Return 1.0
            If tail = 0 Then
                ' At n=1076 the exact value is halfway to the smallest subnormal.
                ' Round to the even endpoint explicitly across runtime implementations.
                Return If(total >= 1076, 0.0, Math.Pow(2.0, 1.0 - total))
            End If

            ' Sum masses relative to the largest one in the tail. The next ratio and
            ' every following ratio are bounded by j/(n-j+1).
            Dim scaledTail As Double = 1.0
            Dim term As Double = 1.0
            Dim compensation As Double = 0.0
            For j = tail To 1 Step -1
                If ((tail - j) And 255) = 0 Then cancellation.ThrowIfCancellationRequested()
                Dim ratio = j / (CDbl(total) - j + 1.0)
                term *= ratio
                Dim adjusted = term - compensation
                Dim nextSum = scaledTail + adjusted
                compensation = (nextSum - scaledTail) - adjusted
                scaledTail = nextSum
                Dim nextRatio = (j - 1.0) / (CDbl(total) - j + 2.0)
                If term * nextRatio / (1.0 - nextRatio) <= RelativeRemainderLimit * scaledTail Then Exit For
            Next

            Dim logProbability = LogFairBinomialMass(tail, total) + Math.Log(2.0 * scaledTail)
            If logProbability < -750.0 Then Return 0.0
            If logProbability < -708.39 Then
                Return QuantizedSubnormalTail(tail, total, cancellation)
            End If
            Return Math.Min(1.0, Math.Exp(logProbability))
        End Function

        Private Shared Function QuantizedSubnormalTail(tail As Integer, total As Integer, cancellation As CancellationToken) As Double
            ' Work in units of 2^-1074. The extra precision prevents the log-mass
            ' rounding error and a runtime's Exp underflow from deciding the final bits.
            Dim scaledTail As Decimal = 1D, term As Decimal = 1D
            For j = tail To 1 Step -1
                If ((tail - j) And 255) = 0 Then cancellation.ThrowIfCancellationRequested()
                term *= CDec(j) / (CDec(total) - j + 1D)
                scaledTail += term
                Dim nextRatio = (CDec(j) - 1D) / (CDec(total) - j + 2D)
                If term * nextRatio / (1D - nextRatio) <= 0.000000000000000000000001D * scaledTail Then Exit For
            Next

            Dim logUnits = PreciseLogFactorial(total) - PreciseLogFactorial(tail) -
                PreciseLogFactorial(total - tail) + (1075D - total) * PreciseLogTwo + PreciseLog(scaledTail)
            If logUnits < -PreciseLogTwo Then Return 0.0
            Dim binaryExponent = CInt(Decimal.Floor(logUnits / PreciseLogTwo))
            Dim remainder = logUnits - binaryExponent * PreciseLogTwo
            Dim units As Decimal = 1D
            term = 1D
            For i = 1 To 28
                term *= remainder / i
                units += term
            Next
            units = If(binaryExponent < 0, units / 2D, units * (1L << binaryExponent))
            ' At and just above the normal boundary, adjacent positive IEEE values are
            ' still spaced by one subnormal quantum, so the same bit construction works.
            Return BitConverter.Int64BitsToDouble(CLng(Decimal.Round(units, 0, MidpointRounding.ToEven)))
        End Function

        Private Shared Function PreciseLog(value As Decimal) As Decimal
            Dim exponent As Integer
            While value > 1.5D
                value /= 2D
                exponent += 1
            End While
            While value < 0.75D
                value *= 2D
                exponent -= 1
            End While
            Dim ratio = (value - 1D) / (value + 1D)
            Dim squared = ratio * ratio, power = ratio, sum = ratio
            For i = 3 To 43 Step 2
                power *= squared
                sum += power / i
            Next
            Return exponent * PreciseLogTwo + 2D * sum
        End Function

        Private Shared Function PreciseLogFactorial(n As Integer) As Decimal
            If n < 32 Then
                Dim sum As Decimal
                For i = 2 To n
                    sum += PreciseLog(i)
                Next
                Return sum
            End If
            ' At n >= 32 the next Stirling term after n^-17 is below 4e-29.
            Dim x = 1D / n, x2 = x * x
            Dim correction = x * (1D / 12D - x2 * (1D / 360D - x2 * (1D / 1260D -
                x2 * (1D / 1680D - x2 * (1D / 1188D - x2 * (691D / 360360D -
                x2 * (1D / 156D - x2 * (3617D / 122400D - x2 * 43867D / 244188D))))))))
            Return (n + 0.5D) * PreciseLog(n) - n + PreciseHalfLogTwoPi + correction
        End Function

        Private Shared Function LogFairBinomialMass(successes As Integer, total As Integer) As Double
            Dim failures = total - successes
            Dim imbalance = (failures - successes) / CDbl(total)
            Dim deviance As Double
            If imbalance <= 0.25 Then
                ' Centered series for half of (1-t)log(1-t)+(1+t)log(1+t).
                ' Direct evaluation near t=0 subtracts terms of opposite sign.
                Dim squared = imbalance * imbalance
                Dim power = squared
                Dim series As Double = 0.0
                Dim order As Integer = 2
                Do
                    Dim term = power / (order * (order - 1))
                    series += term
                    If term <= RelativeRemainderLimit * series Then Exit Do
                    power *= squared
                    order += 2
                Loop
                deviance = total * series
            Else
                deviance = successes * Math.Log(2.0 * successes / total) + failures * Math.Log(2.0 * failures / total)
            End If
            Return (Math.Log(total) - Math.Log(successes) - Math.Log(failures)) * 0.5 - HalfLogTwoPi +
                StirlingCorrection(total) - StirlingCorrection(successes) - StirlingCorrection(failures) - deviance
        End Function

        Private Shared Function StirlingCorrection(n As Integer) As Double
            If n < 16 Then
                Dim logFactorial As Double = 0.0
                For i = 2 To n
                    logFactorial += Math.Log(i)
                Next
                Return logFactorial - ((n + 0.5) * Math.Log(n) - n + HalfLogTwoPi)
            End If
            ' Stirling correction through n^-11. The next term is below 3e-18 for n >= 16.
            Dim inverseSquared = 1.0 / (CDbl(n) * n)
            Return (1.0 / 12.0 - inverseSquared * (1.0 / 360.0 - inverseSquared *
                (1.0 / 1260.0 - inverseSquared * (1.0 / 1680.0 - inverseSquared *
                (1.0 / 1188.0 - inverseSquared * 691.0 / 360360.0))))) / n
        End Function
    End Class
End Namespace
