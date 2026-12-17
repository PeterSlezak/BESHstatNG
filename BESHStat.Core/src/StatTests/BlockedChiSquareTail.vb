Option Explicit On
Option Strict On

Namespace nonparametric
    ''' <summary>Direct integer-degree chi-square survival for Cochran Q and Skillings–Mack.</summary>
    Friend Module BlockedChiSquareTail
        Friend Function Survival(statistic As Double, degrees As Integer) As Double
            If degrees < 1 OrElse Double.IsNaN(statistic) OrElse statistic < 0.0R Then Return Double.NaN
            If Double.IsPositiveInfinity(statistic) Then Return 0.0R
            Dim x = statistic / 2.0R
            If x = 0.0R Then Return 1.0R

            ' Upper gamma recurrence adds positive terms to the one- or two-degree tail.
            ' For large x, scale the terms by their largest member before exponentiating.
            Dim odd = (degrees And 1) <> 0
            Dim terms = degrees \ 2
            Dim first = If(odd, 0.5R, 0.0R)
            If x < 500.0R Then
                Dim term = Math.Exp(-x)
                If odd Then term *= 2.0R * Math.Sqrt(x / Math.PI)
                Dim total = If(odd, distributions.Erfc(Math.Sqrt(x)), 0.0R)
                For index = 0 To terms - 1
                    total += term
                    term *= x / (first + index + 1.0R)
                Next
                Return Math.Min(1.0R, total)
            End If

            Dim logBase = If(odd, LogLargeErfc(x), Double.NegativeInfinity)
            If terms = 0 Then Return TailExp(logBase)
            If degrees = 2 Then Return TailExp(-x)
            Dim peak = CInt(Math.Floor(Math.Min(terms - 1.0R, Math.Max(0.0R, x - first))))
            Dim exponent = first + peak
            Dim logPeak = StatisticalSpecialFunctions.GammaLogPrefactor(exponent + 1.0R, x) - Math.Log(x)
            Dim sum = 1.0R + Math.Exp(logBase - logPeak)
            Dim scaled = 1.0R
            For index = peak To 1 Step -1
                scaled *= (first + index) / x
                sum += scaled
                If scaled = 0.0R Then Exit For
            Next
            scaled = 1.0R
            For index = peak + 1 To terms - 1
                scaled *= x / (first + index)
                sum += scaled
                If scaled = 0.0R Then Exit For
            Next
            Return Math.Min(1.0R, TailExp(logPeak + Math.Log(sum)))
        End Function

        Private Function LogLargeErfc(x As Double) As Double
            ' erfc(sqrt(x)) asymptotic series. At x >= 500, the first omitted
            ' relative term after eight terms is below 4e-20.
            Dim term = 1.0R, sum = 1.0R
            For index = 1 To 8
                term *= -(index - 0.5R) / x
                sum += term
            Next
            Return -x - 0.5R * (Math.Log(Math.PI) + Math.Log(x)) + Math.Log(sum)
        End Function

        Private Function TailExp(value As Double) As Double
            If value >= -700.0R Then Return Math.Exp(value)
            ' The multiplication performs the final binary64 rounding, including
            ' probability below the smallest positive value but above its midpoint.
            Return Math.Exp(value + 700.0R) * Math.Exp(-700.0R)
        End Function
    End Module
End Namespace
