Option Explicit On
Option Strict On

''' <summary>
''' Host-neutral special functions shared by probability-distribution calculations.
''' These members are internal implementation details; the public StatFunc
''' entry points remain compatibility forwarders.
''' </summary>
Friend NotInheritable Class StatisticalSpecialFunctions

    Private Sub New()
    End Sub

    Friend Shared Function LogCombin(n As Integer, k As Integer) As Double
        If k < 0 OrElse k > n Then Return Double.NegativeInfinity
        If k = 0 OrElse k = n Then Return 0.0

        If k > n \ 2 Then k = n - k

        Dim sum As Double = 0.0
        For i As Integer = 1 To k
            sum += Math.Log(n - k + i) - Math.Log(i)
        Next

        Return sum
    End Function

    Friend Shared Function LogGamma(z As Double) As Double
        Dim p() As Double = {
            0.99999999999980993,
            676.5203681218851,
            -1259.1392167224028,
            771.32342877765313,
            -176.61502916214059,
            12.507343278686905,
            -0.13857109526572012,
            0.0000099843695780195716,
            0.00000015056327351493116
        }

        If z <= 0.0 AndAlso z = Math.Floor(z) Then
            Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Errors.LogAndThrow(
                New ArgumentException("Gamma function is undefined for non-positive integers."))
        End If

        If z < 0.5 Then
            Return Math.Log(Math.PI) - Math.Log(Math.Sin(Math.PI * z)) - LogGamma(1.0 - z)
        End If

        z -= 1.0
        Dim x As Double = p(0)
        For i As Integer = 1 To p.Length - 1
            x += p(i) / (z + i)
        Next

        Dim t As Double = z + 7.5
        Return 0.5 * Math.Log(2.0 * Math.PI) +
               (z + 0.5) * Math.Log(t) - t + Math.Log(x)
    End Function

    Friend Shared Function LowerIncompleteGamma(a As Double, x As Double) As Double
        Return IncompleteGammaTail(a, x, False)
    End Function

    Friend Shared Function UpperIncompleteGamma(a As Double, x As Double) As Double
        Return IncompleteGammaTail(a, x, True)
    End Function

    Private Shared Function IncompleteGammaTail(a As Double, x As Double, upperTail As Boolean) As Double
        If Double.IsNaN(a) OrElse Double.IsNaN(x) Then Return Double.NaN
        If x < 0.0 OrElse a <= 0.0 Then Return Double.NaN
        If x = 0.0 Then Return If(upperTail, 1.0, 0.0)
        If Double.IsInfinity(x) Then Return If(upperTail, 0.0, 1.0)
        If Double.IsInfinity(a) Then Return Double.NaN
        If a <= 0.125 AndAlso x < a + 1.0 Then
            Dim probability As Double = SmallShapeGammaTail(a, x, upperTail)
            If Double.IsNaN(probability) OrElse Double.IsInfinity(probability) Then Return Double.NaN
            Return probability
        End If
        Dim logPrefactor As Double = GammaLogPrefactor(a, x)
        If Double.IsNaN(logPrefactor) OrElse Double.IsPositiveInfinity(logPrefactor) Then Return Double.NaN

        If x < a + 1.0 Then
            Dim sum As Double = 1.0 / a
            Dim term As Double = sum
            Dim converged As Boolean = False
            For index As Integer = 1 To 200000
                term *= x / (a + index)
                sum += term
                If Double.IsNaN(sum) OrElse Double.IsInfinity(sum) Then Return Double.NaN
                If Math.Abs(term) <= 0.000000000000002 * Math.Abs(sum) Then
                    converged = True
                    Exit For
                End If
            Next
            If Not converged Then Return Double.NaN
            Dim probability As Double = Math.Exp(logPrefactor + Math.Log(sum))
            If Double.IsNaN(probability) OrElse Double.IsInfinity(probability) Then Return Double.NaN
            probability = Math.Min(1.0, Math.Max(0.0, probability))
            Return If(upperTail, 1.0 - probability, probability)
        End If

        Dim upperProbability As Double = Math.Exp(UpperGammaFractionLog(a, x, logPrefactor))
        If Double.IsNaN(upperProbability) OrElse Double.IsInfinity(upperProbability) Then Return Double.NaN
        upperProbability = Math.Min(1.0, Math.Max(0.0, upperProbability))
        Return If(upperTail, upperProbability, 1.0 - upperProbability)
    End Function

    Friend Shared Function UpperIncompleteGammaLog(a As Double, x As Double) As Double
        If Double.IsNaN(a) OrElse Double.IsInfinity(a) OrElse a <= 0.0 OrElse
           Double.IsNaN(x) OrElse Double.IsInfinity(x) OrElse x < 0.0 Then Return Double.NaN
        If x < a + 1.0 Then
            Dim p = UpperIncompleteGamma(a, x)
            Return If(p > 0.0, Math.Log(p), Double.NaN)
        End If
        Return UpperGammaFractionLog(a, x, GammaLogPrefactor(a, x))
    End Function

    Private Shared Function UpperGammaFractionLog(a As Double, x As Double, logPrefactor As Double) As Double
        Const minimum As Double = 1.0E-300
        Dim b As Double = x + 1.0 - a
        Dim c As Double = 1.0 / minimum
        Dim d As Double = 1.0 / b
        Dim h As Double = d
        Dim fractionConverged As Boolean = False
        For index As Integer = 1 To 100000
            Dim coefficient As Double = -CDbl(index) * (index - a)
            b += 2.0
            d = coefficient * d + b
            If Math.Abs(d) < minimum Then d = If(d < 0.0, -minimum, minimum)
            c = b + coefficient / c
            If Math.Abs(c) < minimum Then c = If(c < 0.0, -minimum, minimum)
            d = 1.0 / d
            Dim delta As Double = d * c
            If Double.IsNaN(delta) OrElse Double.IsInfinity(delta) Then Return Double.NaN
            h *= delta
            If Double.IsNaN(h) OrElse Double.IsInfinity(h) OrElse h <= 0.0 Then Return Double.NaN
            If Math.Abs(delta - 1.0) <= 0.000000000000002 Then
                fractionConverged = True
                Exit For
            End If
        Next
        If Not fractionConverged Then Return Double.NaN
        Return logPrefactor + Math.Log(h)
    End Function

    Friend Shared Function GammaLogPrefactor(a As Double, x As Double) As Double
        If a < 8.0 Then Return -x + a * Math.Log(x) - LogGamma(a)
        ' Stirling's log-Gamma correction through a^-15; the first omitted
        ' term bounds the absolute error by 8e-17 at a=8 and decreases thereafter.
        Dim inverse As Double = 1.0 / a
        Dim square As Double = inverse * inverse
        Dim correction As Double = inverse * (1.0 / 12.0 + square * (-1.0 / 360.0 + square * (1.0 / 1260.0 + square * (-1.0 / 1680.0 + square * (1.0 / 1188.0 + square * (-691.0 / 360360.0 + square * (1.0 / 156.0 - square * 3617.0 / 122400.0)))))))
        Dim relative As Double = (x - a) / a
        Dim deviance As Double
        If Math.Abs(relative) <= 0.5 Then
            Dim term As Double = -relative * relative / 2.0
            Dim sum As Double = term
            For index As Integer = 3 To 128
                term *= -relative * (index - 1.0) / index
                sum += term
                If Math.Abs(term) <= 0.0000000000000002 * Math.Abs(sum) Then Exit For
            Next
            deviance = a * sum
        Else
            deviance = a * Math.Log(x / a) - (x - a)
        End If
        Return deviance + 0.5 * Math.Log(a) - 0.5 * Math.Log(2.0 * Math.PI) - correction
    End Function

    Private Shared Function SmallShapeGammaTail(a As Double, x As Double, upperTail As Boolean) As Double
        ' From integral expansion: P(a,x)=x^a/Gamma(1+a) *
        ' [1+a*sum_{n>=1}(-x)^n/(n!*(a+n))]. Used only for a<=1/8,x<a+1.
        Dim term As Double = -x
        Dim sum As Double = term / (a + 1.0)
        Dim converged As Boolean = False
        For index As Integer = 2 To 256
            term *= -x / index
            Dim increment As Double = term / (a + index)
            sum += increment
            If Math.Abs(increment) <= 0.0000000000000002 * Math.Abs(sum) Then
                converged = True
                Exit For
            End If
        Next
        If Not converged Then Return Double.NaN
        Dim logLower As Double = a * Math.Log(x) - SmallLogGammaOnePlus(a) + GammaLogOnePlus(a * sum)
        If Double.IsNaN(logLower) OrElse logLower > 0.0 Then Return Double.NaN
        Return If(upperTail, -GammaExpMinusOne(logLower), Math.Exp(logLower))
    End Function

    Private Shared Function SmallLogGammaOnePlus(a As Double) As Double
        ' log Gamma(1+a)=-EulerGamma*a+sum_{n>=2}(-1)^n*zeta(n)*a^n/n.
        ' At |a|<=1/8 the omitted tail after n20 is bounded by 6e-21.
        Dim zeta() As Double = {1.6449340668482264, 1.2020569031595943, 1.0823232337111382,
            1.03692775514337, 1.0173430619844491, 1.0083492773819228, 1.0040773561979443,
            1.0020083928260822, 1.000994575127818, 1.0004941886041194, 1.000246086553308,
            1.0001227133475785, 1.0000612481350588, 1.000030588236307, 1.0000152822594086,
            1.0000076371976379, 1.000003817293265, 1.0000019082127166, 1.0000009539620338}
        Dim polynomial As Double = 0.0
        For index As Integer = 20 To 2 Step -1
            polynomial = If(index Mod 2 = 0, zeta(index - 2), -zeta(index - 2)) / index + a * polynomial
        Next
        Return a * (-0.5772156649015329 + a * polynomial)
    End Function

    Private Shared Function GammaLogOnePlus(value As Double) As Double
        Dim rounded As Double = 1.0 + value
        If rounded = 1.0 Then Return value
        Return Math.Log(rounded) * value / (rounded - 1.0)
    End Function

    Private Shared Function GammaExpMinusOne(value As Double) As Double
        If Math.Abs(value) > 0.5 Then Return Math.Exp(value) - 1.0
        Dim term As Double = value
        Dim sum As Double = value
        For index As Integer = 2 To 64
            term *= value / index
            sum += term
            If Math.Abs(term) <= 0.0000000000000002 * Math.Abs(sum) Then Exit For
        Next
        Return sum
    End Function

End Class
