Option Explicit On
Option Strict On

Imports System

Namespace assumptions
    ''' <summary>Stephens (1986), Chapter 4, Table 4.9, fitted-normal Case 3.
    ''' This is a published approximation, not an exact null distribution.</summary>
    Friend NotInheritable Class AndersonDarlingNormalCalibration
        'Table 4.7's last upper-tail critical point is 1.159 (alpha .005).
        'The unbounded final quadratic is not evidence for extreme-tail calibration.
        Friend Const MaximumAdjustedStatistic As Double = 1.159R

        Private Sub New()
        End Sub

        Friend Shared Function Probability(adjustedStatistic As Double) As Double
            If Double.IsNaN(adjustedStatistic) OrElse Double.IsInfinity(adjustedStatistic) OrElse
                adjustedStatistic < 0.0R OrElse adjustedStatistic > MaximumAdjustedStatistic Then Return Double.NaN
            Dim z = adjustedStatistic, square = z * z, p As Double
            'Equality follows the original implementation's right-hand branch.
            'The published joins, including the upward jump at .600, are retained.
            If z < 0.2R Then
                p = NegativeExponentialMinusOne(-13.436R + 101.14R * z - 223.73R * square)
            ElseIf z < 0.34R Then
                p = NegativeExponentialMinusOne(-8.318R + 42.796R * z - 59.938R * square)
            ElseIf z < 0.6R Then
                p = Math.Exp(0.9177R - 4.279R * z - 1.38R * square)
            Else
                p = Math.Exp(1.2937R - 5.709R * z + 0.0186R * square)
            End If
            'No clamping or underflow-to-zero inference. Within this domain the
            'smallest available p is about .005; zero is a numerical failure.
            If Double.IsNaN(p) OrElse Double.IsInfinity(p) OrElse p <= 0.0R OrElse p > 1.0R Then Return Double.NaN
            Return p
        End Function

        ''' <summary>Information for an unavailable probability after the caller has certified its statistic.
        ''' The strict comparison is to the rounded tabulated critical point, not an inferred p bound.</summary>
        Friend Shared Function UnavailableInformation(adjustedStatistic As Double) As String
            If Not Double.IsNaN(adjustedStatistic) AndAlso Not Double.IsInfinity(adjustedStatistic) AndAlso
                adjustedStatistic > MaximumAdjustedStatistic Then
                Return "Beyond the approximate 0.005 critical value (adjusted AD statistic exceeds 1.159). Approximate fitted-normal AD calibration unavailable; no p-value or decision is inferred."
            End If
            Return "Approximate fitted-normal AD calibration unavailable: probability arithmetic could not be represented safely; no p-value or decision is inferred."
        End Function

        ''' <summary>netstandard2.0-compatible -expm1(x), for negative log q.
        ''' Use a convergent series near zero; subtraction elsewhere has no
        ''' small-difference cancellation (1-exp(x) is at least 1-exp(-1)).</summary>
        Private Shared Function NegativeExponentialMinusOne(value As Double) As Double
            If Double.IsNaN(value) OrElse Double.IsInfinity(value) OrElse value > 0.0R Then Return Double.NaN
            If value < -1.0R Then Return 1.0R - Math.Exp(value)
            Dim term = value, total = value
            For denominator = 2 To 64
                term *= value / CDbl(denominator)
                Dim nextTotal = total + term
                If nextTotal = total Then Return -nextTotal
                total = nextTotal
            Next
            Return Double.NaN
        End Function
    End Class
End Namespace
