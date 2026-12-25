Option Strict On
Option Explicit On

Imports BESHStatNG.Core.distributions

Namespace regression
    ' Evaluate the two tails independently. In the far tail use the continued
    ' fraction for the normal Mills ratio to keep the log tail and its score
    ' usable after the probability itself underflows.
    Friend Structure ProbitObservation
        Private Const LogSqrtTwoPi As Double = 0.91893853320467274R
        Friend ReadOnly Lower As Double
        Friend ReadOnly Upper As Double
        Private ReadOnly logLower As Double
        Private ReadOnly logUpper As Double
        Private ReadOnly lowerRatio As Double
        Private ReadOnly upperRatio As Double
        Private ReadOnly lowerCurvature As Double
        Private ReadOnly upperCurvature As Double
        Friend ReadOnly Information As Double

        Friend Sub New(eta As Double)
            Dim z = Math.Abs(eta)
            Dim logDensity = -0.5R * z * z - LogSqrtTwoPi
            Dim tail As Double, logTail As Double, ratio As Double, gap As Double
            If z < 12.0R Then
                tail = Distributions.PNorm(-z)
                logTail = Math.Log(tail)
                ratio = Math.Exp(logDensity - logTail)
                gap = ratio - z
            Else
                For k As Integer = 32 To 1 Step -1
                    gap = k / (z + gap)
                Next
                ratio = z + gap
                logTail = logDensity - Math.Log(ratio)
                tail = Math.Exp(logTail)
            End If
            Dim large = 1.0R - tail
            ' Compensate for rounding in 1 - tail, including when it rounds to 1.
            Dim logLarge = If(large = 1.0R, -tail, Math.Log(large) * tail / (1.0R - large))
            Dim largeRatio = Math.Exp(logDensity - logLarge)
            Dim smallCurvature = ratio * gap
            Dim largeCurvature = Math.Exp(logDensity - logLarge + Math.Log(largeRatio + z))
            Information = Math.Exp(logDensity - logLarge + Math.Log(ratio))
            If eta < 0.0R Then
                Lower = tail : Upper = large
                logLower = logTail : logUpper = logLarge
                lowerRatio = ratio : upperRatio = largeRatio
                lowerCurvature = smallCurvature : upperCurvature = largeCurvature
            Else
                Lower = large : Upper = tail
                logLower = logLarge : logUpper = logTail
                lowerRatio = largeRatio : upperRatio = ratio
                lowerCurvature = largeCurvature : upperCurvature = smallCurvature
            End If
        End Sub

        Friend Function LogLikelihood(y As Double) As Double
            If y = 0.0R Then Return logUpper
            If y = 1.0R Then Return logLower
            Return y * logLower + (1.0R - y) * logUpper
        End Function

        Friend Function Score(y As Double) As Double
            Return y * lowerRatio - (1.0R - y) * upperRatio
        End Function

        Friend Function ObservedInformation(y As Double) As Double
            Return y * lowerCurvature + (1.0R - y) * upperCurvature
        End Function

        Friend Function RawResidual(y As Double) As Double
            Return y * Upper - (1.0R - y) * Lower
        End Function

        Friend Function PearsonResidual(y As Double) As Double
            Dim halfLogOdds = (logLower - logUpper) / 2.0R
            Dim positive = If(y = 0.0R, 0.0R, Math.Exp(Math.Log(y) - halfLogOdds))
            Dim negative = If(y = 1.0R, 0.0R, Math.Exp(Math.Log(1.0R - y) + halfLogOdds))
            Return positive - negative
        End Function
    End Structure
End Namespace
