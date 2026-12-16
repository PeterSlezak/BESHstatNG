Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Linq

Namespace Agreement
    Friend Module DemingPrincipalDirection
        Friend Const UndefinedDirection As String = "The Deming fit has no identifiable finite principal slope (vertical or tied direction)."

        Friend Function ClassicalCoefficients(x As Double(), y As Double(), lambda As Double,
                                               fitIntercept As Boolean,
                                               Optional ByRef interceptRoundoffScale As Double = 0.0R) As (Intercept As Double, Slope As Double)
            Dim first = CenteredAxis(x, fitIntercept)
            Dim second = CenteredAxis(y, fitIntercept)
            If first.Scale = 0.0R Then Throw New InvalidOperationException(UndefinedDirection)
            interceptRoundoffScale = Math.Abs(second.Mean)
            If second.Scale = 0.0R Then Return (second.Mean, 0.0R)

            Dim whitening = Math.Sqrt(lambda)
            Dim relativeY = MultiplyDivide(second.Scale, whitening, first.Scale)
            Dim relativeX = 1.0R
            If relativeY > 1.0R Then
                relativeX = MultiplyDivide(first.Scale, 1.0R / whitening, second.Scale)
                relativeY = 1.0R
            End If

            Dim xx As Double, xy As Double, yy As Double
            For index = 0 To x.Length - 1
                Dim dx = first.Values(index), dy = second.Values(index)
                xx += dx * dx
                yy += dy * dy
                xy += dx * dy
            Next
            Dim difference = relativeY * relativeY * yy - relativeX * relativeX * xx
            If xy = 0.0R Then
                If difference >= 0.0R Then Throw New InvalidOperationException(UndefinedDirection)
                Return (second.Mean, 0.0R)
            End If

            Dim cross = 2.0R * (relativeX * relativeY * xy)
            Dim root = Hypot(difference, cross)
            Dim absCross = 2.0R * Math.Abs(xy)
            Dim slope As Double
            If difference < 0.0R Then
                ' The rationalized root retains the sign and magnitude when covariance is tiny.
                Dim factor = If(relativeX = 1.0R,
                    MultiplyDivide(second.Scale, 1.0R, first.Scale),
                    MultiplyDivide(first.Scale, 1.0R / lambda, second.Scale))
                slope = MultiplyDivide(absCross, factor, root - difference)
            Else
                Dim factor = If(relativeY = 1.0R,
                    MultiplyDivide(first.Scale, 1.0R, second.Scale),
                    MultiplyDivide(second.Scale, lambda, first.Scale))
                slope = MultiplyDivide(root + difference, 1.0R / absCross, factor)
            End If
            If xy < 0.0R Then slope = -slope
            Dim referenceAtCenter = If(fitIntercept, slope * first.Mean, 0.0R)
            Dim intercept = If(fitIntercept, second.Mean - referenceAtCenter, 0.0R)
            interceptRoundoffScale = Math.Max(interceptRoundoffScale, Math.Abs(referenceAtCenter))
            If Not Finite(slope) OrElse Not Finite(intercept) Then Throw New InvalidOperationException(UndefinedDirection)
            Return (intercept, slope)
        End Function

        Friend Function CenteredAxis(values As Double(), center As Boolean) As (Values As Double(), Mean As Double, Scale As Double)
            Dim shifted(values.Length - 1) As Double
            Dim origin = If(center, values(0), 0.0R)
            Dim divisor = 1.0R
            If Not values.All(Function(value) Finite(value - origin)) Then
                divisor = values.Max(Function(value) Math.Abs(value))
            End If
            For index = 0 To values.Length - 1
                shifted(index) = values(index) / divisor - origin / divisor
            Next

            Dim scale = shifted.Max(Function(value) Math.Abs(value))
            If scale = 0.0R Then Return (shifted, origin, 0.0R)
            For index = 0 To shifted.Length - 1
                shifted(index) /= scale
            Next
            Dim offset = If(center, shifted.Average(), 0.0R)
            For index = 0 To shifted.Length - 1
                shifted(index) -= offset
            Next
            Dim mean = If(center, (origin / divisor + offset * scale) * divisor, 0.0R)
            If Not Finite(scale * divisor) Then
                For index = 0 To shifted.Length - 1
                    shifted(index) *= scale
                Next
                Return (shifted, mean, divisor)
            End If
            Return (shifted, mean, scale * divisor)
        End Function

        Friend Function Hypot(first As Double, second As Double) As Double
            Dim high = Math.Max(Math.Abs(first), Math.Abs(second))
            If high = 0.0R OrElse Not Finite(high) Then Return high
            Dim ratio = Math.Min(Math.Abs(first), Math.Abs(second)) / high
            Return high * Math.Sqrt(1.0R + ratio * ratio)
        End Function

        Friend Function MultiplyDivide(value As Double, multiplier As Double, divisor As Double) As Double
            Dim result = value / divisor * multiplier
            If (result > 0.0R AndAlso Finite(result)) OrElse value = 0.0R OrElse multiplier = 0.0R Then Return result
            result = value * multiplier / divisor
            If result > 0.0R AndAlso Finite(result) Then Return result
            Return Math.Exp(Math.Log(value) + Math.Log(multiplier) - Math.Log(divisor))
        End Function

        Friend Function Finite(value As Double) As Boolean
            Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
        End Function
    End Module
End Namespace
