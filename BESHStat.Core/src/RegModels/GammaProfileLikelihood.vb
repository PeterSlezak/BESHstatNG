Option Strict On

Imports System
Imports BESHStatNG.Core.AppInfrastructure

Namespace regression
    Friend NotInheritable Class GammaProfileLikelihood
        Private Sub New()
        End Sub

        Friend Shared Function Evaluate(response As Double(), means As Double()) As Double
            Dim discrepancy = 0.0R, logResponseSum = 0.0R
            For i As Integer = 0 To response.Length - 1
                Dim y = response(i), mu = means(i)
                If Not NumericGuards.IsFinite(y) OrElse Not NumericGuards.IsFinite(mu) OrElse
                    y <= 0.0R OrElse mu <= 0.0R Then Return Double.NaN
                logResponseSum += Math.Log(y)
                discrepancy += UnitDiscrepancy(y, mu)
            Next
            Dim average = discrepancy / response.Length
            If average <= 0.0R OrElse Not NumericGuards.IsFinite(average) Then Return Double.NaN
            ' Solve in log shape to cover large and small estimates with a bounded bisection.
            Dim low = Math.Log(0.25R) - Math.Log(average), high = low + Math.Log(8.0R)
            If low <= -700.0R OrElse high >= 700.0R OrElse
                ShapeEquation(Math.Exp(low)) <= average OrElse ShapeEquation(Math.Exp(high)) >= average Then Return Double.NaN
            For iteration As Integer = 1 To 64
                Dim middle = (low + high) / 2.0R
                If ShapeEquation(Math.Exp(middle)) > average Then
                    low = middle
                Else
                    high = middle
                End If
            Next
            Dim shape = Math.Exp((low + high) / 2.0R)
            Dim normalizer As Double
            If shape < 32.0R Then
                normalizer = shape * (Math.Log(shape) - 1.0R) - StatFunc.LogGamma(shape)
            Else
                Dim inverse = 1.0R / shape, squared = inverse * inverse
                normalizer = 0.5R * Math.Log(shape / (2.0R * Math.PI)) -
                    inverse * (1.0R / 12.0R - squared * (1.0R / 360.0R - squared * (1.0R / 1260.0R - squared / 1680.0R)))
            End If
            Return response.Length * (normalizer - shape * average) - logResponseSum
        End Function

        Friend Shared Function UnitDiscrepancy(y As Double, mean As Double) As Double
            Dim relative = (y - mean) / mean
            If Math.Abs(relative) >= 0.01R Then Return relative - (Math.Log(y) - Math.Log(mean))

            ' d - log(1 + d), evaluated without cancellation close to equality.
            Dim sum = 0.0R, power = relative * relative
            For degree As Integer = 2 To 10
                sum += power / degree
                power *= -relative
            Next
            Return sum
        End Function

        Private Shared Function ShapeEquation(shape As Double) As Double
            If shape < 32.0R Then Return Math.Log(shape) - StatFunc.digamma(shape)
            Dim inverse = 1.0R / shape, squared = inverse * inverse
            Return inverse / 2.0R + squared * (1.0R / 12.0R - squared * (1.0R / 120.0R - squared * (1.0R / 252.0R - squared / 240.0R)))
        End Function
    End Class
End Namespace
