Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq

Namespace regression
    ''' <summary>Report-only Poisson/log calculations at the completed fit.</summary>
    Friend Module PoissonLogDiagnostics
        Friend Function Survival(statistic As Double, df As Integer) As Double
            If Not Finite(statistic) Then Return Double.NaN
            ' Integer-df upper gamma recurrence with a scaled far-tail branch.
            Return nonparametric.BlockedChiSquareTail.Survival(statistic, df)
        End Function

        Friend Function SignedDeviance(observed As Double, mean As Double) As Double
            If Not Finite(observed) OrElse Not Finite(mean) OrElse observed < 0.0R OrElse mean <= 0.0R Then Return Double.NaN
            If observed = mean Then Return 0.0R
            If observed = 0.0R Then Return -Math.Sqrt(mean) * Math.Sqrt(2.0R)

            Dim delta = observed - mean
            If Math.Abs(delta) <= mean / 8.0R Then
                Dim t = delta / mean
                ' ((1+t) log(1+t) - t) / t^2 = sum (-t)^k / ((k+1)(k+2)).
                Dim series As Double = 0.0R
                For k As Integer = 19 To 0 Step -1
                    series = 1.0R / ((k + 1) * (k + 2)) - t * series
                Next
                Return (delta / Math.Sqrt(mean)) * Math.Sqrt(2.0R * series)
            End If

            Dim scale = Math.Max(observed, mean)
            Dim ratio = observed / mean
            Dim logRatio = If(ratio > 0.0R AndAlso Finite(ratio), Math.Log(ratio), Math.Log(observed) - Math.Log(mean))
            Dim normalized = (observed / scale) * logRatio - delta / scale
            Return Math.Sign(delta) * Math.Sqrt(scale) * Math.Sqrt(2.0R * normalized)
        End Function

        Friend Function RowSum(observed() As Double, means() As Double, deviance As Boolean) As Double
            ' Scaled sum of squares. Accumulate before rescaling even when a
            ' single term's square is outside the normal binary64 range.
            Dim scale As Double = 0.0R, squares As Double = 0.0R
            For i As Integer = 0 To observed.Length - 1
                Dim value = Math.Abs(If(deviance, SignedDeviance(observed(i), means(i)),
                                        (observed(i) - means(i)) / Math.Sqrt(means(i))))
                If Not Finite(value) Then Return Double.NaN
                If value = 0.0R Then Continue For
                If value > scale Then
                    Dim ratio = scale / value
                    squares = 1.0R + squares * ratio * ratio
                    scale = value
                Else
                    Dim ratio = value / scale
                    squares += ratio * ratio
                End If
            Next
            Return scale * (scale * squares)
        End Function

        Friend Function TryProjection(design(,) As Double, weights() As Double, ByRef leverage() As Double,
                                      ByRef complement() As LinearModelNumber) As Boolean
            Dim rows = design.GetLength(0), columns = design.GetLength(1)
            If columns > rows OrElse Not weights.All(Function(w) Finite(w) AndAlso w >= 0.0R) OrElse Not weights.Any(Function(w) w > 0.0R) Then Return False
            Try
                Dim space As New LinearModelWeightedDesign(design, New Double(rows - 1) {}, weights,
                                                            New Dictionary(Of Integer, LinearModelPolynomialColumn))
                Dim qr As New LinearModelQr(space, Enumerable.Range(0, columns).ToArray())
                qr.Leverage(leverage, complement)
                Dim trace = leverage.Sum()
                Return Math.Abs(trace - columns) <= 0.000001R * columns AndAlso
                    leverage.All(Function(h) Finite(h) AndAlso h >= 0.0R AndAlso h <= 1.0R) AndAlso
                    complement.All(Function(c) Finite(c.Value) AndAlso c.Value >= 0.0R)
            Catch ex As InvalidOperationException
                Return False
            End Try
        End Function

        Friend Function Finite(value As Double) As Boolean
            Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
        End Function
    End Module
End Namespace
