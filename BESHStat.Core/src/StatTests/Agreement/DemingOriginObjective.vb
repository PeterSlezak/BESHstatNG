Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading

Namespace Agreement
    ''' <summary>Profiles weighted deviations through the origin over all line directions.</summary>
    Friend NotInheritable Class DemingOriginObjective
        Friend Const UndefinedMinimum As String = "The weighted through-origin Deming fit has no identifiable finite minimum."
        Friend Const SearchFailure As String = "The weighted through-origin Deming fit could not resolve the global minimum at the available precision."
        Private Const NumericalTolerance As Double = 5.0E-14

        Private ReadOnly charts As ObjectiveChart()
        Private ReadOnly xUnit As Double
        Private ReadOnly yUnit As Double
        Private ReadOnly cancellation As CancellationToken

        Private Sub New(x As Double(), y As Double(), sdX As Double(), sdY As Double(), cancellation As CancellationToken)
            Me.cancellation = cancellation
            xUnit = x.Max(Function(value) Math.Abs(value))
            yUnit = y.Max(Function(value) Math.Abs(value))
            If xUnit = 0.0R Then Throw New InvalidOperationException(UndefinedMinimum)
            If yUnit = 0.0R Then Return

            'Each chart covers bounded slope or reciprocal slope, at either sign.
            Dim nx = x.Select(Function(value) value / xUnit).ToArray()
            Dim ny = y.Select(Function(value) value / yUnit).ToArray()
            Dim sx = sdX.Select(Function(value) value / xUnit).ToArray()
            Dim sy = sdY.Select(Function(value) value / yUnit).ToArray()
            charts = {New ObjectiveChart(ny, nx, sy, sx, False, 1),
                New ObjectiveChart(ny, nx, sy, sx, False, -1),
                New ObjectiveChart(nx, ny, sx, sy, True, 1),
                New ObjectiveChart(nx, ny, sx, sy, True, -1)}
        End Sub

        Friend Shared Function Slope(x As Double(), y As Double(), sdX As Double(), sdY As Double(),
                                     cancellation As CancellationToken) As Double
            Return New DemingOriginObjective(x, y, sdX, sdY, cancellation).Minimize()
        End Function

        Private Function Minimize() As Double
            If yUnit = 0.0R Then Return 0.0R
            Dim best As New Minimum(Double.PositiveInfinity, 0.0R, charts(0))
            Dim stationary As New List(Of Minimum)
            Dim observedMaximum = 0.0R
            For Each chart In charts
                For index = 0 To 8
                    Dim parameter = index / 8.0R
                    Dim value = chart.Evaluate(parameter).Value
                    observedMaximum = Math.Max(observedMaximum, value)
                    If value < best.Value Then best = New Minimum(value, parameter, chart)
                Next
            Next
            If Not DemingPrincipalDirection.Finite(observedMaximum) Then Throw New InvalidOperationException(SearchFailure)
            If observedMaximum - best.Value <= Tolerance(observedMaximum) Then Throw New InvalidOperationException(UndefinedMinimum)

            For Each chart In charts
                FindMinima(chart, best, stationary)
            Next
            'A stationary root can have the same rounded loss as the best midpoint. Prefer
            'the root in that neighborhood so the reported coefficient solves the fit equations.
            Dim nearby = stationary.Where(Function(item) DirectionDistance(item, best) <= 0.000001R).
                OrderBy(Function(item) item.Value).FirstOrDefault()
            If nearby.Chart IsNot Nothing AndAlso nearby.Value <= best.Value + Tolerance(best.Value) Then best = nearby

            Dim chosen = best
            If stationary.Any(Function(item) item.Value <= chosen.Value + Tolerance(chosen.Value) AndAlso
                DirectionDistance(item, chosen) > 0.000001R) Then
                Throw New InvalidOperationException(UndefinedMinimum)
            End If
            If best.Chart.Inverse AndAlso best.Parameter = 0.0R Then Throw New InvalidOperationException(UndefinedMinimum)
            Dim stationaryCheck = best.Chart.Evaluate(best.Parameter)
            If Not DemingPrincipalDirection.Finite(stationaryCheck.DerivativeScale) OrElse
                Math.Abs(stationaryCheck.Derivative) > 0.00000001R * stationaryCheck.DerivativeScale Then
                Throw New InvalidOperationException(SearchFailure)
            End If

            Dim coordinate = If(best.Chart.Inverse, 1.0R / best.Parameter, best.Parameter)
            Dim fitted = DemingPrincipalDirection.MultiplyDivide(coordinate, yUnit, xUnit) * best.Chart.Sign
            If Not DemingPrincipalDirection.Finite(fitted) Then Throw New InvalidOperationException(UndefinedMinimum)
            Return fitted
        End Function

        Private Sub FindMinima(chart As ObjectiveChart, ByRef best As Minimum, stationary As List(Of Minimum))
            Dim intervals As New Stack(Of (Lower As Double, Upper As Double))
            intervals.Push((0.0R, 1.0R))
            Dim checked As Integer = 0
            While intervals.Count > 0
                cancellation.ThrowIfCancellationRequested()
                checked += 1
                If checked > 32768 Then Throw New InvalidOperationException(SearchFailure)
                Dim interval = intervals.Pop()
                Dim middle = (interval.Lower + interval.Upper) / 2.0R
                Dim evaluation = chart.Evaluate(middle)
                If Not DemingPrincipalDirection.Finite(evaluation.Value) Then Throw New InvalidOperationException(SearchFailure)
                If evaluation.Value < best.Value Then best = New Minimum(evaluation.Value, middle, chart)
                Dim bounds = chart.DerivativeBounds(interval.Lower, interval.Upper)
                If bounds.Lower > 0.0R OrElse bounds.Upper < 0.0R Then Continue While
                Dim halfWidth = middle - interval.Lower
                Dim lowerValue = evaluation.Value - halfWidth * Math.Max(-bounds.Lower, bounds.Upper)
                If lowerValue > best.Value + Tolerance(best.Value) Then Continue While

                If halfWidth <= 0.00000001R Then
                    Dim lowDerivative = chart.Evaluate(interval.Lower).Derivative
                    Dim highDerivative = chart.Evaluate(interval.Upper).Derivative
                    If lowDerivative <= 0.0R AndAlso highDerivative >= 0.0R Then
                        Dim root = FindStationaryMinimum(chart, interval.Lower, interval.Upper)
                        stationary.Add(root)
                        If root.Value < best.Value Then best = root
                    End If
                    Continue While
                End If
                intervals.Push((middle, interval.Upper))
                intervals.Push((interval.Lower, middle))
            End While
        End Sub

        Private Shared Function FindStationaryMinimum(chart As ObjectiveChart, lower As Double, upper As Double) As Minimum
            For iteration = 0 To 47
                Dim middle = (lower + upper) / 2.0R
                If middle = lower OrElse middle = upper Then Exit For
                If chart.Evaluate(middle).Derivative < 0.0R Then
                    lower = middle
                Else
                    upper = middle
                End If
            Next
            Dim parameter = (lower + upper) / 2.0R
            Return New Minimum(chart.Evaluate(parameter).Value, parameter, chart)
        End Function

        Private Shared Function DirectionDistance(first As Minimum, second As Minimum) As Double
            Dim firstAngle = If(first.Chart.Inverse, Math.Atan2(1.0R, first.Parameter), Math.Atan(first.Parameter)) * first.Chart.Sign
            Dim secondAngle = If(second.Chart.Inverse, Math.Atan2(1.0R, second.Parameter), Math.Atan(second.Parameter)) * second.Chart.Sign
            Dim distance = Math.Abs(firstAngle - secondAngle)
            Return Math.Min(distance, Math.PI - distance)
        End Function

        Private Shared Function Tolerance(value As Double) As Double
            Return NumericalTolerance * Math.Abs(value)
        End Function

        Private Structure Minimum
            Friend Sub New(value As Double, parameter As Double, chart As ObjectiveChart)
                Me.Value = value
                Me.Parameter = parameter
                Me.Chart = chart
            End Sub
            Friend ReadOnly Value As Double
            Friend ReadOnly Parameter As Double
            Friend ReadOnly Chart As ObjectiveChart
        End Structure

        Private NotInheritable Class ObjectiveChart
            Private ReadOnly terms As ObjectiveTerm()
            Friend ReadOnly Inverse As Boolean
            Friend ReadOnly Sign As Integer

            Friend Sub New(a As Double(), b As Double(), c As Double(), d As Double(), inverse As Boolean, sign As Integer)
                Me.Inverse = inverse
                Me.Sign = sign
                ReDim terms(a.Length - 1)
                For index = 0 To terms.Length - 1
                    Dim scale = Math.Max(c(index), d(index))
                    If scale <= 0.0R OrElse Not DemingPrincipalDirection.Finite(scale) Then Throw New InvalidOperationException(SearchFailure)
                    terms(index) = New ObjectiveTerm(a(index) / scale, sign * b(index) / scale, c(index) / scale, d(index) / scale)
                Next
            End Sub

            Friend Function Evaluate(parameter As Double) As (Value As Double, Derivative As Double, DerivativeScale As Double)
                Dim value As Double, derivative As Double, derivativeScale As Double
                For Each term In terms
                    Dim residual = term.A - term.B * parameter
                    Dim denominator = term.C2 + term.D2 * parameter * parameter
                    value += (residual / Math.Sqrt(denominator)) ^ 2
                    derivative += -2.0R * (residual / denominator) * ((term.U + term.V * parameter) / denominator)
                    derivativeScale += 2.0R * ((Math.Abs(term.A) + Math.Abs(term.B) * parameter) / denominator) *
                        ((Math.Abs(term.U) + Math.Abs(term.V) * parameter) / denominator)
                Next
                Return (value, derivative, derivativeScale)
            End Function

            Friend Function DerivativeBounds(lower As Double, upper As Double) As (Lower As Double, Upper As Double)
                Dim derivativeLower As Double, derivativeUpper As Double
                For Each term In terms
                    Dim residualAtLower = term.A - term.B * lower, residualAtUpper = term.A - term.B * upper
                    Dim gradientAtLower = term.U + term.V * lower, gradientAtUpper = term.U + term.V * upper
                    Dim p1 = -2.0R * residualAtLower * gradientAtLower, p2 = -2.0R * residualAtLower * gradientAtUpper
                    Dim p3 = -2.0R * residualAtUpper * gradientAtLower, p4 = -2.0R * residualAtUpper * gradientAtUpper
                    Dim minimum = Math.Min(Math.Min(p1, p2), Math.Min(p3, p4))
                    Dim maximum = Math.Max(Math.Max(p1, p2), Math.Max(p3, p4))
                    Dim lowDenom = term.C2 + term.D2 * lower * lower
                    Dim highDenom = term.C2 + term.D2 * upper * upper
                    Dim lo = If(minimum < 0.0R, lowDenom, highDenom)
                    Dim hi = If(maximum > 0.0R, lowDenom, highDenom)
                    derivativeLower += minimum / lo / lo
                    derivativeUpper += maximum / hi / hi
                Next
                If Not DemingPrincipalDirection.Finite(derivativeLower) OrElse Not DemingPrincipalDirection.Finite(derivativeUpper) Then
                    Throw New InvalidOperationException(SearchFailure)
                End If
                Dim rounding = NumericalTolerance * Math.Max(Math.Abs(derivativeLower), Math.Abs(derivativeUpper))
                Return (derivativeLower - rounding, derivativeUpper + rounding)
            End Function
        End Class

        Private Structure ObjectiveTerm
            Friend Sub New(a As Double, b As Double, c As Double, d As Double)
                Me.A = a
                Me.B = b
                C2 = c * c
                D2 = d * d
                U = b * C2
                V = a * D2
                If C2 = 0.0R OrElse D2 = 0.0R Then Throw New InvalidOperationException(SearchFailure)
            End Sub
            Friend ReadOnly A As Double
            Friend ReadOnly B As Double
            Friend ReadOnly C2 As Double
            Friend ReadOnly D2 As Double
            Friend ReadOnly U As Double
            Friend ReadOnly V As Double
        End Structure
    End Class
End Namespace
