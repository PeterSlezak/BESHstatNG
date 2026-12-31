Option Strict On

Imports System
Imports System.Threading

Namespace assumptions
    Public Enum FittedNormalTestStatus
        Inapplicable
        InvalidInput
        ConstantSample
        StatisticUnavailable
        CalibrationUnavailable
        ApproximationLimit
        ProbabilityAvailable
    End Enum

    Public NotInheritable Class FittedNormalTestResult
        Friend Sub New(status As FittedNormalTestStatus, Optional statistic As Double? = Nothing,
                       Optional probability As Double? = Nothing, Optional hasTies As Boolean = False)
            Me.Status = status
            Me.Statistic = statistic
            Me.Probability = probability
            Me.HasTies = hasTies
        End Sub

        Public ReadOnly Property Status As FittedNormalTestStatus
        Public ReadOnly Property Statistic As Double?
        Public ReadOnly Property Probability As Double?
        Public ReadOnly Property HasTies As Boolean
    End Class

    ''' <summary>Shapiro–Francia and Cramér–von Mises tests for a fitted continuous normal distribution.</summary>
    Public NotInheritable Class FittedNormalTests
        Public Const ShapiroFranciaMinimum As Integer = 5
        Public Const ShapiroFranciaMaximum As Integer = 5000
        Public Const CramerVonMisesMinimum As Integer = 8

        Private Sub New()
        End Sub

        Public Shared Function Run(sample As Double(), Optional cancellation As CancellationToken = Nothing) As (
            ShapiroFrancia As FittedNormalTestResult, CramerVonMises As FittedNormalTestResult)

            If sample Is Nothing Then Throw New ArgumentNullException(NameOf(sample))
            cancellation.ThrowIfCancellationRequested()
            Dim n = sample.Length
            Dim useSf = n >= ShapiroFranciaMinimum AndAlso n <= ShapiroFranciaMaximum
            Dim useCvm = n >= CramerVonMisesMinimum
            Dim inapplicable As New FittedNormalTestResult(FittedNormalTestStatus.Inapplicable)
            Dim ordered(n - 1) As Double
            For i = 0 To n - 1
                CheckCancellation(i, cancellation)
                If Not Finite(sample(i)) Then
                    Dim invalid As New FittedNormalTestResult(FittedNormalTestStatus.InvalidInput)
                    Return (invalid, invalid)
                End If
                ordered(i) = sample(i)
            Next
            If Not useSf AndAlso Not useCvm Then Return (inapplicable, inapplicable)

            Array.Sort(ordered)
            cancellation.ThrowIfCancellationRequested()
            Dim low = ordered(0), high = ordered(n - 1)
            If low = high Then
                Dim constant As New FittedNormalTestResult(FittedNormalTestStatus.ConstantSample, hasTies:=True)
                Return (If(useSf, constant, inapplicable), If(useCvm, constant, inapplicable))
            End If

            'For like-signed endpoints subtract before scaling to retain small differences at
            'large offsets. With opposite signs, scale around zero to avoid overflowing the range.
            Dim anchor = If(low < 0.0R AndAlso high > 0.0R, 0.0R, low)
            Dim scale = Math.Max(Math.Abs(low - anchor), Math.Abs(high - anchor))
            Dim hasTies As Boolean
            Dim total As New CompensatedSum
            Dim previous As Double
            For i = 0 To n - 1
                CheckCancellation(i, cancellation)
                Dim value = ordered(i)
                If i > 0 AndAlso value = previous Then hasTies = True
                previous = value
                ordered(i) = (value - anchor) / scale
                total.Add(ordered(i))
            Next

            Dim mean = total.Value / n
            Dim squares As New CompensatedSum
            For i = 0 To n - 1
                CheckCancellation(i, cancellation)
                ordered(i) -= mean
                squares.Add(ordered(i) * ordered(i))
            Next
            If Not Finite(squares.Value) OrElse squares.Value <= 0.0R Then
                Dim failed As New FittedNormalTestResult(FittedNormalTestStatus.StatisticUnavailable, hasTies:=hasTies)
                Return (If(useSf, failed, inapplicable), If(useCvm, failed, inapplicable))
            End If
            Return (If(useSf, ShapiroFrancia(ordered, squares.Value, hasTies, cancellation), inapplicable),
                    If(useCvm, CramerVonMises(ordered, squares.Value, hasTies, cancellation), inapplicable))
        End Function

        'Royston (1993) with the normal-score positions used by nortest:
        'https://rdrr.io/cran/nortest/src/R/sf.test.R
        Private Shared Function ShapiroFrancia(centered As Double(), sumSquares As Double, ties As Boolean,
                                               cancellation As CancellationToken) As FittedNormalTestResult
            Dim n = centered.Length
            Dim scores(n - 1) As Double
            Dim sum As New CompensatedSum
            For i = 0 To n - 1
                CheckCancellation(i, cancellation)
                scores(i) = distributions.QNorm((i + 0.625R) / (n + 0.25R), 0.0R, 1.0R)
                sum.Add(scores(i))
            Next
            Dim mean = sum.Value / n
            Dim scoreSquares, crossProduct As New CompensatedSum
            For i = 0 To n - 1
                CheckCancellation(i, cancellation)
                scores(i) -= mean
                scoreSquares.Add(scores(i) * scores(i))
                crossProduct.Add(scores(i) * centered(i))
            Next

            'The OLS residual fraction equals 1 - r² without subtracting nearly equal numbers.
            Dim slope = crossProduct.Value / scoreSquares.Value
            Dim residualSquares As New CompensatedSum
            For i = 0 To n - 1
                CheckCancellation(i, cancellation)
                Dim residual = centered(i) - slope * scores(i)
                residualSquares.Add(residual * residual)
            Next
            Dim complement = residualSquares.Value / sumSquares
            Dim statistic = 1.0R - complement
            If Not Finite(statistic) OrElse statistic < 0.0R OrElse statistic > 1.0R Then
                Return New FittedNormalTestResult(FittedNormalTestStatus.StatisticUnavailable, hasTies:=ties)
            End If

            If complement = 0.0R Then Return WithProbability(statistic, 1.0R, ties)
            Dim u = Math.Log(n), v = Math.Log(u)
            Dim mu = -1.2725R + 1.0521R * (v - u)
            Dim sigma = 1.0308R - 0.26758R * (v + 2.0R / u)
            Dim z = (Math.Log(complement) - mu) / sigma
            Return WithProbability(statistic, distributions.PNorm(-z), ties)
        End Function

        Private Shared Function CramerVonMises(centered As Double(), sumSquares As Double, ties As Boolean,
                                               cancellation As CancellationToken) As FittedNormalTestResult
            Dim n = centered.Length
            Dim sd = Math.Sqrt(sumSquares / (n - 1))
            Dim squares As New CompensatedSum
            For i = 0 To n - 1
                CheckCancellation(i, cancellation)
                Dim cdf = distributions.PNorm(centered(i) / sd)
                Dim difference = cdf - (i + 0.5R) / n
                squares.Add(difference * difference)
            Next
            Dim statistic = 1.0R / (12.0R * n) + squares.Value
            If Not Finite(statistic) Then Return New FittedNormalTestResult(FittedNormalTestStatus.StatisticUnavailable, hasTies:=ties)
            Return CalibrateCramerVonMises(statistic, (1.0R + 0.5R / n) * statistic, ties)
        End Function

        'Stephens (1986), Table 4.9: preserve branch boundaries and the nortest reporting limit.
        'https://rdrr.io/cran/nortest/src/R/cvm.test.R
        Friend Shared Function CalibrateCramerVonMises(statistic As Double, t As Double, ties As Boolean) As FittedNormalTestResult
            If Not Finite(t) OrElse t < 0.0R Then
                Return New FittedNormalTestResult(FittedNormalTestStatus.CalibrationUnavailable, statistic, hasTies:=ties)
            End If
            Dim square = t * t
            Dim p As Double
            If t < 0.0275R Then
                p = AndersonDarlingNormalCalibration.NegativeExponentialMinusOne(-13.953R + 775.5R * t - 12542.61R * square)
            ElseIf t < 0.051R Then
                p = AndersonDarlingNormalCalibration.NegativeExponentialMinusOne(-5.903R + 179.546R * t - 1515.29R * square)
            ElseIf t < 0.092R Then
                p = Math.Exp(0.886R - 31.62R * t + 10.897R * square)
            ElseIf t < 1.1R Then
                p = Math.Exp(1.111R - 34.242R * t + 12.832R * square)
            Else
                Return New FittedNormalTestResult(FittedNormalTestStatus.ApproximationLimit, statistic, hasTies:=ties)
            End If
            Return WithProbability(statistic, p, ties)
        End Function

        Private Shared Function WithProbability(statistic As Double, probability As Double, ties As Boolean) As FittedNormalTestResult
            If Not Finite(probability) OrElse probability < 0.0R OrElse probability > 1.0R Then
                Return New FittedNormalTestResult(FittedNormalTestStatus.CalibrationUnavailable, statistic, hasTies:=ties)
            End If
            Return New FittedNormalTestResult(FittedNormalTestStatus.ProbabilityAvailable, statistic, probability, ties)
        End Function

        Private Shared Sub CheckCancellation(index As Integer, cancellation As CancellationToken)
            If (index And 1023) = 0 Then cancellation.ThrowIfCancellationRequested()
        End Sub

        Private Shared Function Finite(value As Double) As Boolean
            Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
        End Function

        Private Structure CompensatedSum
            Public Value As Double
            Private correction As Double

            Public Sub Add(term As Double)
                Dim adjusted = term - correction
                Dim updated = Value + adjusted
                correction = (updated - Value) - adjusted
                Value = updated
            End Sub
        End Structure
    End Class
End Namespace
