Option Explicit On
Option Strict On
Option Infer On

Imports System

Namespace SampleSizeCalc
    Friend Module ReliabilityPlanningSearch
        Friend Const MaximumCount As Integer = 1000000

        Friend Function MinimumCount(minimum As Integer, qualifies As Func(Of Integer, Boolean), design As String) As Integer
            If qualifies(minimum) Then Return minimum
            Dim low = minimum + 1
            Dim high = minimum * 2
            While Not qualifies(high)
                If high = MaximumCount Then
                    Throw New InvalidOperationException($"The {design} target cannot be reached within {MaximumCount} observations.")
                End If
                low = high + 1
                high = Math.Min(MaximumCount, high * 2)
            End While
            While low < high
                Dim middle = low + (high - low) \ 2
                If qualifies(middle) Then
                    high = middle
                Else
                    low = middle + 1
                End If
            End While
            Return low
        End Function
    End Module

    ''' <summary>One-way F probability used only for ICC study design.</summary>
    Friend NotInheritable Class IccPlanningPower
        Private ReadOnly logScale As Double
        Private ReadOnly alpha As Double
        Private ReadOnly measurements As Integer
        Private ReadOnly nullIcc As Double
        Private ReadOnly alternativeIcc As Double

        Friend Sub New(measurements As Integer, nullIcc As Double, alternativeIcc As Double, alpha As Double)
            Me.measurements = measurements
            Me.alpha = alpha
            Me.nullIcc = nullIcc
            Me.alternativeIcc = alternativeIcc
            ' c(null) / c(alternative) =
            ' [(1+(m-1)null)/(1+(m-1)alternative)] * [(1-alternative)/(1-null)].
            Dim delta = alternativeIcc - nullIcc
            Dim relativeChange = delta / (1.0R - nullIcc)
            Dim complement = If(relativeChange < 0.5R, PlanningBetaTail.LogOnePlus(-relativeChange),
                                Math.Log((1.0R - alternativeIcc) / (1.0R - nullIcc)))
            Dim m = measurements - 1.0R
            Dim inflation0 = 1.0R + m * nullIcc, inflation1 = 1.0R + m * alternativeIcc
            Dim inflationChange = m * delta / inflation1
            Dim inflation = If(inflationChange < 0.5R, PlanningBetaTail.LogOnePlus(-inflationChange),
                               Math.Log(inflation0 / inflation1))
            logScale = inflation + complement
        End Sub

        Friend Function AtCount(subjects As Integer, upper As Boolean) As Double
            Dim df1 = CLng(subjects) - 1L
            Dim df2 = CLng(subjects) * (CLng(measurements) - 1L)
            ' The supported subject/measurement inputs bound this product below 2^51.
            ' Converting these integer degrees of freedom to Double is exact.
            Dim beta As New PlanningBetaTail(df1 / 2.0R, df2 / 2.0R)
            Dim nullUpper = alpha <= 0.5R
            Dim target = Math.Log(If(nullUpper, alpha, 1.0R - alpha))
            Dim critical = beta.Quantile(target, nullUpper)
            ' The F threshold multiplies by c(null)/c(alternative). This is
            ' an additive shift in the log odds of the equivalent beta variate.
            Return beta.LogTail(critical + logScale / beta.Scale, upper)
        End Function

        Friend Function MeetsTarget(subjects As Integer, beta As Double) As Boolean
            Dim getMiss = beta <= 0.5R
            Dim target = Math.Log(If(getMiss, beta, 1.0R - beta))
            Dim difference = AtCount(subjects, Not getMiss) - target
            ' Use extra precision only to resolve close calls. The trigger does not
            ' modify the acceptance threshold.
            If Math.Abs(difference) <= 2.0E-10R * Math.Max(1.0R, Math.Abs(target)) Then
                Return TSampleSizeCriterion.ResolveIccBoundary(subjects - 1L, CLng(subjects) * (measurements - 1L),
                                                               measurements, nullIcc, alternativeIcc, alpha, beta)
            End If
            Return If(getMiss, difference < 0.0R, difference > 0.0R)
        End Function
    End Class

    ''' <summary>Direct tails of the beta law in centered, scaled log-odds coordinates.</summary>
    Friend NotInheritable Class PlanningBetaTail
        Private Const LogSqrtTwoPi As Double = 0.91893853320467274178R
        Private ReadOnly a As Double
        Private ReadOnly b As Double
        Private ReadOnly total As Double
        Private ReadOnly share As Double
        Private ReadOnly normalizer As Double
        Friend ReadOnly Scale As Double

        Private Shared ReadOnly Nodes As Double() = {
            0.18343464249564980494R, 0.52553240991632898582R, 0.79666647741362673959R, 0.96028985649753623168R
        }
        Private Shared ReadOnly Weights As Double() = {
            0.36268378337836198297R, 0.31370664587788728734R, 0.22238103445337447054R, 0.10122853629037625915R
        }

        Friend Sub New(a As Double, b As Double)
            Me.a = a
            Me.b = b
            total = a + b
            share = a / total
            Scale = Math.Sqrt(1.0R / a + 1.0R / b)
            ' Stirling residuals give the exact density at the logit mode up
            ' to their evaluation precision. Large a*log(a) terms cancel analytically.
            normalizer = StirlingResidual(total) - StirlingResidual(a) - StirlingResidual(b) - LogSqrtTwoPi
        End Sub

        Friend Function Quantile(logProbability As Double, upper As Boolean) As Double
            Dim low = -1.0R, high = 1.0R
            Dim direction = If(upper, -1.0R, 1.0R)
            For i = 0 To 16
                If direction * (LogTail(low, upper) - logProbability) <= 0.0R Then Exit For
                If i = 16 Then Throw New InvalidOperationException("The ICC F critical value could not be bracketed.")
                low *= 2.0R
            Next
            For i = 0 To 16
                If direction * (LogTail(high, upper) - logProbability) >= 0.0R Then Exit For
                If i = 16 Then Throw New InvalidOperationException("The ICC F critical value could not be bracketed.")
                high *= 2.0R
            Next
            Dim point = 0.0R
            For i = 0 To 104
                Dim tail = LogTail(point, upper)
                Dim difference = tail - logProbability
                If Math.Abs(difference) <= 4.0E-15R * Math.Max(1.0R, Math.Abs(logProbability)) Then Return point
                If direction * difference > 0.0R Then
                    high = point
                Else
                    low = point
                End If
                Dim middle = low + (high - low) / 2.0R
                If middle = low OrElse middle = high Then Return middle
                Dim slope = direction * Math.Exp(LogDensity(point) - tail)
                Dim candidate = point - difference / slope
                point = If(candidate > low AndAlso candidate < high, candidate, middle)
            Next
            Throw New InvalidOperationException("The ICC F critical value could not be resolved.")
        End Function

        Friend Function LogTail(point As Double, upper As Boolean) As Double
            ' Integrate away from the mode, so the log-density is nonincreasing.
            Dim right = point >= 0.0R
            Dim direction = If(right, 1.0R, -1.0R)
            Dim origin = LogDensity(point)
            Dim position = 0.0R
            Dim area = 0.0R
            Dim slope = Math.Abs(LogDensitySlope(point))
            For panel = 0 To 127
                Dim nextPosition = position + 1.0R / Math.Max(1.0R, slope)
                Dim estimate = GaussPanel(point, direction, origin, position, nextPosition)
                area += RefinePanel(point, direction, origin, position, nextPosition, estimate, 0)
                Dim edge = point + direction * nextPosition
                slope = Math.Abs(LogDensitySlope(edge))
                ' Log concavity bounds the remaining integral by the exponential
                ' tangent at the endpoint in either tail.
                Dim remainder = Math.Exp(LogDensity(edge) - origin) / slope
                If remainder <= 2.0E-16R * area Then
                    Dim integrated = origin + Math.Log(area)
                    Return If(right = upper, integrated, LogOnePlus(-Math.Exp(integrated)))
                End If
                position = nextPosition
            Next
            Throw New InvalidOperationException("An ICC F tail could not be integrated within the supported precision.")
        End Function

        Private Function RefinePanel(point As Double, direction As Double, origin As Double, left As Double,
                                     right As Double, estimate As Double, depth As Integer) As Double
            Dim center = left + (right - left) / 2.0R
            Dim first = GaussPanel(point, direction, origin, left, center)
            Dim second = GaussPanel(point, direction, origin, center, right)
            Dim sum = first + second
            If Math.Abs(sum - estimate) <= 2.0E-12R * sum OrElse sum = 0.0R Then Return sum
            If depth = 8 Then Throw New InvalidOperationException("An ICC F tail is outside the verified quadrature resolution.")
            Return RefinePanel(point, direction, origin, left, center, first, depth + 1) +
                RefinePanel(point, direction, origin, center, right, second, depth + 1)
        End Function

        Private Function GaussPanel(point As Double, direction As Double, origin As Double, left As Double, right As Double) As Double
            Dim half = (right - left) / 2.0R
            Dim center = left + half
            Dim sum = 0.0R
            For i = 0 To Nodes.Length - 1
                Dim offset = half * Nodes(i)
                sum += Weights(i) * (Math.Exp(LogDensity(point + direction * (center - offset)) - origin) +
                    Math.Exp(LogDensity(point + direction * (center + offset)) - origin))
            Next
            Return half * sum
        End Function

        Private Function LogDensity(point As Double) As Double
            Dim displacement = Scale * point
            If Math.Abs(displacement) < 0.125R Then
                ' Cancel the linear terms before multiplying by the large shape sum.
                Dim residual = ExponentialRemainder(displacement)
                Dim coordinate = share * (displacement + residual)
                Return normalizer - (total * LogRemainder(coordinate) + a * residual)
            End If
            If displacement >= 40.0R Then
                Return normalizer - b * displacement -
                    total * Math.Log(share + (1.0R - share) * Math.Exp(-displacement))
            End If
            Dim product = share * ExpMinusOne(displacement)
            Return normalizer + a * displacement - total * LogOnePlus(product)
        End Function

        Private Function LogDensitySlope(point As Double) As Double
            Dim displacement = Scale * point
            If displacement >= 40.0R Then
                Dim reciprocal = Math.Exp(-displacement)
                Return -Scale * a * (1.0R - share) * (1.0R - reciprocal) / (share + (1.0R - share) * reciprocal)
            End If
            Dim offset = ExpMinusOne(displacement)
            Return -Scale * a * (1.0R - share) * offset / (1.0R + share * offset)
        End Function

        Private Shared Function ExponentialRemainder(x As Double) As Double
            Dim term = x * x / 2.0R
            Dim sum = term
            For k = 3 To 15
                term *= x / k
                sum += term
            Next
            Return sum
        End Function

        Private Shared Function ExpMinusOne(x As Double) As Double
            Return If(Math.Abs(x) < 0.125R, x + ExponentialRemainder(x), Math.Exp(x) - 1.0R)
        End Function

        Private Shared Function LogRemainder(x As Double) As Double
            Dim term = -x * x
            Dim sum = term / 2.0R
            For k = 3 To 16
                term *= -x
                sum += term / k
            Next
            Return sum
        End Function

        Friend Shared Function LogOnePlus(x As Double) As Double
            Dim y = 1.0R + x
            If y = 1.0R Then Return x
            Return Math.Log(y) * (x / (y - 1.0R))
        End Function

        Private Shared Function StirlingResidual(x As Double) As Double
            If x < 8.0R Then Return StatisticalSpecialFunctions.LogGamma(x) - ((x - 0.5R) * Math.Log(x) - x + LogSqrtTwoPi)
            Dim inverse = 1.0R / x
            Dim square = inverse * inverse
            Return inverse * (1.0R / 12.0R + square * (-1.0R / 360.0R + square * (1.0R / 1260.0R +
                square * (-1.0R / 1680.0R + square * (1.0R / 1188.0R + square * (-691.0R / 360360.0R +
                square * (1.0R / 156.0R - square * 3617.0R / 122400.0R)))))))
        End Function
    End Class
End Namespace
