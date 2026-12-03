Option Explicit On
Option Strict On

Imports System

Namespace contingencytable
    ''' <summary>Independently derived inversion of Fisher's conditional
    ''' noncentral-hypergeometric law. No R/Python runtime or copied package code.</summary>
    Public NotInheritable Class ConditionalOddsIntervalCandidate
        Public NotInheritable Class Result
            Public Property Available As Boolean
            Public Property Status As String = String.Empty
            Public Property Method As String = String.Empty
            Public Property Estimate As Double = Double.NaN
            Public Property Lower As Double = Double.NaN
            Public Property Upper As Double = Double.NaN
            Public Property LogLower As Double = Double.NaN
            Public Property LogUpper As Double = Double.NaN
            Public Property LowerTailResidual As Double = Double.NaN
            Public Property UpperTailResidual As Double = Double.NaN
            Public Property Evaluations As Integer
            Public Property Work As Long
            Public Property SupportLower As Long
            Public Property SupportUpper As Long
        End Class

        Private Const MaxSupport As Integer = 4096
        Private Const MaxWork As Long = 2000000
        Private Const RootLogBound As Double = 700.0R
        Private Const ResidualRelativeBudget As Double = 0.0000002R
        Private Sub New()
        End Sub
        Public Shared ReadOnly Property MethodLabel As String
            Get
                Return "Conditional mid-p (Cornfield, epiR-compatible definition)"
            End Get
        End Property

        Private Shared Function Finite(x As Double) As Boolean
            Return Not Double.IsNaN(x) AndAlso Not Double.IsInfinity(x)
        End Function

        Private Shared Sub Add(value As Double, ByRef sum As Double, ByRef compensation As Double)
            Dim corrected As Double = value - compensation
            Dim nextSum As Double = sum + corrected
            compensation = (nextSum - sum) - corrected
            sum = nextSum
        End Sub

        Private NotInheritable Class Workspace
            Public Row1 As Long, Row2 As Long, Col1 As Long, Low As Long, High As Long, Observed As Long
            Public MidP As Boolean
            Public Work As Long, Evaluations As Integer
            Public Function LogRatio(x As Long, logOdds As Double) As Double
                Return logOdds + Math.Log(CDbl(Row1 - x)) - Math.Log(CDbl(x + 1)) +
                    Math.Log(CDbl(Col1 - x)) - Math.Log(CDbl(Row2 - Col1 + x + 1))
            End Function
            Public Function Tail(logOdds As Double, upper As Boolean, Optional target As Double = 0.0R) As Double
                Dim width As Integer = CInt(High - Low + 1)
                Work += 3L * width : Evaluations += 1
                If Work > MaxWork Then Throw New InvalidOperationException("Conditional-tail work budget exceeded.")
                Dim left As Long = Low, right As Long = High
                While left < right
                    Dim middle As Long = left + (right - left) \ 2
                    If LogRatio(middle, logOdds) > 0.0R Then
                        left = middle + 1
                    Else
                        right = middle
                    End If
                End While
                Dim mode As Long = left
                Dim weights(width - 1) As Double
                weights(CInt(mode - Low)) = 1.0R
                For x As Long = mode To High - 1
                    weights(CInt(x + 1 - Low)) = weights(CInt(x - Low)) * Math.Exp(LogRatio(x, logOdds))
                Next
                For x As Long = mode To Low + 1 Step -1
                    weights(CInt(x - 1 - Low)) = weights(CInt(x - Low)) * Math.Exp(-LogRatio(x - 1, logOdds))
                Next
                Dim total As Double = 0.0R, tc As Double = 0.0R, tailSum As Double = 0.0R, sc As Double = 0.0R
                For i As Integer = 0 To width - 1
                    Dim x As Long = Low + i, value As Double = weights(i)
                    Add(value, total, tc)
                    Dim coefficient As Double = -target
                    If (upper AndAlso x > Observed) OrElse (Not upper AndAlso x < Observed) Then
                        coefficient = 1.0R - target
                    ElseIf x = Observed Then
                        coefficient = If(MidP, 0.5R, 1.0R) - target
                    End If
                    Add(value * coefficient, tailSum, sc)
                Next
                Dim answer As Double = tailSum / total
                If Not Finite(answer) OrElse answer < -target - 0.000000000000014210854715202004R OrElse answer > 1.0R - target + 0.000000000000014210854715202004R Then Throw New InvalidOperationException("Conditional tail normalization failed.")
                Return answer
            End Function
        End Class

        Private Shared Function EndpointResolved(lo As Double, hi As Double) As Boolean
            Dim middle As Double = lo + (hi - lo) / 2.0R
            'Resolve the returned odds endpoint, including near log(theta)=0, without
            'oversolving log-space subnormals or imposing an arbitrary finite root cap.
            Return middle = lo OrElse middle = hi OrElse
                BitConverter.DoubleToInt64Bits(Math.Exp(hi)) - BitConverter.DoubleToInt64Bits(Math.Exp(lo)) <= 1L
        End Function

        Private Shared Function Root(w As Workspace, target As Double, lowerEndpoint As Boolean,
                                     ByRef residual As Double) As Double
            Dim lo As Double = -1.0R, hi As Double = 1.0R
            Dim fl As Double = w.Tail(lo, lowerEndpoint, target)
            Dim fh As Double = w.Tail(hi, lowerEndpoint, target)
            If Not lowerEndpoint Then fl = -fl : fh = -fh
            While fl > 0.0R
                If lo <= -RootLogBound Then Throw New InvalidOperationException("Finite positive endpoint below bounded representable root domain.")
                lo = Math.Max(-RootLogBound, 2.0R * lo)
                fl = w.Tail(lo, lowerEndpoint, target)
                If Not lowerEndpoint Then fl = -fl
            End While
            While fh < 0.0R
                If hi >= RootLogBound Then Throw New InvalidOperationException("Finite endpoint above bounded representable root domain.")
                hi = Math.Min(RootLogBound, 2.0R * hi)
                fh = w.Tail(hi, lowerEndpoint, target)
                If Not lowerEndpoint Then fh = -fh
            End While
            For iteration As Integer = 0 To 127
                If EndpointResolved(lo, hi) Then Exit For
                Dim middle As Double = lo + (hi - lo) / 2.0R
                Dim fm As Double = w.Tail(middle, lowerEndpoint, target)
                If Not lowerEndpoint Then fm = -fm
                If fm <= 0.0R Then lo = middle Else hi = middle
            Next
            Dim rootLog As Double = lo + (hi - lo) / 2.0R
            residual = w.Tail(rootLog, lowerEndpoint, target)
            If Not Finite(residual) OrElse Math.Abs(residual) > ResidualRelativeBudget * target OrElse Not EndpointResolved(lo, hi) Then
                Throw New InvalidOperationException("Conditional endpoint root could not be certified within the declared engineering residual/representability budgets.")
            End If
            Return rootLog
        End Function

        Public Shared Function Compute(table As Integer(,), alpha As Double, Optional equalTail As Boolean = False) As Result
            Dim output As New Result With {.Method = If(equalTail, "Conditional exact equal-tail", MethodLabel)}
            If table Is Nothing OrElse table.GetLength(0) <> 2 OrElse table.GetLength(1) <> 2 Then
                output.Status = "INVALID_REQUEST_SHAPE" : Return output
            End If
            Dim a As Long = table(0, 0), b As Long = table(0, 1), c As Long = table(1, 0), d As Long = table(1, 1)
            If a < 0 OrElse b < 0 OrElse c < 0 OrElse d < 0 Then output.Status = "INVALID_REQUEST_NEGATIVE_COUNT" : Return output
            Dim numerator As Double = CDbl(a) * CDbl(d), denominator As Double = CDbl(b) * CDbl(c)
            output.Estimate = If(denominator = 0.0R, If(numerator = 0.0R, Double.NaN, Double.PositiveInfinity), numerator / denominator)
            If Not Finite(alpha) OrElse alpha < 0.000000000001R OrElse alpha > 0.999999999999R Then
                output.Status = "UNAVAILABLE_ALPHA_DOMAIN_1E_MINUS12_TO_1_MINUS1E_MINUS12" : Return output
            End If
            Dim r1 As Long = a + b, r2 As Long = c + d, c1 As Long = a + c
            Dim low As Long = Math.Max(0L, c1 - r2), high As Long = Math.Min(r1, c1)
            output.SupportLower = low : output.SupportUpper = high
            If low = high Then
                output.Available = True : output.Status = "DEGENERATE_CONDITIONAL_MODEL_NO_INFORMATION"
                output.Lower = 0.0R : output.Upper = Double.PositiveInfinity
                output.LogLower = Double.NegativeInfinity : output.LogUpper = Double.PositiveInfinity
                Return output
            End If
            If high - low + 1 > MaxSupport Then output.Status = "UNAVAILABLE_SUPPORT_LIMIT_4096" : Return output
            Dim w As New Workspace With {.Row1 = r1, .Row2 = r2, .Col1 = c1, .Low = low, .High = high,
                .Observed = a, .MidP = Not equalTail}
            Try
                Dim lowerResidual As Double = 0.0R, upperResidual As Double = 0.0R
                Dim logLower As Double = If(a = low, Double.NegativeInfinity, Root(w, alpha / 2.0R, True, lowerResidual))
                Dim logUpper As Double = If(a = high, Double.PositiveInfinity, Root(w, alpha / 2.0R, False, upperResidual))
                output.LogLower = logLower : output.LogUpper = logUpper
                output.Lower = If(a = low, 0.0R, Math.Exp(logLower))
                output.Upper = If(a = high, Double.PositiveInfinity, Math.Exp(logUpper))
                output.LowerTailResidual = lowerResidual : output.UpperTailResidual = upperResidual
                output.Available = True : output.Status = "AVAILABLE_CONDITIONAL_INTERVAL"
            Catch ex As InvalidOperationException
                output.Status = "UNAVAILABLE_NUMERICAL_OR_RESOURCE: " & ex.Message
            End Try
            output.Work = w.Work : output.Evaluations = w.Evaluations
            Return output
        End Function
    End Class
End Namespace
