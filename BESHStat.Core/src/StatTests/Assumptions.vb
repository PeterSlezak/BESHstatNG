Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Numerics
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.Matrix

Namespace assumptions


    Public Module Assumptions

        ''' <summary>
        ''' Performs the Shapiro–Wilk test for normality on a univariate dataset.
        ''' </summary>
        ''' <param name="data">
        ''' A one-dimensional array of doubles containing the sample data.
        ''' </param>
        ''' <param name="strErr">
        ''' A string passed by reference that will contain error messages if the test cannot be performed
        ''' (e.g., sample size too small, zero range, or too large sample size).
        ''' </param>
        ''' <returns>
        ''' A <see cref="TestResult"/> containing:
        ''' <list type="bullet">
        ''' <item><description><c>TestStatistics1</c>: the Shapiro–Wilk W statistic.</description></item>
        ''' <item><description><c>Pvalue</c>: the p-value for the test of normality.</description></item>
        ''' </list>
        ''' Returns <c>Nothing</c> if the test cannot be performed due to invalid sample size or data conditions.
        ''' </returns>
        ''' <remarks>
        ''' - Based on Algorithm AS R94, *Applied Statistics* (1995), Vol. 44, No. 4.  
        ''' - Tests the null hypothesis that the data are normally distributed.  
        ''' - Valid for sample sizes 3 ≤ n ≤ 5000.  
        ''' - For n &lt; 3 or n &gt; 5000, the test is not computed.  
        ''' - For very small samples, exact p-values are used; for larger samples, approximations are applied.  
        ''' </remarks>
        ''' <example>
        ''' ' Example: test normality of a dataset
        ''' Dim data() As Double = {1.2, 2.3, 2.1, 1.9, 2.0, 2.2}
        ''' Dim errMsg As String = ""
        ''' Dim result As TestResult = ShapiroWilk(data, errMsg)
        ''' If result Is Nothing Then
        '''     Console.WriteLine("Error: "  errMsg)
        ''' Else
        '''     Console.WriteLine("W statistic: "  result.TestStatistics1)
        '''     Console.WriteLine("p-value: "  result.Pvalue)
        ''' End If
        ''' </example>
        Public Function ShapiroWilk(data() As Double, ByRef strErr As String) As TestResult
            ' if Arg = 0 function return W statistics, if higher (> 0) return p-value
            ' Function use algorythm AS R94 APPL. STATIST. (1995) VOL.44, NO.4
            Dim out = New TestResult, x() As Double
            Dim i As Integer, i1 As Integer
            Dim a() As Double, W As Double 'the p-value of W and the  W-statistis
            Dim AN25 As Double, SUMM2 As Double, SSUMM2 As Double, RSN As Double, a1 As Double, a2 As Double, fac As Double
            Dim xi As Double, ASA As Double, XSX As Double, w1 As Double, y As Double, m As Double, S As Double, Gamma As Double

            strErr = String.Empty
            Dim n As Integer = data.Length
            ReDim a(n), x(n)
            'original code use 1 based arrays. Shift data by 1
            Array.Sort(data)
            For i = 0 To n - 1
                x(i + 1) = data(i)
            Next

            ' Here start algorythm AS R94 APPL. STATIST. (1995) VOL.44, NO.4
            ' Calculates the Shapiro-Wilk W test and its significance level
            Dim PW As Double = 1.0
            If W >= 0 Then W = 1

            Dim an As Double = n
            Dim n2 As Integer = Convert.ToInt32(n / 2.0R)
            Dim nn2 As Integer = n2

            If n Mod 2 = 0 Then ' N2 = 1/2N if N is even, 1/2(N-1) if N is odd
                n2 = Convert.ToInt32(n / 2.0R)
            Else
                n2 = Convert.ToInt32((n - 1) / 2.0R)
            End If

            ' IF N2 < NN2 Then RETURN
            If n < 3 Then
                strErr = "Small sample size (N < 3); For further information see Remark  AS R94."
                Return Nothing
            End If

            Select Case n
                Case Is = 3
                    a(1) = 1.0 / Math.Sqrt(2.0)
                Case Is <= 5 ' AS R94 small-sample coefficients: correct only the first weight
                    AN25 = an + 0.25
                    SUMM2 = 0.0
                    For i = 1 To n2
                        a(i) = Global.BESHStatNG.Core.distributions.NormSInv((i - 0.375) / AN25)
                        SUMM2 += a(i) * a(i)
                    Next

                    SUMM2 = SUMM2 * 2
                    SSUMM2 = Math.Sqrt(SUMM2)
                    RSN = 1 / (an ^ 0.5)
                    a1 = ((0.221157 * RSN) - 0.147981 * RSN ^ 2 - 2.07119 * RSN ^ 3 + 4.434685 * RSN ^ 4 - 2.706056 * RSN ^ 5) - (a(1) / SSUMM2)
                    i1 = 2
                    fac = Math.Sqrt((SUMM2 - 2.0 * a(1) ^ 2) / (1.0 - 2.0 * a1 ^ 2))
                    a(1) = a1
                    For i = i1 To nn2
                        a(i) = -a(i) / fac
                    Next
                Case Else
                    AN25 = an + 0.25
                    SUMM2 = 0
                    For i = 1 To n2
                        a(i) = Global.BESHStatNG.Core.distributions.NormSInv((i - 0.375) / AN25)
                        SUMM2 += a(i) * a(i)
                    Next

                    SUMM2 = SUMM2 * 2
                    SSUMM2 = Math.Sqrt(SUMM2)
                    RSN = 1 / Math.Sqrt(an)
                    a1 = ((0.221157 * RSN) - 0.147981 * RSN ^ 2 - 2.07119 * RSN ^ 3 + 4.434685 * RSN ^ 4 - 2.706056 * RSN ^ 5) - (a(1) / SSUMM2)
                    a2 = -a(2) / SSUMM2 + (0.042981 * RSN - 0.293762 * RSN ^ 2 - 1.752461 * RSN ^ 3 + 5.682633 * RSN ^ 4 - 3.582633 * RSN ^ 5)
                    i1 = 3

                    fac = Math.Sqrt((SUMM2 - 2.0 * a(1) ^ 2 - 2.0 * a(2) ^ 2) / (1.0 - 2.0 * a1 ^ 2 - 2.0 * a2 ^ 2))
                    a(1) = a1 : a(2) = a2

                    For i = i1 To nn2
                        a(i) = -a(i) / fac
                    Next
            End Select

            ' If W input as negative, calculate significance level of -W
            If W < 0.0 Then w1 = 1.0 + W

            ' Check for zero range
            Dim Range As Double = x(n) - x(1)
            If Range < 1.0E-19 Then
                strErr = "The  data  have  zero  range. For more info see (Remark AS R94)."
                Return Nothing
            End If

            ' Check for correct sort order on range - scaled X
            Dim xx As Double = x(1) / Range
            Dim sx As Double = xx
            Dim SA As Double = -a(1)
            Dim j As Integer = n - 1
            For i = 2 To n
                xi = x(i) / Range
                sx += xi
                If i > j Then ' originaly: if i<> j then SA = SA + SIGN(1, I - J) * A(MIN(I, J))
                    SA = SA + 1.0 * a(Math.Min(i, j))
                ElseIf i < j Then
                    SA = SA - 1.0 * a(Math.Min(i, j))
                End If
                xx = xi
                j -= 1
            Next

            If n > 5000 Then
                strErr = "Shapiro: Sample size is too large (N > 5000)."
                Return Nothing
            End If

            ' Fit W statistic as squared correlation between data and coefficients
            SA = SA / n
            sx = sx / n
            Dim SSA As Double = 0.0
            Dim SSX As Double = 0.0
            Dim SAX As Double = 0.0
            j = n
            For i = 1 To n
                If i > j Then
                    ASA = 1 * a(Math.Min(i, j)) - SA
                ElseIf i < j Then
                    ASA = -1 * a(Math.Min(i, j)) - SA
                Else
                    ASA = -SA
                End If
                XSX = x(i) / Range - sx
                SSA += ASA * ASA
                SSX += XSX * XSX
                SAX += ASA * XSX
                j -= 1
            Next

            ' W1 equals (1-W) claculated to avoid excessive rounding error
            ' for W very near 1 (a potential problem in very large samples)
            Dim SSASSX As Double = Math.Sqrt(SSA * SSX)
            w1 = (SSASSX - SAX) * (SSASSX + SAX) / (SSA * SSX)
            W = 1.0 - w1

            ' Fit significance level for W (exact for N=3)
            Select Case n ' neriesi n<3 to treba vyriesit na zaciatku
                Case Is = 3
                    PW = Math.Max(0.0, Math.Min(1.0, (6.0 / Math.PI) * (Math.Asin(Math.Sqrt(Math.Max(0.0, Math.Min(1.0, W)))) - Math.PI / 3.0)))

                    'outputs
                    out.Pvalue = PW
                    out.TestStatistics1 = W
                    Return out
                Case Is <= 11
                    y = Math.Log(w1)
                    xx = Math.Log(an)
                    m = 0.0
                    S = 1.0
                    Gamma = (-2.273 + 0.459 * an)
                    If y >= Gamma Then
                        PW = 1.0E-19

                        'outputs
                        out.Pvalue = PW
                        out.TestStatistics1 = W
                        Return out
                    End If
                    y = -Math.Log(Gamma - y)
                    m = (0.544 - 0.39978 * an + 0.025054 * an ^ 2 - 0.0006714 * an ^ 3)
                    S = Math.Exp(1.3822 - 0.77857 * an + 0.062767 * an ^ 2 - 0.0020322 * an ^ 3)
                Case Is > 11
                    y = Math.Log(w1)
                    xx = Math.Log(an)
                    m = 0.0 : S = 1.0
                    Gamma = (-2.273 + 0.459 * an)
                    m = (-1.5861 - 0.31082 * xx - 0.083751 * xx ^ 2 + 0.0038915 * xx ^ 3)
                    S = Math.Exp(-0.4803 - 0.082676 * xx + 0.0030302 * xx ^ 2)
            End Select

            'Phi(-z) evaluates the upper tail directly through erfc, including p << epsilon.
            PW = Global.BESHStatNG.Core.distributions.PNorm(-((y - m) / S))
            out.Pvalue = PW
            out.TestStatistics1 = W
            Return out
        End Function

        ''' <summary>
        ''' Performs the D'Agostino–Pearson K² test for normality on a univariate dataset.
        ''' </summary>
        ''' <param name="Values">
        ''' A one-dimensional array of doubles containing the sample data.
        ''' </param>
        ''' <param name="strErr">
        ''' A string passed by reference that will contain error messages if the test cannot be performed
        ''' (e.g., sample size too small).
        ''' </param>
        ''' <returns>
        ''' A <see cref="TestResult"/> containing:
        ''' <list type="bullet">
        ''' <item><description><c>TestStatistics1</c>: the K² test statistic (sum of squared z-scores for skewness and kurtosis).</description></item>
        ''' <item><description><c>Pvalue</c>: the p-value for the test of normality.</description></item>
        ''' </list>
        ''' Returns <c>Nothing</c> if the sample size is less than 9.
        ''' </returns>
        ''' <remarks>
        ''' - Based on D'Agostino and Pearson (1973), *Biometrika*, 60, 613–622.  
        ''' - Extended by D'Agostino, Belanger, and D'Agostino Jr. (1990), *American Statistician*, 44, 316–321.  
        ''' - Tests the null hypothesis that the data are normally distributed.  
        ''' - Valid only for sample sizes n ≥ 9.  
        ''' - Combines skewness and kurtosis into a single omnibus test statistic.  
        ''' </remarks>
        ''' <example>
        ''' ' Example: test normality of a dataset
        ''' Dim data() As Double = {1.2, 2.3, 2.1, 1.9, 2.0, 2.2, 2.5, 2.4, 2.3}
        ''' Dim errMsg As String = ""
        ''' Dim result As TestResult = DAgostino(data, errMsg)
        ''' If result Is Nothing Then
        '''     Console.WriteLine("Error: "  errMsg)
        ''' Else
        '''     Console.WriteLine("K² statistic: "  result.TestStatistics1)
        '''     Console.WriteLine("p-value: "  result.Pvalue)
        ''' End If
        ''' </example>
        Public Function DAgostino(Values() As Double, strErr As String) As TestResult
            Dim out = New TestResult

            'get number of valid values
            'ignore - Empty cells, logical values, text, or error values

            Dim n As Double = CDbl(Values.Length)

            ' According (American Statistician, 44,3 16-321) the hypothesis based on this test is justiafable only if n >= 9.
            If n < 9 Then
                strErr = "Function DAgostino: Sample size too small n < 9. Inference could be inappropriate. See (American Statistician, 44,3 16-321)."
                Return Nothing
            End If

            If Values.All(Function(value) value = Values(0)) Then
                out.TestStatistics1 = Double.NaN
                out.Pvalue = Double.NaN
                Return out
            End If

            Dim Skew As Double, Kurt As Double
            If Not DaStableBiasedMoments(Values, Skew, Kurt) Then
                out.TestStatistics1 = Double.NaN
                out.Pvalue = Double.NaN
                Return out
            End If

            ' compute test statistics for skewness
            Dim y As Double = Skew * Math.Sqrt(((n + 1) * (n + 3)) / (6 * (n - 2)))
            Dim Beta2 As Double = (3.0 * (n ^ 2 + 27 * n - 70) * (n + 1) * (n + 3)) / ((n - 2) * (n + 5) * (n + 7) * (n + 9))
            Dim w2 As Double = Math.Sqrt(2 * (Beta2 - 1)) - 1
            Dim W As Double = Math.Sqrt(w2)
            Dim Delta As Double = 1.0 / Math.Sqrt(Math.Log(W))
            Dim Alpha As Double = Math.Sqrt(2.0 / (w2 - 1.0))
            Dim Zskewness As Double = Delta * Math.Log(y / Alpha + Math.Sqrt((y / Alpha) ^ 2 + 1.0))

            ' compute test statistics for kurtosis
            Dim Eb2 As Double = (3.0 * (n - 1.0)) / (n + 1.0)
            Dim varb2 As Double = (24.0 * n * (n - 2.0) * (n - 3.0)) / (((n + 1.0) ^ 2) * (n + 3.0) * (n + 5.0))
            Dim x As Double = (Kurt - Eb2) / Math.Sqrt(varb2)
            Dim j As Double = (6 * (n ^ 2 - 5.0 * n + 2.0)) / ((n + 7.0) * (n + 9.0)) * Math.Sqrt((6.0 * (n + 3.0) * (n + 5.0)) / (n * (n - 2.0) * (n - 3.0)))
            Dim a As Double = 6.0 + (8.0 / j) * ((2.0 / j) + Math.Sqrt(1.0 + 4.0 / (j ^ 2)))
            Dim cubeArgument As Double = (1.0 - 2.0 / a) / (1.0 + x * Math.Sqrt(2.0 / (a - 4.0)))
            Dim cubeRoot As Double = If(Double.IsNaN(cubeArgument), Double.NaN, Math.Sign(cubeArgument) * Math.Pow(Math.Abs(cubeArgument), 1.0 / 3.0))
            Dim Zkurtosis As Double = ((1.0 - 2.0 / (9.0 * a)) - cubeRoot) / Math.Sqrt(2.0 / (9.0 * a))

            ' compute test statistics K2 and p-value
            out.TestStatistics1 = (Zskewness * Zskewness) + (Zkurtosis * Zkurtosis)
            out.Pvalue = Math.Exp(-out.TestStatistics1 / 2.0R) 'two sided test

            Return out
        End Function

        Private Sub DaCompensatedAdd(value As Double, ByRef total As Double, ByRef correction As Double)
            Dim updated As Double = total + value
            correction += If(Math.Abs(total) >= Math.Abs(value), (total - updated) + value, (value - updated) + total)
            total = updated
        End Sub

        Private Function DaPowerScale(value As Double) As Double
            Dim exponent As Long = (BitConverter.DoubleToInt64Bits(value) >> 52) And &H7FFL
            Return BitConverter.Int64BitsToDouble(If(exponent = 0, 1L, exponent) << 52)
        End Function

        Private Function DaStableBiasedMoments(values As Double(), ByRef skew As Double, ByRef kurt As Double) As Boolean
            ' Isolated fifth-policy proposal: local affine normalization, no shared moment helper edits.
            Dim maximum As Double = 0.0R
            For Each value As Double In values
                If Double.IsNaN(value) OrElse Double.IsInfinity(value) Then Return False
                maximum = Math.Max(maximum, Math.Abs(value))
            Next
            If maximum = 0.0R Then Return False
            Dim firstScale As Double = DaPowerScale(maximum), pivot As Double = values(0) / firstScale
            Dim shifted(values.Length - 1) As Double, range As Double = 0.0R
            For i As Integer = 0 To values.Length - 1
                Dim normalized As Double = values(i) / firstScale
                ' Explicit unsupported boundary if the power-of-two scaling itself loses input bits.
                If normalized * firstScale <> values(i) Then Return False
                shifted(i) = normalized - pivot
                range = Math.Max(range, Math.Abs(shifted(i)))
            Next
            If range = 0.0R Then Return False
            Dim secondScale As Double = DaPowerScale(range), total As Double = 0.0R, correction As Double = 0.0R
            For i As Integer = 0 To shifted.Length - 1
                shifted(i) /= secondScale
                DaCompensatedAdd(shifted(i), total, correction)
            Next
            Dim count As Double = CDbl(values.Length), mean As Double = (total + correction) / count
            Dim s2 As Double = 0.0R, c2 As Double = 0.0R, s3 As Double = 0.0R, c3 As Double = 0.0R, s4 As Double = 0.0R, c4 As Double = 0.0R
            For Each value As Double In shifted
                Dim d As Double = value - mean, square As Double = d * d
                DaCompensatedAdd(square, s2, c2)
                DaCompensatedAdd(square * d, s3, c3)
                DaCompensatedAdd(square * square, s4, c4)
            Next
            Dim m2 As Double = (s2 + c2) / count
            If m2 <= 0.0R Then Return False
            skew = ((s3 + c3) / count) / (m2 * Math.Sqrt(m2))
            kurt = ((s4 + c4) / count) / (m2 * m2)
            Return Not (Double.IsNaN(skew) OrElse Double.IsInfinity(skew) OrElse Double.IsNaN(kurt) OrElse Double.IsInfinity(kurt))
        End Function

        ''' <summary>Fitted-normal Anderson-Darling test, Stephens (1986), Chapter 4, Case 3.</summary>
        ''' <param name="x">8 to 8192 finite observations. The array and its bits are not mutated.</param>
        ''' <returns>TestStatistics1 is modified z = raw A2 * (1 + .75/n + 2.25/n^2),
        ''' using fitted mean and sample SD (variance divisor n-1). Pvalue is the approximate
        ''' upper-tail probability for 0 &lt;= z &lt;= 1.159; otherwise NaN retains a valid statistic.
        ''' strSpecialInformation explains unavailable inference or the continuous-reference ties qualification.</returns>
        ''' <remarks>Table 4.9's literal four fits and historical endpoints are retained, including
        ''' the join mismatch at .600. No extreme-tail extrapolation, clipping, p floor or exact-p claim.
        ''' Above the rounded tabulated .005 critical point, information is not a numeric p bound or decision.
        ''' Tied nonconstant inputs retain their reference qualification even when calibration is unavailable.
        ''' Constant/nonfinite inputs have no fitted-normal inference. Sort and interval work use a copy.</remarks>
        ''' <example>
        ''' Dim data() As Double = {-1.2, -.7, -.3, 0, .15, .32, .5, .9, 1.1, 1.3, -.1, .22, .45, -.55, .78, 1.05, -.95, .6, -.4, .12}
        ''' Dim result = AndersonDarlingTEST(data) ' z approximately .1324953881; p approximately .9809940432
        ''' </example>
        Public Function AndersonDarlingTEST(x() As Double) As TestResult
            Dim result As New TestResult With {.TestStatistics1 = Double.NaN, .Pvalue = Double.NaN}
            If x Is Nothing OrElse x.Length < 8 OrElse x.Length > 8192 Then
                result.strSpecialInformation = "Fitted-normal AD requires 8 <= n <= 8192 finite observations."
                Return result
            End If
            Dim seen As New System.Collections.Generic.HashSet(Of Double), ties As Boolean = False
            For Each value In x
                If Double.IsNaN(value) OrElse Double.IsInfinity(value) Then
                    result.strSpecialInformation = "Fitted-normal AD statistic unavailable: every observation must be finite."
                    Return result
                End If
                If Not seen.Add(value) Then ties = True
            Next
            If seen.Count = 1 Then
                result.strSpecialInformation = "Fitted-normal AD statistic unavailable: constant observations have no positive fitted spread."
                Return result
            End If
            Try
                result.TestStatistics1 = (New AndersonDarlingBoundedArithmetic()).Statistic(x)
            Catch ex As ArithmeticException
                result.strSpecialInformation = "Fitted-normal AD statistic unavailable: bounded numerical work or accuracy could not be certified."
                Return result
            End Try
            If Double.IsNaN(result.TestStatistics1) OrElse Double.IsInfinity(result.TestStatistics1) Then
                result.strSpecialInformation = "Fitted-normal AD statistic unavailable: bounded numerical domain or accuracy could not be certified."
                Return result
            End If
            result.Pvalue = AndersonDarlingNormalCalibration.Probability(result.TestStatistics1)
            If Double.IsNaN(result.Pvalue) Then
                result.strSpecialInformation = AndersonDarlingNormalCalibration.UnavailableInformation(result.TestStatistics1)
            End If
            If ties Then
                result.strSpecialInformation = If(String.IsNullOrEmpty(result.strSpecialInformation), String.Empty, result.strSpecialInformation & " ") &
                    "Ties retained: approximate p-value uses the continuous fitted-normal reference; rounding or discreteness can change its nominal interpretation."
            End If
            Return result
        End Function

        Private ReadOnly AndersonDarlingFixedScale As BigInteger = BigInteger.One << 256

        Private Function AndersonDarlingFloor(n As BigInteger, d As BigInteger) As BigInteger
            Dim r As BigInteger, q As BigInteger = BigInteger.DivRem(n, d, r)
            If Not r.IsZero AndAlso n.Sign <> d.Sign Then q -= BigInteger.One
            Return q
        End Function
        Private Function AndersonDarlingCeiling(n As BigInteger, d As BigInteger) As BigInteger
            Return -AndersonDarlingFloor(-n, d)
        End Function

        Private Structure AndersonDarlingInterval
            Public ReadOnly Lower As BigInteger
            Public ReadOnly Upper As BigInteger
            Public Sub New(lo As BigInteger, hi As BigInteger)
                If lo > hi Then Throw New ArithmeticException("AD_INTERVAL_ORDER")
                Lower = lo : Upper = hi
            End Sub
            Public Shared Function IntegerValue(value As Integer) As AndersonDarlingInterval
                Dim v As BigInteger = New BigInteger(value) * AndersonDarlingFixedScale
                Return New AndersonDarlingInterval(v, v)
            End Function
            Public Shared Operator +(a As AndersonDarlingInterval, b As AndersonDarlingInterval) As AndersonDarlingInterval
                Return New AndersonDarlingInterval(a.Lower + b.Lower, a.Upper + b.Upper)
            End Operator
            Public Shared Operator -(a As AndersonDarlingInterval) As AndersonDarlingInterval
                Return New AndersonDarlingInterval(-a.Upper, -a.Lower)
            End Operator
            Public Shared Operator -(a As AndersonDarlingInterval, b As AndersonDarlingInterval) As AndersonDarlingInterval
                Return a + (-b)
            End Operator
            Public Shared Operator *(a As AndersonDarlingInterval, b As AndersonDarlingInterval) As AndersonDarlingInterval
                Dim aa() As BigInteger = {a.Lower * b.Lower, a.Lower * b.Upper, a.Upper * b.Lower, a.Upper * b.Upper}
                Return New AndersonDarlingInterval(AndersonDarlingFloor(aa.Min(), AndersonDarlingFixedScale), AndersonDarlingCeiling(aa.Max(), AndersonDarlingFixedScale))
            End Operator
            Public Shared Operator /(a As AndersonDarlingInterval, b As AndersonDarlingInterval) As AndersonDarlingInterval
                If b.Lower <= BigInteger.Zero AndAlso b.Upper >= BigInteger.Zero Then Throw New ArithmeticException("AD_INTERVAL_ZERO_DIVISOR")
                Dim lower(3) As BigInteger, upper(3) As BigInteger, j As Integer = 0
                For Each n As BigInteger In New BigInteger() {a.Lower, a.Upper}
                    For Each d As BigInteger In New BigInteger() {b.Lower, b.Upper}
                        lower(j) = AndersonDarlingFloor(n * AndersonDarlingFixedScale, d)
                        upper(j) = AndersonDarlingCeiling(n * AndersonDarlingFixedScale, d)
                        j += 1
                    Next
                Next
                Return New AndersonDarlingInterval(lower.Min(), upper.Max())
            End Operator
        End Structure

        Private NotInheritable Class AndersonDarlingBoundedArithmetic
            Private ReadOnly one As AndersonDarlingInterval = AndersonDarlingInterval.IntegerValue(1)
            Private ReadOnly two As AndersonDarlingInterval = AndersonDarlingInterval.IntegerValue(2)
            Private ReadOnly logTwo As AndersonDarlingInterval
            Private ReadOnly logTwoPi As AndersonDarlingInterval
            Private ReadOnly inverseSqrtTwoPi As AndersonDarlingInterval
            Private ReadOnly tiny As BigInteger = BigInteger.One << 64
            Private work As Integer
            Private Sub Tick()
                work += 1
                If work > 12000000 Then Throw New ArithmeticException("AD_INTERVAL_WORK_BOUND")
            End Sub
            Public Sub New()
                logTwo = LogUnit(two)
                Dim pi As AndersonDarlingInterval = I(16) * AtanReciprocal(5) - I(4) * AtanReciprocal(239)
                logTwoPi = LogInterval(two * pi)
                inverseSqrtTwoPi = one / SqrtInterval(two * pi)
            End Sub
            Private Shared Function I(value As Integer) As AndersonDarlingInterval
                Return AndersonDarlingInterval.IntegerValue(value)
            End Function
            Private Shared Function AbsMax(a As AndersonDarlingInterval) As BigInteger
                Return BigInteger.Max(BigInteger.Abs(a.Lower), BigInteger.Abs(a.Upper))
            End Function
            Private Shared Function HullWithZero(a As AndersonDarlingInterval) As AndersonDarlingInterval
                Return New AndersonDarlingInterval(BigInteger.Min(BigInteger.Zero, a.Lower), BigInteger.Max(BigInteger.Zero, a.Upper))
            End Function
            Private Function AtanReciprocal(divisor As Integer) As AndersonDarlingInterval
                Dim total As AndersonDarlingInterval = I(0), power As BigInteger = New BigInteger(divisor)
                For k As Integer = 0 To 1023
                    Tick()
                    Dim denominator As BigInteger = power * New BigInteger(2 * k + 1)
                    Dim term As New AndersonDarlingInterval(AndersonDarlingFloor(AndersonDarlingFixedScale, denominator), AndersonDarlingCeiling(AndersonDarlingFixedScale, denominator))
                    If (k And 1) = 1 Then term = -term
                    total = total + term
                    power *= New BigInteger(divisor * divisor)
                    Dim nextDenominator As BigInteger = power * New BigInteger(2 * k + 3)
                    Dim nextTerm As New AndersonDarlingInterval(AndersonDarlingFloor(AndersonDarlingFixedScale, nextDenominator), AndersonDarlingCeiling(AndersonDarlingFixedScale, nextDenominator))
                    If (k And 1) = 0 Then nextTerm = -nextTerm
                    If AbsMax(nextTerm) <= BigInteger.One Then Return total + HullWithZero(nextTerm)
                Next
                Throw New ArithmeticException("AD_ATAN_WORK_BOUND")
            End Function
            Private Shared Function IntegerSqrt(value As BigInteger) As BigInteger
                If value.Sign < 0 Then Throw New ArithmeticException("AD_NEGATIVE_SQRT")
                If value.IsZero Then Return BigInteger.Zero
                Dim bits As Integer = value.ToByteArray().Length * 8
                Dim estimate As BigInteger = BigInteger.One << ((bits + 1) \ 2)
                For k As Integer = 0 To 1023
                    Dim nextEstimate As BigInteger = (estimate + value / estimate) / New BigInteger(2)
                    If nextEstimate >= estimate Then Return estimate
                    estimate = nextEstimate
                Next
                Throw New ArithmeticException("AD_SQRT_WORK_BOUND")
            End Function
            Private Shared Function SqrtInterval(a As AndersonDarlingInterval) As AndersonDarlingInterval
                If a.Lower.Sign < 0 Then Throw New ArithmeticException("AD_SQRT_INTERVAL_DOMAIN")
                Dim lo As BigInteger = IntegerSqrt(a.Lower * AndersonDarlingFixedScale)
                Dim hi As BigInteger = IntegerSqrt(a.Upper * AndersonDarlingFixedScale)
                If hi * hi < a.Upper * AndersonDarlingFixedScale Then hi += BigInteger.One
                Return New AndersonDarlingInterval(lo, hi)
            End Function
            Private Function LogUnit(a As AndersonDarlingInterval) As AndersonDarlingInterval
                Dim y As AndersonDarlingInterval = (a - one) / (a + one)
                If y.Lower.Sign < 0 OrElse y.Upper >= AndersonDarlingFixedScale Then Throw New ArithmeticException("AD_LOG_UNIT_DOMAIN")
                Dim square As AndersonDarlingInterval = y * y, power As AndersonDarlingInterval = y, total As AndersonDarlingInterval = y
                For k As Integer = 1 To 1023
                    Tick()
                    power = power * square
                    total = total + power / I(2 * k + 1)
                    Dim remainder As AndersonDarlingInterval = two * power * square / (I(2 * k + 3) * (one - square))
                    If remainder.Upper <= tiny Then Return two * total + New AndersonDarlingInterval(BigInteger.Zero, remainder.Upper)
                Next
                Throw New ArithmeticException("AD_LOG_WORK_BOUND")
            End Function
            Private Function LogPoint(value As BigInteger) As AndersonDarlingInterval
                If value.Sign <= 0 Then Throw New ArithmeticException("AD_LOG_DOMAIN")
                Dim exponent As Integer = 0, lo As BigInteger = value, hi As BigInteger = value
                While lo < AndersonDarlingFixedScale
                    lo <<= 1 : hi <<= 1 : exponent -= 1
                End While
                While hi > 2 * AndersonDarlingFixedScale
                    lo = AndersonDarlingFloor(lo, New BigInteger(2)) : hi = AndersonDarlingCeiling(hi, New BigInteger(2)) : exponent += 1
                End While
                If lo < AndersonDarlingFixedScale Then Throw New ArithmeticException("AD_LOG_NORMALIZATION")
                Return LogUnit(New AndersonDarlingInterval(lo, hi)) + I(exponent) * logTwo
            End Function
            Private Function LogInterval(a As AndersonDarlingInterval) As AndersonDarlingInterval
                Return New AndersonDarlingInterval(LogPoint(a.Lower).Lower, LogPoint(a.Upper).Upper)
            End Function
            Private Function ExpNegativePoint(value As BigInteger) As AndersonDarlingInterval
                If value.Sign > 0 Then Throw New ArithmeticException("AD_EXP_POSITIVE_DOMAIN")
                Dim exponent As Integer = 0, reduced As New AndersonDarlingInterval(-value, -value)
                While reduced.Upper > AndersonDarlingFixedScale / New BigInteger(8)
                    reduced = reduced / two : exponent += 1
                    If exponent > 32 Then Throw New ArithmeticException("AD_EXP_RANGE_BOUND")
                End While
                Dim term As AndersonDarlingInterval = one, total As AndersonDarlingInterval = one
                For k As Integer = 1 To 1023
                    Tick()
                    term = -term * reduced / I(k)
                    total = total + term
                    Dim nextTerm As AndersonDarlingInterval = -term * reduced / I(k + 1)
                    If AbsMax(nextTerm) <= tiny Then
                        total = total + HullWithZero(nextTerm)
                        For j As Integer = 1 To exponent
                            total = total * total
                        Next
                        Return total
                    End If
                Next
                Throw New ArithmeticException("AD_EXP_WORK_BOUND")
            End Function
            Private Function ExpNegativeInterval(a As AndersonDarlingInterval) As AndersonDarlingInterval
                Return New AndersonDarlingInterval(ExpNegativePoint(a.Lower).Lower, ExpNegativePoint(a.Upper).Upper)
            End Function
            Private Function MillsLogTail(t As AndersonDarlingInterval) As AndersonDarlingInterval
                Dim term As AndersonDarlingInterval = one, total As AndersonDarlingInterval = one, square As AndersonDarlingInterval = t * t
                For k As Integer = 1 To 4095
                    Tick()
                    term = -term * I(2 * k - 1) / square
                    total = total + term
                    Dim nextTerm As AndersonDarlingInterval = -term * I(2 * k + 1) / square
                    If AbsMax(nextTerm) >= AbsMax(term) OrElse AbsMax(nextTerm) <= tiny Then
                        Dim series As AndersonDarlingInterval = total + HullWithZero(nextTerm)
                        Return -square / two - LogInterval(t) - logTwoPi / two + LogInterval(series)
                    End If
                Next
                Throw New ArithmeticException("AD_MILLS_WORK_BOUND")
            End Function
            Private Function NegativeCdf(t As AndersonDarlingInterval) As AndersonDarlingInterval
                Dim term As AndersonDarlingInterval = t, total As AndersonDarlingInterval = t, square As AndersonDarlingInterval = t * t
                For k As Integer = 1 To 4095
                    Tick()
                    term = -term * square / I(2 * k)
                    total = total + term / I(2 * k + 1)
                    Dim nextTerm As AndersonDarlingInterval = -term * square / (I(2 * k + 2) * I(2 * k + 3))
                    If AbsMax(nextTerm) <= tiny AndAlso k > 32 Then Return one / two - inverseSqrtTwoPi * (total + HullWithZero(nextTerm))
                Next
                Throw New ArithmeticException("AD_CDF_WORK_BOUND")
            End Function
            Private Function LogCdfPoint(value As BigInteger) As AndersonDarlingInterval
                Dim t As New AndersonDarlingInterval(BigInteger.Abs(value), BigInteger.Abs(value))
                If t.Lower >= 8 * AndersonDarlingFixedScale Then
                    Dim tail As AndersonDarlingInterval = MillsLogTail(t)
                    If value.Sign < 0 Then Return tail
                    Return LogInterval(one - ExpNegativeInterval(tail))
                End If
                Dim probability As AndersonDarlingInterval = NegativeCdf(t)
                If value.Sign > 0 Then probability = one - probability
                Return LogInterval(probability)
            End Function
            Private Function LogCdf(a As AndersonDarlingInterval) As AndersonDarlingInterval
                Return New AndersonDarlingInterval(LogCdfPoint(a.Lower).Lower, LogCdfPoint(a.Upper).Upper)
            End Function
            Private Shared Function ExactFixed(value As Double, scaleExponent As Integer, ByRef ok As Boolean) As BigInteger
                If Double.IsNaN(value) OrElse Double.IsInfinity(value) Then
                    ok = False : Return BigInteger.Zero
                End If
                Dim raw As Long = BitConverter.DoubleToInt64Bits(value), exponent As Integer = CInt((raw >> 52) And &H7FFL)
                Dim mantissa As BigInteger = New BigInteger(raw And &HFFFFFFFFFFFFFL)
                Dim shift As Integer
                If exponent = 0 Then
                    shift = -1074 - scaleExponent + 256
                Else
                    mantissa += BigInteger.One << 52
                    shift = exponent - 1023 - 52 - scaleExponent + 256
                End If
                If shift >= 0 Then
                    mantissa <<= shift
                Else
                    Dim divisor As BigInteger = BigInteger.One << (-shift), remainder As BigInteger
                    mantissa = BigInteger.DivRem(mantissa, divisor, remainder)
                    If Not remainder.IsZero Then ok = False
                End If
                Return If(raw < 0, -mantissa, mantissa)
            End Function
            'A discarded normalization bit is enclosed, never rounded away as exact.
            'All downstream interval operations and the original final error bound
            'remain unchanged. Previously exact observations take the identical path.
            Private Shared Function EncloseNormalizedObservation(value As Double, scaleExponent As Integer) As AndersonDarlingInterval
                Dim exact As Boolean = True
                Dim point = ExactFixed(value, scaleExponent, exact)
                If exact Then Return New AndersonDarlingInterval(point, point)
                If value < 0.0R Then Return New AndersonDarlingInterval(point - BigInteger.One, point)
                Return New AndersonDarlingInterval(point, point + BigInteger.One)
            End Function
            Public Function Statistic(values As Double()) As Double
                Dim copy As Double() = DirectCast(values.Clone(), Double()), maximum As Double = 0.0R
                For Each value As Double In copy
                    If Double.IsNaN(value) OrElse Double.IsInfinity(value) Then Return Double.NaN
                    maximum = Math.Max(maximum, Math.Abs(value))
                Next
                If maximum = 0.0R Then Return Double.NaN
                Array.Sort(copy)
                Dim raw As Long = BitConverter.DoubleToInt64Bits(maximum)
                Dim exponent As Integer = CInt((raw >> 52) And &H7FFL)
                exponent = If(exponent = 0, -1022, exponent - 1023)
                Dim normalized(copy.Length - 1) As AndersonDarlingInterval, total As AndersonDarlingInterval = I(0), ok As Boolean = True
                For j As Integer = 0 To copy.Length - 1
                    normalized(j) = EncloseNormalizedObservation(copy(j), exponent)
                    total = total + normalized(j)
                Next
                Dim n As Integer = copy.Length, mean As AndersonDarlingInterval = total / I(n), variance As AndersonDarlingInterval = I(0)
                For j As Integer = 0 To n - 1
                    normalized(j) = normalized(j) - mean
                    Dim square As AndersonDarlingInterval = normalized(j) * normalized(j)
                    If square.Lower.Sign < 0 Then square = New AndersonDarlingInterval(BigInteger.Zero, square.Upper)
                    variance = variance + square
                Next
                variance = variance / I(n - 1)
                If variance.Lower.Sign <= 0 Then Return Double.NaN
                Dim sd As AndersonDarlingInterval = SqrtInterval(variance), logs(n - 1) As AndersonDarlingInterval, reverseLogs(n - 1) As AndersonDarlingInterval
                Dim cache As New Dictionary(Of String, AndersonDarlingInterval)(StringComparer.Ordinal)
                For j As Integer = 0 To n - 1
                    Dim z As AndersonDarlingInterval = normalized(j) / sd
                    Dim key As String = z.Lower.ToString(Globalization.CultureInfo.InvariantCulture) & ":" & z.Upper.ToString(Globalization.CultureInfo.InvariantCulture)
                    If Not cache.TryGetValue(key, logs(j)) Then
                        logs(j) = LogCdf(z) : cache.Add(key, logs(j))
                    End If
                    Dim negative As AndersonDarlingInterval = -z
                    key = negative.Lower.ToString(Globalization.CultureInfo.InvariantCulture) & ":" & negative.Upper.ToString(Globalization.CultureInfo.InvariantCulture)
                    If Not cache.TryGetValue(key, reverseLogs(j)) Then
                        reverseLogs(j) = LogCdf(negative) : cache.Add(key, reverseLogs(j))
                    End If
                Next
                total = I(0)
                For j As Integer = 0 To n - 1
                    total = total + I(2 * j + 1) * (logs(j) + reverseLogs(n - 1 - j))
                Next
                Dim statisticInterval As AndersonDarlingInterval = (-I(n) - total / I(n)) * (one + I(3) / (I(4) * I(n)) + I(9) / (I(4) * I(n) * I(n)))
                If statisticInterval.Lower.Sign < 0 Then Return Double.NaN
                Dim midpoint As BigInteger = (statisticInterval.Lower + statisticInterval.Upper) / New BigInteger(2)
                Dim answer As Double = CType(midpoint, Double) / CType(AndersonDarlingFixedScale, Double)
                Dim exactAnswer As BigInteger = ExactFixed(answer, 0, ok)
                If Not ok OrElse Double.IsNaN(answer) OrElse Double.IsInfinity(answer) Then Return Double.NaN
                Dim errorBound As BigInteger = BigInteger.Max(BigInteger.Abs(exactAnswer - statisticInterval.Lower), BigInteger.Abs(exactAnswer - statisticInterval.Upper))
                Dim budget As BigInteger = AndersonDarlingFloor(AndersonDarlingFixedScale + statisticInterval.Lower, New BigInteger(10000000000L))
                If errorBound > budget Then Return Double.NaN
                Return answer
            End Function
        End Class

        ''' <summary>
        ''' Performs Box's M test for equality of covariance matrices across multiple groups.
        ''' </summary>
        ''' <param name="Cov_mat">
        ''' A three-dimensional array of doubles containing covariance matrices for each group:
        ''' <list type="bullet">
        ''' <item><description>Dimension 1: group index (0..g-1).</description></item>
        ''' <item><description>Dimension 2: row index of covariance matrix.</description></item>
        ''' <item><description>Dimension 3: column index of covariance matrix.</description></item>
        ''' </list>
        ''' Each covariance matrix must be square (p × p).
        ''' </param>
        ''' <param name="SampleSizes">
        ''' An integer array containing the sample size for each group.
        ''' </param>
        ''' <returns>
        ''' A <see cref="TestResult"/> containing:
        ''' <list type="bullet">
        ''' <item><description><c>TestStatistics1</c>: the Box's M test statistic.</description></item>
        ''' <item><description><c>Pvalue</c>: the p-value from the F-distribution approximation.</description></item>
        ''' </list>
        ''' </returns>
        ''' <remarks>
        ''' - Tests the null hypothesis that all groups have equal covariance matrices.  
        ''' - Uses pooled covariance matrix and determinants of group covariance matrices.  
        ''' - Approximates significance using an F-distribution with degrees of freedom based on matrix dimension and group count.  
        ''' - Throws exceptions if input dimensions are inconsistent.  
        ''' </remarks>
        ''' <example>
        ''' ' Example: Box's M test with 2 groups, each with 2×2 covariance matrix
        ''' Dim Cov_mat(1,1,1) As Double
        ''' ' Group 1 covariance matrix
        ''' Cov_mat(0,0,0) = 1.0 : Cov_mat(0,0,1) = 0.2
        ''' Cov_mat(0,1,0) = 0.2 : Cov_mat(0,1,1) = 0.9
        ''' ' Group 2 covariance matrix
        ''' Cov_mat(1,0,0) = 1.1 : Cov_mat(1,0,1) = 0.25
        ''' Cov_mat(1,1,0) = 0.25 : Cov_mat(1,1,1) = 1.0
        ''' Dim SampleSizes() As Integer = {30, 35}
        '''
        ''' Dim result As TestResult = BoxM(Cov_mat, SampleSizes)
        ''' Console.WriteLine("Box's M statistic: "  result.TestStatistics1)
        ''' Console.WriteLine("p-value: "  result.Pvalue)
        ''' </example>
        Public Function BoxM(Cov_mat(,,) As Double, SampleSizes() As Integer) As TestResult
            'Box test for equality of covariance matrix
            ' Cov_mat is 3D array - one covariance matrix (p x p) for each group (1st dimension)
            ' SampleSizes - sample size for each group
            Dim out = New TestResult, test_stat As Double, nn As Double, nn2 As Double

            Dim n_grp As Integer = Cov_mat.GetLength(0)
            Dim p As Integer = Cov_mat.GetLength(1)
            ' Cov_mat is (group, row, col)
            If Cov_mat.GetLength(1) <> Cov_mat.GetLength(2) Then
                CoreServices.Errors.LogAndThrow(New ApplicationException("Error: Box test require the same dimensions of Covariance matrix for each group."))
            End If
            If n_grp <> SampleSizes.Length Then
                CoreServices.Errors.LogAndThrow(New ApplicationException("Error: Box test - incorrect input array dimensions."))
            End If

            Dim cov_pooled(p - 1, p - 1) As Double, tmp(p - 1, p - 1) As Double
            Dim tot As Double = SampleSizes.Sum()
            For i = 0 To p - 1
                For j = 0 To p - 1
                    For k = 0 To n_grp - 1
                        cov_pooled(i, j) = cov_pooled(i, j) + Cov_mat(k, i, j) * (SampleSizes(k) - 1)
                    Next k
                    cov_pooled(i, j) = cov_pooled(i, j) * (1 / (tot - n_grp))
                Next
            Next

            For k = 0 To n_grp - 1
                ' get covariance matrix for the NoGroups-th group
                For i = 0 To p - 1
                    For j = 0 To p - 1
                        tmp(i, j) = Cov_mat(k, i, j)
                    Next
                Next
                test_stat += (Math.Log(MatrixFactorizationCore.Determinant(tmp)) * (SampleSizes(k) - 1))
                nn += (1.0 / (SampleSizes(k) - 1))
                nn2 += ((1.0 / (SampleSizes(k) - 1)) ^ 2)
            Next
            test_stat = (Math.Log(MatrixFactorizationCore.Determinant(cov_pooled)) * (tot - n_grp)) - test_stat
            nn -= (1.0 / (tot - n_grp))
            nn2 -= (1.0 / (tot - n_grp)) ^ 2

            'Compute p-value using F distribution
            Dim c As Double = (2.0 * p ^ 2 + 3.0 * p - 1.0) / (6.0 * (p + 1) * (n_grp - 1)) * nn
            Dim c2 As Double = (p - 1) * (p + 2) / (6 * (n_grp - 1)) * nn2
            Dim df As Double = p * (p + 1) * (n_grp - 1) / 2.0
            Dim df2 As Double = (df + 2) / Math.Abs(c2 - c ^ 2)
            Dim a1 As Double = df / (1 - c - df / df2)
            Dim a2 As Double = df2 / (1 - c + 2 / df2)
            Dim F1 As Double = test_stat / a1
            Dim F2 As Double = df2 * test_stat / (df * (a2 - test_stat))
            Dim F As Double = If(c2 > c ^ 2, F1, F2)

            out.TestStatistics1 = test_stat
            out.Pvalue = Global.BESHStatNG.Core.distributions.F_RT(F, df, df2)
            Return out
        End Function

        ''' <summary>
        ''' Performs the Fligner–Killeen test for homogeneity of variances across multiple groups.
        ''' </summary>
        ''' <param name="arDataColumn">
        ''' A jagged array of doubles, where each inner array represents the sample values for one group.
        ''' </param>
        ''' <returns>
        ''' A <see cref="TestResult"/> containing:
        ''' <list type="bullet">
        ''' <item><description><c>TestStatistics1</c>: the chi-square test statistic for variance equality.</description></item>
        ''' <item><description><c>Pvalue</c>: the p-value for the test of homogeneity of variances.</description></item>
        ''' </list>
        ''' Returns an empty <see cref="TestResult"/> if only one group is provided.
        ''' </returns>
        ''' <remarks>
        ''' - The Fligner–Killeen test is a nonparametric test for equality of variances.  
        ''' - It is robust against departures from normality.  
        ''' - Uses ranks of absolute deviations from group medians, transformed via the normal quantile function.  
        ''' - The test statistic is compared to a chi-square distribution with k − 1 degrees of freedom.  
        ''' </remarks>
        ''' <example>
        ''' ' Example: compare variances across 3 groups
        ''' Dim group1() As Double = {5.1, 4.9, 5.0, 5.2}
        ''' Dim group2() As Double = {6.0, 6.1, 5.9, 6.2}
        ''' Dim group3() As Double = {5.5, 5.6, 5.4, 5.7}
        ''' Dim data()() As Double = {group1, group2, group3}
        '''
        ''' Dim result As TestResult = FlignerKilleenTEST(data)
        ''' Console.WriteLine("Chi-square statistic: " + result.TestStatistics1)
        ''' Console.WriteLine("p-value: " + result.Pvalue)
        ''' </example>
        Public Function FlignerKilleenTEST(arDataColumn()() As Double) As TestResult

            Dim out = New TestResult
            Dim Aktualna As Double, Poradie As Double, Numerator As Double
            Dim Medians() As Double, Temporal() As Double, diffs() As Double, Ranks() As Double
            Dim j As Integer, jj As Integer, a As Double, ai() As Double, V2 As Double

            Dim k As Integer = arDataColumn.Length 'find out # of groups
            Dim arNs(k - 1) As Integer
            For i = 0 To k - 1
                arNs(i) = arDataColumn(i).Length
            Next
            Dim n As Integer = arNs.Sum() 'total sample size
            ReDim Medians(k - 1), diffs(n - 1), Ranks(n - 1), ai(k - 1)

            'Check assumptions
            If k <= 1 Then Return out 'only one group

            'compute absolute differences between respective group and group median
            Dim ii As Integer = 0
            For i = 0 To k - 1
                Temporal = arDataColumn(i)
                Medians(i) = Median(Temporal) 'compute medians for i-th group
                For j = 0 To arNs(i) - 1
                    diffs(ii) = Math.Abs(arDataColumn(i)(j) - Medians(i))
                    ii += 1
                Next
            Next

            'compute ranks
            ii = 0 : jj = 0
            j = arNs(0)
            Do While ii <= n - 1
                Poradie = n
                Aktualna = diffs(ii) 'take a value
                For i = 0 To n - 1
                    If i <> ii Then
                        If Aktualna < diffs(i) Then
                            Poradie = Poradie - 1.0
                        ElseIf Aktualna = diffs(i) Then 'tied ranks
                            Poradie = Poradie - 0.5
                        End If
                    End If
                Next
                Ranks(ii) = Global.BESHStatNG.Core.distributions.NormSInv(0.5 + Poradie / (2.0 * (n + 1)))

                If ii < j Then
                    ai(jj) += Ranks(ii)
                Else
                    jj += 1
                    j += arNs(jj)
                    ai(jj) += Ranks(ii)
                End If
                ii += 1
            Loop
            a = Ranks.Average()
            V2 = variance(Ranks)


            For i = 0 To k - 1 'calculate mean ranks for respecitve groups
                ai(i) = ai(i) / arNs(i)
                Numerator += (arNs(i) * (a - ai(i)) ^ 2)
            Next

            out.TestStatistics1 = Numerator / V2
            out.Pvalue = 1.0 - Global.BESHStatNG.Core.distributions.ChiSquareCDF(out.TestStatistics1, k - 1)
            Return out
        End Function

        ''' <summary>
        ''' Performs Levene's test (or the Brown–Forsythe modification) for equality of variances across groups.
        ''' </summary>
        ''' <param name="arDataColumn">
        ''' A jagged array of doubles, where each inner array represents the sample values for one group.
        ''' </param>
        ''' <param name="bW50">
        ''' A Boolean flag specifying the test variant:
        ''' <list type="bullet">
        ''' <item><description><c>True</c>: Brown–Forsythe modification (uses group medians).</description></item>
        ''' <item><description><c>False</c>: Classical Levene's test (uses group means).</description></item>
        ''' </list>
        ''' </param>
        ''' <returns>
        ''' A <see cref="TestResult"/> containing:
        ''' <list type="bullet">
        ''' <item><description><c>TestStatistics1</c>: the F statistic from Levene's or Brown–Forsythe test.</description></item>
        ''' <item><description><c>Pvalue</c>: the p-value for the test of homogeneity of variances.</description></item>
        ''' </list>
        ''' Returns an empty <see cref="TestResult"/> if only one group is provided.
        ''' </returns>
        ''' <remarks>
        ''' - Levene's test evaluates the null hypothesis that all groups have equal variances.  
        ''' - The Brown–Forsythe modification uses medians instead of means, making the test more robust to non-normality.  
        ''' - The test statistic is compared to an F distribution with (k − 1, n − k) degrees of freedom.  
        ''' - References:  
        '''   • Levene, H. (1960), *Robust Tests for Equality of Variances*, in I. Olkin (ed.), *Contributions to Probability and Statistics*, Stanford University Press.  
        '''   • Brown, M.B., Forsythe, A.B. (1974), *Robust Tests for the Equality of Variances*, JASA, 69, 364–367.  
        ''' </remarks>
        ''' <example>
        ''' ' Example: compare variances across 3 groups
        ''' Dim group1() As Double = {5.1, 4.9, 5.0, 5.2}
        ''' Dim group2() As Double = {6.0, 6.1, 5.9, 6.2}
        ''' Dim group3() As Double = {5.5, 5.6, 5.4, 5.7}
        ''' Dim data()() As Double = {group1, group2, group3}
        '''
        ''' ' Classical Levene's test (means)
        ''' Dim result1 As TestResult = LeveneTEST(data, False)
        ''' Console.WriteLine("Levene's F statistic: " + result1.TestStatistics1)
        ''' Console.WriteLine("p-value: " + result1.Pvalue)
        '''
        ''' ' Brown–Forsythe modification (medians)
        ''' Dim result2 As TestResult = LeveneTEST(data, True)
        ''' Console.WriteLine("Brown–Forsythe F statistic: " + result2.TestStatistics1)
        ''' Console.WriteLine("p-value: " + result2.Pvalue)
        ''' </example>
        Public Function LeveneTEST(arDataColumn()() As Double, bW50 As Boolean) As TestResult
            'bW50 = true    Brown and Forsythe modification of Levene's test
            'bW50 = false   W statistic and associated p-value of Levene's test
            'Levene, H., "Robust Tests for Equality of Variances," in I. Olkin, ed., Contributions to Probability and Statistics,
            'Palo Alto, Calif.: Stanford University Press , 1960, 278 - 92
            'Brown MB, Forsythe AB. Robust tests for the equality of variances. Journal of the American Statistical Association 1974;69:364-7.
            Dim out = New TestResult

            Dim sum1 As Double, sum2 As Double, Sum3 As Double, Sum4 As Double
            Dim SumNominator1 As Double, SumDenominator1 As Double, SumNominator2 As Double, SumDenominator2 As Double

            Dim k As Integer = arDataColumn.Length 'find out # of groups
            Dim arNs(k - 1) As Integer
            For i = 0 To k - 1
                arNs(i) = arDataColumn(i).Length
            Next
            Dim n As Integer = arNs.Sum() 'total sample size

            Dim means(k - 1) As Double, Medians(k - 1) As Double, Zi1AVG(k - 1) As Double, Zi2AVG(k - 1) As Double

            'Check assumptions
            If k <= 1 Then Return out

            Dim Zmean(arNs.Max() - 1, k - 1) As Double, Zmedian(arNs.Max() - 1, k - 1) As Double

            'calculate difference from groups means and medians and sums required for the test statistics computation
            For i = 0 To k - 1
                Dim Temporal() As Double = arDataColumn(i)
                Medians(i) = Median(Temporal) 'calculate groups medians
                means(i) = Temporal.Average() 'and means
                sum1 = 0 : sum2 = 0
                For j = 0 To arNs(i) - 1
                    Zmean(j, i) = Math.Abs(arDataColumn(i)(j) - means(i))
                    Zmedian(j, i) = Math.Abs(arDataColumn(i)(j) - Medians(i))
                    sum1 += Zmean(j, i)
                    sum2 += Zmedian(j, i)
                Next
                Zi1AVG(i) = sum1 / arNs(i)
                Zi2AVG(i) = sum2 / arNs(i)
                Sum3 += sum1
                Sum4 += sum2
            Next i
            Dim Z1avg As Double = Sum3 / n
            Dim Z2avg As Double = Sum4 / n

            For i = 0 To k - 1
                SumNominator1 += arNs(i) * (Zi1AVG(i) - Z1avg) ^ 2
                SumNominator2 += arNs(i) * (Zi2AVG(i) - Z2avg) ^ 2
                For j = 0 To arNs(i) - 1
                    SumDenominator1 += (Zmean(j, i) - Zi1AVG(i)) ^ 2
                    SumDenominator2 += (Zmedian(j, i) - Zi2AVG(i)) ^ 2
                Next
            Next

            'compute test statistics
            Dim Wmean As Double = (n - k) * SumNominator1 / ((k - 1) * SumDenominator1)
            Dim Wmedian As Double = (n - k) * SumNominator2 / ((k - 1) * SumDenominator2)

            If bW50 Then 'Brown and Forsythe modification of Levene's test
                out.Pvalue = Global.BESHStatNG.Core.distributions.F_RT(Wmedian, k - 1, n - k)
                out.TestStatistics1 = Wmedian
            Else 'Levene's test
                out.Pvalue = Global.BESHStatNG.Core.distributions.F_RT(Wmean, k - 1, n - k)
                out.TestStatistics1 = Wmean
            End If

            Return out
        End Function

        ''' <summary>
        ''' Performs Bartlett's test for homogeneity of variances across multiple groups.
        ''' </summary>
        ''' <param name="arDataColumn">
        ''' A jagged array of doubles, where each inner array represents the sample values for one group.
        ''' </param>
        ''' <returns>
        ''' A <see cref="TestResult"/> containing:
        ''' <list type="bullet">
        ''' <item><description><c>TestStatistics1</c>: the Bartlett K-squared statistic.</description></item>
        ''' <item><description><c>DF1</c>: the degrees of freedom for the chi-square reference distribution.</description></item>
        ''' <item><description><c>Pvalue</c>: the p-value for the test of equal variances.</description></item>
        ''' </list>
        ''' Returns an empty <see cref="TestResult"/> if only one group is provided or if any group has fewer than 2 observations.
        ''' </returns>
        ''' <remarks>
        ''' - Bartlett's test evaluates the null hypothesis that all groups have equal variances.  
        ''' - It is sensitive to departures from normality; non-normal data may inflate Type I error rates.  
        ''' - The test statistic is compared to a chi-square distribution with (k − 1) degrees of freedom.  
        ''' - References: Bartlett, M.S. (1937), *Properties of Sufficiency and Statistical Tests*, Proc. Royal Soc. A, 160, 268–282.  
        ''' </remarks>
        ''' <example>
        ''' ' Example: compare variances across 3 groups
        ''' Dim group1() As Double = {5.1, 4.9, 5.0, 5.2}
        ''' Dim group2() As Double = {6.0, 6.1, 5.9, 6.2}
        ''' Dim group3() As Double = {5.5, 5.6, 5.4, 5.7}
        ''' Dim data()() As Double = {group1, group2, group3}
        '''
        ''' Dim result As TestResult = BartlettTEST(data)
        ''' Console.WriteLine("Bartlett chi-square statistic: " + result.TestStatistics1)
        ''' Console.WriteLine("p-value: " + result.Pvalue)
        ''' </example>
        Public Function BartlettTEST(arDataColumn()() As Double) As TestResult
            Dim out = New TestResult, Sp As Double   'Sp - pooled variance
            Dim sum1 As Double, sum2 As Double
            Dim k As Integer = arDataColumn.Length 'find out # of groups
            Dim arNs(k - 1) As Integer
            For i = 0 To k - 1
                arNs(i) = arDataColumn(i).Length
            Next
            Dim n As Integer = arNs.Sum() 'total sample size

            'Check assumptions
            For i = 0 To k - 1
                If arNs(i) <= 1 Then Return out
            Next
            If k <= 1 Then Return out

            Dim Si(k - 1) As Double 'variances

            For i = 0 To k - 1
                Dim Temporal() As Double = arDataColumn(i)
                If arNs(i) > 1 Then Si(i) = variance(Temporal)
                sum1 += ((arNs(i) - 1) * Math.Log(Si(i)))
                sum2 += (1 / (arNs(i) - 1))
                Sp += ((arNs(i) - 1) * Si(i) / (n - k))
            Next

            out.TestStatistics1 = ((n - k) * Math.Log(Sp) - sum1) / (1 + (1.0 / (3 * (k - 1))) * (sum2 - 1.0 / (n - k)))
            out.DF1 = k - 1
            out.Pvalue = 1.0 - Global.BESHStatNG.Core.distributions.ChiSquareCDF(out.TestStatistics1, out.DF1)

            Return out
        End Function

        ''' <summary>
        ''' Performs the Squared Ranks Test for equality of variances across multiple groups.
        ''' </summary>
        ''' <param name="arDataColumn">
        ''' A jagged array of doubles, where each inner array represents the sample values for one group.
        ''' </param>
        ''' <returns>
        ''' A <see cref="TestResult"/> containing:
        ''' <list type="bullet">
        ''' <item><description><c>TestStatistics1</c>: the chi-square test statistic for variance equality.</description></item>
        ''' <item><description><c>Pvalue</c>: the p-value for the test of homogeneity of variances.</description></item>
        ''' </list>
        ''' Returns an empty <see cref="TestResult"/> if only one group is provided.
        ''' </returns>
        ''' <remarks>
        ''' - The Squared Ranks Test is a nonparametric test for equality of variances.  
        ''' - It is based on ranking absolute deviations from group means, squaring ranks, and comparing group sums.  
        ''' - The test statistic is compared to a chi-square distribution with k − 1 degrees of freedom.  
        ''' - Robust against departures from normality.  
        ''' </remarks>
        ''' <example>
        ''' ' Example: compare variances across 3 groups
        ''' Dim group1() As Double = {5.1, 4.9, 5.0, 5.2}
        ''' Dim group2() As Double = {6.0, 6.1, 5.9, 6.2}
        ''' Dim group3() As Double = {5.5, 5.6, 5.4, 5.7}
        ''' Dim data()() As Double = {group1, group2, group3}
        '''
        ''' Dim result As TestResult = SquaredRanksTestVARIANCE(data)
        ''' Console.WriteLine("Chi-square statistic: " + result.TestStatistics1)
        ''' Console.WriteLine("p-value: " + result.Pvalue)
        ''' </example>
        Public Function SquaredRanksTestVARIANCE(arDataColumn()() As Double) As TestResult
            Dim out = New TestResult
            Dim sum1 As Double, sum2 As Double, Sum3 As Double

            Dim k As Integer = arDataColumn.Length 'find out # of groups
            Dim arNs(k - 1) As Integer
            For i = 0 To k - 1
                arNs(i) = arDataColumn(i).Length
            Next
            Dim n As Integer = arNs.Sum() 'total sample size
            Dim means(k - 1) As Double, diffs(n - 1) As Double

            'Check assumptions
            If k <= 1 Then Return out

            Dim ii As Integer = 0
            For i = 0 To k - 1
                Dim Temporal() As Double = arDataColumn(i)
                means(i) = Temporal.Average()
                For j = 0 To arNs(i) - 1
                    diffs(ii) = Math.Abs(arDataColumn(i)(j) - means(i))
                    ii += 1
                Next
            Next

            Dim Si(k - 1) As Double
            Dim Ranks() As Double = Global.BESHStatNG.Core.nonparametric.ComputeAvgRanks(diffs)
            ii = 0
            For i = 0 To k - 1
                For j = 0 To arNs(i) - 1
                    Si(i) += Ranks(ii) * Ranks(ii)
                    sum2 += Ranks(ii) ^ 4
                    Sum3 += Ranks(ii) * Ranks(ii)
                    ii += 1
                Next
                sum1 += ((Si(i) * Si(i)) / arNs(i))
            Next

            Dim Saverage As Double = Sum3 / n
            Dim d As Double = 1.0 / (n - 1) * (sum2 - n * Saverage * Saverage)
            out.TestStatistics1 = 1.0 / d * (sum1 - n * Saverage * Saverage)
            out.Pvalue = 1.0 - Global.BESHStatNG.Core.distributions.ChiSquareCDF(out.TestStatistics1, k - 1)

            Return out
        End Function

        ''' <summary>
        ''' Performs Mauchly's Test of Sphericity for a one-way repeated measures ANOVA.
        ''' </summary>
        ''' <param name="arData">
        ''' A two-dimensional array of doubles containing the repeated measures data.
        ''' Rows correspond to subjects, and columns correspond to groups (conditions).
        ''' </param>
        ''' <returns>
        ''' A <see cref="TestResult"/> containing:
        ''' <list type="bullet">
        ''' <item><description><c>TestStatistics1</c>: the chi-square test statistic for sphericity.</description></item>
        ''' <item><description><c>Pvalue</c>: the p-value for the test of sphericity.</description></item>
        ''' </list>
        ''' </returns>
        ''' <remarks>
        ''' - Constructs the variance–covariance matrix of the data.  
        ''' - Applies double-centering to estimate the population variance–covariance matrix.  
        ''' - Computes eigenvalues and uses them to calculate Mauchly's W statistic.  
        ''' - Adjusts the test statistic with a correction factor and evaluates significance using the chi-square distribution.  
        ''' - A significant result (p &lt; α) indicates violation of the sphericity assumption.  
        ''' </remarks>
        ''' <example>
        ''' ' Example: 5 subjects measured under 3 conditions
        ''' Dim arData(4,2) As Double
        ''' arData(0,0) = 12 : arData(0,1) = 15 : arData(0,2) = 14
        ''' arData(1,0) = 10 : arData(1,1) = 13 : arData(1,2) = 12
        ''' arData(2,0) = 11 : arData(2,1) = 14 : arData(2,2) = 13
        ''' arData(3,0) = 9  : arData(3,1) = 12 : arData(3,2) = 11
        ''' arData(4,0) = 13 : arData(4,1) = 16 : arData(4,2) = 15
        '''
        ''' Dim result As TestResult = MauchlyTest(arData)
        ''' Console.WriteLine("Chi-square statistic: "  result.TestStatistics1)
        ''' Console.WriteLine("p-value: "  result.Pvalue)
        ''' </example>
        Public Function MauchlyTest(arData(,) As Double) As TestResult
            If arData IsNot Nothing AndAlso arData.GetLength(1) = 3 Then Return MauchlyQ2Gaussian(arData)
            If arData IsNot Nothing AndAlso arData.GetLength(1) > 3 Then Return MauchlyQGreaterTwoR451(arData)
            Dim out = New TestResult, i As Integer, Den As Double

            Dim NoSub As Integer = arData.GetLength(0)
            Dim NoGroups As Integer = arData.GetLength(1)

            Dim VarCovar(,) As Double = MatrixStatisticsCore.SampleCovariance(arData) 'create variance-covariance matrix
            'double center sample var-covar matrix to estimate population var-covar matrix
            Dim PopVarCovar(,) As Double = MatrixStatisticsCore.DoubleCenter(VarCovar)
            Dim eig = MatrixStatisticsCore.EigenJk(PopVarCovar) 'calculate eigenvector and eigenvalues
            Dim Eigenval() As Double = eig.Eigenvalues

            Dim Num As Double = 1.0
            For i = 0 To Eigenval.GetUpperBound(0) - 1
                Num *= Eigenval(i) 'numerator
                Den += Eigenval(i) 'denominator
            Next
            Den = (Den / (NoGroups - 1)) ^ (NoGroups - 1)
            Dim W As Double = Num / Den
            Dim F As Double = (2.0 * ((NoGroups - 1) ^ 2) + NoGroups + 2) / (6.0 * (NoGroups - 1) * (NoSub - 1))
            out.TestStatistics1 = -(1.0 - F) * (NoSub - 1) * Math.Log(W)
            out.Pvalue = 1.0 - Global.BESHStatNG.Core.distributions.ChiSquareCDF(out.TestStatistics1, 0.5 * NoGroups * (NoGroups - 1))

            Return out
        End Function

        ' NONSHIPPING C7: independently derived one-way complete Gaussian subject route.
        ' R 4.5.1 second-order approximation; not exact generic q>2 null calibration.
        Private Structure MauchlyR451WorkspaceData
            Public W As Double, LogW As Double, Rho As Double, Z As Double, Df As Double
            Public W2 As Double, P1 As Double, P2 As Double, P As Double, LogP As Double
            Public Condition As Double, LogWErrorBudget As Double
            Public Nu As Integer, Q As Integer, K As Integer
            Public Status As String
        End Structure

        Friend Function MauchlyR451Details(data(,) As Double) As Object(,)
            Dim r As MauchlyR451WorkspaceData = MauchlyR451Workspace(data)
            Return New Object(,) {{"Status", r.Status}, {"W", r.W}, {"logW", r.LogW},
                {"rho", r.Rho}, {"z", r.Z}, {"df", r.Df}, {"w2", r.W2},
                {"p1", r.P1}, {"p2", r.P2}, {"p", r.P}, {"logP", r.LogP},
                {"nu", r.Nu}, {"q", r.Q}, {"k", r.K}, {"condition", r.Condition},
                {"logW_error_budget", r.LogWErrorBudget}}
        End Function

        Private Function MauchlyQGreaterTwoR451(data(,) As Double) As TestResult
            Dim r As MauchlyR451WorkspaceData = MauchlyR451Workspace(data)
            Return New TestResult With {.TestStatistics1 = r.Z, .Pvalue = r.P}
        End Function

        Private Function MauchlyR451Workspace(data(,) As Double) As MauchlyR451WorkspaceData
            Dim r As New MauchlyR451WorkspaceData With {.W = Double.NaN, .LogW = Double.NaN,
                .Rho = Double.NaN, .Z = Double.NaN, .Df = Double.NaN, .W2 = Double.NaN,
                .P1 = Double.NaN, .P2 = Double.NaN, .P = Double.NaN, .LogP = Double.NaN,
                .Condition = Double.NaN, .LogWErrorBudget = Double.NaN, .Status = "UNAVAILABLE_INPUT_DOMAIN"}
            If data Is Nothing Then Return r
            Dim n As Integer = data.GetLength(0), k As Integer = data.GetLength(1), q As Integer = k - 1
            r.Nu = n - 1 : r.Q = q : r.K = k
            If q < 3 OrElse q > 32 OrElse n > 10001 OrElse n - 1 < q Then Return r
            Dim maxInput As Double = 0.0R
            For Each value As Double In data
                If Double.IsNaN(value) OrElse Double.IsInfinity(value) Then
                    r.Status = "UNAVAILABLE_COMPLETE_FINITE_SUBJECT_ROWS_REQUIRED" : Return r
                End If
                maxInput = Math.Max(maxInput, Math.Abs(value))
            Next
            If maxInput = 0.0R Then Return r
            Dim inputScale As Double = DaPowerScale(maxInput), normalized(n - 1, k - 1) As Double
            For row As Integer = 0 To n - 1
                For col As Integer = 0 To k - 1
                    normalized(row, col) = data(row, col) / inputScale
                    If normalized(row, col) * inputScale <> data(row, col) Then
                        r.Status = "UNAVAILABLE_INPUT_SCALE_LOSS" : Return r
                    End If
                Next
            Next
            ' Orthonormal Helmert basis, formed before covariance. Row-common shifts cancel.
            Dim contrasts(n - 1, q - 1) As Double, maxContrast As Double = 0.0R
            For row As Integer = 0 To n - 1
                For col As Integer = 0 To q - 1
                    Dim total As Double = 0.0R, correction As Double = 0.0R, count As Integer = col + 1
                    For j As Integer = 0 To count - 1
                        DaCompensatedAdd(normalized(row, j) - normalized(row, count), total, correction)
                    Next
                    contrasts(row, col) = (total + correction) / Math.Sqrt(CDbl(count) * (count + 1))
                    maxContrast = Math.Max(maxContrast, Math.Abs(contrasts(row, col)))
                Next
            Next
            If maxContrast = 0.0R Then Return r
            Dim contrastScale As Double = DaPowerScale(maxContrast), means(q - 1) As Double
            For col As Integer = 0 To q - 1
                Dim pivot As Double = contrasts(0, col) / contrastScale, total As Double = 0.0R, correction As Double = 0.0R
                For row As Integer = 0 To n - 1
                    Dim value As Double = contrasts(row, col) / contrastScale
                    If value * contrastScale <> contrasts(row, col) Then
                        r.Status = "UNAVAILABLE_CONTRAST_SCALE_LOSS" : Return r
                    End If
                    contrasts(row, col) = value - pivot
                    DaCompensatedAdd(contrasts(row, col), total, correction)
                Next
                means(col) = (total + correction) / n
            Next
            Dim covariance(q - 1, q - 1) As Double, trace As Double = 0.0R, traceCorrection As Double = 0.0R
            For j As Integer = 0 To q - 1
                For l As Integer = 0 To j
                    Dim total As Double = 0.0R, correction As Double = 0.0R
                    For row As Integer = 0 To n - 1
                        DaCompensatedAdd((contrasts(row, j) - means(j)) * (contrasts(row, l) - means(l)), total, correction)
                    Next
                    covariance(j, l) = (total + correction) / (n - 1)
                    covariance(l, j) = covariance(j, l)
                Next
                DaCompensatedAdd(covariance(j, j), trace, traceCorrection)
            Next
            trace += traceCorrection
            If trace <= 0.0R OrElse Double.IsInfinity(trace) OrElse Double.IsNaN(trace) Then Return r
            Dim meanVariance As Double = trace / q
            For j As Integer = 0 To q - 1
                For l As Integer = 0 To q - 1 : covariance(j, l) /= meanVariance : Next
            Next
            Dim fault As Integer = 0, lower As Double(,) = MatrixFactorizationCore.Cholesky(covariance, fault, False)
            If fault <> 0 Then
                r.Status = "UNAVAILABLE_NONPOSITIVE_CONTRAST_COVARIANCE" : Return r
            End If
            Dim singular As Double() = MatrixDecompositionCore.DecomposeSvd(covariance).SingularValues
            Dim smallest As Double = singular.Min(), largest As Double = singular.Max()
            If smallest <= 0.0R OrElse Double.IsNaN(smallest) OrElse Double.IsInfinity(largest) Then Return r
            r.Condition = largest / smallest
            ' Relative precision guard, not an absolute eigenvalue cutoff or regularization.
            r.LogWErrorBudget = 128.0R * 0.00000000000000022204460492503131R * q * q * r.Condition
            If Double.IsInfinity(r.Condition) OrElse r.LogWErrorBudget > 0.000001R OrElse
                (n - 1) * r.LogWErrorBudget > 0.0001R Then
                r.Status = "UNAVAILABLE_LOGDETERMINANT_PRECISION" : Return r
            End If
            Dim logW As Double = 0.0R, logCorrection As Double = 0.0R
            For j As Integer = 0 To q - 1
                DaCompensatedAdd(2.0R * Math.Log(lower(j, j)), logW, logCorrection)
            Next
            logW += logCorrection
            If logW > r.LogWErrorBudget Then
                r.Status = "UNAVAILABLE_AMGM_VIOLATION" : Return r
            End If
            If logW > 0.0R Then logW = 0.0R
            r.LogW = logW : r.W = Math.Exp(logW)
            r.Rho = 1.0R - (2.0R * q * q + q + 2.0R) / (6.0R * q * r.Nu)
            r.Df = q * (q + 1.0R) / 2.0R - 1.0R
            If r.Rho <= 0.0R Then Return r
            r.W2 = (q + 2.0R) * (q - 1.0R) * (q - 2.0R) *
                (2.0R * q * q * q + 6.0R * q * q + 3.0R * k + 2.0R) /
                (288.0R * (r.Nu * q * r.Rho) ^ 2)
            If r.W2 < 0.0R OrElse r.W2 > 1.0R OrElse Double.IsNaN(r.W2) Then
                r.Status = "UNAVAILABLE_NONCONVEX_SECOND_ORDER_APPROXIMATION" : Return r
            End If
            Dim z As Double = -r.Nu * r.Rho * logW
            If Double.IsInfinity(z) OrElse Double.IsNaN(z) Then Return r
            Dim logP1 As Double = MauchlyLogChiSquareSf(z, r.Df)
            Dim logP2 As Double = MauchlyLogChiSquareSf(z, r.Df + 4.0R)
            If Double.IsNaN(logP1) OrElse Double.IsNaN(logP2) Then
                r.Status = "UNAVAILABLE_UPPER_GAMMA" : Return r
            End If
            r.P1 = Math.Exp(logP1) : r.P2 = Math.Exp(logP2)
            Dim lo As Double = logP1 + Math.Log(1.0R - r.W2), hi As Double = logP2 + Math.Log(r.W2)
            Dim maximum As Double = Math.Max(lo, hi), logP As Double = maximum + Math.Log(Math.Exp(lo - maximum) + Math.Exp(hi - maximum))
            If r.W2 = 0.0R Then logP = logP1
            If r.W2 = 1.0R Then logP = logP2
            Dim probability As Double = Math.Exp(logP)
            If Double.IsNaN(probability) OrElse probability < 0.0R OrElse probability > 1.0R Then
                r.Status = "UNAVAILABLE_PROBABILITY_RANGE" : Return r
            End If
            If probability = 0.0R Then
                Dim a As Double = (r.Df + 4.0R) / 2.0R, x As Double = z / 2.0R
                ' Gamma Chernoff bound: the convex mixture is <= its larger SF.
                If x <= a OrElse -x + a + a * Math.Log(x / a) >= -1075.0R * Math.Log(2.0R) - 0.0001R Then
                    r.Status = "UNAVAILABLE_UNCERTIFIED_ZERO_TAIL" : Return r
                End If
            End If
            r.Z = z : r.P = probability : r.LogP = logP
            r.Status = If(probability = 0.0R, "AVAILABLE_R451_APPROXIMATION_GENUINE_UNDERFLOW", "AVAILABLE_R451_SECOND_ORDER_APPROXIMATION")
            Return r
        End Function

        Private Function MauchlyLogChiSquareSf(z As Double, df As Double) As Double
            If z = 0.0R Then Return 0.0R
            Dim a As Double = df / 2.0R, x As Double = z / 2.0R
            Dim probability As Double = Global.BESHStatNG.Core.StatisticalSpecialFunctions.UpperIncompleteGamma(a, x)
            If probability > 1.0E-280R Then Return Math.Log(probability)
            ' Only the difficult extreme tail uses an independent integration-by-parts
            ' expansion. For half-integer a and x>=2a, the remainder beyond floor(a)
            ' alternates and is bounded by the next term; integer a terminates exactly.
            If x < 600.0R OrElse x < 2.0R * a Then Return Double.NaN
            Dim term As Double = 1.0R, total As Double = 1.0R, correction As Double = 0.0R
            For j As Integer = 1 To 512
                term *= (a - j) / x
                DaCompensatedAdd(term, total, correction)
                If term = 0.0R OrElse (j > a AndAlso Math.Abs(term) <= 0.0000000000000002R * Math.Abs(total)) Then
                    Dim series As Double = total + correction
                    If series <= 0.0R Then Return Double.NaN
                    Return Global.BESHStatNG.Core.StatisticalSpecialFunctions.GammaLogPrefactor(a, x) - Math.Log(x) + Math.Log(series)
                End If
            Next
            Return Double.NaN
        End Function

        Private Function MauchlyQ2Gaussian(arData(,) As Double) As TestResult
            Dim out As New TestResult With {.TestStatistics1 = Double.NaN, .Pvalue = Double.NaN}
            Dim n As Integer = arData.GetLength(0), p As Integer = arData.GetLength(1) - 1
            If p <> 2 OrElse n <= p Then Return out
            ' Orthonormal Helmert contrasts. Form subject contrasts before covariance to avoid cancellation.
            Dim contrasts(n - 1, p - 1) As Double
            For row As Integer = 0 To n - 1
                For col As Integer = 0 To p - 1
                    Dim count As Integer = col + 1
                    Dim sum As Double = 0.0R
                    For j As Integer = 0 To count - 1
                        sum += arData(row, j) - arData(row, count)
                    Next
                    contrasts(row, col) = sum / Math.Sqrt(CDbl(count) * (count + 1))
                Next
            Next
            Dim covariance = MatrixStatisticsCore.SampleCovariance(contrasts)
            Dim scale As Double = 0.0R
            For i As Integer = 0 To p - 1
                scale = Math.Max(scale, Math.Abs(covariance(i, i)))
            Next
            If Double.IsNaN(scale) OrElse Double.IsInfinity(scale) OrElse scale <= 0.0R Then Return out
            Dim normalized(p - 1, p - 1) As Double, trace As Double = 0.0R
            For i As Integer = 0 To p - 1
                For j As Integer = 0 To p - 1
                    normalized(i, j) = covariance(i, j) / scale
                Next
                trace += normalized(i, i)
            Next
            Dim singular = MatrixDecompositionCore.DecomposeSvd(normalized).SingularValues
            Dim maximum As Double = singular.Max(), minimum As Double = singular.Min()
            Dim rankBudget As Double = 64.0R * 0.00000000000000022204460492503131R * p * maximum
            If Double.IsNaN(maximum) OrElse Double.IsInfinity(maximum) OrElse maximum <= 0.0R OrElse minimum <= rankBudget Then Return out
            Dim fault As Integer = 0
            Dim lower = MatrixFactorizationCore.Cholesky(normalized, fault, False)
            If fault <> 0 Then Return out
            Dim logW As Double = -p * Math.Log(trace / p)
            For i As Integer = 0 To p - 1
                logW += 2.0R * Math.Log(lower(i, i))
            Next
            If logW > 64.0R * 0.00000000000000022204460492503131R * p Then Return out
            logW = Math.Min(0.0R, logW)
            Dim correction As Double = 1.0R - (2.0R * p * p + p + 2.0R) / (6.0R * p * (n - 1))
            Dim df As Double = p * (p + 1.0R) / 2.0R - 1.0R
            If correction <= 0.0R Then Return out
            out.TestStatistics1 = -correction * (n - 1) * logW
            ' Under spherical Gaussian subjects, nu=n-1 and W~Beta((nu-1)/2,1).
            ' This lower CDF is the small-W sphericity p, not its complement.
            out.Pvalue = Math.Exp((CDbl(n) - 2.0R) * 0.5R * logW)
            Return out
        End Function

        ''' <summary>
        ''' Performs a statistical test of symmetry about an unknown median.
        ''' </summary>
        ''' <param name="data">
        ''' A one-dimensional array of doubles containing the sample data.
        ''' </param>
        ''' <param name="strType">
        ''' Specifies the test type:
        ''' <list type="bullet">
        ''' <item><description><c>"Miao-Gel-Gastwirth"</c>: MGG test of symmetry (Miao, Gel, Gastwirth, 2006).</description></item>
        ''' <item><description><c>"Cabilio-Masaro"</c>: CM test of symmetry (Cabilio, Masaro, 1996).</description></item>
        ''' </list>
        ''' </param>
        ''' <returns>
        ''' A <see cref="TestResult"/> containing:
        ''' <list type="bullet">
        ''' <item><description><c>TestStatistics1</c>: the test statistic for the chosen symmetry test.</description></item>
        ''' <item><description><c>Pvalue</c>: the two-sided p-value for the test.</description></item>
        ''' </list>
        ''' </returns>
        ''' <remarks>
        ''' - The MGG test uses a robust scale estimator based on deviations from the median.  
        ''' - The CM test uses the difference between mean and median scaled by the sample standard deviation.  
        ''' - Both tests are distribution-free and test the null hypothesis of symmetry about the median.  
        ''' - If the robust scale estimator is zero, the test statistic is set to 0 and p-value to 1.  
        ''' </remarks>
        ''' <example>
        ''' ' Example: test symmetry of a dataset
        ''' Dim data() As Double = {1.2, 2.3, 2.1, 1.9, 2.0, 2.2}
        ''' Dim result As TestResult = SymmetryTest(data, "Miao-Gel-Gastwirth")
        ''' Console.WriteLine("Test statistic: "  result.TestStatistics1)
        ''' Console.WriteLine("p-value: "  result.Pvalue)
        ''' </example>
        Public Function SymmetryTest(data() As Double, strType As String) As TestResult
            'MGG test
            'Miao W., Gel Y.R., Gastwirth J.L. A NEW TEST OF SYMMETRY ABOUT AN UNKNOWN MEDIAN. In Random Walk, Sequential Analysis and
            'Related Topics a Festschrift in Honor of Yuan-Shih Chow. By Yuan Shih Chow, Agnes Chao. Hsiung, Zhiliang Ying, and Cun-Hui Zhang
            'Singapore: World Scientific Pub., 2006. 199-214.
            'CM test: Cabilio P., Masaro J. (1996) A simple test of symmetry about an unknown median. The Canadian Journal of Statistics, 24, 349-361
            'M test:  Mira A. (1999) Distribution-free test for symmetry based on Bonferroni's measure. Journal of Applied Statistics, 26, 959-972

            Dim out = New TestResult
            Dim SDrobust As Double
            Dim n As Integer = data.Length

            Dim Medn As Double = Median(data)
            Dim Mean As Double = data.Average()
            Dim sd As Double = stDev(data)
            For i = 0 To n - 1
                SDrobust += Math.Abs(data(i) - Medn)
            Next
            Dim temp As Double = Math.Sqrt(Math.PI / 2.0) / n
            SDrobust = temp * SDrobust
            SDrobust = SDrobust / Math.Sqrt(n)

            If SDrobust = 0.0 Then
                out.TestStatistics1 = 0.0
                out.Pvalue = 1.0
                Return out
            End If

            'test statistic and two-sided P-value
            If strType = "Miao-Gel-Gastwirth" Then
                If SDrobust <> 0.0 Then out.TestStatistics1 = (Mean - Medn) / SDrobust
                out.TestStatistics1 = out.TestStatistics1 / Math.Sqrt(Math.PI / 2.0 - 1.0)
                out.Pvalue = 2.0 * (1.0 - Global.BESHStatNG.Core.distributions.PNorm(Math.Abs(out.TestStatistics1)))
            ElseIf strType = "Cabilio-Masaro" Then
                out.TestStatistics1 = (Mean - Medn) / (sd / Math.Sqrt(n))
                out.TestStatistics1 = out.TestStatistics1 / Math.Sqrt(Math.PI / 2.0 - 1.0)
                out.Pvalue = 2.0 * (1.0 - Global.BESHStatNG.Core.distributions.PNorm(Math.Abs(out.TestStatistics1)))
            End If

            Return out
        End Function

        ''' <summary>
        ''' Performs the two-sided Grubbs' Test for detecting a single outlier in a univariate dataset.
        ''' </summary>
        ''' <param name="x">
        ''' A one-dimensional array of doubles containing the sample data.
        ''' </param>
        ''' <param name="Alpha">
        ''' The significance level for the test (default = 0.05 for 5%).
        ''' </param>
        ''' <returns>
        ''' A <see cref="TestResult"/> containing:
        ''' <list type="bullet">
        ''' <item><description><c>TestStatistics1</c>: the critical value Gcrit based on alpha.</description></item>
        ''' <item><description><c>TestStatistics2</c>: the observed Grubbs' test statistic G.</description></item>
        ''' <item><description><c>strSpecialInformation</c>: textual conclusion ("Maximum value (…) is an outlier.", "Minimum value (…) is an outlier.", or "No outlier present in the data.").</description></item>
        ''' </list>
        ''' </returns>
        ''' <remarks>
        ''' - Based on NIST/SEMATECH e-Handbook of Statistical Methods (2012).  
        ''' - Tests whether the maximum or minimum value in the dataset is an outlier.  
        ''' - Uses Student's t-distribution to compute the critical value.  
        ''' - Only valid for detecting one outlier at a time.  
        ''' </remarks>
        ''' <example>
        ''' ' Example: dataset with a potential outlier
        ''' Dim data() As Double = {10, 12, 11, 13, 50}
        ''' Dim result As TestResult = Grubbs(data, 0.05)
        ''' Console.WriteLine("Critical value (Gcrit): "  result.TestStatistics1)
        ''' Console.WriteLine("Observed statistic (G): "  result.TestStatistics2)
        ''' Console.WriteLine("Conclusion: "  result.strSpecialInformation)
        ''' ' Output: Maximum value (50) is an outlier.
        ''' </example>
        Public Function Grubbs(x() As Double, Optional Alpha As Double = 0.05) As TestResult
            Return GrubbsDetailed(x, Alpha).ToLegacyResult()
        End Function

        ''' <summary>Same Grubbs arithmetic; every zero-based observation competes for the maximum.
        ''' The legacy initializer/short-input policy and max-first conclusion are retained.</summary>
        Public Function GrubbsDetailed(x() As Double, Optional Alpha As Double = 0.05) As GrubbsResult

            Dim out = New TestResult
            Dim G1 As Double
            Dim n As Integer = x.Length
            Dim Max As Double = x.Max()
            Dim min As Double = x.Min()
            Dim Avg As Double = x.Average()
            Dim sd As Double = stDev(x)
            Dim Gmax As Double = Math.Abs(Max - Avg) / sd 'important at the end when identifying whether
            Dim Gmin As Double = Math.Abs(min - Avg) / sd 'max or min value is an outlier

            Dim G As Double = Math.Abs(x(1) - Avg) / sd
            Dim candidates As New System.Collections.Generic.List(Of Integer)
            For i = 0 To n - 1  'All admitted observations, including index zero.
                G1 = Math.Abs(x(i) - Avg) / sd
                If G1 > G Then
                    G = G1 : candidates.Clear()
                End If
                If G1 = G Then candidates.Add(i)
            Next

            Dim Tcrit As Double = Global.BESHStatNG.Core.distributions.T_Inv((Alpha / (2.0 * n)), n - 2)
            Dim Gcrit As Double = ((n - 1) / Math.Sqrt(n)) * Math.Sqrt(Tcrit ^ 2 / (n - 2 + Tcrit * Tcrit))

            Dim extreme As String = ""
            Select Case G 'compare G value with critical value and make conclusion
                Case Is > Gcrit
                    If G = Gmax Then
                        extreme = "Maximum"
                        out.strSpecialInformation = $"Maximum value {(Max)} Is an outlier."
                    ElseIf G = Gmin Then
                        extreme = "Minimum"
                        out.strSpecialInformation = $"Minimum value {(min)} Is an outlier."
                    End If
                Case Else
                    out.strSpecialInformation = "No outlier present in the data."
            End Select

            out.TestStatistics1 = Gcrit
            out.TestStatistics2 = G

            Return New GrubbsResult(x, Avg, sd, G, Gcrit, Alpha, candidates.ToArray(), out.strSpecialInformation, extreme)
        End Function

        ''' <summary>
        ''' Performs the two-sided Rosner generalized ESD test for up to ten outliers.
        ''' </summary>
        ''' <param name="x">The sample values in admission order.</param>
        ''' <param name="Alpha">The significance level (default 0.05).</param>
        ''' <returns>The selected outlier values in removal order, or Nothing when none are returned.</returns>
        ''' <remarks>
        ''' Uses Rosner B. (1983), Technometrics 25(2), 165-172. The minimum sample size is 15,
        ''' with a small-sample warning below 25. The largest significant step determines the
        ''' length of the selected removal prefix.
        ''' </remarks>
        Public Function Rosner(x() As Double, Optional Alpha As Double = 0.05#) As Double()
            Return ComputeRosner(x, Alpha).ToLegacyValues()
        End Function

        ''' <summary>Returns the same test decision with evaluated steps and original observation identities.</summary>
        Public Function RosnerDetailed(x() As Double, Optional alpha As Double = 0.05R) As RosnerResult
            Return ComputeRosner(x, alpha)
        End Function

        Private Function ComputeRosner(x() As Double, alpha As Double) As RosnerResult
            Dim original = DirectCast(x.Clone(), Double())
            Const maximumRemovals As Integer = 10
            Dim steps As New List(Of RosnerRemovalStep)(maximumRemovals)
            If original.Length < 15 Then
                CoreServices.Log("Rosner: Sample size too small for calculation (n < 15).", LogMsgType.Warn)
                Return New RosnerResult(original, alpha, steps, 0, RosnerTermination.InsufficientSample)
            End If
            If original.Length < 25 Then
                CoreServices.Log("Rosner: Interpret results with caution for n < 25 (Technometrics, 25(2), 165-172).",
                                 LogMsgType.Warn)
            End If
            If Not (alpha > 0.0R AndAlso alpha < 1.0R) Then
                Return New RosnerResult(original, alpha, steps, 0, RosnerTermination.InvalidAlpha)
            End If
            If original.Any(Function(value) Not IsFiniteRosnerValue(value)) Then
                Return New RosnerResult(original, alpha, steps, 0, RosnerTermination.NonfiniteSample)
            End If

            Dim active As New List(Of Integer)(Enumerable.Range(0, original.Length))
            Dim rejectedCount = 0
            Dim termination = RosnerTermination.Completed
            For iteration = 1 To maximumRemovals
                ' The minimum admitted sample size leaves at least six observations for every permitted step.
                Dim remainingCount = active.Count
                Dim minimum = original(active(0))
                Dim maximum = minimum
                For Each index In active
                    Dim value = original(index)
                    minimum = Math.Min(minimum, value)
                    maximum = Math.Max(maximum, value)
                Next
                If minimum = maximum Then
                    termination = RosnerTermination.ExhaustedVariance
                    Exit For
                End If

                ' Center before scaling to retain small differences on a large common offset.
                ' Scaling before squaring keeps the moments finite for very small and very large values.
                Dim spread = maximum - minimum
                Dim origin = If(Double.IsInfinity(spread), minimum / 2.0R + maximum / 2.0R,
                                minimum + spread / 2.0R)
                Dim scale = Math.Max(maximum - origin, origin - minimum)
                Dim total = 0.0R, totalCorrection = 0.0R
                For Each index In active
                    RosnerAccumulate(total, totalCorrection, (original(index) - origin) / scale)
                Next
                Dim centeredMean = (total + totalCorrection) / remainingCount
                Dim mean = origin + centeredMean * scale
                Dim squared = 0.0R, squaredCorrection = 0.0R
                Dim maximumDeviation = -1.0R
                Dim candidates As New List(Of Integer)
                Dim chosenPosition = 0
                For position = 0 To remainingCount - 1
                    Dim index = active(position)
                    Dim deviation = Math.Abs((original(index) - origin) / scale - centeredMean)
                    RosnerAccumulate(squared, squaredCorrection, deviation * deviation)
                    If deviation > maximumDeviation Then
                        maximumDeviation = deviation
                        chosenPosition = position
                        candidates.Clear()
                    End If
                    If deviation = maximumDeviation Then candidates.Add(index)
                Next
                Dim centeredSd = Math.Sqrt((squared + squaredCorrection) / (remainingCount - 1))
                Dim sd = centeredSd * scale
                Dim observed = maximumDeviation / centeredSd

                ' Use the equivalent lower-tail quantile to avoid subtracting a small probability from 1.
                Dim criticalT = -Global.BESHStatNG.Core.distributions.T_Inv(alpha / (2.0R * remainingCount), remainingCount - 2)
                ' Divide through by t before squaring to avoid overflow in the critical value formula.
                Dim critical = (remainingCount - 1) / Math.Sqrt(remainingCount) /
                    Math.Sqrt(1.0R + ((remainingCount - 2) / criticalT) / criticalT)
                If Not (sd > 0.0R AndAlso criticalT > 0.0R AndAlso critical > 0.0R) OrElse
                   Not IsFiniteRosnerValue(mean) OrElse Not IsFiniteRosnerValue(sd) OrElse Not IsFiniteRosnerValue(observed) OrElse
                   Not IsFiniteRosnerValue(criticalT) OrElse Not IsFiniteRosnerValue(critical) Then
                    termination = RosnerTermination.NumericalFailure
                    Exit For
                End If

                Dim chosen = active(chosenPosition)
                Dim stepValue = New RosnerRemovalStep(iteration, remainingCount, candidates.ToArray(),
                                                      original(chosen), mean, sd, observed, critical)
                steps.Add(stepValue)
                If stepValue.IsSignificant Then rejectedCount = iteration
                active.RemoveAt(chosenPosition)
            Next
            Return New RosnerResult(original, alpha, steps, rejectedCount, termination)
        End Function

        Private Sub RosnerAccumulate(ByRef total As Double, ByRef correction As Double, value As Double)
            Dim updated = total + value
            correction += If(Math.Abs(total) >= Math.Abs(value), (total - updated) + value, (value - updated) + total)
            total = updated
        End Sub

        Private Function IsFiniteRosnerValue(value As Double) As Boolean
            Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
        End Function

    End Module
End Namespace
