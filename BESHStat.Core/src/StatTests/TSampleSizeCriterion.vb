Option Explicit On
Option Strict On

Imports System.Globalization
Imports System.Numerics

Namespace SampleSizeCalc
    ''' <summary>
    ''' Evaluates the existing strict Student t sizing criterion at one integer count.
    ''' Binary64 inputs are converted to binary fixed point before solving the t tails.
    ''' </summary>
    Friend NotInheritable Class TSampleSizeCriterion
        Private ReadOnly precision As Integer
        Private ReadOnly one As Number
        Private ReadOnly two As Number
        Private ReadOnly half As Number
        Private ReadOnly pi As Number
        Private ReadOnly logTwo As Number
        Private ReadOnly logSqrtPi As Number
        Private ReadOnly alphaTail As Number
        Private ReadOnly betaTail As Number
        Private ReadOnly subtractBeta As Boolean
        Private ReadOnly effectSquared As Number
        Private ReadOnly deviationSquared As Number
        Private ReadOnly allocation As Number
        Private ReadOnly ratioPlusOne As Number
        Private ReadOnly paired As Boolean
        Private ReadOnly zeroCriticalSum As Boolean
        Friend ReadOnly NormalSeed As Double

        Private Shared ReadOnly StirlingNumerators As Long() = {1, -1, 1, -1, 1, -691, 1, -3617, 43867, -174611, 77683, -236364091}
        Private Shared ReadOnly StirlingDenominators As Long() = {12, 360, 1260, 1680, 1188, 360360, 156, 122400, 244188, 125400, 5796, 1506960}

        Friend Sub New(diff As Double, sd As Double, alpha As Double, beta As Double, kappa As Double?)
            Dim smallerBeta = If(beta > 0.5R, 1.0R - beta, beta)
            Dim tailBits = CInt(Math.Ceiling(-Math.Log(Math.Min(alpha, smallerBeta), 2.0R))) + 1
            ' Squaring a small beta coordinate or a small input must not underflow.
            ' At least 224 fraction bits are retained in every deciding calculation.
            Dim inputMin = Math.Min(Math.Abs(diff), Math.Min(sd, If(kappa, 1.0R)))
            Dim inputBits = Math.Max(0, CInt(Math.Ceiling(-Math.Log(inputMin, 2.0R))))
            precision = Math.Max(224, Math.Max(2 * inputBits + 240, 2 * tailBits + 160))
            one = Whole(1)
            two = Whole(2)
            half = one.Shift(-1)
            pi = ConstantValue("3141592653589793238462643383279502884197169399375105820974944592307816406286208998628034825342117068", 99)
            logTwo = ConstantValue("693147180559945309417232121458176568075500134360255254120680009493393621969694715605863326996418687", 99)
            logSqrtPi = ConstantValue("572364942924700087071713675676529355823647406457655785756811535736068884942412458917332705499180762", 99)
            alphaTail = Number.FromDouble(alpha, precision).Shift(-1)
            betaTail = Number.FromDouble(smallerBeta, precision)
            subtractBeta = beta > 0.5R
            zeroCriticalSum = subtractBeta AndAlso alphaTail.Raw = betaTail.Raw
            Dim effect = Number.FromDouble(Math.Abs(diff), precision)
            Dim deviation = Number.FromDouble(sd, precision)
            effectSquared = effect * effect
            deviationSquared = deviation * deviation
            paired = Not kappa.HasValue
            Dim ratio = Number.FromDouble(If(kappa, 1.0R), precision)
            allocation = If(paired, one, ratio)
            ratioPlusOne = If(paired, one, ratio + one)

            Dim seedTail = alpha / 2.0R
            If seedTail > 0.0R Then
                Dim z = -distributions.NormSInv(seedTail) - distributions.NormSInv(beta)
                Dim scaled = (sd / Math.Abs(diff)) * z
                NormalSeed = If(paired, 1.0R, 1.0R + 1.0R / If(kappa, 1.0R)) * scaled * scaled
            End If
        End Sub

        Friend Function Qualifies(count As Integer) As Boolean
            If zeroCriticalSum Then Return True
            Dim n = Whole(count)
            Dim df = If(paired, n - one, n * ratioPlusOne - two)
            ' Compare cross-products rather than squaring a potentially huge SD/effect ratio.
            Dim left = n * effectSquared * allocation
            Dim scale = deviationSquared * ratioPlusOne
            If df.Raw = two.Raw Then Return QualifiesTwoDegrees(left.Raw, scale.Raw)
            If df.Raw = one.Raw Then
                Dim a0 As Integer, a1 As Integer, b0 As Integer, b1 As Integer
                If CauchyRadical(alphaTail, a0, a1) AndAlso CauchyRadical(betaTail, b0, b1) Then
                    Dim rational = If(subtractBeta, a0 - b0, a0 + b0)
                    Dim radical = If(subtractBeta, a1 - b1, a1 + b1)
                    Dim gap = left.Raw - scale.Raw * (rational * rational + 2 * radical * radical)
                    Dim coefficient = scale.Raw * (2 * rational * radical)
                    Return GreaterThanRadical(gap, coefficient.Sign, 2 * coefficient * coefficient)
                End If
            End If

            Dim normalization = If(df.Raw = one.Raw OrElse df.Raw = two.Raw, Whole(0), LogBeta(df.Shift(-1)))
            Dim first = PositiveQuantile(alphaTail, df, normalization)
            Dim second = PositiveQuantile(betaTail, df, normalization)
            Dim sum = If(subtractBeta, first - second, first + second)
            Dim right = sum * sum * scale
            Dim delta = left - right
            Dim comparisonScale = If(left.Raw > right.Raw, left, right)
            If BigInteger.Abs(delta.Raw) <= comparisonScale.Shift(-90).Raw Then
                Throw New InvalidOperationException("The strict t sample-size boundary could not be resolved at the supported numerical precision.")
            End If
            Return delta.Raw.Sign > 0
        End Function

        ' Internal diagnostic for independently checking the numerical path without a calculation wrapper.
        Friend Shared Function CriticalValue(probability As Double, df As Double) As Double
            Dim bounds As New TSampleSizeCriterion(1.0R, 1.0R, 0.5R, probability, Nothing)
            Dim degrees = Number.FromDouble(df, bounds.precision)
            Dim normalization = If(df = 1.0R OrElse df = 2.0R, bounds.Whole(0), bounds.LogBeta(degrees.Shift(-1)))
            Dim magnitude = bounds.PositiveQuantile(bounds.betaTail, degrees, normalization).ToDouble()
            Return If(probability > 0.5R, -magnitude, magnitude)
        End Function

        Friend Shared Function PlanLoAPrecision(sd As Double, target As Double, alpha As Double,
                                                 multiplier As Double) As (Pairs As Integer, Width As Double)
            Dim solver As New TSampleSizeCriterion(1.0R, Math.Min(sd, Math.Min(target, multiplier)), alpha, 0.5R, Nothing)
            Dim deviation = Number.FromDouble(sd, solver.precision)
            Dim widthTarget = Number.FromDouble(target, solver.precision)
            Dim factor = Number.FromDouble(multiplier, solver.precision)
            Dim logComparisonScale = Math.Log(sd) - Math.Log(target)
            Dim minimum = ReliabilityPlanningSearch.MinimumCount(3,
                Function(n)
                    Dim gap = LogLoAWidthFactor(n, alpha, multiplier) + logComparisonScale
                    ' Retain the same criterion. Resolve close comparisons in fixed point.
                    If Math.Abs(gap) > 2.0E-9R Then Return gap < 0.0R
                    Return solver.LoaMeetsTarget(n, deviation, widthTarget, factor)
                End Function, "Bland-Altman precision")
            Dim selectedGap = LogLoAWidthFactor(minimum, alpha, multiplier) + logComparisonScale
            Dim width = If(Math.Abs(selectedGap) <= 2.0E-9R, solver.RoundLoAWidth(solver.LoaWidth(minimum, deviation, factor)),
                           LoAWidthAt(minimum, sd, alpha, multiplier))
            Return (minimum, width)
        End Function

        Friend Shared Function LoAWidthAt(pairs As Integer, sd As Double, alpha As Double, multiplier As Double) As Double
            Dim widthFactor = Math.Exp(LogLoAWidthFactor(pairs, alpha, multiplier))
            Dim width = sd * widthFactor
            Const smallestNormal As Double = 2.2250738585072014E-308R
            If width >= smallestNormal * (1.0R + 2.0E-9R) AndAlso Not Double.IsInfinity(width) Then Return width
            If width < smallestNormal Then
                ' Compare a subnormal midpoint in units of Double.Epsilon. The deciding
                ' count has already been selected before rounding any dimensional width.
                Dim units = (sd / Double.Epsilon) * widthFactor
                If Not Double.IsInfinity(units) AndAlso
                   Math.Abs(units - Math.Floor(units) - 0.5R) > 2.0E-10R * Math.Max(1.0R, units) Then Return width
            End If
            Dim solver As New TSampleSizeCriterion(1.0R, Math.Min(sd, multiplier), alpha, 0.5R, Nothing)
            Return solver.RoundLoAWidth(solver.LoaWidth(pairs, Number.FromDouble(sd, solver.precision),
                                                       Number.FromDouble(multiplier, solver.precision)))
        End Function

        Private Shared Function LogLoAWidthFactor(pairs As Integer, alpha As Double, multiplier As Double) As Double
            ' If T is Student(n-1), T^2/(n-1+T^2) is beta(1/2,(n-1)/2).
            ' Its upper tail at the positive two-sided critical is alpha itself.
            Dim law As New PlanningBetaTail(0.5R, (pairs - 1.0R) / 2.0R)
            Dim upper = alpha <= 0.5R
            Dim point = law.Quantile(Math.Log(If(upper, alpha, 1.0R - alpha)), upper)
            Dim first = 1.0R / Math.Sqrt(pairs)
            Dim second = multiplier / Math.Sqrt(2.0R * (pairs - 1.0R))
            Dim high = Math.Max(first, second)
            Dim ratio = Math.Min(first, second) / high
            ' The beta log-odds mode is log(1/(n-1)), which cancels on
            ' transforming the centered coordinate back to log(t).
            Return point * law.Scale / 2.0R + Math.Log(high) + 0.5R * PlanningBetaTail.LogOnePlus(ratio * ratio)
        End Function

        Private Function LoaMeetsTarget(pairs As Integer, deviation As Number, target As Number, factor As Number) As Boolean
            If pairs = 3 Then
                ' The two-df critical has a rational square. Compare exact dyadic products,
                ' including the equality case, before dimensional rounding.
                Dim alpha = alphaTail.Raw << 1
                Dim unit = one.Raw * one.Raw
                Dim left = 12 * target.Raw * target.Raw * alpha * (2 * one.Raw - alpha) * unit
                Dim residual = one.Raw - alpha
                Dim right = 2 * deviation.Raw * deviation.Raw * residual * residual * (4 * unit + 3 * factor.Raw * factor.Raw)
                Return left >= right
            End If
            Return LoaWidth(pairs, deviation, factor).Raw <= target.Raw
        End Function

        Private Function LoaWidth(pairs As Integer, deviation As Number, factor As Number) As Number
            Dim df = Whole(pairs - 1L)
            Dim normalization = If(pairs = 3, Whole(0), LogBeta(df.Shift(-1)))
            Dim critical = PositiveQuantile(alphaTail, df, normalization)
            Dim shape = (one / Whole(pairs) + (factor * factor) / df.Shift(1)).SquareRoot()
            ' Retain the width in fixed point throughout the decision. The operands and
            ' their products can exceed binary64's range without overflowing here.
            Return deviation * shape * critical
        End Function

        Private Function RoundLoAWidth(width As Number) As Double
            If width.Raw.IsZero Then Return 0.0R
            Dim shift = Math.Max(precision - 1074, Number.BitLength(width.Raw) - 53)
            If shift <= 0 Then Return width.ToDouble()
            Dim digits = width.Raw >> shift
            Dim midpoint = BigInteger.One << (shift - 1)
            Dim remainder = width.Raw - (digits << shift)
            If remainder > midpoint OrElse (remainder = midpoint AndAlso Not digits.IsEven) Then digits += BigInteger.One
            Return CDbl(digits) * Math.Pow(2.0R, shift - precision)
        End Function

        Friend Shared Function ResolveIccBoundary(df1 As Long, df2 As Long, measurements As Integer,
                                                nullIcc As Double, alternativeIcc As Double,
                                                alpha As Double, beta As Double) As Boolean
            Dim solver As New TSampleSizeCriterion(1.0R, 1.0R, alpha, beta, Nothing)
            Return solver.FixedIccDecision(df1, df2, measurements, nullIcc, alternativeIcc, alpha, beta)
        End Function

        Private Function FixedIccDecision(df1 As Long, df2 As Long, measurements As Integer, nullIcc As Double,
                                          alternativeIcc As Double, alpha As Double, beta As Double) As Boolean
            Dim a = Whole(df1).Shift(-1), b = Whole(df2).Shift(-1)
            Dim normalizer = FixedLogGamma(a) + FixedLogGamma(b) - FixedLogGamma(a + b)
            Dim target = Number.FromDouble(If(alpha <= 0.5R, alpha, 1.0R - alpha), precision)
            Dim lo = Whole(0), hi = one, critical = half
            For i = 0 To precision - 1
                Dim tail = FixedBetaTail(critical, a, b, normalizer, alpha <= 0.5R)
                If BigInteger.Abs(tail.Raw - target.Raw) <= target.Shift(-157).Raw Then Exit For
                If (tail.Raw > target.Raw) = (alpha <= 0.5R) Then
                    lo = critical
                Else
                    hi = critical
                End If
                critical = (lo + hi).Shift(-1)
            Next
            Dim rho0 = Number.FromDouble(nullIcc, precision), rho1 = Number.FromDouble(alternativeIcc, precision)
            Dim m = Whole(measurements - 1L)
            Dim scaling = ((one + m * rho0) * (one - rho1)) / ((one + m * rho1) * (one - rho0))
            Dim shifted = critical * scaling
            Dim coordinate = shifted / (one - critical + shifted)
            Dim getMiss = beta <= 0.5R
            Dim criterion = Number.FromDouble(If(getMiss, beta, 1.0R - beta), precision)
            Dim difference = FixedBetaTail(coordinate, a, b, normalizer, Not getMiss) - criterion
            If BigInteger.Abs(difference.Raw) <= criterion.Shift(-114).Raw Then
                Throw New InvalidOperationException("The ICC power boundary cannot be distinguished at the supported numerical precision.")
            End If
            Return If(getMiss, difference.Raw.Sign < 0, difference.Raw.Sign > 0)
        End Function

        Private Function FixedBetaTail(x As Number, a As Number, b As Number, normalizer As Number, upper As Boolean) As Number
            If x.Raw.IsZero Then Return If(upper, one, Whole(0))
            If x.Raw = one.Raw Then Return If(upper, Whole(0), one)
            Dim y = one - x
            Dim front = ExpValue(a * LogValue(x) + b * LogValue(y) - normalizer)
            If x.Raw <= ((a + one) / (a + b + two)).Raw Then
                Dim lower = front * BetaFraction(x, a, b) / a
                Return If(upper, one - lower, lower)
            End If
            Dim directUpper = front * BetaFraction(y, b, a) / b
            Return If(upper, directUpper, one - directUpper)
        End Function

        Private Function FixedLogGamma(x As Number) As Number
            Dim product = one
            Dim threshold = Whole(128)
            While x.Raw < threshold.Raw
                product *= x
                x += one
            End While
            Return (x - half) * LogValue(x) - x + logSqrtPi + logTwo.Shift(-1) + StirlingCorrection(x) - LogValue(product)
        End Function

        Private Function CauchyRadical(p As Number, ByRef rational As Integer, ByRef radical As Integer) As Boolean
            ' Cotangents at these eighth-turn angles are exactly a + b sqrt(2).
            Dim eighth = half.Shift(-2)
            If p.Raw = eighth.Raw Then
                rational = 1
                radical = 1
            ElseIf p.Raw = eighth.Shift(1).Raw Then
                rational = 1
                radical = 0
            ElseIf p.Raw = (half - eighth).Raw Then
                rational = -1
                radical = 1
            ElseIf p.Raw = half.Raw Then
                rational = 0
                radical = 0
            Else
                Return False
            End If
            Return True
        End Function

        Private Function QualifiesTwoDegrees(left As BigInteger, scale As BigInteger) As Boolean
            ' For two df, each critical magnitude squared is (1-2p)^2/[2p(1-p)].
            ' Keep the rational numerators and denominators until the final sign comparison.
            Dim a = one.Raw - 2 * alphaTail.Raw
            Dim b = one.Raw - 2 * betaTail.Raw
            Dim numeratorA = a * a
            Dim numeratorB = b * b
            Dim denominatorA = 2 * alphaTail.Raw * (one.Raw - alphaTail.Raw)
            Dim denominatorB = 2 * betaTail.Raw * (one.Raw - betaTail.Raw)
            Dim gap = left * denominatorA * denominatorB - scale * (numeratorA * denominatorB + numeratorB * denominatorA)
            Dim squared = 4 * scale * scale * numeratorA * numeratorB * denominatorA * denominatorB
            Return GreaterThanRadical(gap, If(subtractBeta, -1, 1), squared)
        End Function

        Private Shared Function GreaterThanRadical(rational As BigInteger, radicalSign As Integer, square As BigInteger) As Boolean
            If square.IsZero Then Return rational.Sign > 0
            If rational.Sign <> radicalSign Then Return rational.Sign > radicalSign
            Dim rationalSquare = rational * rational
            Return If(radicalSign > 0, rationalSquare > square, rationalSquare < square)
        End Function

        Private Function PositiveQuantile(p As Number, df As Number, logBetaValue As Number) As Number
            If p.Raw = half.Raw Then Return Whole(0)
            If df.Raw = one.Raw Then Return CauchyCritical(p)
            If df.Raw = two.Raw Then
                Dim denominator = (p * (one - p)).Shift(2).SquareRoot()
                Return two.SquareRoot() * (one - p.Shift(1)) / denominator
            End If

            Dim lo = Whole(0)
            Dim startingProbability = p.ToDouble()
            Dim normalGuess = If(startingProbability > 0.0R, -distributions.NormSInv(startingProbability), 1.0R)
            Dim hi = Number.FromDouble(2.0R * Math.Max(1.0R, normalGuess), precision)
            Dim x = Number.FromDouble(normalGuess, precision)
            Dim middleProbability = half - p
            Dim tolerance = If(p.Raw < middleProbability.Raw, p, middleProbability).Shift(-155)
            Dim logDegrees = LogValue(df)
            Dim logDensityAtZero = -logBetaValue - logDegrees.Shift(-1)
            Dim halfDf = df.Shift(-1)

            For stepIndex = 0 To 1100
                If UpperTail(hi, halfDf, logBetaValue).Raw <= p.Raw Then Exit For
                If stepIndex = 1100 Then Throw New InvalidOperationException("A Student t critical value could not be bracketed.")
                lo = hi
                hi = hi.Shift(1)
                If stepIndex = 0 AndAlso p.Raw < one.Shift(-64).Raw Then
                    ' Integrating the large-t power bound on the density gives
                    ' P(T>t) <= df^(df/2-1)/(B(df/2,1/2)*t^df).
                    ' Recheck the endpoint after using the bound to jump across
                    ' many doublings for extreme scalar probabilities.
                    Dim logBound = ((halfDf - one) * logDegrees - logBetaValue - LogValue(p)) / df
                    Dim powerBound = ExpValue(logBound).Shift(1)
                    If powerBound.Raw > hi.Raw Then hi = powerBound
                End If
            Next
            If x.Raw <= lo.Raw OrElse x.Raw >= hi.Raw Then x = (lo + hi).Shift(-1)

            For stepIndex = 0 To 383
                Dim difference = UpperTail(x, halfDf, logBetaValue) - p
                If BigInteger.Abs(difference.Raw) <= tolerance.Raw Then Return x
                If difference.Raw.Sign > 0 Then
                    lo = x
                Else
                    hi = x
                End If

                Dim logScale = LogValue(one + x * x / df)
                Dim density = ExpValue(logDensityAtZero - (df + one).Shift(-1) * logScale)
                Dim nextX = If(density.Raw.IsZero, (lo + hi).Shift(-1), x + difference / density)
                If nextX.Raw <= lo.Raw OrElse nextX.Raw >= hi.Raw Then nextX = (lo + hi).Shift(-1)
                x = nextX
            Next
            Throw New InvalidOperationException("A Student t critical value did not converge.")
        End Function

        Private Function CauchyCritical(p As Number) As Number
            Dim quarter = half.Shift(-1)
            If p.Raw = quarter.Raw Then Return one
            Dim invert = p.Raw < quarter.Raw
            Dim angle = pi * If(invert, p, half - p)
            Dim negativeSquare = -(angle * angle)
            Dim sine = angle
            Dim cosine = one
            Dim sineTerm = angle
            Dim cosineTerm = one
            For j = 1 To 512
                Dim even = 2L * j
                sineTerm = sineTerm * negativeSquare / Whole(even * (even + 1L))
                cosineTerm = cosineTerm * negativeSquare / Whole(even * (even - 1L))
                sine += sineTerm
                cosine += cosineTerm
                If sineTerm.Raw.IsZero AndAlso cosineTerm.Raw.IsZero Then Exit For
            Next
            Return If(invert, cosine / sine, sine / cosine)
        End Function

        Private Function UpperTail(t As Number, a As Number, logBetaValue As Number) As Number
            If t.Raw.IsZero Then Return half
            Dim square = t * t
            Dim df = a.Shift(1)
            Dim denominator = square + df
            Dim x = square / denominator
            Dim y = df / denominator
            ' Read both beta coordinates directly, including the small coordinate.
            Dim logPart = a * LogValue(y) - logBetaValue
            If x.Raw < (Whole(3) / (df + Whole(5))).Raw Then
                ' Evaluate sqrt(x) as t/sqrt(df+t²) to preserve the central
                ' displacement even when x itself is small relative to the fixed scale.
                Dim centralFront = t / denominator.SquareRoot() * ExpValue(logPart)
                Return half - centralFront * BetaFraction(x, half, a)
            End If
            Dim front = ExpValue(LogValue(x).Shift(-1) + logPart)
            Return front * BetaFraction(y, a, half) / df
        End Function

        Private Function BetaFraction(x As Number, a As Number, b As Number) As Number
            Dim sum = a + b
            Dim aPlus = a + one
            Dim aMinus = a - one
            Dim minimum = one.Shift(-190)
            Dim c = one
            Dim d = one / Nonzero(one - sum * x / aPlus, minimum)
            Dim h = d
            Dim tolerance = one.Shift(-170)
            For j = 1 To 10000
                Dim index = Whole(j)
                Dim twice = index.Shift(1)
                Dim coefficient = index * (b - index) * x / ((aMinus + twice) * (a + twice))
                d = one / Nonzero(one + coefficient * d, minimum)
                c = Nonzero(one + coefficient / c, minimum)
                h = h * d * c
                coefficient = -(a + index) * (sum + index) * x / ((a + twice) * (aPlus + twice))
                d = one / Nonzero(one + coefficient * d, minimum)
                c = Nonzero(one + coefficient / c, minimum)
                Dim correction = d * c
                h *= correction
                If BigInteger.Abs((correction - one).Raw) <= tolerance.Raw Then Return h
            Next
            Throw New InvalidOperationException("The beta continued fraction for t sizing did not converge.")
        End Function

        Private Shared Function Nonzero(value As Number, minimum As Number) As Number
            Return If(value.Raw.IsZero, minimum, value)
        End Function

        Private Function LogBeta(a As Number) As Number
            ' Compute log Γ(a+1/2) − log Γ(a) directly to avoid subtracting
            ' O(a log a) log-gamma values at large degrees of freedom.
            Dim shiftFactor = one
            Dim target = Whole(128)
            While a.Raw < target.Raw
                shiftFactor = shiftFactor * a / (a + half)
                a += one
            End While
            Dim logGammaRatio = LogValue(a).Shift(-1) + a * LogValue(one + half / a) - half +
                StirlingCorrection(a + half) - StirlingCorrection(a)
            Return logSqrtPi - logGammaRatio - LogValue(shiftFactor)
        End Function

        Private Function StirlingCorrection(value As Number) As Number
            ' At a >= 128 the first omitted magnitude is below 5e-50.
            Dim inverse = one / value
            Dim squared = inverse * inverse
            Dim sum = Whole(0)
            For j = StirlingNumerators.Length - 1 To 0 Step -1
                sum = Whole(StirlingNumerators(j)) / Whole(StirlingDenominators(j)) + squared * sum
            Next
            Return inverse * sum
        End Function

        Private Function LogValue(value As Number) As Number
            If value.Raw.Sign <= 0 Then Throw New InvalidOperationException("A Student t probability coordinate is outside its numeric range.")
            If value.Raw = one.Raw Then Return Whole(0)
            Dim exponent = Number.BitLength(value.Raw) - precision - 1
            Dim range = value.Shift(-exponent)
            If range.Raw > (one + half).Raw Then
                range = range.Shift(-1)
                exponent += 1
            End If
            Dim z = (range - one) / (range + one)
            Dim zSquared = z * z
            Dim term = z
            Dim sum = z
            For divisor = 3 To 16383 Step 2
                term *= zSquared
                Dim increment = term / Whole(divisor)
                If increment.Raw.IsZero Then Exit For
                sum += increment
            Next
            Return sum.Shift(1) + Whole(exponent) * logTwo
        End Function

        Private Function ExpValue(value As Number) As Number
            Dim divisorBits = Math.Max(0, Number.BitLength(BigInteger.Abs(value.Raw)) - precision + 2)
            Dim range = value.Shift(-divisorBits)
            Dim term = one
            Dim sum = one
            For divisor = 1 To 8192
                term = term * range / Whole(divisor)
                If term.Raw.IsZero Then Exit For
                sum += term
            Next
            For j = 1 To divisorBits
                sum *= sum
            Next
            Return sum
        End Function

        Private Function Whole(value As Long) As Number
            Return New Number(New BigInteger(value) << precision, precision)
        End Function

        Private Function ConstantValue(digits As String, decimalPlaces As Integer) As Number
            Dim numerator = BigInteger.Parse(digits, CultureInfo.InvariantCulture) << precision
            Return New Number(numerator / BigInteger.Pow(10, decimalPlaces), precision)
        End Function

        ' All operands in one evaluation use the same binary fixed-point scale.
        Private Structure Number
            Friend ReadOnly Raw As BigInteger
            Private ReadOnly bits As Integer

            Friend Sub New(raw As BigInteger, bits As Integer)
                Me.Raw = raw
                Me.bits = bits
            End Sub

            Friend Shared Function FromDouble(value As Double, bits As Integer) As Number
                Dim rawBits = BitConverter.DoubleToInt64Bits(value)
                Dim exponent = CInt((rawBits >> 52) And &H7FFL)
                Dim fraction = New BigInteger(rawBits And &HFFFFFFFFFFFFFL)
                If exponent <> 0 Then fraction += BigInteger.One << 52
                Dim shift = bits + Math.Max(1, exponent) - 1075
                Dim scaled = If(shift >= 0, fraction << shift, fraction >> -shift)
                Return New Number(If(rawBits < 0L, -scaled, scaled), bits)
            End Function

            Friend Function ToDouble() As Double
                If Raw.IsZero Then Return 0.0R
                Dim shift = Math.Max(0, BitLength(BigInteger.Abs(Raw)) - 55)
                Dim magnitude = CDbl(BigInteger.Abs(Raw) >> shift)
                Dim exponent = shift - bits
                ' Avoid underflow of the scaling factor before the multiplication.
                If exponent < -1022 Then
                    magnitude *= Math.Pow(2.0R, exponent + 1022)
                    exponent = -1022
                End If
                Return Raw.Sign * magnitude * Math.Pow(2.0R, exponent)
            End Function

            Friend Function Shift(amount As Integer) As Number
                If amount >= 0 Then Return New Number(Raw << amount, bits)
                Return New Number(Raw.Sign * (BigInteger.Abs(Raw) >> -amount), bits)
            End Function

            Friend Function SquareRoot() As Number
                If Raw.IsZero Then Return Me
                Dim target = Raw << bits
                Dim estimate = BigInteger.One << ((BitLength(target) + 1) \ 2)
                Do
                    Dim nextEstimate = (estimate + target / estimate) >> 1
                    If nextEstimate >= estimate Then Return New Number(estimate, bits)
                    estimate = nextEstimate
                Loop
            End Function

            Friend Shared Function BitLength(value As BigInteger) As Integer
                If value.IsZero Then Return 0
                Dim bytes = value.ToByteArray()
                Dim top = bytes.Length - 1
                If bytes(top) = 0 Then top -= 1
                Dim leading = CInt(bytes(top))
                Dim length = top * 8
                While leading > 0
                    leading >>= 1
                    length += 1
                End While
                Return length
            End Function

            Public Shared Operator +(left As Number, right As Number) As Number
                Return New Number(left.Raw + right.Raw, left.bits)
            End Operator
            Public Shared Operator -(left As Number, right As Number) As Number
                Return New Number(left.Raw - right.Raw, left.bits)
            End Operator
            Public Shared Operator -(value As Number) As Number
                Return New Number(-value.Raw, value.bits)
            End Operator
            Public Shared Operator *(left As Number, right As Number) As Number
                Dim product = left.Raw * right.Raw
                Return New Number(product.Sign * (BigInteger.Abs(product) >> left.bits), left.bits)
            End Operator
            Public Shared Operator /(left As Number, right As Number) As Number
                Return New Number((left.Raw << left.bits) / right.Raw, left.bits)
            End Operator
        End Structure
    End Class
End Namespace
