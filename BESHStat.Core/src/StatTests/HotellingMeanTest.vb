Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.Matrix

Namespace parametric
    Public Enum HotellingMeanTestMode
        OneSample = 0
        Paired = 1
        Independent = 2
    End Enum

    Public NotInheritable Class HotellingMeanInference
        Friend Sub New(tSquared As Double, fStatistic As Double, numeratorDf As Integer, denominatorDf As Double,
                       upperTailProbability As Double)
            Me.TSquared = tSquared
            Me.FStatistic = fStatistic
            Me.NumeratorDf = numeratorDf
            Me.DenominatorDf = denominatorDf
            Me.UpperTailProbability = upperTailProbability
        End Sub

        Public ReadOnly Property TSquared As Double
        Public ReadOnly Property FStatistic As Double
        Public ReadOnly Property NumeratorDf As Integer
        Public ReadOnly Property DenominatorDf As Double
        Public ReadOnly Property UpperTailProbability As Double
    End Class

    Public NotInheritable Class HotellingMeanCoordinate
        Friend Sub New(hypothesis As Double, estimate As Double, contrast As Double, standardError As Double,
                       lower As Double, upper As Double, marginalT As Double?, marginalProbability As Double?)
            Me.Hypothesis = hypothesis
            Me.Estimate = estimate
            Me.Contrast = contrast
            Me.StandardError = standardError
            Me.Lower = lower
            Me.Upper = upper
            Me.MarginalT = marginalT
            Me.MarginalProbability = marginalProbability
        End Sub

        Public ReadOnly Property Hypothesis As Double
        Public ReadOnly Property Estimate As Double
        Public ReadOnly Property Contrast As Double
        Public ReadOnly Property StandardError As Double
        Public ReadOnly Property Lower As Double
        Public ReadOnly Property Upper As Double
        Public ReadOnly Property MarginalT As Double?
        Public ReadOnly Property MarginalProbability As Double?
    End Class

    Public NotInheritable Class HotellingMeanTestResult
        Private ReadOnly scatter As Double(,)
        Private ReadOnly meanCovariance As Double(,)

        Friend Sub New(mode As HotellingMeanTestMode, firstCount As Integer, secondCount As Integer, residualDf As Integer,
                       alpha As Double, primary As HotellingMeanInference, coordinates As HotellingMeanCoordinate(),
                       sampleCovariance As Double(,), estimateCovariance As Double(,), unequal As HotellingMeanInference,
                       boxMStatistic As Double?, boxMProbability As Double?)
            Me.Mode = mode
            Me.FirstCount = firstCount
            Me.SecondCount = secondCount
            Me.ResidualDf = residualDf
            Me.Alpha = alpha
            Me.Primary = primary
            Me.Coordinates = Array.AsReadOnly(coordinates)
            scatter = sampleCovariance
            meanCovariance = estimateCovariance
            Me.Unequal = unequal
            Me.BoxMStatistic = boxMStatistic
            Me.BoxMProbability = boxMProbability
        End Sub

        Public ReadOnly Property Mode As HotellingMeanTestMode
        Public ReadOnly Property FirstCount As Integer
        Public ReadOnly Property SecondCount As Integer
        Public ReadOnly Property ResidualDf As Integer
        Public ReadOnly Property Alpha As Double
        Public ReadOnly Property Primary As HotellingMeanInference
        Public ReadOnly Property Coordinates As IReadOnlyList(Of HotellingMeanCoordinate)
        Public ReadOnly Property Unequal As HotellingMeanInference
        Public ReadOnly Property BoxMStatistic As Double?
        Public ReadOnly Property BoxMProbability As Double?

        ''' <summary>Sample covariance of the observations or differences, or pooled within-group covariance.</summary>
        Public ReadOnly Property SampleCovariance As Double(,)
            Get
                Return DirectCast(scatter.Clone(), Double(,))
            End Get
        End Property

        ''' <summary>Estimated covariance of the mean or mean difference in the original measurement units.</summary>
        Public ReadOnly Property EstimateCovariance As Double(,)
            Get
                Return DirectCast(meanCovariance.Clone(), Double(,))
            End Get
        End Property
    End Class

    ''' <summary>Classical, full-rank inference for a multivariate mean or mean difference.</summary>
    Public NotInheritable Class HotellingMeanTest
        Private Const Roundoff As Double = 2.2204460492503131E-16R

        Private Sub New()
        End Sub

        Public Shared Function Fit(first As Double(,), Optional mode As HotellingMeanTestMode = HotellingMeanTestMode.OneSample,
                                   Optional second As Double(,) = Nothing, Optional hypothesis As IReadOnlyList(Of Double) = Nothing,
                                   Optional alpha As Double = 0.05R, Optional cancellation As CancellationToken = Nothing) As HotellingMeanTestResult
            cancellation.ThrowIfCancellationRequested()
            If first Is Nothing Then Throw New ArgumentNullException(NameOf(first))
            If Not [Enum].IsDefined(GetType(HotellingMeanTestMode), mode) Then Throw New ArgumentOutOfRangeException(NameOf(mode))
            If Not (alpha > 0.0R AndAlso alpha < 1.0R) Then Throw New ArgumentOutOfRangeException(NameOf(alpha), "Alpha must be strictly between zero and one.")

            Dim n1 = first.GetLength(0), p = first.GetLength(1)
            Dim n2 As Integer = If(second Is Nothing, 0, second.GetLength(0))
            If p < 1 OrElse n1 < 2 OrElse (second IsNot Nothing AndAlso second.GetLength(1) <> p) Then
                Throw New ArgumentException("Samples need at least two observations and compatible variable counts.")
            End If
            If mode = HotellingMeanTestMode.OneSample AndAlso second IsNot Nothing OrElse
                mode <> HotellingMeanTestMode.OneSample AndAlso n2 < 2 OrElse
                mode = HotellingMeanTestMode.Paired AndAlso n1 <> n2 Then
                Throw New ArgumentException("Sample dimensions do not match the selected Hotelling test.")
            End If
            Dim nullMean(p - 1) As Double
            If hypothesis IsNot Nothing Then
                If hypothesis.Count <> p Then Throw New ArgumentException("The hypothesis needs one finite value per variable.", NameOf(hypothesis))
                For j = 0 To p - 1
                    nullMean(j) = RequireFinite(hypothesis(j))
                Next
            End If

            Dim independent = mode = HotellingMeanTestMode.Independent
            Dim residualDf = If(independent, n1 + n2 - 2, n1 - 1)
            Dim df2 = residualDf - p + 1
            If df2 < 1 Then Throw New ArgumentException("Too few complete observations for the number of variables.")

            ' Difference before estimation for paired subjects. A finite input difference can exceed
            ' the representable range; it is checked along with the remaining observations.
            Dim firstData = If(mode = HotellingMeanTestMode.Paired, MatrixArithmeticCore.Subtract(first, second), first)
            Dim secondData = If(independent, second, Nothing)
            Dim origin(p - 1) As Double, scales(p - 1) As Double
            For j = 0 To p - 1
                cancellation.ThrowIfCancellationRequested()
                Dim minValue = Double.PositiveInfinity, maxValue = Double.NegativeInfinity
                ScanColumn(firstData, j, minValue, maxValue, cancellation)
                If independent Then ScanColumn(secondData, j, minValue, maxValue, cancellation)
                origin(j) = minValue / 2.0R + maxValue / 2.0R
                scales(j) = Math.Max(maxValue - origin(j), origin(j) - minValue)
                If scales(j) = 0.0R Then scales(j) = 1.0R
            Next

            Dim x = Normalize(firstData, origin, scales, cancellation)
            Dim y = If(independent, Normalize(secondData, origin, scales, cancellation), Nothing)
            Dim s1 = MatrixStatisticsCore.SampleCovariance(x)
            cancellation.ThrowIfCancellationRequested()
            Dim s2 = If(independent, MatrixStatisticsCore.SampleCovariance(y), Nothing)
            Dim sampleCovariance = s1
            Dim multiplier = 1.0R / n1
            If independent Then
                sampleCovariance = MatrixArithmeticCore.Add(
                    MatrixArithmeticCore.Multiply(s1, CDbl(n1 - 1) / residualDf),
                    MatrixArithmeticCore.Multiply(s2, CDbl(n2 - 1) / residualDf))
                multiplier += 1.0R / n2
            End If
            Dim covariance = MatrixArithmeticCore.Multiply(sampleCovariance, multiplier)

            Dim mean(p - 1) As Double, difference(p - 1) As Double, rhs(p - 1) As Double
            Dim standardDeviation(p - 1) As Double
            For j = 0 To p - 1
                cancellation.ThrowIfCancellationRequested()
                Dim scaledMean = DataManagement.ArrayUtilities.GetColumn(x, j).Average()
                If independent Then scaledMean -= DataManagement.ArrayUtilities.GetColumn(y, j).Average()
                mean(j) = RequireFinite(scaledMean * scales(j) + If(independent, 0.0R, origin(j)))
                ' Compute the contrast in centered coordinates so subtracting a large common
                ' location does not first round the estimated mean to the original units.
                Dim nullCentered = nullMean(j) - If(independent, 0.0R, origin(j))
                difference(j) = RequireFinite(scaledMean * scales(j) - nullCentered)
                standardDeviation(j) = Math.Sqrt(covariance(j, j))
                If standardDeviation(j) <= 0.0R Then Throw SingularCovariance()
                rhs(j) = RequireFinite((difference(j) / scales(j)) / standardDeviation(j))
            Next

            Dim lower = FactorCorrelation(covariance, standardDeviation)
            Dim solution = MatrixFactorizationCore.CholeskySolve(lower, rhs)
            Dim statistic As Double = 0.0R
            For j = 0 To p - 1
                statistic += solution(j) * rhs(j)
            Next
            If RequireFinite(statistic) < 0.0R Then Throw SingularCovariance()
            Dim multiplierF = CDbl(df2) / (CDbl(p) * residualDf)
            Dim f = RequireFinite(multiplierF * statistic)
            Dim primary As New HotellingMeanInference(statistic, f, p, CDbl(df2), RequireFinite(distributions.F_RT(f, p, df2)))
            Dim critical = RequireFinite(Math.Sqrt(distributions.F_Inv_RT(alpha, p, df2) / multiplierF))

            Dim coordinates(p - 1) As HotellingMeanCoordinate
            For j = 0 To p - 1
                Dim se = RequireFinite(standardDeviation(j) * scales(j))
                If se = 0.0R Then Throw New ArgumentException("The standard error cannot be represented in the original measurement units.")
                Dim halfWidth = RequireFinite(critical * se)
                Dim marginalT As Double? = Nothing, marginalProbability As Double? = Nothing
                If Not independent Then
                    marginalT = rhs(j)
                    marginalProbability = RequireFinite(distributions.T_2T(Math.Abs(rhs(j)), residualDf))
                End If
                coordinates(j) = New HotellingMeanCoordinate(nullMean(j), mean(j), difference(j), se,
                    RequireFinite(mean(j) - halfWidth), RequireFinite(mean(j) + halfWidth), marginalT, marginalProbability)
            Next

            Dim unequal As HotellingMeanInference = Nothing, boxStatistic As Double? = Nothing, boxProbability As Double? = Nothing
            If independent Then
                cancellation.ThrowIfCancellationRequested()
                ' The independent workflow uses zero as its native null. A nonzero numerical
                ' null is supported by the classical test only, so the zero-null legacy diagnostic
                ' is used only when it addresses the same hypothesis.
                If nullMean.All(Function(value) value = 0.0R) AndAlso statistic > 0.0R Then
                    unequal = TryUnequalInference(x, y, p, multiplierF)
                End If
                If n1 > p AndAlso n2 > p AndAlso UsableCovariance(s1) AndAlso UsableCovariance(s2) Then
                    Dim covariances(1, p - 1, p - 1) As Double
                    For i = 0 To p - 1
                        For j = 0 To p - 1
                            covariances(0, i, j) = s1(i, j)
                            covariances(1, i, j) = s2(i, j)
                        Next
                    Next
                    Dim box = assumptions.BoxM(covariances, {n1, n2})
                    If IsFinite(box.TestStatistics1) AndAlso box.TestStatistics1 >= 0.0R AndAlso IsFinite(box.Pvalue) AndAlso
                        box.Pvalue >= 0.0R AndAlso box.Pvalue <= 1.0R Then
                        boxStatistic = box.TestStatistics1
                        boxProbability = box.Pvalue
                    End If
                End If
            End If

            cancellation.ThrowIfCancellationRequested()
            Return New HotellingMeanTestResult(mode, n1, n2, residualDf, alpha, primary, coordinates,
                RestoreUnits(sampleCovariance, scales), RestoreUnits(covariance, scales), unequal, boxStatistic, boxProbability)
        End Function

        Private Shared Sub ScanColumn(data As Double(,), column As Integer, ByRef minValue As Double, ByRef maxValue As Double,
                                      cancellation As CancellationToken)
            For row = 0 To data.GetLength(0) - 1
                If (row And 1023) = 0 Then cancellation.ThrowIfCancellationRequested()
                Dim value = RequireFinite(data(row, column))
                minValue = Math.Min(minValue, value)
                maxValue = Math.Max(maxValue, value)
            Next
        End Sub

        Private Shared Function Normalize(data As Double(,), origin As Double(), scales As Double(),
                                          cancellation As CancellationToken) As Double(,)
            Dim normalized(data.GetLength(0) - 1, scales.Length - 1) As Double
            For i = 0 To normalized.GetUpperBound(0)
                If (i And 1023) = 0 Then cancellation.ThrowIfCancellationRequested()
                For j = 0 To scales.Length - 1
                    normalized(i, j) = (data(i, j) - origin(j)) / scales(j)
                Next
            Next
            Return normalized
        End Function

        Private Shared Function FactorCorrelation(covariance As Double(,), deviations As Double()) As Double(,)
            Dim dimension = deviations.Length
            Dim correlation(dimension - 1, dimension - 1) As Double
            For i = 0 To dimension - 1
                correlation(i, i) = 1.0R
                For j = i + 1 To dimension - 1
                    Dim value = RequireFinite((covariance(i, j) / deviations(i)) / deviations(j))
                    correlation(i, j) = value
                    correlation(j, i) = value
                Next
            Next
            Dim fault As Integer
            Dim factor = MatrixFactorizationCore.Cholesky(correlation, fault, False)
            If fault <> 0 Then Throw SingularCovariance()
            ' Test pivots in a unitless matrix: the tolerance does not depend on worksheet units.
            Dim minimumPivot = Math.Sqrt(64.0R * Roundoff * dimension)
            For i = 0 To dimension - 1
                If Not (factor(i, i) > minimumPivot) Then Throw SingularCovariance()
            Next
            Return factor
        End Function

        Private Shared Function UsableCovariance(covariance As Double(,)) As Boolean
            Dim deviations(covariance.GetLength(0) - 1) As Double
            For i = 0 To deviations.Length - 1
                deviations(i) = Math.Sqrt(covariance(i, i))
                If Not (deviations(i) > 0.0R) Then Return False
            Next
            Try
                FactorCorrelation(covariance, deviations)
                Return True
            Catch ex As ArgumentException
                Return False
            End Try
        End Function

        Private Shared Function TryUnequalInference(first As Double(,), second As Double(,), dimension As Integer,
                                                    multiplier As Double) As HotellingMeanInference
            Try
                Dim legacy = New HotelingsT_independent(first, second, New String(dimension - 1) {}).calculate(False)
                Dim f = multiplier * legacy.TestStatistics1
                If Not IsFinite(f) OrElse f < 0.0R OrElse Not IsFinite(legacy.DF1) OrElse legacy.DF1 <= 0.0R OrElse
                    Not IsFinite(legacy.Pvalue) OrElse legacy.Pvalue < 0.0R OrElse legacy.Pvalue > 1.0R Then Return Nothing
                Return New HotellingMeanInference(legacy.TestStatistics1, f, dimension, legacy.DF1, legacy.Pvalue)
            Catch ex As ApplicationException
                Return Nothing
            End Try
        End Function

        Private Shared Function RestoreUnits(covariance As Double(,), scales As Double()) As Double(,)
            Dim output(scales.Length - 1, scales.Length - 1) As Double
            For i = 0 To scales.Length - 1
                For j = i To scales.Length - 1
                    Dim value = RequireFinite((covariance(i, j) * Math.Max(scales(i), scales(j))) * Math.Min(scales(i), scales(j)))
                    If i = j AndAlso value <= 0.0R Then
                        Throw New ArgumentException("The covariance cannot be represented in the original measurement units.")
                    End If
                    output(i, j) = value
                    output(j, i) = value
                Next
            Next
            Return output
        End Function

        Private Shared Function SingularCovariance() As ArgumentException
            Return New ArgumentException("The estimated covariance is singular or too ill-conditioned for a classical Hotelling test.")
        End Function

        Private Shared Function RequireFinite(value As Double) As Double
            If Not IsFinite(value) Then Throw New ArgumentException("The input or computed result exceeds the finite numerical range.")
            Return value
        End Function

        Private Shared Function IsFinite(value As Double) As Boolean
            Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
        End Function
    End Class
End Namespace
