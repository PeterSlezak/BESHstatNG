Option Explicit On
Option Strict On

Imports System
Imports System.Threading

Namespace Multivariate
    Public Enum PcoaMetric
        Euclidean
        Manhattan
        Maximum
        Minkowski
        Canberra
        Binary
        BrayCurtis
    End Enum

    Public Enum PcoaCorrection
        None
        Lingoes
        Cailliez
    End Enum

    Public Enum PcoaMatrix
        Original
        Effective
        CenteredGram
        WeightedGram
        CenteredSquaredDistances
        WeightedCenteredSquaredDistances
        Fitted
        Residuals
    End Enum

    Public Module PcoaDistances
        Public Const MaximumObjects As Integer = 128
        Public Const MaximumCailliezObjects As Integer = 48
        Public Const MaximumFeatures As Integer = 512
        Public Const MatrixRelativeTolerance As Double = 1.0E-12

        Public Sub CheckSize(count As Integer, correction As PcoaCorrection)
            If Not [Enum].IsDefined(GetType(PcoaCorrection), correction) Then Throw New ArgumentOutOfRangeException(NameOf(correction))
            Dim limit = If(correction = PcoaCorrection.Cailliez, MaximumCailliezObjects, MaximumObjects)
            If count < 2 OrElse count > limit Then
                Throw New ArgumentException($"PCoA requires 2 to {limit} objects for {correction}.")
            End If
        End Sub

        Public Function CondensedOrder(length As Integer, correction As PcoaCorrection) As Integer
            CheckSize(2, correction)
            Dim limit = If(correction = PcoaCorrection.Cailliez, MaximumCailliezObjects, MaximumObjects)
            If length < 1 OrElse CLng(length) > PairCount(limit) Then
                Throw New ArgumentException($"The condensed vector exceeds the supported range for {correction}.")
            End If
            For count = 2 To limit
                Dim pairs = PairCount(count)
                If pairs = length Then Return count
                If pairs > length Then Exit For
            Next
            Throw New ArgumentException("The condensed vector length must be n(n-1)/2 for an integer n.")
        End Function

        Private Function PairCount(count As Integer) As Long
            Return CLng(count) * (count - 1) \ 2
        End Function

        Public Function ExpandCondensed(values As Double(), correction As PcoaCorrection,
                                        Optional cancellation As CancellationToken = Nothing) As Double(,)
            If values Is Nothing Then Throw New ArgumentNullException(NameOf(values))
            Dim count = CondensedOrder(values.Length, correction)
            cancellation.ThrowIfCancellationRequested()
            Dim matrix(count - 1, count - 1) As Double
            Dim pair = 0
            For i = 0 To count - 2
                cancellation.ThrowIfCancellationRequested()
                For j = i + 1 To count - 1
                    Dim value = values(pair)
                    CheckDistance(value, i, j)
                    matrix(i, j) = value
                    matrix(j, i) = value
                    pair += 1
                Next
            Next
            Return matrix
        End Function

        Public Function FromObservations(observations As Double(,), metric As PcoaMetric, standardize As Boolean,
                                         minkowskiPower As Double, correction As PcoaCorrection,
                                         Optional cancellation As CancellationToken = Nothing) As Double(,)
            If observations Is Nothing Then Throw New ArgumentNullException(NameOf(observations))
            Dim count = observations.GetLength(0)
            Dim features = observations.GetLength(1)
            CheckSize(count, correction)
            If features < 1 OrElse features > MaximumFeatures Then
                Throw New ArgumentException($"PCoA supports 1 to {MaximumFeatures} raw features.")
            End If
            If Not [Enum].IsDefined(GetType(PcoaMetric), metric) Then Throw New ArgumentOutOfRangeException(NameOf(metric))
            If Not IsFinite(minkowskiPower) OrElse minkowskiPower < 1.0 Then Throw New ArgumentException("Minkowski p must be finite and at least 1.")
            If standardize AndAlso (metric = PcoaMetric.Binary OrElse metric = PcoaMetric.BrayCurtis) Then
                Throw New ArgumentException("Z-scores are unavailable for binary and Bray–Curtis distances.")
            End If

            For i = 0 To count - 1
                cancellation.ThrowIfCancellationRequested()
                For j = 0 To features - 1
                    Dim value = observations(i, j)
                    If Not IsFinite(value) OrElse (metric = PcoaMetric.BrayCurtis AndAlso value < 0.0) Then
                        Throw New ArgumentException($"Invalid feature value at object {i + 1}, feature {j + 1} for {metric}.")
                    End If
                Next
            Next
            Dim data = If(standardize, Standardized(observations, cancellation), observations)
            Dim matrix(count - 1, count - 1) As Double
            Dim differences(features - 1) As Double
            Dim power = If(metric = PcoaMetric.Manhattan, 1.0, If(metric = PcoaMetric.Euclidean, 2.0, minkowskiPower))
            For i = 0 To count - 2
                cancellation.ThrowIfCancellationRequested()
                For j = i + 1 To count - 1
                    Dim distance As Double
                    Select Case metric
                        Case PcoaMetric.Binary, PcoaMetric.Canberra, PcoaMetric.BrayCurtis
                            distance = RatioDistance(data, i, j, metric)
                        Case Else
                            Dim maximum = 0.0
                            For k = 0 To features - 1
                                differences(k) = Math.Abs(data(i, k) - data(j, k))
                                maximum = Math.Max(maximum, differences(k))
                            Next
                            distance = If(metric = PcoaMetric.Maximum, maximum, StableNorm(differences, maximum, power))
                    End Select
                    CheckDistance(distance, i, j)
                    matrix(i, j) = distance
                    matrix(j, i) = distance
                Next
            Next
            Return matrix
        End Function

        Private Function Standardized(data As Double(,), cancellation As CancellationToken) As Double(,)
            Dim n = data.GetLength(0)
            Dim result(n - 1, data.GetLength(1) - 1) As Double
            For j = 0 To data.GetLength(1) - 1
                cancellation.ThrowIfCancellationRequested()
                Dim scale = 0.0
                For i = 0 To n - 1
                    scale = Math.Max(scale, Math.Abs(data(i, j)))
                Next
                If scale = 0.0 Then Throw New ArgumentException($"Feature {j + 1} is constant and cannot be standardized.")
                Dim anchor = data(0, j)
                Dim mean = 0.0
                For i = 0 To n - 1
                    Dim difference = data(i, j) - anchor
                    Dim delta = If(IsFinite(difference), difference / scale, data(i, j) / scale - anchor / scale)
                    result(i, j) = delta
                    mean += delta / n
                Next
                Dim squares = 0.0
                For i = 0 To n - 1
                    result(i, j) -= mean
                    squares += result(i, j) * result(i, j)
                Next
                Dim deviation = Math.Sqrt(squares / (n - 1))
                If deviation = 0.0 Then Throw New ArgumentException($"Feature {j + 1} is constant or its spread cannot be resolved.")
                For i = 0 To n - 1
                    result(i, j) /= deviation
                Next
            Next
            Return result
        End Function

        Private Function RatioDistance(data As Double(,), i As Integer, j As Integer, metric As PcoaMetric) As Double
            Dim count = data.GetLength(1)
            Dim contributing = 0
            Dim numerator = 0.0
            Dim denominator = 0.0
            Dim pairScale = 0.0
            If metric = PcoaMetric.BrayCurtis Then
                For k = 0 To count - 1
                    pairScale = Math.Max(pairScale, Math.Max(data(i, k), data(j, k)))
                Next
                If pairScale = 0.0 Then Throw New ArgumentException($"Bray–Curtis has a zero denominator for objects {i + 1} and {j + 1}.")
            End If
            For k = 0 To count - 1
                Dim x = data(i, k)
                Dim y = data(j, k)
                If x = 0.0 AndAlso y = 0.0 Then Continue For
                contributing += 1
                Select Case metric
                    Case PcoaMetric.Binary
                        If (x = 0.0) <> (y = 0.0) Then numerator += 1.0
                    Case PcoaMetric.Canberra
                        Dim scale = Math.Max(Math.Abs(x), Math.Abs(y))
                        Dim difference = x - y
                        numerator += If(IsFinite(difference), Math.Abs(difference / scale), Math.Abs(x / scale - y / scale)) /
                            (Math.Abs(x / scale) + Math.Abs(y / scale))
                    Case PcoaMetric.BrayCurtis
                        numerator += Math.Abs(x - y) / pairScale
                        denominator += x / pairScale + y / pairScale
                End Select
            Next
            Select Case metric
                Case PcoaMetric.Binary
                    Return If(contributing = 0, 0.0, numerator / contributing)
                Case PcoaMetric.Canberra
                    If contributing = 0 Then Throw New ArgumentException($"Canberra has no contributing features for objects {i + 1} and {j + 1}.")
                    Return numerator * count / contributing
                Case Else
                    Return numerator / denominator
            End Select
        End Function

        Friend Function StableNorm(differences As Double(), maximum As Double, power As Double) As Double
            If maximum = 0.0 OrElse Not IsFinite(maximum) Then Return maximum
            Dim sum = 0.0
            For Each difference In differences
                sum += Math.Pow(difference / maximum, power)
            Next
            Return maximum * Math.Pow(sum, 1.0 / power)
        End Function

        Friend Sub CheckDistance(value As Double, i As Integer, j As Integer)
            If Not IsFinite(value) OrElse value < 0.0 Then
                Throw New ArgumentException($"Distance ({i + 1}, {j + 1}) must be finite, representable and nonnegative.")
            End If
        End Sub

        Friend Function IsFinite(value As Double) As Boolean
            Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
        End Function
    End Module
End Namespace
