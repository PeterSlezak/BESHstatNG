Option Explicit On
Option Strict On

Imports System
Imports System.Threading

Namespace Multivariate
    Public Module PcoaFit
        Private Const MachineEpsilon As Double = 2.2204460492503131E-16

        ''' <summary>Fits exact classical scaling to unsquared dissimilarities.
        ''' A missing dimension option keeps up to two axes, zero keeps all positive axes,
        ''' and an option strictly between zero and one targets cumulative positive inertia.
        ''' </summary>
        Public Function Fit(distances As Double(,), Optional dimensions As Double? = Nothing,
                            Optional correction As PcoaCorrection = PcoaCorrection.None,
                            Optional weights As Double() = Nothing,
                            Optional cancellation As CancellationToken = Nothing) As PcoaFitResult
            Return FitWithProgress(distances, dimensions, correction, weights, cancellation, Nothing)
        End Function

        Friend Enum FitStage
            OriginalSolved
            CailliezTrialSolved
        End Enum

        Friend Function FitWithProgress(distances As Double(,), dimensions As Double?, correction As PcoaCorrection,
                                        weights As Double(), cancellation As CancellationToken,
                                        progress As Action(Of FitStage)) As PcoaFitResult
            If distances Is Nothing OrElse distances.GetLength(0) <> distances.GetLength(1) Then
                Throw New ArgumentException("PCoA requires a square distance matrix.")
            End If
            Dim n = distances.GetLength(0)
            PcoaDistances.CheckSize(n, correction)
            Dim request = dimensions.GetValueOrDefault(Math.Min(2, n - 1))
            If Not PcoaDistances.IsFinite(request) OrElse request < 0.0 OrElse
                request > n - 1 OrElse (request >= 1.0 AndAlso request <> Math.Truncate(request)) Then
                Throw New ArgumentException($"Dimensions must be an integer from 1 to {n - 1}, all, or a fraction between zero and one.")
            End If

            cancellation.ThrowIfCancellationRequested()
            Dim distanceScale As Double
            Dim normalized As Boolean
            Dim original = PrepareDistances(distances, distanceScale, normalized, cancellation)
            Dim weightScale As Double
            Dim factors = WeightFactors(n, weights, weightScale)
            Dim probability = Probabilities(factors)
            Dim originalGram = Center(original, probability, True, cancellation)
            Dim originalWeighted = Weight(originalGram, factors)
            Dim originalBasis = Solve(originalWeighted, cancellation)
            progress?.Invoke(FitStage.OriginalSolved)
            cancellation.ThrowIfCancellationRequested()
            Dim originalSpectrum = New PcoaSpectrum(originalBasis.Values, originalBasis.Tolerance, distanceScale, weightScale)
            If originalSpectrum.PositiveCount = 0 Then Throw New ArithmeticException("PCoA has no resolved positive axis.")

            Dim constant = 0.0
            Dim effective = original
            Dim effectiveGram = originalGram
            Dim effectiveWeighted = originalWeighted
            Dim basis = originalBasis
            If correction <> PcoaCorrection.None Then
                constant = CorrectionConstant(original, correction, cancellation, progress)
                If constant > 0.0 Then
                    effective = Corrected(original, correction, constant)
                    effectiveGram = Center(effective, probability, True, cancellation)
                    effectiveWeighted = Weight(effectiveGram, factors)
                    basis = Solve(effectiveWeighted, cancellation)
                End If
            End If
            Dim spectrum = New PcoaSpectrum(basis.Values, basis.Tolerance, distanceScale, weightScale)
            If spectrum.PositiveCount = 0 Then Throw New ArithmeticException("PCoA has no resolved positive axis after correction.")
            If correction <> PcoaCorrection.None AndAlso spectrum.NegativeCount > 0 Then
                Throw New ArithmeticException("A material negative eigenvalue remains after the requested correction.")
            End If

            Dim requested = SelectDimensions(request, spectrum)
            Dim retained = Math.Min(requested, spectrum.PositiveCount)
            Dim coordinates = BuildCoordinates(basis, factors, cancellation)
            VerifyGeometry(effectiveGram, coordinates, spectrum, factors, cancellation)
            For axis = 0 To n - 1
                originalSpectrum.Eigenvalue(axis)
                spectrum.Eigenvalue(axis)
            Next
            Dim inertia = originalSpectrum.PositiveInertia + originalSpectrum.NegativeInertia
            If Not PcoaDistances.IsFinite(inertia) Then Throw New ArithmeticException("Total original inertia exceeds the representable scale.")
            inertia = spectrum.PositiveInertia + spectrum.NegativeInertia
            If Not PcoaDistances.IsFinite(inertia) Then Throw New ArithmeticException("Total effective inertia exceeds the representable scale.")
            Return New PcoaFitResult(original, effective, effectiveGram, effectiveWeighted, coordinates, distanceScale, weightScale,
                                     originalSpectrum, spectrum, correction, constant, normalized, request, requested, retained)
        End Function

        Private Function PrepareDistances(input As Double(,), ByRef scale As Double, ByRef normalized As Boolean,
                                          cancellation As CancellationToken) As Double(,)
            Dim n = input.GetLength(0)
            For i = 0 To n - 1
                cancellation.ThrowIfCancellationRequested()
                For j = 0 To n - 1
                    PcoaDistances.CheckDistance(input(i, j), i, j)
                    If i <> j Then scale = Math.Max(scale, input(i, j))
                Next
            Next
            If scale = 0.0 Then Throw New ArgumentException("All dissimilarities are zero. PCoA requires a positive distance.")
            Dim result(n - 1, n - 1) As Double
            For i = 0 To n - 1
                If input(i, i) / scale > PcoaDistances.MatrixRelativeTolerance Then
                    Throw New ArgumentException($"Distance diagonal ({i + 1}, {i + 1}) must be zero.")
                End If
                normalized = normalized OrElse input(i, i) <> 0.0
                For j = i + 1 To n - 1
                    If Math.Abs(input(i, j) - input(j, i)) / scale > PcoaDistances.MatrixRelativeTolerance Then
                        Throw New ArgumentException($"Distances ({i + 1}, {j + 1}) and ({j + 1}, {i + 1}) disagree.")
                    End If
                    normalized = normalized OrElse input(i, j) <> input(j, i)
                    Dim low = Math.Min(input(i, j), input(j, i))
                    Dim high = Math.Max(input(i, j), input(j, i))
                    Dim value = low / scale + ((high - low) / scale) / 2.0
                    If value = 0.0 AndAlso high > 0.0 Then
                        Throw New ArithmeticException("The smallest dissimilarity cannot be resolved at the input scale.")
                    End If
                    result(i, j) = value
                    result(j, i) = value
                Next
            Next
            Return result
        End Function

        Private Function WeightFactors(n As Integer, weights As Double(), ByRef scale As Double) As Double()
            Dim result(n - 1) As Double
            If weights IsNot Nothing AndAlso weights.Length <> n Then Throw New ArgumentException("Supply one weight per object.")
            For i = 0 To n - 1
                Dim value = If(weights Is Nothing, 1.0, weights(i))
                If Not PcoaDistances.IsFinite(value) OrElse value <= 0.0 Then
                    Throw New ArgumentException($"Weight for object {i + 1} must be finite and strictly positive.")
                End If
                scale = Math.Max(scale, value)
                result(i) = Math.Sqrt(value)
            Next
            Dim root = Math.Sqrt(scale)
            For i = 0 To n - 1
                result(i) /= root
            Next
            Return result
        End Function

        Private Function Probabilities(factors As Double()) As Double()
            Dim result(factors.Length - 1) As Double
            Dim total = 0.0
            For i = 0 To factors.Length - 1
                result(i) = factors(i) * factors(i)
                total += result(i)
            Next
            For i = 0 To factors.Length - 1
                result(i) /= total
            Next
            Return result
        End Function

        Private Function Center(distances As Double(,), probability As Double(), square As Boolean,
                                cancellation As CancellationToken) As Double(,)
            Dim n = probability.Length
            Dim means(n - 1) As Double
            Dim grand = 0.0
            For i = 0 To n - 1
                cancellation.ThrowIfCancellationRequested()
                For j = 0 To n - 1
                    Dim distance = distances(i, j)
                    means(i) += probability(j) * If(square, distance * distance, distance)
                Next
                grand += probability(i) * means(i)
            Next
            Dim result(n - 1, n - 1) As Double
            For i = 0 To n - 1
                For j = i To n - 1
                    Dim distance = distances(i, j)
                    Dim value = -0.5 * (If(square, distance * distance, distance) - means(i) - means(j) + grand)
                    result(i, j) = value
                    result(j, i) = value
                Next
            Next
            Return result
        End Function

        Private Function Weight(gram As Double(,), factors As Double()) As Double(,)
            Dim n = factors.Length
            Dim result(n - 1, n - 1) As Double
            For i = 0 To n - 1
                For j = i To n - 1
                    Dim value = gram(i, j) * factors(i) * factors(j)
                    result(i, j) = value
                    result(j, i) = value
                Next
            Next
            Return result
        End Function

        Private NotInheritable Class Eigensystem
            Friend ReadOnly Values As Double()
            Friend ReadOnly Vectors As Double(,)
            Friend ReadOnly Tolerance As Double

            Friend Sub New(values As Double(), vectors As Double(,), tolerance As Double)
                Me.Values = values
                Me.Vectors = vectors
                Me.Tolerance = tolerance
            End Sub
        End Class

        Private Function Solve(matrix As Double(,), cancellation As CancellationToken) As Eigensystem
            Dim scale = 0.0
            For Each value In matrix
                scale = Math.Max(scale, Math.Abs(value))
            Next
            Dim n = matrix.GetLength(0)
            Dim scaled(n - 1, n - 1) As Double
            If scale > 0.0 Then
                For i = 0 To n - 1
                    For j = i To n - 1
                        scaled(i, j) = matrix(i, j) / scale
                        scaled(j, i) = scaled(i, j)
                    Next
                Next
            End If
            Dim residual As Double
            Dim eig As Tuple(Of Double(), Double(,))
            Try
                eig = JointCovarianceGls.SignedEigen(scaled, residual, cancellation)
            Catch ex As ArithmeticException
                Throw New ArithmeticException("The PCoA signed symmetric eigensolve did not resolve. Check the distance and weight scales.", ex)
            End Try
            Dim spectralScale = Math.Max(Math.Abs(eig.Item1(0)), Math.Abs(eig.Item1(n - 1)))
            Dim tolerance = Math.Max(2.0 * Math.Sqrt(n) * residual, 64.0 * n * MachineEpsilon * spectralScale) * scale
            For i = 0 To n - 1
                eig.Item1(i) *= scale
            Next
            Return New Eigensystem(eig.Item1, eig.Item2, tolerance)
        End Function

        Private Function CorrectionConstant(distances As Double(,), correction As PcoaCorrection,
                                            cancellation As CancellationToken, progress As Action(Of FitStage)) As Double
            Dim n = distances.GetLength(0)
            Dim uniform(n - 1) As Double
            For i = 0 To n - 1
                uniform(i) = 1.0 / n
            Next
            Dim squared = Center(distances, uniform, True, cancellation)
            Dim unweighted = Solve(squared, cancellation)
            Dim smallest = unweighted.Values(n - 1)
            If smallest >= -unweighted.Tolerance Then Return 0.0
            If correction = PcoaCorrection.Lingoes Then Return -smallest

            ' On the centered subspace, B(c) = B(0) + c[-J D J] + c^2 I/2.
            ' Feasibility is monotone: once D+c is Euclidean, its unsquared
            ' Euclidean distances are conditionally negative definite and every
            ' further nonnegative shift preserves positive semidefiniteness.
            Dim linear = Center(distances, uniform, False, cancellation)
            Dim basis = Helmert(n)
            Dim intercept = Restrict(squared, basis)
            Dim slope = Restrict(linear, basis)
            Dim lower = 0.0
            Dim upper = CDbl(2 * n)
            Dim top = CailliezSpectrum(intercept, slope, upper, cancellation)
            If top.Values(n - 2) <= top.Tolerance Then Throw New ArithmeticException("Cailliez could not bound the correction.")
            For iteration = 1 To 64
                cancellation.ThrowIfCancellationRequested()
                Dim middle = lower + (upper - lower) / 2.0
                If middle = lower OrElse middle = upper Then Exit For
                Dim trial = CailliezSpectrum(intercept, slope, middle, cancellation)
                progress?.Invoke(FitStage.CailliezTrialSolved)
                cancellation.ThrowIfCancellationRequested()
                If trial.Values(n - 2) < 0.0 Then
                    lower = middle
                Else
                    upper = middle
                End If
            Next
            Dim guard = 1.0E-10 * Math.Max(1.0, upper)
            Dim below = CailliezSpectrum(intercept, slope, Math.Max(0.0, upper - guard), cancellation)
            Dim above = CailliezSpectrum(intercept, slope, upper + guard, cancellation)
            If below.Values(n - 2) >= -below.Tolerance OrElse above.Values(n - 2) <= above.Tolerance Then
                Throw New ArithmeticException("Cailliez could not certify minimality within the distance-scale tolerance.")
            End If
            Return upper
        End Function

        Private Function Helmert(n As Integer) As Double(,)
            Dim result(n - 1, n - 2) As Double
            For axis = 0 To n - 2
                Dim leading = axis + 1
                Dim scale = 1.0 / Math.Sqrt(CDbl(leading) * (leading + 1))
                For row = 0 To leading - 1
                    result(row, axis) = scale
                Next
                result(leading, axis) = -leading * scale
            Next
            Return result
        End Function

        Private Function Restrict(matrix As Double(,), basis As Double(,)) As Double(,)
            Dim n = matrix.GetLength(0)
            Dim product(n - 1, n - 2) As Double
            Dim result(n - 2, n - 2) As Double
            For i = 0 To n - 1
                For j = 0 To n - 2
                    For k = 0 To n - 1
                        product(i, j) += matrix(i, k) * basis(k, j)
                    Next
                Next
            Next
            For i = 0 To n - 2
                For j = i To n - 2
                    For k = 0 To n - 1
                        result(i, j) += basis(k, i) * product(k, j)
                    Next
                    result(j, i) = result(i, j)
                Next
            Next
            Return result
        End Function

        Private Function CailliezSpectrum(intercept As Double(,), slope As Double(,), constant As Double,
                                         cancellation As CancellationToken) As Eigensystem
            Dim n = intercept.GetLength(0)
            Dim test(n - 1, n - 1) As Double
            For i = 0 To n - 1
                For j = i To n - 1
                    Dim entry = intercept(i, j) + constant * (2.0 * slope(i, j) + If(i = j, constant / 2.0, 0.0))
                    test(i, j) = entry
                    test(j, i) = entry
                Next
            Next
            Return Solve(test, cancellation)
        End Function

        Private Function Corrected(original As Double(,), correction As PcoaCorrection, constant As Double) As Double(,)
            Dim n = original.GetLength(0)
            Dim result(n - 1, n - 1) As Double
            For i = 0 To n - 2
                For j = i + 1 To n - 1
                    Dim value = original(i, j)
                    Dim correctedDistance = If(correction = PcoaCorrection.Lingoes,
                                               Math.Sqrt(value * value + 2.0 * constant), value + constant)
                    result(i, j) = correctedDistance
                    result(j, i) = correctedDistance
                Next
            Next
            Return result
        End Function

        Private Function SelectDimensions(optionValue As Double, spectrum As PcoaSpectrum) As Integer
            If optionValue = 0.0 Then Return spectrum.PositiveCount
            If optionValue >= 1.0 Then Return CInt(optionValue)
            Dim target = optionValue * spectrum.PositiveMass
            Dim retained = 0.0
            For axis = 0 To spectrum.PositiveCount - 1
                retained += spectrum.Root(axis)
                If retained >= target Then Return axis + 1
            Next
            Return spectrum.PositiveCount
        End Function

        Private Function BuildCoordinates(basis As Eigensystem, factors As Double(),
                                     cancellation As CancellationToken) As Double(,)
            Dim n = factors.Length
            Dim result(n - 1, n - 1) As Double
            For axis = 0 To n - 1
                cancellation.ThrowIfCancellationRequested()
                If Math.Abs(basis.Values(axis)) <= basis.Tolerance Then Continue For
                Dim root = Math.Sqrt(Math.Abs(basis.Values(axis)))
                Dim pivot = 0
                For i = 0 To n - 1
                    result(i, axis) = basis.Vectors(i, axis) * root / factors(i)
                    If Not PcoaDistances.IsFinite(result(i, axis)) Then
                        Throw New ArithmeticException("The case-weight scale does not resolve a finite object coordinate.")
                    End If
                    If Math.Abs(result(i, axis)) > Math.Abs(result(pivot, axis)) Then pivot = i
                Next
                If result(pivot, axis) >= 0.0 Then Continue For
                For i = 0 To n - 1
                    result(i, axis) = -result(i, axis)
                Next
            Next
            Return result
        End Function

        Friend Sub VerifyGeometry(gram As Double(,), scores As Double(,), spectrum As PcoaSpectrum,
                                  factors As Double(), cancellation As CancellationToken)
            Dim n = spectrum.Count
            Dim scale = 0.0
            Dim totalWeight = 0.0
            For Each entry In gram
                scale = Math.Max(scale, Math.Abs(entry))
            Next
            For Each factor In factors
                totalWeight += factor * factor
            Next
            Dim weightNorm = Math.Sqrt(totalWeight)
            Dim radius = Math.Max(Math.Abs(spectrum.Root(0)), Math.Abs(spectrum.Root(n - 1)))
            Dim roundoff = 64.0 * n * MachineEpsilon
            Dim spectralError = spectrum.Tolerance / radius
            Dim reconstructionBound = Math.Max(2.0 * roundoff, 4.0 * spectralError) * scale
            Dim orthogonalityBound = roundoff + 4.0 * spectralError
            Dim unitScores(n - 1, n - 1) As Double

            ' Normalizing each weighted score by sqrt(|lambda|) checks small axes
            ' on their own scale and avoids forming squares of unweighted scores.
            For axis = 0 To n - 1
                cancellation.ThrowIfCancellationRequested()
                Dim root = Math.Abs(spectrum.Root(axis))
                If spectrum.Kind(axis) = PcoaAxisKind.Zero Then Continue For
                Dim axisNorm = Math.Sqrt(root)
                Dim centroid = 0.0
                For i = 0 To n - 1
                    Dim value = (scores(i, axis) * factors(i)) / axisNorm
                    If Not PcoaDistances.IsFinite(value) Then
                        Throw New ArithmeticException("PCoA coordinates cannot be resolved at the supplied weight scale.")
                    End If
                    unitScores(i, axis) = value
                    centroid += (factors(i) / weightNorm) * value
                Next
                ' The residual of S against its known centering null vector
                ' permits proportionally more leakage as the root nears zero.
                If Math.Abs(centroid) > roundoff + spectrum.Tolerance / root Then
                    Throw New ArithmeticException("PCoA coordinates failed the weighted-centering check.")
                End If
                For other = 0 To axis
                    If spectrum.Kind(other) = PcoaAxisKind.Zero Then Continue For
                    Dim dot = 0.0
                    For i = 0 To n - 1
                        dot += unitScores(i, axis) * unitScores(i, other)
                    Next
                    If Not PcoaDistances.IsFinite(dot) OrElse
                        Math.Abs(dot - If(axis = other, 1.0, 0.0)) > orthogonalityBound Then
                        Throw New ArithmeticException("PCoA coordinates failed weighted orthogonality. Check the distance and case-weight scales.")
                    End If
                Next
            Next

            For i = 0 To n - 1
                cancellation.ThrowIfCancellationRequested()
                For j = i To n - 1
                    Dim reconstructed = 0.0
                    For axis = 0 To spectrum.PositiveCount - 1
                        reconstructed += scores(i, axis) * scores(j, axis)
                    Next
                    For axis = n - spectrum.NegativeCount To n - 1
                        reconstructed -= scores(i, axis) * scores(j, axis)
                    Next
                    If Not PcoaDistances.IsFinite(reconstructed) OrElse Math.Abs(reconstructed - gram(i, j)) > reconstructionBound Then
                        Throw New ArithmeticException("PCoA cannot resolve the signed Gram reconstruction at the supplied weight scale.")
                    End If
                Next
            Next
        End Sub
    End Module
End Namespace
