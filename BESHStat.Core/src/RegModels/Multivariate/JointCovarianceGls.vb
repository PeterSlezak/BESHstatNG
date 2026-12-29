Option Explicit On
Option Strict On

Imports System
Imports System.Threading
Imports BESHStatNG.Core.Matrix

Namespace Multivariate
    ''' <summary>Normal-theory joint covariance GLS. No runtime reference-package dependency.</summary>
    Public Module JointCovarianceGls
        Friend Const MinimumSelectedGap As Double = 1.0E-8
        Friend Const FreeCurvatureAllowance As Double = 1.0E-5
        Friend Const RelativeUniquenessFloor As Double = 1.0E-8
        Friend Function SupportsVariableCount(count As Integer) As Boolean
            Return count >= 2 AndAlso count <= 64
        End Function

        Friend Function NominalDegreesOfFreedom(n As Integer, q As Integer) As Integer
            Return n * (n + 1) \ 2 - (n * q + n - q * (q - 1) \ 2)
        End Function

        Public Class FitResult
            Public Loadings(,) As Double
            Public Uniquenesses() As Double
            Public Objective As Double
            Public ProjectedGradient As Double
            Public MinimumFreeCurvature As Double
            Public Iterations As Integer
            Public Converged As Boolean
            Public Termination As String
            Public EigenGap As Double
            Public MaximumIterationsPerStart As Integer
            Public StartsAttempted As Integer
            Public RequestedTolerance As Double
            Public EffectiveTolerance As Double
            Public NominalModelDegreesOfFreedom As Integer
            Public Identification As String
            Friend SampleConditionEstimate As Double
        End Class

        ''' <summary>Detached immutable scalar diagnostics for report consumers.</summary>
        Public NotInheritable Class FitDiagnostics
            Public ReadOnly Property Objective As Double
            Public ReadOnly Property ProjectedGradient As Double
            Public ReadOnly Property MinimumFreeCurvature As Double
            Friend ReadOnly Property EigenGap As Double
            Friend ReadOnly Property SampleConditionEstimate As Double
            Public ReadOnly Property Termination As String
            Public ReadOnly Property MaximumIterationsPerStart As Integer
            Public ReadOnly Property StartsAttempted As Integer
            Public ReadOnly Property RequestedTolerance As Double
            Public ReadOnly Property EffectiveTolerance As Double
            Public ReadOnly Property NominalModelDegreesOfFreedom As Integer
            Public ReadOnly Property Identification As String
            Public Sub New(source As FitResult)
                If source Is Nothing Then Throw New ArgumentNullException(NameOf(source))
                Objective = source.Objective
                ProjectedGradient = source.ProjectedGradient
                MinimumFreeCurvature = source.MinimumFreeCurvature
                EigenGap = source.EigenGap
                SampleConditionEstimate = source.SampleConditionEstimate
                Termination = source.Termination
                MaximumIterationsPerStart = source.MaximumIterationsPerStart
                StartsAttempted = source.StartsAttempted
                RequestedTolerance = source.RequestedTolerance
                EffectiveTolerance = source.EffectiveTolerance
                NominalModelDegreesOfFreedom = source.NominalModelDegreesOfFreedom
                Identification = source.Identification
            End Sub
        End Class

        Private Class Evaluation
            Public Value As Double
            Public Gradient() As Double
            Public Loadings(,) As Double
            Public Gap As Double
            Public Eigenvalues() As Double
            Public Eigenvectors(,) As Double
        End Class

        ' The inherited EigenJk routine returns singular values. The GLS profile
        ' and curvature require SIGNED symmetric eigenvalues, including negatives.
        Private Function SignedEigen(a(,) As Double) As Tuple(Of Double(), Double(,))
            Dim unusedResidual As Double
            Return SignedEigen(a, unusedResidual, CancellationToken.None)
        End Function

        Friend Function SignedEigen(a(,) As Double, ByRef maximumResidual As Double,
                                    cancellation As CancellationToken) As Tuple(Of Double(), Double(,))
            cancellation.ThrowIfCancellationRequested()
            Dim n As Integer = a.GetLength(0)
            Dim b(,) As Double = DirectCast(a.Clone(), Double(,)), vectors(n - 1, n - 1) As Double
            Dim norm As Double = 0.0
            For i As Integer = 0 To n - 1
                vectors(i, i) = 1.0
                For j As Integer = 0 To n - 1
                    If Not Finite(b(i, j)) Then Throw New ArithmeticException("GLS unavailable: non-finite signed spectral input.")
                    norm = Math.Max(norm, Math.Abs(b(i, j)))
                Next
            Next
            Dim done As Boolean = False
            For sweep As Integer = 1 To 100
                cancellation.ThrowIfCancellationRequested()
                Dim maximum As Double = 0.0
                For p As Integer = 0 To n - 2
                    For q As Integer = p + 1 To n - 1
                        Dim off As Double = b(p, q)
                        maximum = Math.Max(maximum, Math.Abs(off))
                        If Math.Abs(off) <= 2.0E-15 * Math.Max(1.0, norm) Then Continue For
                        Dim tau As Double = (b(q, q) - b(p, p)) / (2.0 * off)
                        Dim tangent As Double
                        If Math.Abs(tau) > 1.0E150 Then
                            tangent = 0.5 / tau
                        Else
                            tangent = If(tau >= 0.0, 1.0, -1.0) / (Math.Abs(tau) + Math.Sqrt(1.0 + tau * tau))
                        End If
                        Dim cosine As Double = 1.0 / Math.Sqrt(1.0 + tangent * tangent), sine As Double = tangent * cosine
                        b(p, p) -= tangent * off : b(q, q) += tangent * off
                        b(p, q) = 0.0 : b(q, p) = 0.0
                        For k As Integer = 0 To n - 1
                            If k <> p AndAlso k <> q Then
                                Dim u As Double = b(k, p), v As Double = b(k, q)
                                b(k, p) = cosine * u - sine * v : b(p, k) = b(k, p)
                                b(k, q) = sine * u + cosine * v : b(q, k) = b(k, q)
                            End If
                            Dim up As Double = vectors(k, p), uq As Double = vectors(k, q)
                            vectors(k, p) = cosine * up - sine * uq
                            vectors(k, q) = sine * up + cosine * uq
                        Next
                    Next
                Next
                If maximum <= 2.0E-14 * Math.Max(1.0, norm) Then
                    done = True : Exit For
                End If
            Next
            If Not done Then Throw New ArithmeticException("GLS signed symmetric eigensolver did not converge.")
            Dim values(n - 1) As Double
            For i As Integer = 0 To n - 1
                values(i) = b(i, i)
            Next
            Dim sorted = MultivariateShared.SortEigenpairsDescending(values, vectors)
            Dim residual As Double = 0.0, orthogonality As Double = 0.0
            For i As Integer = 0 To n - 1
                cancellation.ThrowIfCancellationRequested()
                For j As Integer = 0 To n - 1
                    Dim av As Double = 0.0, dot As Double = 0.0
                    For k As Integer = 0 To n - 1
                        av += a(i, k) * sorted.Item2(k, j)
                        dot += sorted.Item2(k, i) * sorted.Item2(k, j)
                    Next
                    residual = Math.Max(residual, Math.Abs(av - sorted.Item2(i, j) * sorted.Item1(j)))
                    orthogonality = Math.Max(orthogonality, Math.Abs(dot - If(i = j, 1.0, 0.0)))
                Next
            Next
            If residual > 1.0E-10 * Math.Max(1.0, norm) OrElse orthogonality > 1.0E-10 Then Throw New ArithmeticException("GLS eigensystem residual or orthogonality check failed.")
            maximumResidual = residual
            Return Tuple.Create(sorted.Item1, sorted.Item2)
        End Function

        Private Function Finite(x As Double) As Boolean
            Return Not Double.IsNaN(x) AndAlso Not Double.IsInfinity(x)
        End Function

        ''' <summary>
        ''' Fits 0.5 ||C^-1 (S - L L' - diag(psi)) C^-T||_F^2, S=C C'.
        ''' Uniquenesses are at least 1e-8 times the corresponding sample variance;
        ''' there is no artificial upper bound. Four deterministic starts, each bounded
        ''' by maxIterations, are compared. Convergence requires projected stationarity,
        ''' a separated active spectral subspace and nonnegative tested free curvature.
        ''' This is a local numerical certificate, not global optimum certification.
        ''' </summary>
        Public Function Fit(s(,) As Double, q As Integer, startPsi() As Double,
                            maxIterations As Integer, epsilon As Double) As FitResult
            Return Fit(s, q, startPsi, maxIterations, epsilon, CancellationToken.None)
        End Function

        Friend Function Fit(s(,) As Double, q As Integer, startPsi() As Double,
                            maxIterations As Integer, epsilon As Double, cancellation As CancellationToken) As FitResult
            cancellation.ThrowIfCancellationRequested()
            If s Is Nothing OrElse s.GetLength(0) <> s.GetLength(1) Then Throw New ArgumentException("GLS requires a square matrix.")
            Dim n As Integer = s.GetLength(0)
            If Not SupportsVariableCount(n) OrElse q < 1 OrElse q >= n Then Throw New ArgumentException("GLS supports 2..64 variables and 1..p-1 factors.")
            Dim nominalDf = NominalDegreesOfFreedom(n, q)
            If nominalDf < 0 Then Throw New ArgumentException("GLS unavailable: nominal common-factor parameter count exceeds covariance statistics after removing orthogonal rotation freedom.")
            If maxIterations < 1 OrElse maxIterations > Integer.MaxValue \ 4 OrElse Not Finite(epsilon) OrElse epsilon <= 0.0 Then Throw New ArgumentException("Invalid GLS iteration or tolerance request; four-start total iteration count must be representable.")
            If startPsi IsNot Nothing Then
                If startPsi.Length <> n Then Throw New ArgumentException("GLS starting uniqueness length must match the sample matrix.")
                For Each value As Double In startPsi
                    If Not Finite(value) OrElse value < 0.0 Then Throw New ArgumentException("GLS starting uniqueness must be finite and nonnegative; zero is projected to the positive numerical bound.")
                Next
            End If
            Dim scale(n - 1) As Double, standardDeviation(n - 1) As Double
            For i As Integer = 0 To n - 1
                If Not Finite(s(i, i)) OrElse s(i, i) <= 0.0 Then Throw New ArgumentException("GLS requires positive finite sample variances.")
                scale(i) = s(i, i)
                standardDeviation(i) = Math.Sqrt(scale(i))
            Next
            For i As Integer = 0 To n - 1
                For j As Integer = 0 To n - 1
                    If Not Finite(s(i, j)) Then Throw New ArgumentException("GLS requires a finite symmetric matrix.")
                    ' Divide by square roots sequentially: multiplying variances
                    ' before square-rooting overflows for ordinary rescaled SPD input.
                    Dim forward As Double = s(i, j) / standardDeviation(i) / standardDeviation(j)
                    Dim reverse As Double = s(j, i) / standardDeviation(i) / standardDeviation(j)
                    If Not Finite(forward) OrElse Not Finite(reverse) OrElse Math.Abs(forward - reverse) > 1.0E-12 Then Throw New ArgumentException("GLS requires a finite symmetric matrix on its variance-normalized scale.")
                Next
            Next
            Dim fault As Integer = 0
            Dim c(,) As Double = MatrixFactorizationCore.Cholesky(s, fault, False)
            If fault <> 0 Then Throw New ArgumentException("GLS requires a positive definite sample matrix.")
            ' Forward solves form the whitening operator; no inverse of S is used in fitting.
            Dim w(n - 1, n - 1) As Double
            For col As Integer = 0 To n - 1
                For i As Integer = 0 To n - 1
                    Dim v As Double = If(i = col, 1.0, 0.0)
                    For j As Integer = 0 To i - 1
                        v -= c(i, j) * w(j, col)
                    Next
                    w(i, col) = v / c(i, i)
                Next
            Next
            Dim sinv(,) As Double = MatrixArithmeticCore.Multiply(MatrixArithmeticCore.Transpose(w), w)
            Dim normS As Double = 0.0, normInv As Double = 0.0
            For i As Integer = 0 To n - 1
                Dim a As Double = 0.0, b As Double = 0.0
                For j As Integer = 0 To n - 1
                    a += Math.Abs(s(i, j)) : b += Math.Abs(sinv(i, j))
                Next
                normS = Math.Max(normS, a) : normInv = Math.Max(normInv, b)
            Next
            If Not Finite(normS) OrElse Not Finite(normInv) Then Throw New ArithmeticException("GLS unavailable: condition diagnostic is outside the representable binary64 range.")
            If Not Finite(normS * normInv) OrElse normS * normInv > 1.0E12 Then Throw New ArgumentException("GLS unavailable: sample matrix infinity-norm condition exceeds 1e12.")
            Dim best As FitResult = Nothing
            Dim totalIterations As Integer = 0
            For restart As Integer = 0 To 3
                cancellation.ThrowIfCancellationRequested()
                Dim x(n - 1) As Double
                For i As Integer = 0 To n - 1
                    x(i) = If(restart = 0 AndAlso startPsi IsNot Nothing AndAlso startPsi.Length = n, startPsi(i) / scale(i), 0.2 + 0.3 * Math.Max(0, restart - 1))
                    x(i) = Math.Max(RelativeUniquenessFloor, x(i))
                    If Not Finite(x(i)) Then Throw New ArgumentException("GLS starting uniqueness must be finite.")
                Next
                Dim candidate As FitResult = Optimize(x, scale, c, w, q, maxIterations, Math.Min(epsilon, 1.0E-7), cancellation)
                totalIterations += candidate.Iterations
                If best Is Nothing OrElse candidate.Objective < best.Objective - 1.0E-13 OrElse
                    (Math.Abs(candidate.Objective - best.Objective) <= 1.0E-13 AndAlso candidate.Converged AndAlso Not best.Converged) Then best = candidate
            Next
            best.Iterations = totalIterations
            best.MaximumIterationsPerStart = maxIterations
            best.StartsAttempted = 4
            best.RequestedTolerance = epsilon
            best.EffectiveTolerance = Math.Min(epsilon, 1.0E-7)
            best.NominalModelDegreesOfFreedom = nominalDf
            best.SampleConditionEstimate = normS * normInv
            best.Identification = "Orthogonal rotation/sign indeterminate; nominal parameter-count check only. No pointwise or global identifiability certification."
            Return best
        End Function

        ' For fixed psi, B=I-W diag(psi) W'. The best PSD rank-q approximation
        ' is its q largest positive eigenpairs. L=C Q sqrt(D+). This is the
        ' Eckart-Young spectral projection; the envelope gradient is -diag(W' R W).
        Private Function Evaluate(x() As Double, scale() As Double, c(,) As Double, w(,) As Double, q As Integer) As Evaluation
            Dim n As Integer = x.Length
            Dim b(n - 1, n - 1) As Double
            For i As Integer = 0 To n - 1
                For j As Integer = 0 To n - 1
                    Dim v As Double = If(i = j, 1.0, 0.0)
                    For k As Integer = 0 To n - 1
                        v -= w(i, k) * x(k) * scale(k) * w(j, k)
                    Next
                    b(i, j) = v
                Next
            Next
            Dim sorted = SignedEigen(b)
            Dim a(n - 1, q - 1) As Double
            For k As Integer = 0 To q - 1
                Dim root As Double = Math.Sqrt(Math.Max(0.0, sorted.Item1(k)))
                For i As Integer = 0 To n - 1
                    a(i, k) = sorted.Item2(i, k) * root
                Next
            Next
            Dim r(,) As Double = MatrixArithmeticCore.Subtract(b, MatrixArithmeticCore.Multiply(a, MatrixArithmeticCore.Transpose(a)))
            Dim f As Double = 0.0
            For Each v As Double In r
                f += 0.5 * v * v
            Next
            Dim rw(,) As Double = MatrixArithmeticCore.Multiply(r, w)
            Dim g(n - 1) As Double
            For k As Integer = 0 To n - 1
                For i As Integer = 0 To n - 1
                    g(k) -= scale(k) * w(i, k) * rw(i, k)
                Next
                If Not Finite(g(k)) Then Throw New ArithmeticException("GLS unavailable: non-finite profile gradient.")
            Next
            If Not Finite(f) Then Throw New ArithmeticException("GLS unavailable: non-finite profile objective.")
            Dim retained As Double = sorted.Item1(q - 1)
            Dim gap As Double
            If retained > 0.0 Then
                ' A positive cutoff must be separated from both zero and the
                ' excluded spectrum, even when its magnitude is tiny.
                gap = Math.Min(retained, retained - Math.Max(0.0, sorted.Item1(q)))
            Else
                ' The rank cap is inactive. The positive-part spectral map is
                ' smooth only away from every eigenvalue crossing zero.
                gap = Double.PositiveInfinity
                For Each root As Double In sorted.Item1
                    gap = Math.Min(gap, Math.Abs(root))
                Next
            End If
            Return New Evaluation With {.Value = f, .Gradient = g, .Loadings = MatrixArithmeticCore.Multiply(c, a), .Gap = gap, .Eigenvalues = sorted.Item1, .Eigenvectors = sorted.Item2}
        End Function

        Private Function ProjectedNorm(x() As Double, g() As Double) As Double
            Dim v As Double = 0.0
            For i As Integer = 0 To x.Length - 1
                v = Math.Max(v, Math.Abs(x(i) - Math.Max(RelativeUniquenessFloor, x(i) - g(i))))
            Next
            Return v
        End Function

        Private Function FreeCurvature(x() As Double, scale() As Double, c(,) As Double, w(,) As Double, q As Integer) As Double
            Dim evaluation As Evaluation = Evaluate(x, scale, c, w, q)
            If evaluation.Gap <= MinimumSelectedGap Then Return Double.NegativeInfinity
            Dim free As New System.Collections.Generic.List(Of Integer)
            For i As Integer = 0 To x.Length - 1
                ' Include weakly active bounds as well as interior coordinates.
                ' PSD on this full subspace is sufficient for its feasible cone.
                If x(i) > RelativeUniquenessFloor + 1.0E-12 OrElse Math.Abs(evaluation.Gradient(i)) <= 1.0E-7 Then free.Add(i)
            Next
            If free.Count = 0 Then Return 0.0
            Dim h(free.Count - 1, free.Count - 1) As Double
            Dim z(,) As Double = MatrixArithmeticCore.Multiply(MatrixArithmeticCore.Transpose(evaluation.Eigenvectors), w)
            ' Signed spectral derivative of R=B-P_q+(B). For eigenvalues d_i,
            ' dP[H]_ij=(a_i-a_j)/(d_i-d_j) H_ij in the eigenbasis,
            ' where a_i=d_i for a selected positive root and zero otherwise.
            For i As Integer = 0 To free.Count - 1
                For j As Integer = 0 To free.Count - 1
                    Dim k As Integer = free(i), l As Integer = free(j), value As Double = 0.0
                    For r As Integer = 0 To x.Length - 1
                        Dim selectedR As Boolean = r < q AndAlso evaluation.Eigenvalues(r) > 0.0
                        For t As Integer = 0 To x.Length - 1
                            Dim selectedT As Boolean = t < q AndAlso evaluation.Eigenvalues(t) > 0.0
                            Dim derivative As Double
                            If selectedR = selectedT Then
                                derivative = If(selectedR, 1.0, 0.0)
                            Else
                                Dim ar As Double = If(selectedR, evaluation.Eigenvalues(r), 0.0)
                                Dim at As Double = If(selectedT, evaluation.Eigenvalues(t), 0.0)
                                derivative = (ar - at) / (evaluation.Eigenvalues(r) - evaluation.Eigenvalues(t))
                            End If
                            value += (1.0 - derivative) * z(r, k) * z(t, k) * z(r, l) * z(t, l)
                        Next
                    Next
                    h(i, j) = scale(k) * scale(l) * value
                Next
            Next
            For i As Integer = 0 To free.Count - 1
                For j As Integer = 0 To i - 1
                    Dim v As Double = 0.5 * (h(i, j) + h(j, i))
                    h(i, j) = v : h(j, i) = v
                Next
            Next
            Dim eig = SignedEigen(h)
            Dim minimum As Double = Double.PositiveInfinity
            For Each v As Double In eig.Item1
                minimum = Math.Min(minimum, v)
            Next
            Return minimum
        End Function

        Private Function Optimize(x() As Double, scale() As Double, c(,) As Double, w(,) As Double,
                                  q As Integer, cap As Integer, tolerance As Double, cancellation As CancellationToken) As FitResult
            Dim n As Integer = x.Length
            Dim h(n - 1, n - 1) As Double
            For i As Integer = 0 To n - 1
                h(i, i) = 1.0
            Next
            Dim current As Evaluation = Evaluate(x, scale, c, w, q)
            Dim reason As String = "ITERATION_LIMIT", converged As Boolean = False, used As Integer = 0
            Dim curvature As Double = Double.NaN
            For iteration As Integer = 1 To cap
                cancellation.ThrowIfCancellationRequested()
                used = iteration
                If ProjectedNorm(x, current.Gradient) <= tolerance Then
                    If current.Gap <= MinimumSelectedGap Then
                        curvature = Double.NaN
                        reason = "UNRESOLVED_SPECTRAL_CROSSING"
                    Else
                        curvature = FreeCurvature(x, scale, c, w, q)
                        If Not Finite(curvature) Then
                            reason = "UNAVAILABLE_FREE_CURVATURE"
                        ElseIf curvature < -FreeCurvatureAllowance Then
                            reason = "NEGATIVE_FREE_CURVATURE"
                        Else
                            reason = "PROJECTED_STATIONARITY_AND_TESTED_CURVATURE" : converged = True
                        End If
                    End If
                    Exit For
                End If
                Dim direction(n - 1) As Double
                For i As Integer = 0 To n - 1
                    For j As Integer = 0 To n - 1
                        direction(i) -= h(i, j) * current.Gradient(j)
                    Next
                    If x(i) <= RelativeUniquenessFloor + 1.0E-12 AndAlso direction(i) < 0.0 Then direction(i) = 0.0
                Next
                Dim slope As Double = 0.0
                For i As Integer = 0 To n - 1
                    slope += direction(i) * current.Gradient(i)
                Next
                If slope >= -1.0E-16 Then
                    For i As Integer = 0 To n - 1
                        direction(i) = Math.Max(RelativeUniquenessFloor, x(i) - current.Gradient(i)) - x(i)
                    Next
                End If
                Dim accepted As Boolean = False, nextX() As Double = Nothing, nextEval As Evaluation = Nothing
                Dim alpha As Double = 1.0
                For backtrack As Integer = 1 To 40
                    cancellation.ThrowIfCancellationRequested()
                    ReDim nextX(n - 1)
                    Dim actualSlope As Double = 0.0
                    For i As Integer = 0 To n - 1
                        nextX(i) = Math.Max(RelativeUniquenessFloor, x(i) + alpha * direction(i))
                        actualSlope += current.Gradient(i) * (nextX(i) - x(i))
                    Next
                    nextEval = Evaluate(nextX, scale, c, w, q)
                    If Finite(nextEval.Value) AndAlso actualSlope < 0.0 AndAlso nextEval.Value <= current.Value + 1.0E-4 * actualSlope Then
                        accepted = True : Exit For
                    End If
                    alpha *= 0.5
                Next
                If Not accepted Then
                    reason = "FAILED_BACKTRACKING" : Exit For
                End If
                Dim displacement(n - 1) As Double, y(n - 1) As Double, hy(n - 1) As Double
                Dim ys As Double = 0.0, yhy As Double = 0.0
                For i As Integer = 0 To n - 1
                    displacement(i) = nextX(i) - x(i) : y(i) = nextEval.Gradient(i) - current.Gradient(i)
                    ys += y(i) * displacement(i)
                Next
                For i As Integer = 0 To n - 1
                    For j As Integer = 0 To n - 1
                        hy(i) += h(i, j) * y(j)
                    Next
                    yhy += y(i) * hy(i)
                Next
                If ys > 1.0E-14 Then
                    For i As Integer = 0 To n - 1
                        For j As Integer = 0 To n - 1
                            h(i, j) += ((ys + yhy) / (ys * ys)) * displacement(i) * displacement(j) - (hy(i) * displacement(j) + displacement(i) * hy(j)) / ys
                        Next
                    Next
                Else
                    For i As Integer = 0 To n - 1
                        For j As Integer = 0 To n - 1
                            h(i, j) = If(i = j, 1.0, 0.0)
                        Next
                    Next
                End If
                x = nextX : current = nextEval
            Next
            Dim psi(n - 1) As Double
            For i As Integer = 0 To n - 1
                psi(i) = x(i) * scale(i)
            Next
            Return New FitResult With {.Loadings = current.Loadings, .Uniquenesses = psi, .Objective = current.Value,
                .ProjectedGradient = ProjectedNorm(x, current.Gradient), .MinimumFreeCurvature = curvature,
                .EigenGap = current.Gap, .Iterations = used, .Converged = converged, .Termination = reason}
        End Function
    End Module
End Namespace
