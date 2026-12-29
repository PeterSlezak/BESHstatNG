Option Explicit On
Option Strict On

Imports System
Imports System.Threading
Imports BESHStatNG.Core.Matrix

Namespace Multivariate
    ''' <summary>A qualified working rank and linear system for Factor Analysis.</summary>
    Friend NotInheritable Class FactorRegressionSystem
        Private Const MachineEpsilon As Double = 2.2204460492503131E-16
        Private ReadOnly normalized(,) As Double
        Private ReadOnly scale As Double
        Private ReadOnly norm As Double
        Private ReadOnly lower(,) As Double
        Private ReadOnly eigenvalues() As Double
        Private ReadOnly basis(,) As Double
        Private ReadOnly checkTolerance As Double

        Private Sub New(matrix(,) As Double, magnitude As Double, matrixNorm As Double, rank As Integer,
                        floor As Double, residual As Double, cholesky(,) As Double,
                        values() As Double, vectors(,) As Double)
            normalized = matrix
            scale = magnitude
            norm = matrixNorm
            Me.Rank = rank
            Resolution = floor
            checkTolerance = Math.Max(128.0 * Dimension * MachineEpsilon, 8.0 * Dimension * residual)
            lower = cholesky
            eigenvalues = values
            basis = vectors
        End Sub

        Friend ReadOnly Property Rank As Integer
        Friend ReadOnly Property Resolution As Double
        Friend ReadOnly Property Dimension As Integer
            Get
                Return normalized.GetLength(0)
            End Get
        End Property

        Friend Shared Function TryCreate(matrix(,) As Double, cancellation As CancellationToken,
                                          ByRef system As FactorRegressionSystem, ByRef reason As String) As Boolean
            cancellation.ThrowIfCancellationRequested()
            system = Nothing
            reason = Nothing
            Dim diagnostic As String = Nothing
            If matrix Is Nothing OrElse matrix.Length = 0 OrElse
                Not MatrixArithmeticCore.MatrixIsFiniteAndSymmetric(matrix, 0.0, diagnostic) Then
                reason = "domain"
                Return False
            End If

            Dim n = matrix.GetLength(0)
            Dim magnitude As Double
            For Each value As Double In matrix
                magnitude = Math.Max(magnitude, Math.Abs(value))
            Next
            Dim scaled = If(magnitude = 0.0, New Double(n - 1, n - 1) {}, MatrixArithmeticCore.Divide(matrix, magnitude))
            Dim matrixNorm = InfinityNorm(scaled)
            Dim roundoff = 64.0 * n * MachineEpsilon
            Dim fault As Integer
            Dim cholesky = MatrixFactorizationCore.Cholesky(scaled, fault, errorRaise:=False)
            Dim reconstructionError = If(fault = 0 AndAlso FinitePositiveDiagonal(cholesky),
                                         CholeskyReconstructionError(scaled, cholesky, cancellation), Double.PositiveInfinity)
            Dim choleskyQualified = reconstructionError <= roundoff * matrixNorm
            If choleskyQualified AndAlso
                CholeskyLowerBound(cholesky, cancellation) - reconstructionError > 2.0 * roundoff * matrixNorm Then
                system = New FactorRegressionSystem(scaled, magnitude, matrixNorm, n, roundoff * matrixNorm, 0.0,
                                                    cholesky, Nothing, Nothing)
                Return True
            End If

            Dim spectral As Tuple(Of Double(), Double(,)) = Nothing
            Dim floor As Double, residual As Double, rank As Integer
            If Not TryResolveSpectrum(scaled, cancellation, spectral, floor, residual, rank, reason) Then Return False
            ' The signed spectrum can establish rank independently of whether a
            ' full-rank Cholesky solve is qualified for regression or SMC.
            system = New FactorRegressionSystem(scaled, magnitude, matrixNorm, rank, floor, residual,
                                                If(rank = n AndAlso choleskyQualified, cholesky, Nothing),
                                                spectral.Item1, spectral.Item2)
            Return True
        End Function

        Private Shared Function TryResolveSpectrum(scaled(,) As Double, cancellation As CancellationToken,
                                                    ByRef spectral As Tuple(Of Double(), Double(,)),
                                                    ByRef floor As Double, ByRef residual As Double,
                                                    ByRef rank As Integer, ByRef reason As String) As Boolean
            Dim n = scaled.GetLength(0)
            Try
                spectral = JointCovarianceGls.SignedEigen(scaled, residual, cancellation)
            Catch ex As ArithmeticException
                reason = "decomposition"
                Return False
            End Try
            Dim spectralScale = Math.Max(Math.Abs(spectral.Item1(0)), Math.Abs(spectral.Item1(n - 1)))
            If residual > Math.Max(32.0 * n * MachineEpsilon, 5.0E-14) * Math.Max(1.0, spectralScale) Then
                reason = "decomposition"
                Return False
            End If

            ' The normwise eigensystem error is bounded by n times its maximum
            ' entry residual. Use a roundoff floor on the largest algebraic magnitude.
            floor = Math.Max(64.0 * n * MachineEpsilon * spectralScale, 2.0 * n * residual)
            If spectral.Item1(n - 1) < -floor Then
                reason = "domain"
                Return False
            End If
            rank = 0
            While rank < n AndAlso spectral.Item1(rank) > floor
                rank += 1
            End While
            Return True
        End Function

        Friend Function CumulativeVarianceCount(target As Double, initialValues() As Double, initialVectors(,) As Double,
                                                cancellation As CancellationToken) As Integer
            cancellation.ThrowIfCancellationRequested()
            If Not Finite(target) OrElse target <= 0.0 OrElse target > 100.0 Then
                Throw New ArgumentOutOfRangeException(NameOf(target), "Variance retention targets must be finite and in (0, 100].")
            End If
            ' The endpoint is a rank request. The extraction spectrum and its
            ' eligibility checks remain independent of this retention decision.
            If target = 100.0 OrElse Rank = 0 Then Return Rank

            Dim trace As Double, correction As Double
            Dim initial(Dimension - 1) As Double
            For i = 0 To Dimension - 1
                AddCompensated(normalized(i, i), trace, correction)
                initial(i) = initialValues(i) / scale
                If Not Finite(initial(i)) OrElse (i < Rank AndAlso initial(i) <= 0.0) Then
                    Throw New FactorVarianceRetentionException()
                End If
            Next
            If Not Finite(trace) OrElse trace <= 0.0 Then Throw New FactorVarianceRetentionException()
            Dim required = (target / 100.0) * trace

            Dim values = eigenvalues
            Dim vectors = basis
            If values Is Nothing Then
                ' A well-separated decision can use the initial spectrum.
                ' Resolve close comparisons with signed spectral evidence.
                Dim errorBound = SpectrumError(initial, initialVectors, trace, cancellation)
                If Finite(errorBound) Then
                    Dim count = VariancePrefix(initial, trace, required, errorBound, qualified:=False)
                    If count > 0 Then Return count
                End If
                Dim spectral As Tuple(Of Double(), Double(,)) = Nothing
                Dim floor As Double, residual As Double, spectralRank As Integer
                Dim reason As String = Nothing
                If Not TryResolveSpectrum(normalized, cancellation, spectral, floor, residual, spectralRank, reason) OrElse
                    spectralRank <> Rank Then Throw New FactorVarianceRetentionException()
                values = spectral.Item1
                vectors = spectral.Item2
            End If

            Dim qualifiedError = SpectrumError(values, vectors, trace, cancellation)
            If Not Finite(qualifiedError) Then Throw New FactorVarianceRetentionException()
            Dim selected = VariancePrefix(values, trace, required, qualifiedError, qualified:=True)
            If selected = 0 Then Throw New FactorVarianceRetentionException()
            Return selected
        End Function

        Private Function VariancePrefix(values() As Double, trace As Double, required As Double,
                                        spectralError As Double, qualified As Boolean) As Integer
            Dim prefix As Double, correction As Double
            For i = 0 To Rank - 1
                AddCompensated(values(i), prefix, correction)
                ' Compare in normalized variance units. Count one eigenvalue
                ' error per prefix term, plus scaling/target and sum roundoff.
                Dim allowance = (i + 1) * spectralError +
                                (2.0 * Dimension + 4.0) * MachineEpsilon * Math.Max(trace, prefix)
                If Not qualified Then
                    If prefix - required > allowance Then Return i + 1
                    If required - prefix <= allowance Then Return 0
                Else
                    If i = Rank - 1 Then
                        ' An unresolved positive tail cannot be fitted. Its
                        ' measured mass only affects the total-prefix endpoint.
                        For j = Rank To Dimension - 1
                            allowance += Math.Max(0.0, values(j))
                        Next
                    End If
                    If required - prefix <= allowance Then Return i + 1
                End If
            Next
            Return 0
        End Function

        Private Function SpectrumError(values() As Double, vectors(,) As Double, trace As Double,
                                       cancellation As CancellationToken) As Double
            ' Bound the spectral norm by Frobenius norms of A V - V D and
            ' V' V - I. When the Gram error is small, the orthogonal polar
            ' factor of V is within that error of V. Weyl then bounds the
            ' error of each sorted eigenvalue by the returned scalar.
            Dim residualSquared As Double, gramSquared As Double
            Dim dotRoundoff = (2.0 * Dimension + 2.0) * MachineEpsilon
            For i = 0 To Dimension - 1
                cancellation.ThrowIfCancellationRequested()
                For j = 0 To Dimension - 1
                    Dim residual = -vectors(i, j) * values(j)
                    Dim gram = If(i = j, -1.0, 0.0)
                    Dim residualTerms = Math.Abs(residual), gramTerms = Math.Abs(gram)
                    For k = 0 To Dimension - 1
                        Dim av = normalized(i, k) * vectors(k, j)
                        Dim vv = vectors(k, i) * vectors(k, j)
                        residual += av
                        gram += vv
                        residualTerms += Math.Abs(av)
                        gramTerms += Math.Abs(vv)
                    Next
                    residualSquared += (Math.Abs(residual) + dotRoundoff * residualTerms) ^ 2
                    gramSquared += (Math.Abs(gram) + dotRoundoff * gramTerms) ^ 2
                Next
            Next
            Dim normPadding = 1.0 + (2.0 * Dimension * Dimension + 2.0) * MachineEpsilon
            Dim gramError = Math.Sqrt(gramSquared) * normPadding
            If Not Finite(gramError) OrElse gramError >= 0.5 Then Return Double.PositiveInfinity
            Dim maxEigenvalue = Math.Max(Math.Abs(values(0)), Math.Abs(values(Dimension - 1)))
            ' For PSD A the trace bounds ||A||₂; max |D| gives ||D||₂.
            Return Math.Sqrt(residualSquared) * normPadding + (trace + maxEigenvalue) * gramError
        End Function

        Private Shared Sub AddCompensated(value As Double, ByRef sum As Double, ByRef correction As Double)
            Dim adjusted = value - correction
            Dim updated = sum + adjusted
            correction = (updated - sum) - adjusted
            sum = updated
        End Sub

        Friend Function TrySolve(rhs(,) As Double, cancellation As CancellationToken,
                                 ByRef coefficients(,) As Double, ByRef reason As String) As Boolean
            cancellation.ThrowIfCancellationRequested()
            coefficients = Nothing
            reason = Nothing
            If Rank = Dimension AndAlso lower Is Nothing Then
                reason = "decomposition"
                Return False
            End If
            If rhs Is Nothing OrElse rhs.GetLength(0) <> Dimension OrElse rhs.GetLength(1) = 0 Then
                reason = "rhs"
                Return False
            End If
            Dim output(Dimension - 1, rhs.GetUpperBound(1)) As Double
            For factor = 0 To rhs.GetUpperBound(1)
                cancellation.ThrowIfCancellationRequested()
                Dim magnitude As Double = 0.0
                For row = 0 To Dimension - 1
                    Dim value = rhs(row, factor)
                    If Not Finite(value) Then
                        reason = "nonfinite"
                        Return False
                    End If
                    magnitude = Math.Max(magnitude, Math.Abs(value))
                Next
                If magnitude = 0.0 Then Continue For

                Dim b(Dimension - 1) As Double
                For row = 0 To Dimension - 1
                    b(row) = rhs(row, factor) / magnitude
                Next
                If Not InResolvedSubspace(b) Then
                    reason = "rhs"
                    Return False
                End If
                Dim weights = If(lower IsNot Nothing, MatrixFactorizationCore.CholeskySolve(lower, b), SolveInResolvedSubspace(b))
                For row = 0 To Dimension - 1
                    Dim coefficient = Rescale(weights(row), magnitude, scale)
                    If Not Finite(coefficient) Then
                        reason = "nonfinite"
                        Return False
                    End If
                    output(row, factor) = coefficient
                    ' Check the coefficients that will actually be published, including
                    ' any rounding when the original covariance scale is restored.
                    weights(row) = Rescale(coefficient, scale, magnitude)
                    If Not Finite(weights(row)) Then
                        reason = "residual"
                        Return False
                    End If
                Next
                If Not InResolvedSubspace(weights) OrElse Not EquationResolved(weights, b) Then
                    reason = "residual"
                    Return False
                End If
            Next
            coefficients = output
            Return True
        End Function

        Friend Function NullProjection(variable As Integer) As Double()
            If Rank = Dimension Then Return Nothing
            Dim result(Dimension - 1) As Double
            For column = Rank To Dimension - 1
                For row = 0 To Dimension - 1
                    result(row) += basis(row, column) * basis(variable, column)
                Next
            Next
            Return result
        End Function

        Friend Function TryInverseDiagonal(variable As Integer, cancellation As CancellationToken,
                                           ByRef precision As Double) As Boolean
            cancellation.ThrowIfCancellationRequested()
            precision = 0.0
            If lower Is Nothing Then Return False
            ' e_i' S^-1 e_i = ||L^-1 e_i||² / scale, requiring only one triangular solve.
            Dim column(Dimension - 1) As Double
            For row = variable To Dimension - 1
                Dim value = If(row = variable, 1.0, 0.0)
                For j = variable To row - 1
                    value -= lower(row, j) * column(j)
                Next
                column(row) = value / lower(row, row)
                precision += column(row) * column(row)
            Next
            precision /= scale
            Return Finite(precision) AndAlso precision > 0.0
        End Function

        Private Function SolveInResolvedSubspace(rhs() As Double) As Double()
            Dim weights(Dimension - 1) As Double
            For column = 0 To Rank - 1
                Dim coefficient = Project(rhs, column, 1.0) / eigenvalues(column)
                For row = 0 To Dimension - 1
                    weights(row) += basis(row, column) * coefficient
                Next
            Next
            Return weights
        End Function

        Private Function InResolvedSubspace(values() As Double) As Boolean
            If Rank = Dimension Then Return True
            Dim magnitude = MaxAbs(values)
            If magnitude = 0.0 Then Return True
            Dim squaredNorm As Double
            For Each value In values
                squaredNorm += (value / magnitude) ^ 2
            Next
            Dim allowance = checkTolerance * Math.Sqrt(squaredNorm)
            For column = Rank To Dimension - 1
                If Math.Abs(Project(values, column, magnitude)) > allowance Then Return False
            Next
            Return True
        End Function

        Private Function Project(values() As Double, column As Integer, magnitude As Double) As Double
            Dim total As Double
            For row = 0 To Dimension - 1
                total += basis(row, column) * (values(row) / magnitude)
            Next
            Return total
        End Function

        Private Function EquationResolved(weights() As Double, rhs() As Double) As Boolean
            ' Divide both sides by max(1, ||w||∞) so a large but finite solution
            ' cannot overflow the residual or its normwise error denominator.
            Dim magnitude = Math.Max(1.0, MaxAbs(weights))
            Dim rhsNorm = MaxAbs(rhs) / magnitude
            Dim residual As Double
            For row = 0 To Dimension - 1
                Dim value = -rhs(row) / magnitude
                For j = 0 To Dimension - 1
                    value += normalized(row, j) * (weights(j) / magnitude)
                Next
                residual = Math.Max(residual, Math.Abs(value))
            Next
            Dim backwardScale = norm * (MaxAbs(weights) / magnitude) + rhsNorm
            ' Full rank supplies an independent uniqueness certificate. For the
            ' singular case also require an RHS-relative check, so a large
            ' weight cannot hide a projected, incompatible equation.
            Return residual <= checkTolerance * backwardScale AndAlso
                   (Rank = Dimension OrElse residual <= checkTolerance * rhsNorm)
        End Function

        Private Shared Function CholeskyLowerBound(l(,) As Double, cancellation As CancellationToken) As Double
            ' Absolute triangular recurrences bound ||L^-1||∞ and ||L^-1||1.
            ' The reciprocal product bounds λmin(LL'); allow for reconstruction error.
            Dim n = l.GetLength(0)
            Dim forward(n - 1) As Double, backward(n - 1) As Double
            Dim forwardNorm As Double, backwardNorm As Double
            For i = 0 To n - 1
                cancellation.ThrowIfCancellationRequested()
                Dim reverse = n - 1 - i
                Dim down = 1.0, up = 1.0
                For j = 0 To i - 1
                    down += Math.Abs(l(i, j)) * forward(j)
                    up += Math.Abs(l(n - 1 - j, reverse)) * backward(n - 1 - j)
                Next
                forward(i) = down / l(i, i)
                backward(reverse) = up / l(reverse, reverse)
                forwardNorm = Math.Max(forwardNorm, forward(i))
                backwardNorm = Math.Max(backwardNorm, backward(reverse))
            Next
            Return (1.0 / forwardNorm) / backwardNorm
        End Function

        Private Shared Function CholeskyReconstructionError(matrix(,) As Double, l(,) As Double,
                                                             cancellation As CancellationToken) As Double
            Dim n = matrix.GetLength(0)
            Dim errorNorm As Double
            For i = 0 To n - 1
                cancellation.ThrowIfCancellationRequested()
                Dim rowError As Double = 0.0
                For j = 0 To n - 1
                    Dim entryError = -matrix(i, j)
                    For k = 0 To Math.Min(i, j)
                        entryError += l(i, k) * l(j, k)
                    Next
                    rowError += Math.Abs(entryError)
                Next
                errorNorm = Math.Max(errorNorm, rowError)
            Next
            Return errorNorm
        End Function

        Private Shared Function FinitePositiveDiagonal(l(,) As Double) As Boolean
            For i = 0 To l.GetUpperBound(0)
                If Not Finite(l(i, i)) OrElse l(i, i) <= 0.0 Then Return False
            Next
            Return True
        End Function

        Private Shared Function InfinityNorm(values(,) As Double) As Double
            Dim norm As Double
            For row = 0 To values.GetUpperBound(0)
                Dim total As Double = 0.0
                For column = 0 To values.GetUpperBound(1)
                    total += Math.Abs(values(row, column))
                Next
                norm = Math.Max(norm, total)
            Next
            Return norm
        End Function

        Private Shared Function MaxAbs(values() As Double) As Double
            Dim magnitude As Double
            For Each value In values
                magnitude = Math.Max(magnitude, Math.Abs(value))
            Next
            Return magnitude
        End Function

        Private Shared Function Rescale(value As Double, numerator As Double, denominator As Double) As Double
            If value = 0.0 Then Return 0.0
            Dim ratio = numerator / denominator
            If Finite(ratio) AndAlso ratio >= 1.0E-150 AndAlso ratio <= 1.0E150 Then Return value * ratio
            ' Quarter powers keep each intermediate scale ratio representable
            ' even at opposite extremes of finite Double.
            Dim part = Math.Sqrt(Math.Sqrt(numerator)) / Math.Sqrt(Math.Sqrt(denominator))
            Return (((value * part) * part) * part) * part
        End Function

        Private Shared Function Finite(value As Double) As Boolean
            Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
        End Function
    End Class
End Namespace
