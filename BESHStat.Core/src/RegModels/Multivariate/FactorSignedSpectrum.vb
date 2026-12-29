Option Explicit On
Option Strict On

Imports System
Imports System.Threading
Imports BESHStatNG.Core.Matrix

Namespace Multivariate
    Friend Enum FactorSpectrumFailure
        InsufficientPositiveRank
        EigensolverUnresolved
    End Enum

    Friend NotInheritable Class FactorSpectrumException
        Inherits ArgumentException

        Friend Sub New(reason As FactorSpectrumFailure, message As String)
            MyBase.New(message)
            Me.Reason = reason
        End Sub

        Friend ReadOnly Property Reason As FactorSpectrumFailure
    End Class

    Friend Module FactorSignedSpectrum
        Private Const MachineEpsilon As Double = 2.2204460492503131E-16

        Friend Function PositiveLoadings(reduced(,) As Double, factorCount As Integer,
                                         cancellation As CancellationToken) As Double(,)
            cancellation.ThrowIfCancellationRequested()
            Dim validationMessage As String = Nothing
            If Not MatrixArithmeticCore.MatrixIsFiniteAndSymmetric(reduced, 0.0, validationMessage) Then
                Throw New FactorSpectrumException(FactorSpectrumFailure.EigensolverUnresolved,
                    "The reduced factor matrix must be finite and symmetric.")
            End If
            Dim dimension = reduced.GetLength(0)
            If factorCount < 1 Then Throw New ArgumentOutOfRangeException(NameOf(factorCount))
            If factorCount > dimension Then Throw PositiveRankFailure()

            Dim scale As Double = 0.0
            For Each value As Double In reduced
                scale = Math.Max(scale, Math.Abs(value))
            Next
            If scale = 0.0 Then Throw PositiveRankFailure()

            ' Analyze a dimensionless matrix so the signed Jacobi convergence
            ' criterion has the same relative meaning at each working scale.
            Dim normalized = MatrixArithmeticCore.Divide(reduced, scale)
            Dim maximumResidual As Double
            Dim spectral As Tuple(Of Double(), Double(,))
            Try
                spectral = JointCovarianceGls.SignedEigen(normalized, maximumResidual, cancellation)
            Catch ex As ArithmeticException
                Throw New FactorSpectrumException(FactorSpectrumFailure.EigensolverUnresolved,
                    "The signed eigensolver could not resolve the reduced factor matrix.")
            End Try

            Dim eigenvalues = spectral.Item1
            Dim spectralScale = Math.Max(Math.Abs(eigenvalues(0)), Math.Abs(eigenvalues(dimension - 1)))
            ' A column's Euclidean eigenpair residual bounds its eigenvalue error.
            ' Require a positive value above that bound and the roundoff floor.
            Dim resolution = Math.Max(2.0 * Math.Sqrt(dimension) * maximumResidual,
                                      64.0 * dimension * MachineEpsilon * spectralScale)
            If eigenvalues(factorCount - 1) <= resolution Then Throw PositiveRankFailure()

            For i As Integer = 0 To factorCount - 1
                eigenvalues(i) *= scale
                If eigenvalues(i) <= 0.0 OrElse Double.IsInfinity(eigenvalues(i)) Then
                    Throw New FactorSpectrumException(FactorSpectrumFailure.EigensolverUnresolved,
                        "A selected positive eigenvalue is outside the representable working scale.")
                End If
            Next
            Return MultivariateShared.BuildLoadingsFromEigenpairs(eigenvalues, spectral.Item2, factorCount)
        End Function

        Private Function PositiveRankFailure() As FactorSpectrumException
            Return New FactorSpectrumException(FactorSpectrumFailure.InsufficientPositiveRank,
                "The reduced factor matrix has fewer resolved positive eigenvalues than the retained factor count.")
        End Function
    End Module
End Namespace
