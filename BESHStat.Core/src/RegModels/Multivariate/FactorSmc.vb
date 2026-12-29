Option Explicit On
Option Strict On

Imports System
Imports System.Threading

Namespace Multivariate
    Friend NotInheritable Class FactorSmcDomainException
        Inherits ArgumentException

        Friend Sub New()
            MyBase.New("Squared multiple correlation starts could not be resolved for the factor analysis.")
        End Sub
    End Class

    Friend Module FactorSmc
        Friend Function InitialCommunalities(correlation(,) As Double, targetDiagonal() As Double,
                                            cancellation As CancellationToken) As Double()
            Dim squared() As Double = Nothing
            If Not TrySquaredMultipleCorrelations(correlation, cancellation, squared) Then
                Throw New FactorSmcDomainException()
            End If
            If targetDiagonal.Length <> squared.Length Then
                Throw New ArgumentException("The correlation and working matrix orders do not match.")
            End If
            For i = 0 To squared.Length - 1
                squared(i) = MultivariateShared.Clamp(squared(i), 0.0, 0.999999) * targetDiagonal(i)
            Next
            Return squared
        End Function

        Friend Function TrySquaredMultipleCorrelations(correlation(,) As Double, cancellation As CancellationToken,
                                                       ByRef squared() As Double) As Boolean
            squared = Nothing
            Dim system As FactorRegressionSystem = Nothing
            Dim reason As String = Nothing
            If Not FactorRegressionSystem.TryCreate(correlation, cancellation, system, reason) Then Return False
            Dim dimension = system.Dimension
            Dim scale As Double = 0.0
            For Each value As Double In correlation
                scale = Math.Max(scale, Math.Abs(value))
            Next

            Dim result(dimension - 1) As Double
            Dim unitVector(dimension - 1, 0) As Double
            For variable = 0 To dimension - 1
                cancellation.ThrowIfCancellationRequested()
                Dim variance = correlation(variable, variable)
                If variance <= 0.0 Then Return False
                If IsUncorrelated(correlation, variable) Then Continue For
                Dim nullProjection = system.NullProjection(variable)
                If nullProjection IsNot Nothing AndAlso
                    Math.Sqrt(Math.Max(0.0, nullProjection(variable))) > system.Resolution Then
                    ' A null vector with coefficient 1 at this variable proves
                    ' complete prediction by the remaining variables. Check the
                    ' rescaled vector against the original matrix before using it.
                    If Not CertifiesPerfectPrediction(correlation, nullProjection, variable,
                                                      scale, system.Resolution, cancellation) Then Return False
                    result(variable) = 1.0
                    Continue For
                End If

                Dim precision As Double
                If system.Rank = dimension Then
                    If Not system.TryInverseDiagonal(variable, cancellation, precision) Then Return False
                Else
                    ' Only use reciprocal precision after certifying that R x = e_i
                    ' has a solution. Then x / x_i is the unit-coefficient residual
                    ' vector, with variance 1 / x_i. This covers a coordinate
                    ' orthogonal to the nullspace of a singular full matrix.
                    unitVector(variable, 0) = 1.0
                    Dim coefficients(,) As Double = Nothing
                    If Not system.TrySolve(unitVector, cancellation, coefficients, reason) Then Return False
                    unitVector(variable, 0) = 0.0
                    precision = coefficients(variable, 0)
                End If
                If Not IsFinite(precision) OrElse precision <= 0.0 Then Return False
                Dim rSquared = 1.0 - (1.0 / precision) / variance
                If Not IsFinite(rSquared) OrElse rSquared < -system.Resolution OrElse rSquared > 1.0 Then Return False
                result(variable) = Math.Max(0.0, rSquared)
            Next
            squared = result
            Return True
        End Function

        Private Function IsUncorrelated(correlation(,) As Double, variable As Integer) As Boolean
            For column = 0 To correlation.GetLength(1) - 1
                If column <> variable AndAlso correlation(variable, column) <> 0.0 Then Return False
            Next
            Return True
        End Function

        Private Function CertifiesPerfectPrediction(correlation(,) As Double, nullProjection() As Double,
                                                    variable As Integer, scale As Double, resolution As Double,
                                                    cancellation As CancellationToken) As Boolean
            Dim weight = nullProjection(variable)
            For row = 0 To nullProjection.Length - 1
                cancellation.ThrowIfCancellationRequested()
                Dim errorInEquation As Double = 0.0
                For column = 0 To nullProjection.Length - 1
                    errorInEquation += (correlation(row, column) / scale) * (nullProjection(column) / weight)
                Next
                If Not IsFinite(errorInEquation) OrElse Math.Abs(errorInEquation) > resolution Then Return False
            Next
            Return True
        End Function

        Private Function IsFinite(value As Double) As Boolean
            Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
        End Function
    End Module
End Namespace
