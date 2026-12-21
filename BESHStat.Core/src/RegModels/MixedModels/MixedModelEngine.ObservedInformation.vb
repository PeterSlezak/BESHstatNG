Option Explicit On
Option Strict On

Imports System
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.Matrix

Namespace regression

    Partial Public Class MixedModelEngine

        Private Function UsesRefinedRemlObservedInformation() As Boolean
            Return IsCurrentMMRMFit() AndAlso pRequest.FitMethod = MixedModelFitMethod.REML AndAlso pRequest.ResidualStruct IsNot Nothing AndAlso
                   (pRequest.ResidualStruct.GetType() Is GetType(UnstructuredR) OrElse pRequest.ResidualStruct.GetType() Is GetType(AR1R))
        End Function

        Private Function GetInferenceThetaCovariance(res As MixedModelResult) As Double(,)
            If Not UsesRefinedRemlObservedInformation() Then Return ComputeApproxCovThetaFromProfileHessian(res.Theta)
            If res.ObservedInformationEvaluated Then Return res.ObservedOptimizerThetaCovariance

            Dim reason As String = Nothing
            Dim hessian(,) As Double = Nothing
            Dim covariance(,) As Double = Nothing
            Try
                hessian = ComputeRefinedRemlHessian(res.Theta, reason)
                If hessian IsNot Nothing Then covariance = InvertObservedInformation(hessian, reason)
            Catch ex As OperationCanceledException
                Throw
            Catch ex As ArithmeticException
                reason = ex.Message
            Catch ex As ApplicationException
                reason = ex.Message
            End Try

            res.ObservedInformationEvaluated = True
            res.ObservedOptimizerThetaCovariance = covariance
            If covariance Is Nothing Then
                Dim warning As String = "REML inference unavailable: the observed covariance-parameter information could not be verified. " &
                                        reason & " Check visit coverage and the residual covariance, or select ordinary Wald inference."
                AppendWarn(warning)
                res.AddUserWarning(warning)
            End If
            Return covariance
        End Function

        ' Differentiate the -2 log restricted likelihood score in the optimizer's coordinates.
        ' This includes the score-dependent curvature of the covariance parameter map. Score differences
        ' avoid subtracting the much larger likelihood values and dividing by the squared step.
        Private Function ComputeRefinedRemlHessian(theta() As Double, ByRef reason As String) As Double(,)
            If theta Is Nothing OrElse theta.Length = 0 Then
                reason = "No fitted covariance parameters are available."
                Return Nothing
            End If

            Dim size As Integer = theta.Length
            Dim hessian(size - 1, size - 1) As Double
            Dim errors(size - 1, size - 1) As Double
            Dim evaluate As Func(Of Double(), MixedModelProfileEvaluation) =
                Function(point) EvaluateProfileCriterion(point, throwOnFailure:=False, collectTrace:=False)
            ReportProgress("REML observed information", 96, iteration:=0, maxIterations:=size)

            For column As Integer = 0 To size - 1
                ' Start above the score's floating-point noise floor, especially when forming
                ' residuals from a large response offset. Richardson removes the leading h^2 error.
                Dim stepSize As Double = 0.004R * Math.Max(1.0R, Math.Abs(theta(column)))
                Dim coarse() As Double = Nothing
                Dim previous() As Double = Nothing
                Dim accepted As Boolean = False
                For refinement As Integer = 0 To 5
                    Dim fine() As Double = EvaluateSymmetricScoreDifference(theta, column, stepSize, evaluate)
                    If fine Is Nothing Then
                        ' Start a new consecutive sequence at a smaller step when a perturbation is invalid.
                        previous = Nothing
                    ElseIf coarse IsNot Nothing Then
                        Dim extrapolated(size - 1) As Double
                        accepted = previous IsNot Nothing
                        For row As Integer = 0 To size - 1
                            Dim value As Double = fine(row) + (fine(row) - coarse(row)) / 3.0R
                            extrapolated(row) = value
                            If previous IsNot Nothing Then
                                Dim estimatedError As Double = Math.Abs(value - previous(row))
                                errors(row, column) = estimatedError
                                accepted = accepted AndAlso IsFinite(value) AndAlso
                                           estimatedError <= 2.0E-8R + 2.0E-9R * Math.Abs(value)
                            End If
                        Next
                        If accepted Then
                            For row As Integer = 0 To size - 1
                                hessian(row, column) = extrapolated(row)
                            Next
                            Exit For
                        End If
                        previous = extrapolated
                    End If
                    coarse = fine
                    stepSize /= 2.0R
                Next

                If Not accepted Then
                    reason = "Symmetric score perturbations were invalid or failed to stabilize."
                    Return Nothing
                End If
                ReportProgress("REML observed information", 96, iteration:=column + 1, maxIterations:=size)
            Next

            Dim maxErrorRowSum As Double = 0.0R
            For row As Integer = 0 To size - 1
                Dim rowError As Double = 0.0R
                For column As Integer = 0 To size - 1
                    Dim scale As Double = Math.Max(Math.Abs(hessian(row, column)), Math.Abs(hessian(column, row)))
                    Dim difference As Double = Math.Abs(hessian(row, column) - hessian(column, row))
                    If difference > 1.0E-7R + 1.0E-8R * scale Then
                        reason = "The differentiated score was not symmetric within numerical precision."
                        Return Nothing
                    End If
                    rowError += Math.Max(errors(row, column), errors(column, row)) + 0.5R * difference
                Next
                maxErrorRowSum = Math.Max(maxErrorRowSum, rowError)
            Next

            SymmetrizeInPlace(hessian)
            Dim spectrum = MatrixDecompositionCore.DecomposeSvd(DirectCast(hessian.Clone(), Double(,)))
            If spectrum Is Nothing OrElse spectrum.SingularValues Is Nothing OrElse spectrum.SingularValues.Length <> size Then
                reason = "The rank of the observed information could not be verified."
                Return Nothing
            End If
            Dim smallest As Double = Double.PositiveInfinity
            Dim largest As Double = 0.0R
            For Each value As Double In spectrum.SingularValues
                smallest = Math.Min(smallest, value)
                largest = Math.Max(largest, value)
            Next

            ' Require full numerical rank and keep the estimated curvature error small relative to
            ' the weakest direction. An entrywise convergence test alone cannot protect the inverse.
            If Not IsFinite(smallest) OrElse Not IsFinite(largest) OrElse smallest <= 0.0R OrElse
                largest / smallest > 1.0E+8R OrElse maxErrorRowSum > 1.0E-4R * smallest Then
                reason = "The curvature is rank deficient, ill conditioned or indistinguishable from refinement error."
                Return Nothing
            End If
            Return hessian
        End Function

        Private Function EvaluateSymmetricScoreDifference(theta() As Double, column As Integer, stepSize As Double,
                                                          evaluate As Func(Of Double(), MixedModelProfileEvaluation)) As Double()
            ThrowIfCancellationRequested()
            Dim plus() As Double = DirectCast(theta.Clone(), Double())
            Dim minus() As Double = DirectCast(theta.Clone(), Double())
            plus(column) += stepSize
            minus(column) -= stepSize
            Dim span As Double = plus(column) - minus(column)
            If Not IsFinite(span) OrElse span <= 0.0R Then Return Nothing

            Dim above As MixedModelAnalyticGradientEvaluation = Nothing
            Dim below As MixedModelAnalyticGradientEvaluation = Nothing
            If Not MixedModelAnalyticGradient.TryEvaluateGradient(pRequest, plus, Nothing, evaluate, AddressOf IsCancellationRequested, above) OrElse
                Not MixedModelAnalyticGradient.TryEvaluateGradient(pRequest, minus, Nothing, evaluate, AddressOf IsCancellationRequested, below) Then
                ThrowIfCancellationRequested()
                Return Nothing
            End If

            Dim values(theta.Length - 1) As Double
            For row As Integer = 0 To values.Length - 1
                values(row) = (above.Gradient(row) - below.Gradient(row)) / span
                If Not IsFinite(values(row)) Then Return Nothing
            Next
            Return values
        End Function

        Private Shared Function InvertObservedInformation(hessian(,) As Double, ByRef reason As String) As Double(,)
            Dim lower(,) As Double = Nothing
            If Not MixedModelCovariance.TryCholesky(hessian, lower) Then
                reason = "The observed information is not positive definite."
                Return Nothing
            End If
            Dim inverse(,) As Double = MatrixFactorizationCore.CholeskyInverse(lower)
            Dim last As Integer = hessian.GetLength(0) - 1
            Dim covariance(last, last) As Double
            For row As Integer = 0 To last
                Dim residual As Double = 0.0R
                For column As Integer = 0 To last
                    Dim product As Double = 0.0R
                    For k As Integer = 0 To last
                        product += hessian(row, k) * inverse(k, column)
                    Next
                    residual += Math.Abs(product - If(row = column, 1.0R, 0.0R))
                    covariance(row, column) = 2.0R * inverse(row, column)
                    If Not IsFinite(covariance(row, column)) Then residual = Double.PositiveInfinity
                Next
                If Not IsFinite(residual) OrElse residual > 1.0E-7R Then
                    reason = "The observed-information inverse failed its residual check."
                    Return Nothing
                End If
            Next
            Return covariance
        End Function

    End Class

End Namespace
