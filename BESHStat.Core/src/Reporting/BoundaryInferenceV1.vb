Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports BESHStatNG.Core.regression
Imports BESHStatNG.Core.Matrix

Namespace Reporting
    Public NotInheritable Class BoundaryContrastV1
        Public Property Estimate As Double
        Public Property StandardError As Double = Double.NaN
        Public Property Status As String = "UNAVAILABLE_NONREGULAR_NORMAL_DIRECTION"
    End Class

    ''' <summary>Single active face certificate for known-alpha identity NB. Other geometries remain explicitly unqualified.</summary>
    Public NotInheritable Class BoundaryInferenceV1
        Public ReadOnly Property Version As String = "BESH.NB_INFERENCE/1"
        Public Property MeanStatus As String = "NOT_APPLICABLE"
        Public Property AlphaStatus As String = "NOT_APPLICABLE"
        Public Property AlphaEstimate As Double = Double.NaN
        Public ReadOnly Property AlphaUncertainty As String = "NOT_EXPOSED"
        Public Property ActiveRows As Integer() = New Integer() {}
        Public Property ActiveSourceRows As Integer() = New Integer() {}
        Public Property ObjectiveBudget As Double
        Public Property FaceLikelihoodLossBound As Double
        Public Property ScaledKktResidual As Double = Double.NaN
        Public Property KktMultiplier As Double = Double.NaN
        Public Property TangentCondition As Double = Double.NaN
        Public Property CoefficientSupported As Boolean()
        Public Property TangentCovariance As Double(,)
        Private Estimates As Double()
        Private ColumnScale As Double()
        Private TangentBasis As Double(,)

        Public Function Contrast(coefficients() As Double) As BoundaryContrastV1
            If coefficients Is Nothing OrElse Estimates Is Nothing OrElse coefficients.Length <> Estimates.Length Then Throw New ArgumentException("Contrast dimension must match the fitted coefficient vector.")
            Dim r As New BoundaryContrastV1
            For i As Integer = 0 To coefficients.Length - 1
                If Not Finite(coefficients(i)) Then Throw New ArgumentException("Contrast coefficients must be finite.")
                r.Estimate += coefficients(i) * Estimates(i)
            Next
            If TangentCovariance Is Nothing Then
                r.Status = "UNAVAILABLE_" & MeanStatus : Return r
            End If
            If MeanStatus = "CERTIFIED_ACTIVE_ZERO_MEAN_FACE_AT_FIT_PRECISION" Then
                Dim total As Double = 0, free As Double = 0
                For i As Integer = 0 To coefficients.Length - 1
                    total += (coefficients(i) / ColumnScale(i)) ^ 2
                Next
                For k As Integer = 0 To TangentBasis.GetLength(1) - 1
                    Dim value As Double = 0
                    For i As Integer = 0 To coefficients.Length - 1
                        value += coefficients(i) / ColumnScale(i) * TangentBasis(i, k)
                    Next
                    free += value * value
                Next
                If free <= 0.000000000001 * total Then Return r
            End If
            Dim variance As Double = 0
            For i As Integer = 0 To coefficients.Length - 1
                For j As Integer = 0 To coefficients.Length - 1
                    variance += coefficients(i) * TangentCovariance(i, j) * coefficients(j)
                Next
            Next
            If variance > 0 AndAlso Finite(variance) Then
                r.StandardError = Math.Sqrt(variance)
                r.Status = If(MeanStatus = "CERTIFIED_ACTIVE_ZERO_MEAN_FACE_AT_FIT_PRECISION", "QUALIFIED_TANGENT_ASYMPTOTIC_INFERENCE", "LEGACY_INTERIOR_MEAN_INFERENCE")
            End If
            Return r
        End Function

        Friend Shared Function Create(model As GLM, family As Global.BESHStatNG.Core.regression.Family, estimatedAlpha As Boolean, Optional outerConverged As Boolean? = Nothing) As BoundaryInferenceV1
            Dim r As New BoundaryInferenceV1
            If model.results Is Nothing Then
                r.MeanStatus = "NOT_FITTED" : Return r
            End If
            r.Estimates = CType(model.results.Coeffs_est.Clone(), Double())
            Dim p As Integer = r.Estimates.Length
            r.CoefficientSupported = New Boolean(p - 1) {}
            If Not TypeOf family Is Global.BESHStatNG.Core.regression.NegativeBinomial Then Return r
            If family.GetType() IsNot GetType(Global.BESHStatNG.Core.regression.NegativeBinomial) Then
                r.MeanStatus = "UNSUPPORTED_CUSTOM_NB_FAMILY" : Return r
            End If
            r.AlphaEstimate = family.pdAlpha
            r.AlphaStatus = If(estimatedAlpha, "ESTIMATED_ALPHA_OPTIMIZER_UNQUALIFIED", "FIXED_KNOWN_ALPHA")
            If Not outerConverged.GetValueOrDefault(model.Converged) Then
                r.MeanStatus = "FAILED_OPTIMIZER" : Return r
            End If
            If estimatedAlpha Then
                Dim maximumMean As Double = 0
                For Each value As Double In model.mu
                    maximumMean = Math.Max(maximumMean, Math.Abs(value))
                Next
                r.AlphaStatus = If(family.pdAlpha >= 0 AndAlso family.pdAlpha * Math.Max(1, maximumMean) <= 64 * 0.0000000000000002220446049250313, "POISSON_DISPERSION_BOUNDARY_NUMERICALLY_INDISTINGUISHABLE", "ESTIMATED_POSITIVE_ALPHA_CALIBRATION_UNQUALIFIED")
            End If
            r.MeanStatus = "INTERIOR_MEAN_INFERENCE_CONDITIONAL_ON_MODEL"
            For i As Integer = 0 To p - 1 : r.CoefficientSupported(i) = True : Next
            r.TangentCovariance = CType(model.computeVarCovar().Clone(), Double(,))
            If Not TypeOf model.pLink Is Global.BESHStatNG.Core.regression.Identity OrElse model.WlsRidgePenalty > 0 Then Return r
            Dim objective As Double = 0, sumw As Double = 0
            For i As Integer = 0 To model.n - 1
                objective += model.pWeights(i) * family.residDev_(model.y(i), model.mu(i))
                sumw += model.pWeights(i)
            Next
            r.ObjectiveBudget = Math.Max(model.pEps, 128 * 0.0000000000000002220446049250313) * Math.Max(1, Math.Abs(objective))
            Dim active As New List(Of Integer)
            For i As Integer = 0 To model.n - 1
                If model.pWeights(i) > 0 AndAlso model.y(i) = 0 AndAlso model.mu(i) >= 0 AndAlso 2 * sumw * model.mu(i) <= r.ObjectiveBudget Then active.Add(i)
            Next
            If active.Count = 0 Then Return r
            r.ActiveRows = active.ToArray()
            ReDim r.ActiveSourceRows(active.Count - 1)
            For j As Integer = 0 To active.Count - 1
                r.ActiveSourceRows(j) = model.pRowNums(active(j))
            Next
            r.MeanStatus = "UNCERTIFIED_NEAR_ZERO_MEAN_GEOMETRY"
            r.TangentCovariance = Nothing
            Array.Clear(r.CoefficientSupported, 0, p)
            Dim scale(p - 1) As Double, normal(p - 1) As Double, beta(p - 1) As Double
            For j As Integer = 0 To p - 1
                For i As Integer = 0 To model.n - 1 : scale(j) = Math.Max(scale(j), Math.Abs(model.x(i, j))) : Next
                If scale(j) = 0 OrElse Not Finite(scale(j)) Then Return r
                beta(j) = r.Estimates(j) * scale(j)
                normal(j) = model.x(active(0), j) / scale(j)
            Next
            Dim norm As Double = 0
            For Each a As Double In normal : norm += a * a : Next
            If norm = 0 Then Return r
            Dim displacement As Double = model.mu(active(0)) / Math.Sqrt(norm)
            For j As Integer = 0 To p - 1
                normal(j) /= Math.Sqrt(norm)
                beta(j) -= normal(j) * displacement
            Next
            Dim means(model.n - 1) As Double, score(p - 1) As Double, scoreScale As Double = 1
            For i As Integer = 0 To model.n - 1
                Dim value As Double = If(model.pbOffset, model.pOffset(i), 0), forwardScale As Double = Math.Abs(value)
                For j As Integer = 0 To p - 1
                    value += model.x(i, j) / scale(j) * beta(j)
                    forwardScale += Math.Abs(model.x(i, j) / scale(j) * beta(j))
                Next
                Dim roundBound As Double = 256 * p * 0.0000000000000002220446049250313 * Math.Max(1, forwardScale)
                If active.Contains(i) Then
                    If Math.Abs(value) > roundBound Then Return r
                    value = 0
                    r.FaceLikelihoodLossBound += 2 * model.pWeights(i) * model.mu(i)
                ElseIf value <= roundBound AndAlso model.pWeights(i) > 0 Then
                    Return r
                End If
                means(i) = value
                If model.pWeights(i) = 0 Then Continue For
                Dim contribution As Double = If(value = 0 AndAlso model.y(i) = 0, -model.pWeights(i), model.pWeights(i) * (model.y(i) - value) / (value * (1 + family.pdAlpha * value)))
                For j As Integer = 0 To p - 1
                    Dim part As Double = model.x(i, j) / scale(j) * contribution
                    score(j) += part : scoreScale += Math.Abs(part)
                Next
            Next
            If r.FaceLikelihoodLossBound > r.ObjectiveBudget Then Return r
            Dim multiplier As Double = 0
            For j As Integer = 0 To p - 1 : multiplier -= normal(j) * score(j) : Next
            Dim residual As Double = 0
            For j As Integer = 0 To p - 1 : residual = Math.Max(residual, Math.Abs(score(j) + multiplier * normal(j))) : Next
            r.KktMultiplier = multiplier : r.ScaledKktResidual = residual / scoreScale
            If multiplier < 0 OrElse r.ScaledKktResidual > 0.00000001 Then Return r
            If multiplier <= 0.00000001 * scoreScale Then
                r.MeanStatus = "UNCERTIFIED_WEAK_FACE" : Return r
            End If
            Dim basis As New List(Of Double())
            For j As Integer = 0 To p - 1
                Dim v(p - 1) As Double
                For k As Integer = 0 To p - 1 : v(k) = If(k = j, 1.0, 0.0) - normal(j) * normal(k) : Next
                For Each previous As Double() In basis
                    Dim dot As Double = 0
                    For k As Integer = 0 To p - 1 : dot += v(k) * previous(k) : Next
                    For k As Integer = 0 To p - 1 : v(k) -= dot * previous(k) : Next
                Next
                Dim length As Double = 0
                For Each a As Double In v : length += a * a : Next
                If length > 0.000000000001 Then
                    For k As Integer = 0 To p - 1 : v(k) /= Math.Sqrt(length) : Next
                    basis.Add(v)
                End If
            Next
            If basis.Count <> p - 1 Then Return r
            Dim q As Integer = basis.Count
            Dim z(p - 1, q - 1) As Double, covariance(p - 1, p - 1) As Double
            For k As Integer = 0 To q - 1
                For j As Integer = 0 To p - 1 : z(j, k) = basis(k)(j) : Next
            Next
            If q > 0 Then
                Dim weighted(model.n - 1, q - 1) As Double
                For i As Integer = 0 To model.n - 1
                    If active.Contains(i) OrElse model.pWeights(i) = 0 Then Continue For
                    Dim weight As Double = Math.Sqrt(model.pWeights(i) / (means(i) * (1 + family.pdAlpha * means(i))))
                    For k As Integer = 0 To q - 1
                        For j As Integer = 0 To p - 1 : weighted(i, k) += weight * model.x(i, j) / scale(j) * z(j, k) : Next
                    Next
                Next
                Dim svd = MatrixDecompositionCore.DecomposeSvd(weighted)
                Dim largest As Double = 0, smallest As Double = Double.PositiveInfinity
                For Each s As Double In svd.SingularValues : largest = Math.Max(largest, s) : smallest = Math.Min(smallest, s) : Next
                If smallest <= 0.0000000001 * largest Then Return r
                r.TangentCondition = largest / smallest
                For i As Integer = 0 To p - 1
                    For j As Integer = 0 To p - 1
                        For k As Integer = 0 To q - 1
                            Dim vi As Double = 0, vj As Double = 0
                            For l As Integer = 0 To q - 1
                                vi += z(i, l) * svd.V(l, k) : vj += z(j, l) * svd.V(l, k)
                            Next
                            covariance(i, j) += (vi / svd.SingularValues(k)) * (vj / svd.SingularValues(k)) / scale(i) / scale(j)
                        Next
                    Next
                Next
            End If
            r.ColumnScale = scale : r.TangentBasis = z : r.TangentCovariance = covariance
            r.MeanStatus = "CERTIFIED_ACTIVE_ZERO_MEAN_FACE_AT_FIT_PRECISION"
            For j As Integer = 0 To p - 1
                Dim c(p - 1) As Double : c(j) = 1
                r.CoefficientSupported(j) = Not Double.IsNaN(r.Contrast(c).StandardError)
            Next
            Return r
        End Function

        Private Shared Function Finite(x As Double) As Boolean
            Return Not Double.IsNaN(x) AndAlso Not Double.IsInfinity(x)
        End Function
    End Class
End Namespace
