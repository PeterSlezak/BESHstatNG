Option Explicit On
Option Strict On

Imports System
Imports BESHStatNG.Core.regression

Namespace Reporting
    ''' <summary>Explicit sampling meaning. None of these selectors changes fitting.</summary>
    Public Enum WeightMeaningV1
        Frequency = 0
        PriorPower = 1
        Precision = 2
    End Enum

    ''' <summary>Opt-in report at the actual fitted means, separate from legacy tables.</summary>
    Public NotInheritable Class PriorWeightReportV1
        Public ReadOnly Property Version As String = "BESH.PRIOR_WEIGHT_REPORT/1"
        Public Property Family As String
        Public Property WeightMeaning As WeightMeaningV1
        Public Property Status As String = "UNAVAILABLE"
        Public Property LikelihoodKind As String = "UNAVAILABLE"
        Public Property Normalization As String = "Full density constants; zero-weight rows omitted"
        Public Property DispersionEstimator As String = "UNAVAILABLE"
        Public Property Regularity As String = "UNQUALIFIED"
        Public Property PositiveObservations As Integer
        Public Property EffectiveObservations As Double
        Public Property MeanParameters As Integer
        Public Property EstimatedParameters As Integer
        Public Property ResidualDf As Double = Double.NaN
        Public Property LegacyResidualDf As Integer
        Public Property LogLikelihood As Double = Double.NaN
        Public Property MLDispersion As Double = Double.NaN
        Public Property CoefficientInferenceDispersion As Double = Double.NaN
        Public Property FixedOrFittedNbAlpha As Double = Double.NaN
        Public Property FitObjectiveDeviance As Double = Double.NaN
        Public Property AIC As Double = Double.NaN
        Public Property AICStatus As String = "UNAVAILABLE"
        Public Property LRStatus As String = "UNAVAILABLE_NESTED_CALIBRATION_NOT_ESTABLISHED"

        Friend Shared Function Create(model As GLM, family As Global.BESHStatNG.Core.regression.Family,
                                      meaning As WeightMeaningV1, estimatedAlpha As Boolean, Optional outerConverged As Boolean? = Nothing) As PriorWeightReportV1
            If model Is Nothing Then Throw New ArgumentNullException(NameOf(model))
            If Not [Enum].IsDefined(GetType(WeightMeaningV1), meaning) Then Throw New ArgumentOutOfRangeException(NameOf(meaning))
            Dim r As New PriorWeightReportV1 With {.Family = family.GetType().Name, .WeightMeaning = meaning}
            Dim familyType As Type = family.GetType()
            If familyType IsNot GetType(Global.BESHStatNG.Core.regression.Gaussian) AndAlso familyType IsNot GetType(Global.BESHStatNG.Core.regression.Gamma) AndAlso
               familyType IsNot GetType(Global.BESHStatNG.Core.regression.Binomial) AndAlso familyType IsNot GetType(Global.BESHStatNG.Core.regression.Poisson) AndAlso
               familyType IsNot GetType(Global.BESHStatNG.Core.regression.NegativeBinomial) Then
                r.Status = "UNSUPPORTED_FAMILY" : Return r
            End If
            If model.results Is Nothing OrElse model.mu Is Nothing Then
                r.Status = "UNAVAILABLE_NOT_FITTED" : Return r
            End If
            r.MeanParameters = model.results.Coeffs_est.Length
            r.LegacyResidualDf = model.DFresid
            Dim gaussian As Boolean = TypeOf family Is Global.BESHStatNG.Core.regression.Gaussian
            Dim gamma As Boolean = TypeOf family Is Global.BESHStatNG.Core.regression.Gamma
            Dim nb As Boolean = TypeOf family Is Global.BESHStatNG.Core.regression.NegativeBinomial
            Dim binomial As Boolean = TypeOf family Is Global.BESHStatNG.Core.regression.Binomial
            Dim continuous As Boolean = gaussian OrElse gamma
            If nb Then
                r.FixedOrFittedNbAlpha = family.pdAlpha
                If Not Finite(family.pdAlpha) OrElse family.pdAlpha <= 0 Then
                    r.Status = "UNAVAILABLE_INVALID_FIXED_OR_FITTED_NB_ALPHA" : Return r
                End If
            End If
            r.EstimatedParameters = r.MeanParameters + If(continuous OrElse estimatedAlpha, 1, 0)
            If meaning = WeightMeaningV1.Precision AndAlso Not continuous Then
                r.Status = "UNSUPPORTED_PRECISION_FOR_COUNT_FAMILY" : Return r
            End If
            If meaning = WeightMeaningV1.PriorPower AndAlso continuous Then
                r.Status = "UNSUPPORTED_POWER_FOR_CONTINUOUS_FAMILY" : Return r
            End If
            Dim sumw As Double = 0, wrss As Double = 0, objective As Double = 0
            For i As Integer = 0 To model.n - 1
                Dim w As Double = model.pWeights(i)
                If Not Finite(w) OrElse w < 0 Then
                    r.Status = "UNAVAILABLE_INVALID_WEIGHT" : Return r
                End If
                If w = 0 Then Continue For
                If meaning = WeightMeaningV1.Frequency AndAlso w <> Math.Floor(w) Then
                    r.Status = "UNSUPPORTED_NONINTEGER_FREQUENCY" : Return r
                End If
                Dim y As Double = model.y(i), mu As Double = model.mu(i)
                If Not Finite(y) OrElse Not Finite(mu) OrElse
                   (Not gaussian AndAlso mu < 0) OrElse (gamma AndAlso (mu = 0 OrElse y <= 0)) OrElse
                   (Not continuous AndAlso mu = 0 AndAlso y > 0) OrElse
                   (Not continuous AndAlso (y < 0 OrElse y <> Math.Floor(y))) OrElse
                   (binomial AndAlso (y > 1 OrElse mu >= 1)) Then
                    r.Status = "UNAVAILABLE_SAMPLING_DOMAIN" : Return r
                End If
                sumw += w : r.PositiveObservations += 1
                wrss += w * (y - mu) * (y - mu)
                If Not (y = 0 AndAlso mu = 0 AndAlso Not continuous) Then objective += w * family.residDev_(y, mu)
            Next
            If r.PositiveObservations = 0 OrElse Not Finite(sumw) OrElse Not Finite(objective) Then
                r.Status = "UNAVAILABLE_NO_FINITE_WEIGHTED_SAMPLE" : Return r
            End If
            r.EffectiveObservations = If(meaning = WeightMeaningV1.Frequency, sumw, CDbl(r.PositiveObservations))
            r.ResidualDf = r.EffectiveObservations - r.MeanParameters
            r.CoefficientInferenceDispersion = model.CoefficientInferenceScale()
            r.FitObjectiveDeviance = objective
            If model.HasNonunitPoissonPriors Then
                r.EffectiveObservations = model.n
                r.ResidualDf = model.DFresid
                r.CoefficientInferenceDispersion = 1.0R
                r.LikelihoodKind = "UNAVAILABLE_NONUNIT_PRIOR_WEIGHTS"
                r.Normalization = "Prior-weight fit; observation-count degrees of freedom"
                r.Status = "NONUNIT_PRIOR_DESCRIPTIVE_ONLY"
                r.AICStatus = "UNSUPPORTED_NONUNIT_PRIOR_WEIGHTS"
                r.LRStatus = "UNAVAILABLE_NONUNIT_PRIOR_WEIGHTS"
                Return r
            End If
            r.LikelihoodKind = If(meaning = WeightMeaningV1.PriorPower, "POWER_LIKELIHOOD", "INDEPENDENT_SAMPLING_LIKELIHOOD")
            Dim phi As Double = 1
            If gaussian Then
                phi = wrss / r.EffectiveObservations
                r.DispersionEstimator = "ML_WRSS_OVER_EFFECTIVE_N"
            ElseIf gamma Then
                ' One-dimensional full-density ML at the actual fitted means. A bounded
                ' search is certified only when its optimum is strictly inside the bracket.
                Dim left As Double = -30, right As Double = 30
                Const ratio As Double = 0.6180339887498949
                Dim a As Double = right - ratio * (right - left), b As Double = left + ratio * (right - left)
                Dim fa As Double = GammaLikelihood(model, meaning, Math.Exp(a))
                Dim fb As Double = GammaLikelihood(model, meaning, Math.Exp(b))
                For iteration As Integer = 0 To 159
                    If fa < fb Then
                        left = a : a = b : fa = fb : b = left + ratio * (right - left)
                        fb = GammaLikelihood(model, meaning, Math.Exp(b))
                    Else
                        right = b : b = a : fb = fa : a = right - ratio * (right - left)
                        fa = GammaLikelihood(model, meaning, Math.Exp(a))
                    End If
                    If right - left < 0.00000001 Then Exit For
                Next
                Dim optimum As Double = (left + right) / 2
                If Math.Abs(optimum) > 29.9 Then
                    r.Status = "UNAVAILABLE_DISPERSION_OPTIMUM_NOT_BRACKETED" : Return r
                End If
                phi = Math.Exp(optimum)
                Dim score As Double = 0, scoreScale As Double = 1
                For i As Integer = 0 To model.n - 1
                    Dim w As Double = model.pWeights(i)
                    If w = 0 Then Continue For
                    Dim shape As Double = If(meaning = WeightMeaningV1.Precision, w / phi, 1 / phi)
                    If shape > 1000000 OrElse shape < 0.000001 Then
                        r.Status = "UNAVAILABLE_GAMMA_SHAPE_NUMERICALLY_UNQUALIFIED" : Return r
                    End If
                    Dim v As Double = shape * (StatFunc.digamma(shape) - Math.Log(shape) + Math.Log(model.mu(i) / model.y(i)) + model.y(i) / model.mu(i) - 1)
                    If meaning = WeightMeaningV1.Frequency Then v *= w
                    score += v : scoreScale += If(meaning = WeightMeaningV1.Frequency, w, 1)
                Next
                If Not Finite(score) OrElse Math.Abs(score) > 0.000001 * scoreScale Then
                    r.Status = "UNAVAILABLE_GAMMA_DISPERSION_STATIONARITY" : Return r
                End If
                r.DispersionEstimator = "ML_FULL_GAMMA_DENSITY_AT_FITTED_MEANS"
            Else
                r.DispersionEstimator = If(estimatedAlpha, "NB2_ALPHA_FROM_EXISTING_ALTERNATING_FIT", "FIXED_UNIT_SCALE")
            End If
            If Not Finite(phi) OrElse phi <= 0 Then
                r.Status = "UNAVAILABLE_DEGENERATE_ML_DISPERSION" : Return r
            End If
            r.MLDispersion = phi
            Dim ll As Double = 0
            For i As Integer = 0 To model.n - 1
                Dim w As Double = model.pWeights(i)
                If w = 0 Then Continue For
                If gaussian Then
                    If meaning = WeightMeaningV1.Precision Then
                        ll += -0.5 * (Math.Log(2 * Math.PI) + Math.Log(phi) - Math.Log(w) + w * (model.y(i) - model.mu(i)) ^ 2 / phi)
                    Else
                        ll += w * family.loglike_obs(model.y(i), model.mu(i), phi)
                    End If
                ElseIf Not gamma Then
                    If Not (model.y(i) = 0 AndAlso model.mu(i) = 0) Then ll += w * family.loglike_obs(model.y(i), model.mu(i), 1)
                End If
            Next
            If gamma Then ll = GammaLikelihood(model, meaning, phi)
            If Not Finite(ll) Then
                r.Status = "UNAVAILABLE_NONFINITE_DENSITY" : Return r
            End If
            r.LogLikelihood = ll
            r.Status = "AVAILABLE_AT_ACTUAL_FIT"
            r.Regularity = If(outerConverged.GetValueOrDefault(model.Converged), "INTERIOR_CALIBRATION_UNQUALIFIED", "FAILED_OPTIMIZER")
            If nb Then
                Dim qualification = BoundaryInferenceV1.Create(model, family, estimatedAlpha, outerConverged)
                r.Regularity = qualification.MeanStatus & ";" & qualification.AlphaStatus
            End If
            If meaning = WeightMeaningV1.PriorPower Then
                r.AICStatus = "UNSUPPORTED_ARBITRARY_POWER_LIKELIHOOD"
            ElseIf estimatedAlpha Then
                r.AICStatus = "UNAVAILABLE_JOINT_NB2_ML_NOT_CERTIFIED"
            ElseIf Not outerConverged.GetValueOrDefault(model.Converged) OrElse model.WlsRidgePenalty > 0 Then
                r.AICStatus = "UNAVAILABLE_OPTIMIZER_OR_PENALIZED_FIT"
            ElseIf Not RegularFit(model, family) Then
                r.AICStatus = "UNAVAILABLE_NONREGULAR_OR_UNCERTIFIED_ML"
            Else
                ' This is the density-based information criterion. Its usual sampling
                ' interpretation remains explicitly conditional on regular fitted ML.
                r.AIC = -2 * ll + 2 * r.EstimatedParameters
                r.AICStatus = "DENSITY_CRITERION_REGULAR_ML_INTERPRETATION_CONDITIONAL"
            End If
            Return r
        End Function

        Private Shared Function RegularFit(model As GLM, family As Global.BESHStatNG.Core.regression.Family) As Boolean
            If TypeOf family Is Global.BESHStatNG.Core.regression.NegativeBinomial Then
                Dim boundary = BoundaryInferenceV1.Create(model, family, False)
                If boundary.MeanStatus <> "INTERIOR_MEAN_INFERENCE_CONDITIONAL_ON_MODEL" Then Return False
            End If
            Dim p As Integer = model.results.Coeffs_est.Length
            Dim weighted(model.n - 1, p - 1) As Double, score(p - 1) As Double, scale As Double = 1
            For i As Integer = 0 To model.n - 1
                If model.pWeights(i) = 0 Then Continue For
                Dim derivative As Double = model.pLink.deriv(model.mu(i))
                Dim variance As Double = family.Variance(model.mu(i))
                Dim root As Double = Math.Sqrt(model.pWeights(i) / (derivative * derivative * variance))
                For j As Integer = 0 To p - 1
                    weighted(i, j) = root * model.x(i, j)
                    Dim part As Double = model.pWeights(i) * (model.y(i) - model.mu(i)) * model.x(i, j) / (derivative * variance)
                    If Not Finite(weighted(i, j)) OrElse Not Finite(part) Then Return False
                    score(j) += part : scale += Math.Abs(part)
                Next
            Next
            For Each value As Double In score
                If Math.Abs(value) > Math.Max(0.00000001, Math.Sqrt(model.pEps)) * scale Then Return False
            Next
            Dim svd = Global.BESHStatNG.Core.Matrix.MatrixDecompositionCore.DecomposeSvd(weighted)
            Dim largest As Double = 0, smallest As Double = Double.PositiveInfinity
            For Each value As Double In svd.SingularValues
                largest = Math.Max(largest, value) : smallest = Math.Min(smallest, value)
            Next
            Return smallest > 0.0000000001 * largest AndAlso largest > 0
        End Function

        Private Shared Function GammaLikelihood(model As GLM, meaning As WeightMeaningV1, phi As Double) As Double
            Dim ll As Double = 0
            For i As Integer = 0 To model.n - 1
                Dim w As Double = model.pWeights(i)
                If w = 0 Then Continue For
                Dim shape As Double = If(meaning = WeightMeaningV1.Precision, w / phi, 1 / phi)
                Dim scale As Double = model.mu(i) / shape
                Dim density As Double = (shape - 1) * Math.Log(model.y(i)) - model.y(i) / scale - StatFunc.LogGamma(shape) - shape * Math.Log(scale)
                ll += If(meaning = WeightMeaningV1.Precision, density, w * density)
            Next
            Return ll
        End Function

        Private Shared Function Finite(value As Double) As Boolean
            Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
        End Function
    End Class
End Namespace
