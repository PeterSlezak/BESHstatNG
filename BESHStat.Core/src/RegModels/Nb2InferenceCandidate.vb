Option Explicit On
Option Strict On

Imports System
Imports BESHStatNG.Core.regression


    ''' <summary>Detached curvature report. Arbitrary power weights do not imply sampling covariance.</summary>
    Public NotInheritable Class Nb2InferenceCandidate
        Private ReadOnly pInformation As Double(,)
        Private ReadOnly pCovariance As Double(,)
        Private ReadOnly pBeta As Double()
        Public ReadOnly Property Alpha As Double
        Public ReadOnly Property LogLikelihood As Double
        Public ReadOnly Property UnitWeights As Boolean
        Public ReadOnly Property PositiveRows As Integer
        Public ReadOnly Property TotalWeight As Double
        Public ReadOnly Property ParameterCount As Integer
        Public ReadOnly Property CurvatureStatus As String
        Public ReadOnly Property SamplingStatus As String
        Public ReadOnly Property AlphaStandardError As Double
        Public ReadOnly Property LogAlphaStandardError As Double
        Public ReadOnly Property AIC As Double
        Public ReadOnly Property BIC As Double
        Public ReadOnly Property ObjectiveCriterion As Double
        Public ReadOnly Property LRStatus As String = "UNAVAILABLE_NULL_DISPERSION_NOT_REFITTED"
        Public ReadOnly Property AICcStatus As String = "UNAVAILABLE_NB2_SMALL_SAMPLE_CORRECTION_NOT_ESTABLISHED"
        Public ReadOnly Property PredictionStatus As String = "MEAN_AVAILABLE; UNCERTAINTY_CONDITIONAL_ASYMPTOTIC_ONLY"

        ''' <summary>Joint-observed normal-Wald mean contrast. Sampling inference is withheld for arbitrary power weights.</summary>
        Public Function CoefficientContrast(coefficients As Double(), confidenceAlpha As Double) As Nb2ContrastCandidate
            If coefficients Is Nothing OrElse coefficients.Length <> pBeta.Length Then Throw New ArgumentException("Contrast dimension must match fitted beta.")
            If Not (confidenceAlpha > 0.0 AndAlso confidenceAlpha < 1.0) Then Throw New ArgumentOutOfRangeException(NameOf(confidenceAlpha))
            Dim estimate As Double = 0.0, variance As Double = 0.0
            For i As Integer = 0 To pBeta.Length - 1
                If Double.IsNaN(coefficients(i)) OrElse Double.IsInfinity(coefficients(i)) Then Throw New ArgumentException("Contrast coefficients must be finite.")
                estimate += coefficients(i) * pBeta(i)
                For j As Integer = 0 To pBeta.Length - 1
                    variance += coefficients(i) * pCovariance(i, j) * coefficients(j)
                Next
            Next
            Return New Nb2ContrastCandidate(estimate, variance, confidenceAlpha, UnitWeights)
        End Function

        ''' <summary>Log-link mean prediction; the supplied full design includes the intercept. No observation prediction interval is asserted.</summary>
        Public Function MeanPrediction(fullDesign As Double(), offset As Double, confidenceAlpha As Double) As Nb2MeanPredictionCandidate
            If Double.IsNaN(offset) OrElse Double.IsInfinity(offset) Then Throw New ArgumentException("Prediction offset must be finite.")
            Dim contrast As Nb2ContrastCandidate = CoefficientContrast(fullDesign, confidenceAlpha)
            Return New Nb2MeanPredictionCandidate(contrast, offset, UnitWeights)
        End Function

        Friend Sub New(beta As Double(), alphaValue As Double, likelihood As Double, total As Double,
                       positive As Integer, unit As Boolean, information As Double(,), covariance As Double(,))
            pBeta = DirectCast(beta.Clone(), Double())
            pInformation = DirectCast(information.Clone(), Double(,))
            pCovariance = DirectCast(covariance.Clone(), Double(,))
            Alpha = alphaValue : LogLikelihood = likelihood : TotalWeight = total
            PositiveRows = positive : UnitWeights = unit : ParameterCount = beta.Length + 1
            CurvatureStatus = "JOINT_OBSERVED_INFORMATION_IN_BETA_AND_ALPHA; LOCAL_INTERIOR"
            SamplingStatus = If(unit, "ASYMPTOTIC_IID_NB2_CONDITIONAL_ON_MODEL_AND_LOCAL_FIT", "POWER_OBJECTIVE_CURVATURE_ONLY; SAMPLING_VARIANCE_UNAVAILABLE")
            AlphaStandardError = Math.Sqrt(covariance(beta.Length, beta.Length))
            LogAlphaStandardError = AlphaStandardError / alphaValue
            ObjectiveCriterion = -2.0 * likelihood + 2.0 * ParameterCount
            AIC = If(unit, ObjectiveCriterion, Double.NaN)
            BIC = If(unit, -2.0 * likelihood + Math.Log(positive) * ParameterCount, Double.NaN)
        End Sub
        Public ReadOnly Property Coefficients As Double()
            Get
                Return DirectCast(pBeta.Clone(), Double())
            End Get
        End Property
        Public ReadOnly Property JointInformation As Double(,)
            Get
                Return DirectCast(pInformation.Clone(), Double(,))
            End Get
        End Property
        Public ReadOnly Property JointCovariance As Double(,)
            Get
                Return DirectCast(pCovariance.Clone(), Double(,))
            End Get
        End Property
        Public Function ToTable() As Object(,)
            Dim r(12 + pBeta.Length, 3) As Object
            r(0, 0) = "Field" : r(0, 1) = "Estimate" : r(0, 2) = "CurvatureStandardError" : r(0, 3) = "Status"
            r(1, 0) = "ReportVersion" : r(1, 1) = "BESH.NB2.JOINT_OBSERVED/1" : r(1, 3) = CurvatureStatus
            r(2, 0) = "WeightedLogLikelihood" : r(2, 1) = LogLikelihood : r(2, 3) = "SUM_W_LOG_FULL_NB2_MASS"
            r(3, 0) = "Alpha" : r(3, 1) = Alpha : r(3, 2) = AlphaStandardError : r(3, 3) = SamplingStatus
            r(4, 0) = "LogAlpha" : r(4, 1) = Math.Log(Alpha) : r(4, 2) = LogAlphaStandardError : r(4, 3) = "DELTA_TRANSFORM; NO_BOUNDARY_INFERENCE"
            r(5, 0) = "AIC" : r(5, 1) = Available(AIC) : r(5, 3) = If(UnitWeights, "IID_LOCAL_FIT_CRITERION", "UNAVAILABLE_WEIGHT_SAMPLING_MEANING")
            r(6, 0) = "BIC" : r(6, 1) = Available(BIC) : r(6, 3) = If(UnitWeights, "N_POSITIVE_UNIT_ROWS", "UNAVAILABLE_EFFECTIVE_SAMPLE_SIZE")
            r(7, 0) = "AICc" : r(7, 1) = "UNAVAILABLE" : r(7, 3) = AICcStatus
            r(8, 0) = "WeightedObjectiveCriterion" : r(8, 1) = ObjectiveCriterion : r(8, 3) = "-2_SUM_W_LOG_F_PLUS_2K; NO_AUTOMATIC_SAMPLING_INTERPRETATION"
            r(9, 0) = "LikelihoodRatioInference" : r(9, 1) = "UNAVAILABLE" : r(9, 3) = LRStatus
            r(10, 0) = "Prediction" : r(10, 3) = PredictionStatus
            r(11, 0) = "TotalWeight" : r(11, 1) = TotalWeight : r(11, 3) = "OBJECTIVE_SCALE; NOT_EFFECTIVE_SAMPLE_SIZE"
            r(12, 0) = "PositiveRows" : r(12, 1) = PositiveRows : r(12, 3) = "ZERO_WEIGHT_ROWS_OMITTED"
            For j As Integer = 0 To pBeta.Length - 1
                r(13 + j, 0) = "Beta" & j.ToString(Globalization.CultureInfo.InvariantCulture)
                r(13 + j, 1) = pBeta(j) : r(13 + j, 2) = Math.Sqrt(pCovariance(j, j)) : r(13 + j, 3) = SamplingStatus
            Next
            Return r
        End Function
        Private Shared Function Available(value As Double) As Object
            Return If(Double.IsNaN(value) OrElse Double.IsInfinity(value), CType("UNAVAILABLE", Object), value)
        End Function
    End Class

    Public NotInheritable Class Nb2ContrastCandidate
        Public ReadOnly Property Estimate As Double
        Public ReadOnly Property CurvatureStandardError As Double
        Public ReadOnly Property Lower As Double
        Public ReadOnly Property Upper As Double
        Public ReadOnly Property TwoSidedP As Double
        Public ReadOnly Property Status As String
        Public ReadOnly Property SamplingIntervalAvailable As Boolean
        Friend Sub New(value As Double, variance As Double, confidenceAlpha As Double, sampling As Boolean)
            If Double.IsNaN(value) OrElse Double.IsInfinity(value) Then Throw New InvalidOperationException("NB2 contrast estimate is not representable.")
            Estimate = value
            CurvatureStandardError = If(variance >= 0.0, Math.Sqrt(variance), Double.NaN)
            Dim qualified As Boolean = sampling AndAlso CurvatureStandardError > 0.0 AndAlso Not Double.IsInfinity(CurvatureStandardError)
            Status = If(qualified, "JOINT_OBSERVED_NORMAL_WALD_CONDITIONAL_ON_IID_MODEL_AND_LOCAL_FIT", "UNAVAILABLE_SAMPLING_INFERENCE; OBJECTIVE_CURVATURE_ONLY")
            Dim tail As Double = confidenceAlpha / 2.0
            If tail <= 0.0 Then Throw New InvalidOperationException("Requested confidence level is outside the representable normal quantile domain.")
            Dim critical As Double = -Global.BESHStatNG.Core.distributions.NormSInv(tail)
            If Double.IsNaN(critical) OrElse Double.IsInfinity(critical) Then Throw New InvalidOperationException("Requested confidence level is outside the representable normal quantile domain.")
            Lower = If(qualified, Estimate - critical * CurvatureStandardError, Double.NaN)
            Upper = If(qualified, Estimate + critical * CurvatureStandardError, Double.NaN)
            TwoSidedP = If(qualified, 2.0 * Global.BESHStatNG.Core.distributions.PNorm(-Math.Abs(Estimate / CurvatureStandardError)), Double.NaN)
            If qualified AndAlso (Double.IsNaN(Lower) OrElse Double.IsInfinity(Lower) OrElse Double.IsNaN(Upper) OrElse Double.IsInfinity(Upper) OrElse Double.IsNaN(TwoSidedP)) Then
                Throw New InvalidOperationException("NB2 contrast uncertainty is not representable.")
            End If
            SamplingIntervalAvailable = qualified
        End Sub
    End Class

    Public NotInheritable Class Nb2MeanPredictionCandidate
        Public ReadOnly Property Mean As Double
        Public ReadOnly Property MeanVariance As Double
        Public ReadOnly Property Lower As Double
        Public ReadOnly Property Upper As Double
        Public ReadOnly Property Status As String
        Friend Sub New(contrast As Nb2ContrastCandidate, offset As Double, sampling As Boolean)
            sampling = sampling AndAlso contrast.SamplingIntervalAvailable
            Mean = Math.Exp(contrast.Estimate + offset)
            MeanVariance = If(sampling, Mean * Mean * contrast.CurvatureStandardError * contrast.CurvatureStandardError, Double.NaN)
            Lower = If(sampling, Math.Exp(contrast.Lower + offset), Double.NaN)
            Upper = If(sampling, Math.Exp(contrast.Upper + offset), Double.NaN)
            Status = If(sampling, "JOINT_OBSERVED_DELTA_MEAN_VARIANCE_LOG_WALD_CI; NO_OBSERVATION_INTERVAL", "MEAN_ONLY; SAMPLING_UNCERTAINTY_UNAVAILABLE")
            If Double.IsNaN(Mean) OrElse Double.IsInfinity(Mean) OrElse Double.IsInfinity(MeanVariance) OrElse Double.IsInfinity(Upper) Then
                Throw New InvalidOperationException("NB2 prediction or uncertainty is not representable.")
            End If
        End Sub
    End Class

    Partial Public Class GLM_NB
        Public Function GetJointInferenceCandidate() As Nb2InferenceCandidate
            If Not pNbPrivateWorker Then Return GetCompletedConsumerCandidate().CreateJointInferenceReport()
            Dim model As GLM = pNBglm, alphaValue As Double = model.pFamily.pdAlpha
            Dim information(p, p) As Double, positive As Integer = 0, unit As Boolean = True
            For i As Integer = 0 To n - 1
                Dim wi As Double = pWeights(i)
                If wi = 0.0 Then Continue For
                positive += 1 : unit = unit AndAlso wi = 1.0
                Dim yy As Double = model.y(i), mm As Double = model.mu(i), denom As Double = 1.0 + alphaValue * mm
                For j As Integer = 0 To p - 1
                    For k As Integer = 0 To p - 1
                        information(j, k) += wi * model.x(i, j) * model.x(i, k) * mm * (1.0 + alphaValue * yy) / (denom * denom)
                    Next
                    Dim cross As Double = wi * model.x(i, j) * mm * (yy - mm) / (denom * denom)
                    information(j, p) += cross : information(p, j) += cross
                Next
                Dim sum As Double = 0.0, correction As Double = 0.0
                For j As Integer = 1 To Convert.ToInt32(yy) - 1
                    NegativeBinomialAdd(sum, correction, (j / (1.0 + j * alphaValue)) ^ 2)
                Next
                Dim b As Double, c As Double : NegativeBinomialRatios(alphaValue * mm, b, c)
                information(p, p) += wi * (sum - mm ^ 3 * c - yy * mm * mm / (denom * denom))
            Next
            Dim fault As Integer = 0, chol As Double(,) = Global.BESHStatNG.Core.Matrix.MatrixFactorizationCore.Cholesky(information, fault, False)
            If fault <> 0 Then Throw New InvalidOperationException("NB2 joint observed information unavailable.")
            Dim covariance(p, p) As Double
            For j As Integer = 0 To p
                Dim basis(p) As Double : basis(j) = 1.0
                Dim solution As Double() = Global.BESHStatNG.Core.Matrix.MatrixFactorizationCore.CholeskySolve(chol, basis)
                For k As Integer = 0 To p
                    If Double.IsNaN(solution(k)) OrElse Double.IsInfinity(solution(k)) Then Throw New InvalidOperationException("NB2 joint covariance nonfinite.")
                    covariance(k, j) = solution(k)
                Next
            Next
            Return New Nb2InferenceCandidate(model.results.Coeffs_est, alphaValue, pNb9WeightedLogLikelihood,
                                               pNb9TotalWeight, positive, unit, information, covariance)
        End Function
    End Class
