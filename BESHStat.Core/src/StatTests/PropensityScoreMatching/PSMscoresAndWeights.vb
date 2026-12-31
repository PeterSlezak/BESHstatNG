Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.Matrix
Imports BESHStatNG.Core.regression

Namespace CausalInference

    Public NotInheritable Class PsmScoreDesignException
        Inherits ArgumentException
        Friend Sub New(message As String)
            MyBase.New(message)
        End Sub
    End Class

    ''' <summary>
    ''' Propensity score estimation and balancing-weight helpers.
    ''' This implementation is self-contained so it can be unit-tested without Excel-DNA or the GUI layer.
    ''' </summary>
    Public NotInheritable Class PsmPropensityEstimator
        Private Sub New()
        End Sub

        Public Shared Function Estimate(input As PsmInputData, options As PsmOptions) As PsmScoreModelResult
            Return Estimate(input, options, CancellationToken.None)
        End Function

        Friend Shared Function Estimate(input As PsmInputData, options As PsmOptions, token As CancellationToken) As PsmScoreModelResult
            token.ThrowIfCancellationRequested()
            If input Is Nothing Then Throw New ArgumentNullException("input")
            If options Is Nothing Then Throw New ArgumentNullException("options")
            input.Validate(options)

            If options.ScoreMethod = PsmScoreMethod.Supplied Then
                Return FromSupplied(input)
            End If

            Return FitLogisticRegression(input, options, token)
        End Function

        Private Shared Function FromSupplied(input As PsmInputData) As PsmScoreModelResult
            Dim n As Integer = input.RowCount
            Dim scores(n - 1) As Double
            Dim eta(n - 1) As Double
            For i As Integer = 0 To n - 1
                scores(i) = PsmMath.Clamp(input.SuppliedPropensityScores(i), 0.000000000001, 0.999999999999)
                eta(i) = PsmMath.SafeLogit(scores(i))
            Next

            Return New PsmScoreModelResult With {
                .Method = PsmScoreMethod.Supplied,
                .Scores = scores,
                .UnclippedScores = DirectCast(input.SuppliedPropensityScores.Clone(), Double()),
                .LinearPredictor = eta,
                .Converged = True,
                .Iterations = 0,
                .LogLikelihood = Double.NaN
            }
        End Function

        Public Shared Function FitLogisticRegression(input As PsmInputData, options As PsmOptions) As PsmScoreModelResult
            Return FitLogisticRegression(input, options, CancellationToken.None)
        End Function

        Private Shared Function FitLogisticRegression(input As PsmInputData, options As PsmOptions, token As CancellationToken) As PsmScoreModelResult
            Dim n As Integer = input.RowCount
            Dim pCov As Integer = input.CovariateCount
            Dim p As Integer = pCov + If(options.IncludeIntercept, 1, 0)
            If n <= p Then Throw New PsmScoreDesignException("There are not enough eligible observations to estimate the propensity score model.")

            Dim fitData(n - 1, pCov) As Double
            Dim variableNames(p - 1) As String
            Dim glmVarNames(pCov) As String
            glmVarNames(0) = "Treatment"

            If options.IncludeIntercept Then variableNames(0) = "Intercept"
            Dim variableOffset As Integer = If(options.IncludeIntercept, 1, 0)
            Dim centers(pCov - 1) As Double
            Dim scales(pCov - 1) As Double

            For i As Integer = 0 To n - 1
                fitData(i, 0) = If(input.Treatment(i) >= 0.5, 1.0, 0.0)
            Next

            For j As Integer = 0 To pCov - 1
                token.ThrowIfCancellationRequested()
                Dim covariateName As String = input.GetCovariateName(j)
                glmVarNames(j + 1) = covariateName
                variableNames(j + variableOffset) = covariateName

                Dim col(n - 1) As Double
                For i As Integer = 0 To n - 1
                    col(i) = input.Covariates(i, j)
                Next
                Dim mean As Double = If(options.StandardizeCovariates, col.Average(), 0.0)
                Dim sd As Double = If(options.StandardizeCovariates, StatFunc.stDev(col), 1.0)
                If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(sd) OrElse sd <= 0 Then sd = 1.0
                centers(j) = mean
                scales(j) = sd
                For i As Integer = 0 To n - 1
                    fitData(i, j + 1) = If(options.StandardizeCovariates, (input.Covariates(i, j) - mean) / sd, input.Covariates(i, j))
                Next
            Next
            If options.RequireFullScoreRank OrElse options.RefitAfterTrimming Then
                CheckScoreRank(fitData, options.IncludeIntercept, token)
            End If

            Dim warningList As New List(Of String)()
            Dim glm As New GLM(New Global.BESHStatNG.Core.regression.Binomial(), New Global.BESHStatNG.Core.regression.Logit())
            glm.bHosmerLemeshow = False
            glm.bComputeResiduals = False
            glm.bReturnCov = False
            glm.bIterationDetails = False
            glm.settingInputs(0.05, options.LogisticMaxIterations, options.LogisticTolerance)
            ApplyGlmRidgeOptions(glm, options, warningList)
            glm.data(fitData)
            glm.setVarNames(glmVarNames)
            glm.Fit(If(options.IncludeIntercept, 1, 0), False)
            token.ThrowIfCancellationRequested()

            If glm.results Is Nothing OrElse glm.results.Coeffs_est Is Nothing Then
                Dim msg As String = "Propensity score logistic regression did not return coefficient estimates."
                If Not String.IsNullOrWhiteSpace(glm.strError) Then msg &= " " & glm.strError.Trim()
                Throw New InvalidOperationException(msg)
            End If

            Dim scores As Double() = PsmMath.CopyVector(glm.PredictedResponses)
            Dim finalEta As Double() = PsmMath.CopyVector(glm.LinPred)
            If scores Is Nothing OrElse scores.Length <> n Then Throw New InvalidOperationException("GLM did not return a fitted propensity score for every row.")
            If finalEta Is Nothing OrElse finalEta.Length <> n Then Throw New InvalidOperationException("GLM did not return a linear predictor for every row.")
            Dim unclipped = DirectCast(scores.Clone(), Double())

            For i As Integer = 0 To n - 1
                scores(i) = PsmMath.Clamp(scores(i), 0.00000001, 0.99999999)
                If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(finalEta(i)) Then finalEta(i) = PsmMath.SafeLogit(scores(i))
            Next

            If Not glm.Converged Then warningList.Add("Propensity-score GLM did not converge within the configured iteration limit.")
            If glm.bSeparation Then warningList.Add("Complete separation was detected in the propensity-score GLM; scores and matches may be unstable.")
            If glm.bQuasiSeparation Then warningList.Add("Quasi-separation was detected in the propensity-score GLM; scores and matches may be unstable.")
            If Not String.IsNullOrWhiteSpace(glm.strError) Then warningList.Add(glm.strError.Trim())
            If scores.Min() < 0.01 OrElse scores.Max() > 0.99 Then warningList.Add("Some estimated propensity scores are close to 0 or 1; overlap and weight stability should be checked.")

            Return New PsmScoreModelResult With {
                .Method = PsmScoreMethod.LogisticRegression,
                .Scores = scores,
                .UnclippedScores = unclipped,
                .PredictorCenters = centers,
                .PredictorScales = scales,
                .LinearPredictor = finalEta,
                .Coefficients = PsmMath.CopyVector(glm.results.Coeffs_est),
                .StandardErrors = PsmMath.CopyVector(glm.results.Coeffs_SEs),
                .VariableNames = variableNames,
                .Converged = glm.Converged,
                .SeparationDetected = glm.bSeparation OrElse glm.bQuasiSeparation,
                .Iterations = glm.pIRLSiterations,
                .LogLikelihood = glm.LogLikelihoodUnscaled,
                .Warnings = warningList
            }
        End Function

        Private Shared Sub CheckScoreRank(fitData As Double(,), intercept As Boolean, token As CancellationToken)
            Dim width = fitData.GetLength(1) - 1 + If(intercept, 1, 0)
            Dim rankData(fitData.GetLength(0) - 1, width - 1) As Double
            If intercept Then
                For i As Integer = 0 To rankData.GetLength(0) - 1
                    rankData(i, 0) = 1.0R
                Next
            End If
            For j As Integer = 1 To fitData.GetUpperBound(1)
                Dim maximum As Double = 0.0R
                For i As Integer = 0 To fitData.GetUpperBound(0)
                    Dim value = fitData(i, j)
                    If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(value) Then
                        Throw New PsmScoreDesignException("An expanded predictor has non-finite model values.")
                    End If
                    maximum = Math.Max(maximum, Math.Abs(value))
                Next
                If maximum = 0.0R Then Throw New PsmScoreDesignException("An expanded predictor has no remaining level or variation.")
                For i As Integer = 0 To fitData.GetUpperBound(0)
                    rankData(i, j - If(intercept, 0, 1)) = fitData(i, j) / maximum
                Next
            Next
            Dim singularValues = MatrixDecompositionCore.DecomposeSvd(rankData, token).SingularValues
            Const machineEpsilon As Double = 0.00000000000000022204460492503131R
            Dim tolerance = machineEpsilon * Math.Max(rankData.GetLength(0), width) * singularValues.Max()
            If singularValues.Count(Function(value) value > tolerance) < width Then
                Throw New PsmScoreDesignException("The propensity model has aliased terms or a category lost after trimming. Remove redundant terms or relax the filter.")
            End If
        End Sub

        Private Shared Sub ApplyGlmRidgeOptions(glm As GLM, options As PsmOptions, warnings As List(Of String))
            If glm Is Nothing OrElse options Is Nothing Then Return
            If options.LogisticRidgePenalty <= 0 Then Return

            Try
                glm.WlsRidgePenalty = options.LogisticRidgePenalty
                glm.WlsRidgeExcludeIntercept = True
            Catch ex As Exception
                warnings.Add("Could not apply GLM ridge penalty for PSM logistic fitting: " & ex.Message)
            End Try
        End Sub
    End Class

    Public NotInheritable Class PsmWeightEngine
        Private Sub New()
        End Sub

        Public Shared Function ComputeBalancingWeights(input As PsmInputData, scores As Double(), options As PsmOptions) As Double()
            Return ComputeBalancingWeights(input, scores, options, Nothing)
        End Function

        Friend Shared Function ComputeBalancingWeights(input As PsmInputData, scores As Double(), options As PsmOptions,
                                                         eligible As Boolean()) As Double()
            If input Is Nothing Then Throw New ArgumentNullException("input")
            If scores Is Nothing OrElse scores.Length <> input.RowCount Then Throw New ArgumentException("Scores must match input row count.")
            If options Is Nothing Then Throw New ArgumentNullException("options")
            If options.Estimand = PsmEstimand.ATM Then Throw New ArgumentException("ATM requires subclasses or coarsened exact cells.", NameOf(options))

            Dim n As Integer = input.RowCount
            Dim weights(n - 1) As Double
            For i As Integer = 0 To n - 1
                Dim raw = scores(i)
                'Clipping stabilizes inverse denominators. It never changes scientific trimming or overlap weights.
                Dim p As Double = PsmMath.Clamp(raw, 0.00000001, 0.99999999)
                Dim treated As Boolean = input.Treatment(i) >= 0.5
                If If(eligible IsNot Nothing, Not eligible(i), raw < options.TrimPropensityLower OrElse raw > options.TrimPropensityUpper) Then
                    weights(i) = 0.0
                Else
                    Select Case options.Estimand
                        Case PsmEstimand.ATE
                            weights(i) = If(treated, 1.0 / p, 1.0 / (1.0 - p))
                        Case PsmEstimand.ATT
                            weights(i) = If(treated, 1.0, p / (1.0 - p))
                        Case PsmEstimand.ATC
                            weights(i) = If(treated, (1.0 - p) / p, 1.0)
                        Case PsmEstimand.ATO
                            weights(i) = If(treated, 1.0 - raw, raw)
                        Case Else
                            weights(i) = 1.0
                    End Select
                End If
            Next

            If options.NormalizeWeightsToSampleSize Then PsmEligibility.NormalizePositiveWeights(input, weights)
            Return weights
        End Function
    End Class

End Namespace
