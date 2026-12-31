Option Explicit On
Option Strict On

Imports System
Imports System.Linq

Namespace CausalInference
    ''' <summary>The weights and effect used for the selected design in both worksheet hosts.</summary>
    Public NotInheritable Class PsmFinalDesign
        Public Const ReusedSubjectReason As String = "Independent-set uncertainty is unavailable when a subject appears in more than one matched set."
        Public Const TooFewMatchedSetsReason As String = "At least two independent matched sets are required for an interval."

        Private Sub New(weights As Double(), strata As Integer(), pairMatching As Boolean, reuse As Boolean,
                        effect As PsmEffectResult, reason As String)
            Me.Weights = weights
            Me.Strata = strata
            Me.PairMatching = pairMatching
            ReusesRecords = reuse
            Me.Effect = effect
            InferenceUnavailableReason = reason
        End Sub

        Public ReadOnly Property Weights As Double()
        Public ReadOnly Property Strata As Integer()
        Public ReadOnly Property PairMatching As Boolean
        Public ReadOnly Property ReusesRecords As Boolean
        Public ReadOnly Property Effect As PsmEffectResult
        Public ReadOnly Property InferenceUnavailableReason As String
        Public ReadOnly Property BalanceSample As PsmBalanceSample
            Get
                Return If(PairMatching, PsmBalanceSample.AfterMatching, PsmBalanceSample.AfterWeighting)
            End Get
        End Property

        Public Shared Function Create(input As PsmInputData, fit As PsmComprehensiveResult,
                                      Optional subclassWeights As Double() = Nothing,
                                      Optional subclassStrata As Integer() = Nothing) As PsmFinalDesign
            Dim result = fit.Result
            Dim options = result.Options
            Select Case fit.RunMethod
                Case PsmBackendRunMethod.StandardNearestNeighbor, PsmBackendRunMethod.OptimalPairMatching
                    Dim reused = PsmOutcomeAnalysis.HasReusedSubjects(result.Matches)
                    Dim reason = If(reused, ReusedSubjectReason,
                        If(result.MatchedEffect IsNot Nothing AndAlso result.MatchedEffect.MatchedSets < 2, TooFewMatchedSetsReason, Nothing))
                    If reason IsNot Nothing Then WithholdUncertainty(result.MatchedEffect, reason)
                    Return New PsmFinalDesign(result.MatchingWeights, Nothing, True, reused, result.MatchedEffect, reason)
                Case PsmBackendRunMethod.StandardSubclassification
                    Dim weights = subclassWeights
                    Dim strata = subclassStrata
                    If weights Is Nothing Then
                        weights = PsmSubclassificationEngine.BuildSubclassWeights(input, result.ScoreModel.Scores,
                            result.Subclasses, options.Estimand, strata, options.NormalizeWeightsToSampleSize)
                    End If
                    Dim effect = PsmOutcomeAnalysis.EstimateWeightedEffect(input, weights, options)
                    Const reason As String = "Analytic uncertainty is unavailable for subclassification."
                    If effect IsNot Nothing Then effect.Method = "Subclass-adjusted mean difference"
                    WithholdUncertainty(effect, reason)
                    Return New PsmFinalDesign(weights, strata, False, False, effect, reason)
                Case PsmBackendRunMethod.CoarsenedExactMatching
                    Const reason As String = "Analytic uncertainty is unavailable for coarsened exact matching."
                    WithholdUncertainty(result.WeightedEffect, reason)
                    Return New PsmFinalDesign(result.BalancingWeights, fit.CoarsenedExactResult?.RowStratumIds,
                                              False, False, result.WeightedEffect, reason)
                Case PsmBackendRunMethod.WeightingOnly
                    Dim reason = If(options.ScoreMethod = PsmScoreMethod.Supplied, Nothing,
                                    "Analytic uncertainty is unavailable when the propensity scores are fitted.")
                    If reason Is Nothing AndAlso result.WeightedEffect IsNot Nothing AndAlso
                        Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(result.WeightedEffect.StandardError) Then
                        reason = "Analytic uncertainty requires valid weighted outcome variances in both treatment arms."
                    End If
                    If reason IsNot Nothing Then WithholdUncertainty(result.WeightedEffect, reason)
                    Return New PsmFinalDesign(result.BalancingWeights, Nothing, False, False, result.WeightedEffect, reason)
                Case Else
                    Throw New ArgumentOutOfRangeException(NameOf(fit), "Unsupported propensity-score design.")
            End Select
        End Function

        Public Shared Sub WithholdUncertainty(effect As PsmEffectResult, reason As String)
            If effect Is Nothing Then Return
            effect.StandardError = Double.NaN
            effect.LowerConfidenceLimit = Double.NaN
            effect.UpperConfidenceLimit = Double.NaN
            If Not effect.Warnings.Contains(reason) Then effect.Warnings.Add(reason)
        End Sub

        Public Shared Function AipwUnavailableReason(input As PsmInputData, fit As PsmComprehensiveResult) As String
            If input.Outcome Is Nothing Then Return "An outcome is required for augmented weighting."
            Dim result = fit.Result
            Dim options = result.Options
            If fit.RunMethod <> PsmBackendRunMethod.WeightingOnly OrElse options.TrimPropensityLower > 0 OrElse
                options.TrimPropensityUpper < 1 OrElse options.CommonSupport <> PsmCommonSupportMode.None OrElse
                input.ExactGroupLabels IsNot Nothing OrElse
                result.Observations.Any(Function(point) Not point.IncludedByTrimming OrElse Not point.IncludedByCommonSupport) Then
                Return "Augmented weighting requires an untrimmed weighting design without exact-group or support restrictions."
            End If
            If options.ScoreMethod = PsmScoreMethod.Supplied AndAlso
                input.SuppliedPropensityScores.Any(Function(score) score <= 0.0R OrElse score >= 1.0R) Then
                Return "Augmented weighting requires supplied probabilities strictly between zero and one."
            End If
            Select Case options.Estimand
                Case PsmEstimand.ATT, PsmEstimand.ATC, PsmEstimand.ATE, PsmEstimand.ATO
                    Return Nothing
                Case Else
                    Return "Augmented weighting is unavailable for the selected estimand."
            End Select
        End Function
    End Class
End Namespace
