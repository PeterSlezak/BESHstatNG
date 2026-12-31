Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.AppInfrastructure

Namespace CausalInference
    Public NotInheritable Class PsmEligibilityException
        Inherits ArgumentException
        Friend Sub New(code As String, message As String)
            MyBase.New(message)
            Me.Code = code
        End Sub
        Public ReadOnly Property Code As String
    End Class

    ''' <summary>One unmodified row axis for score fitting, eligibility and all retained designs.</summary>
    Friend NotInheritable Class PsmEligibility
        Private Sub New()
        End Sub

        Friend Shared Function Prepare(input As PsmInputData, options As PsmOptions, token As CancellationToken) As PsmResult
            Dim initial = PsmPropensityEstimator.Estimate(input, options, token)
            Dim observations = BuildObservations(input, initial, options, token)
            Dim result As New PsmResult With {.Options = options, .ScoreModel = initial,
                .OriginalScoreModel = initial, .Observations = observations}
            result.Warnings.AddRange(initial.Warnings)
            If Not options.RefitAfterTrimming Then Return result
            If Not initial.Converged OrElse initial.SeparationDetected Then
                Throw New PsmEligibilityException("initial-score", "The initial propensity score fit did not qualify for trimming and refitting.")
            End If
            Dim kept = EligibleRows(result)
            If kept.Length = input.RowCount Then Return result
            If Not kept.Any(Function(row) input.Treatment(row) = 1.0R) OrElse Not kept.Any(Function(row) input.Treatment(row) = 0.0R) Then
                Throw New PsmEligibilityException("refit-no-arms", "Trimming and support must retain both treatment arms before refitting.")
            End If
            Dim refitted As PsmScoreModelResult
            Try
                refitted = PsmPropensityEstimator.Estimate(SelectRows(input, kept), options, token)
            Catch ex As PsmScoreDesignException
                Throw New PsmEligibilityException("refit-design", ex.Message)
            Catch ex As InvalidOperationException
                Throw New PsmEligibilityException("refit-failed", "The retained score model could not be refitted. Relax trimming or revise the model.")
            End Try
            If Not refitted.Converged OrElse refitted.SeparationDetected Then
                Throw New PsmEligibilityException("refit-failed", "The retained score model did not converge or shows separation. Relax trimming or revise the model.")
            End If
            SetDesignScores(observations, refitted, kept)
            result.RefittedScoreModel = refitted
            Dim clipped = DirectCast(initial.Scores.Clone(), Double())
            For i As Integer = 0 To kept.Length - 1
                clipped(kept(i)) = refitted.Scores(i)
            Next
            result.ScoreModel = ScoreModelOnAxis(refitted, observations, clipped)
            result.Warnings.AddRange(refitted.Warnings)
            Return result
        End Function

        Friend Shared Function BuildObservations(input As PsmInputData, model As PsmScoreModelResult, options As PsmOptions,
                                                 token As CancellationToken) As List(Of PsmObservation)
            Dim observations = PsmMatchingEngine.BuildUnrestrictedObservations(input, model)
            SetDesignScores(observations, model, Enumerable.Range(0, input.RowCount).ToArray())
            For Each row In observations
                row.IncludedByTrimming = row.PropensityScore >= options.TrimPropensityLower AndAlso row.PropensityScore <= options.TrimPropensityUpper
            Next
            Dim groups = observations.Where(Function(row) row.IncludedByTrimming).
                GroupBy(Function(row) row.ExactGroupKey, StringComparer.Ordinal)
            For Each group In groups
                token.ThrowIfCancellationRequested()
                ApplyGroupSupport(group, options.CommonSupport, input.ExactGroupLabels IsNot Nothing)
            Next
            Return observations
        End Function

        Private Shared Function ScoreModelOnAxis(model As PsmScoreModelResult, observations As List(Of PsmObservation), scores As Double()) As PsmScoreModelResult
            Return New PsmScoreModelResult With {
                .Method = model.Method, .Scores = scores,
                .UnclippedScores = observations.Select(Function(row) row.PropensityScore).ToArray(),
                .LinearPredictor = observations.Select(Function(row) row.LogitPropensityScore).ToArray(),
                .Coefficients = model.Coefficients, .StandardErrors = model.StandardErrors, .VariableNames = model.VariableNames,
                .Converged = model.Converged, .SeparationDetected = model.SeparationDetected,
                .Iterations = model.Iterations, .LogLikelihood = model.LogLikelihood,
                .PredictorCenters = model.PredictorCenters, .PredictorScales = model.PredictorScales,
                .Warnings = model.Warnings}
        End Function

        Private Shared Sub SetDesignScores(observations As List(Of PsmObservation), model As PsmScoreModelResult, rows As Integer())
            Dim raw = If(model.UnclippedScores, model.Scores)
            For index As Integer = 0 To rows.Length - 1
                Dim row = observations(rows(index))
                row.PropensityScore = raw(index)
                row.LogitPropensityScore = If(model.LinearPredictor Is Nothing OrElse model.LinearPredictor.Length <> rows.Length,
                    PsmMath.SafeLogit(raw(index)), model.LinearPredictor(index))
            Next
        End Sub

        Private Shared Sub ApplyGroupSupport(group As IEnumerable(Of PsmObservation), mode As PsmCommonSupportMode, exact As Boolean)
            Dim treated = group.Where(Function(row) row.Treated).Select(Function(row) row.PropensityScore).ToArray()
            Dim control = group.Where(Function(row) Not row.Treated).Select(Function(row) row.PropensityScore).ToArray()
            If treated.Length = 0 OrElse control.Length = 0 Then
                For Each row In group
                    If exact Then
                        row.IncludedByExactRestriction = False
                    ElseIf mode <> PsmCommonSupportMode.None Then
                        row.IncludedByCommonSupport = False
                    End If
                Next
                Return
            End If
            If mode = PsmCommonSupportMode.None Then Return
            Dim minT = treated.Min()
            Dim maxT = treated.Max()
            Dim minC = control.Min()
            Dim maxC = control.Max()
            For Each row In group
                Dim score = row.PropensityScore
                Select Case mode
                    Case PsmCommonSupportMode.DropOutsideOverlapRange
                        row.IncludedByCommonSupport = score >= Math.Max(minT, minC) AndAlso score <= Math.Min(maxT, maxC)
                    Case PsmCommonSupportMode.DropTreatedOutsideControlRange
                        row.IncludedByCommonSupport = Not row.Treated OrElse (score >= minC AndAlso score <= maxC)
                    Case PsmCommonSupportMode.DropControlsOutsideTreatedRange
                        row.IncludedByCommonSupport = row.Treated OrElse (score >= minT AndAlso score <= maxT)
                End Select
            Next
            If exact AndAlso (Not group.Any(Function(row) row.Treated AndAlso row.IncludedByCommonSupport) OrElse
                Not group.Any(Function(row) Not row.Treated AndAlso row.IncludedByCommonSupport)) Then
                For Each row In group
                    row.IncludedByExactRestriction = False
                Next
            End If
        End Sub

        Friend Shared Function EligibleRows(result As PsmResult) As Integer()
            Return result.Observations.Where(Function(row) row.IsEligible).Select(Function(row) row.RowIndex).ToArray()
        End Function

        Friend Shared Function SelectRows(input As PsmInputData, rows As Integer()) As PsmInputData
            Dim matrix(rows.Length - 1, input.CovariateCount - 1) As Double
            For i As Integer = 0 To rows.Length - 1
                For j As Integer = 0 To input.CovariateCount - 1
                    matrix(i, j) = input.Covariates(rows(i), j)
                Next
            Next
            Return New PsmInputData With {.Treatment = rows.Select(Function(row) input.Treatment(row)).ToArray(),
                .Covariates = matrix, .CovariateNames = input.CovariateNames, .Ids = rows.Select(Function(row) input.GetId(row)).ToArray(),
                .Outcome = If(input.Outcome Is Nothing, Nothing, rows.Select(Function(row) input.Outcome(row)).ToArray()),
                .ExactGroupLabels = If(input.ExactGroupLabels Is Nothing, Nothing, rows.Select(Function(row) input.ExactGroupLabels(row)).ToArray()),
                .ExactGroupKeys = If(input.ExactGroupKeys Is Nothing, Nothing, rows.Select(Function(row) input.ExactGroupKeys(row)).ToArray()),
                .SuppliedPropensityScores = If(input.SuppliedPropensityScores Is Nothing, Nothing,
                    rows.Select(Function(row) input.SuppliedPropensityScores(row)).ToArray())}
        End Function

        Friend Shared Function FinalScores(result As PsmResult) As Double()
            Return result.Observations.Select(Function(row) row.PropensityScore).ToArray()
        End Function

        Friend Shared Sub BuildSubclasses(input As PsmInputData, result As PsmResult, token As CancellationToken)
            Dim options = result.Options
            Dim retained = result.Observations.Where(Function(row) row.IsEligible).
                GroupBy(Function(row) row.ExactGroupKey, StringComparer.Ordinal)
            Dim weights(input.RowCount - 1) As Double
            Dim ids(input.RowCount - 1) As Integer
            For Each group In retained
                token.ThrowIfCancellationRequested()
                Dim rows = group.Select(Function(value) value.RowIndex).ToArray()
                Dim data = SelectRows(input, rows)
                Dim scores = group.Select(Function(value) value.PropensityScore).ToArray()
                Dim strata = PsmSubclassificationEngine.BuildDesignSubclasses(data, scores, options)
                Dim localIds As Integer() = Nothing
                Dim localWeights = PsmSubclassificationEngine.BuildSubclassWeights(data, scores, strata, options.Estimand, localIds)
                Dim offset = result.Subclasses.Count
                For i As Integer = 0 To rows.Length - 1
                    weights(rows(i)) = localWeights(i)
                    If localIds(i) > 0 Then ids(rows(i)) = localIds(i) + offset
                Next
                For Each stratum In strata
                    stratum.Stratum += offset
                    result.Subclasses.Add(stratum)
                Next
            Next
            If options.NormalizeWeightsToSampleSize Then NormalizePositiveWeights(input, weights)
            PsmSubclassificationEngine.NormalizeSubclassMasses(result.Subclasses, options.Estimand)
            result.SubclassWeights = weights
            result.SubclassIds = ids
            result.SubclassificationEffect = PsmSubclassificationEngine.EstimateEffect(result.Subclasses, options)
        End Sub

        Friend Shared Function BuildCem(input As PsmInputData, result As PsmResult, selected As PsmCoarseningSpec) As PsmCoarsenedExactResult
            Dim kept = EligibleRows(result)
            Dim weights(input.RowCount - 1) As Double
            Dim ids = Enumerable.Repeat(-1, input.RowCount).ToArray()
            If kept.Length = 0 Then Return New PsmCoarsenedExactResult With {
                .Weights = weights, .RowStratumIds = ids, .DroppedRows = input.RowCount}
            Dim spec As New PsmCoarseningSpec With {.Estimand = result.Options.Estimand,
                .NormalizeWeightsToSampleSize = result.Options.NormalizeWeightsToSampleSize}
            If selected IsNot Nothing Then
                spec.BinCounts = selected.BinCounts
                spec.CutPoints = selected.CutPoints
                spec.IncludePropensityScore = selected.IncludePropensityScore
                spec.PropensityScoreBins = selected.PropensityScoreBins
                spec.DefaultCovariateBins = selected.DefaultCovariateBins
                spec.DropUnmatchedStrata = selected.DropUnmatchedStrata
            End If
            Dim output = PsmAdvancedMatching.BuildCoarsenedExactWeights(SelectRows(input, kept),
                kept.Select(Function(row) result.Observations(row).PropensityScore).ToArray(), spec)
            For i As Integer = 0 To kept.Length - 1
                weights(kept(i)) = output.Weights(i)
                ids(kept(i)) = output.RowStratumIds(i)
            Next
            output.Weights = weights
            output.RowStratumIds = ids
            output.DroppedRows = input.RowCount - output.RetainedRows
            Return output
        End Function

        Friend Shared Sub NormalizePositiveWeights(input As PsmInputData, weights As Double())
            Dim totals(1) As Double
            Dim counts(1) As Integer
            For i As Integer = 0 To weights.Length - 1
                If weights(i) <= 0.0R Then Continue For
                Dim arm = CInt(input.Treatment(i))
                totals(arm) += weights(i)
                counts(arm) += 1
            Next
            For i As Integer = 0 To weights.Length - 1
                If weights(i) <= 0.0R Then Continue For
                Dim arm = CInt(input.Treatment(i))
                weights(i) *= counts(arm) / totals(arm)
            Next
        End Sub

        Friend Shared Function CaliperDivisor(rows As IEnumerable(Of PsmObservation), scale As PsmCaliperScale, optimal As Boolean) As Double?
            Dim values As IEnumerable(Of Double)
            Select Case scale
                Case PsmCaliperScale.StandardizedPropensityScore
                    values = rows.Select(Function(row) row.PropensityScore)
                Case PsmCaliperScale.StandardizedLogitPropensityScore
                    values = rows.Select(Function(row) row.LogitPropensityScore)
                Case Else
                    Return Nothing
            End Select
            Dim sd = PsmMath.StandardDeviation(values)
            If Not IsFinite(sd) OrElse sd <= 0.0R Then Return 1.0R
            Return If(optimal, Math.Max(sd, 0.000000000001R), sd)
        End Function
    End Class
End Namespace
