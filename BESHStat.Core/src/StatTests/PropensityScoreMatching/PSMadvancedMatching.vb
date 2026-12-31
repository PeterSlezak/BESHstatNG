Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading

Namespace CausalInference

    ''' <summary>
    ''' Optional advanced matching modes that can be called by GUI/UDF layers without changing the main PsmBackend facade yet.
    ''' These methods intentionally return the same PsmMatchLink / weight structures used by the existing backend.
    ''' </summary>
    Public Enum PsmAdvancedMatchingMethod
        OptimalPair = 0
        CoarsenedExact = 1
    End Enum

    ''' <summary>
    ''' Coarsening rules for coarsened exact matching. If CutPoints(j) is supplied, those cut points are used for covariate j.
    ''' Otherwise BinCounts(j) quantile-based bins are used. BinCounts defaults to 4 for unspecified covariates.
    ''' </summary>
    Public Class PsmCoarseningSpec
        Public Property BinCounts As Integer()
        Public Property CutPoints As Double()()
        Public Property IncludePropensityScore As Boolean = False
        Public Property PropensityScoreBins As Integer = 5
        Public Property DefaultCovariateBins As Integer = 4
        Public Property Estimand As PsmEstimand = PsmEstimand.ATT
        Public Property NormalizeWeightsToSampleSize As Boolean = True
        Public Property DropUnmatchedStrata As Boolean = True
    End Class

    Public Class PsmCemStratumRow
        Public Property StratumId As Integer
        Public Property Key As String
        Public Property TreatedN As Integer
        Public Property ControlN As Integer
        Public Property TotalN As Integer
        Public Property Retained As Boolean
        Public Property WeightTreated As Double
        Public Property WeightControl As Double
    End Class

    Public Class PsmCoarsenedExactResult
        Public Property Weights As Double()
        Public Property RowStratumIds As Integer()
        Public Property Strata As New List(Of PsmCemStratumRow)()
        Public Property RetainedRows As Integer
        Public Property DroppedRows As Integer
        Public Property Warnings As New List(Of String)()
    End Class

    ''' <summary>
    ''' Additional backend matching routines commonly available in mature PSM tools.
    ''' Provides optimal pair matching and coarsened exact matching. These are additive helpers;
    ''' the main Fit facade can be wired to them later when GUI/UDF options are introduced.
    ''' </summary>
    Public NotInheritable Class PsmAdvancedMatching
        Private Sub New()
        End Sub

        ''' <summary>
        ''' Optimal 1:1 pair matching without replacement. In each exact group, maximize the number of feasible pairs,
        ''' then minimize the total distance among solutions of that size.
        ''' ATT matches treated focal units to controls. ATC matches control focal units to treated units.
        ''' ATE/ATO should use weighting, subclassification, or CEM weights instead.
        ''' </summary>
        Public Shared Function MatchOptimalPairs(input As PsmInputData, observations As List(Of PsmObservation), options As PsmOptions) As List(Of PsmMatchLink)
            Return MatchOptimalPairs(input, observations, options, CancellationToken.None)
        End Function

        Public Shared Function MatchOptimalPairs(input As PsmInputData, observations As List(Of PsmObservation), options As PsmOptions,
                                                 cancellation As CancellationToken) As List(Of PsmMatchLink)
            cancellation.ThrowIfCancellationRequested()
            If input Is Nothing Then Throw New ArgumentNullException("input")
            If observations Is Nothing Then Throw New ArgumentNullException("observations")
            If options Is Nothing Then Throw New ArgumentNullException("options")
            If options.Estimand <> PsmEstimand.ATT AndAlso options.Estimand <> PsmEstimand.ATC Then Throw New ArgumentException("Optimal pair matching supports ATT and ATC.")

            Dim focalIsTreated As Boolean = (options.Estimand = PsmEstimand.ATT)
            Dim eligible As List(Of PsmObservation) = observations.Where(Function(o) o.IsEligible).ToList()
            If eligible.Count = 0 Then Return New List(Of PsmMatchLink)()

            Dim invCov As Double(,) = Nothing
            If options.DistanceMetric = PsmDistanceMetric.Mahalanobis OrElse options.DistanceMetric = PsmDistanceMetric.MahalanobisWithinPropensityCaliper Then
                invCov = BuildInverseCovariance(eligible, input.CovariateCount)
            End If

            Dim caliperDenom As Double = PsmEligibility.CaliperDivisor(eligible, options.CaliperScale, optimal:=True).GetValueOrDefault(1.0R)
            Dim matches As New List(Of PsmMatchLink)()
            Dim nextSetId As Integer = 0

            For Each exactGroup In eligible.GroupBy(Function(o) o.ExactGroupKey, StringComparer.Ordinal)
                cancellation.ThrowIfCancellationRequested()
                Dim focal As List(Of PsmObservation) = exactGroup.Where(Function(o) o.Treated = focalIsTreated).OrderBy(Function(o) o.RowIndex).ToList()
                Dim candidates As List(Of PsmObservation) = exactGroup.Where(Function(o) o.Treated <> focalIsTreated).OrderBy(Function(o) o.RowIndex).ToList()
                If focal.Count = 0 OrElse candidates.Count = 0 Then Continue For

                Dim groupMatches = MatchOptimalPairsWithinGroup(focal, candidates, options, invCov, caliperDenom, nextSetId, cancellation)
                matches.AddRange(groupMatches)
                If groupMatches.Count > 0 Then nextSetId = matches.Max(Function(m) m.SetId)
            Next

            Return matches
        End Function

        ''' <summary>
        ''' Build coarsened exact matching weights. The returned weights can be used with PsmOutcomeAnalysis.EstimateWeightedEffect
        ''' and PsmBalanceDiagnostics.ComputeBalance. Unmatched strata receive weight 0 when DropUnmatchedStrata is true.
        ''' </summary>
        Public Shared Function BuildCoarsenedExactWeights(input As PsmInputData, Optional scores As Double() = Nothing, Optional spec As PsmCoarseningSpec = Nothing) As PsmCoarsenedExactResult
            If input Is Nothing Then Throw New ArgumentNullException("input")
            If input.Covariates Is Nothing Then Throw New ArgumentException("Covariate matrix is required.")
            If spec Is Nothing Then spec = New PsmCoarseningSpec()
            If spec.IncludePropensityScore AndAlso (scores Is Nothing OrElse scores.Length <> input.RowCount) Then Throw New ArgumentException("Propensity scores are required when IncludePropensityScore is true.")

            Dim n As Integer = input.RowCount
            Dim p As Integer = input.CovariateCount
            Dim strataByKey As New Dictionary(Of (Exact As String, Bins As String), List(Of Integer))
            Dim cutPoints As Double()() = BuildCutPoints(input, scores, spec)

            For i As Integer = 0 To n - 1
                Dim key = (input.ExactGroupKey(i), BuildCemBins(input, scores, cutPoints, spec, i))
                If Not strataByKey.ContainsKey(key) Then strataByKey.Add(key, New List(Of Integer)())
                strataByKey(key).Add(i)
            Next

            Dim result As New PsmCoarsenedExactResult()
            Dim weights(n - 1) As Double
            Dim rowStrata(n - 1) As Integer
            For i As Integer = 0 To n - 1
                rowStrata(i) = -1
            Next

            Dim stratumId As Integer = 0
            For Each kvp In strataByKey.OrderBy(Function(k) CemLabel(input, k.Value(0), k.Key.Bins), StringComparer.Ordinal).
                ThenBy(Function(k) k.Key.Exact, StringComparer.Ordinal)
                stratumId += 1
                Dim rows As List(Of Integer) = kvp.Value
                Dim treatedRows As List(Of Integer) = rows.Where(Function(r) input.Treatment(r) >= 0.5).ToList()
                Dim controlRows As List(Of Integer) = rows.Where(Function(r) input.Treatment(r) < 0.5).ToList()
                Dim retained As Boolean = (treatedRows.Count > 0 AndAlso controlRows.Count > 0)
                Dim wtT As Double = 0.0
                Dim wtC As Double = 0.0

                If retained OrElse Not spec.DropUnmatchedStrata Then
                    Dim cellWeights As Tuple(Of Double, Double) = ComputeCemCellWeights(treatedRows.Count, controlRows.Count, spec.Estimand)
                    wtT = cellWeights.Item1
                    wtC = cellWeights.Item2
                End If

                For Each r In treatedRows
                    weights(r) = If(retained OrElse Not spec.DropUnmatchedStrata, wtT, 0.0)
                    rowStrata(r) = stratumId
                Next
                For Each r In controlRows
                    weights(r) = If(retained OrElse Not spec.DropUnmatchedStrata, wtC, 0.0)
                    rowStrata(r) = stratumId
                Next

                result.Strata.Add(New PsmCemStratumRow With {
                    .StratumId = stratumId,
                    .Key = CemLabel(input, rows(0), kvp.Key.Bins),
                    .TreatedN = treatedRows.Count,
                    .ControlN = controlRows.Count,
                    .TotalN = rows.Count,
                    .Retained = retained,
                    .WeightTreated = wtT,
                    .WeightControl = wtC
                })
            Next

            If spec.NormalizeWeightsToSampleSize Then
                Dim scale = NormalizeWeightsByTreatment(input, weights)
                For Each stratum In result.Strata
                    stratum.WeightTreated *= scale.Treated
                    stratum.WeightControl *= scale.Control
                Next
            End If

            result.Weights = weights
            result.RowStratumIds = rowStrata
            result.RetainedRows = System.Linq.Enumerable.Count(weights, Function(w) Global.BESHStatNG.Core.AppInfrastructure.IsFinite(w) AndAlso w > 0.0)
            result.DroppedRows = n - result.RetainedRows
            If result.RetainedRows = 0 Then result.Warnings.Add("Coarsened exact matching retained no rows. Use fewer bins or wider user-specified cut points.")
            If result.Strata.Any(Function(s) Not s.Retained) Then result.Warnings.Add("One or more coarsened strata contained only treated or only control observations and were assigned zero weight.")
            Return result
        End Function

        Public Shared Function EstimateCoarsenedExactEffect(input As PsmInputData, cemResult As PsmCoarsenedExactResult, estimand As PsmEstimand) As PsmEffectResult
            If input Is Nothing Then Throw New ArgumentNullException("input")
            If cemResult Is Nothing OrElse cemResult.Weights Is Nothing Then Throw New ArgumentNullException("cemResult")
            Dim options As New PsmOptions With {.Estimand = estimand}
            Dim effect As PsmEffectResult = PsmOutcomeAnalysis.EstimateWeightedEffect(input, cemResult.Weights, options)
            If effect IsNot Nothing Then effect.Method = "Coarsened Exact Matching"
            Return effect
        End Function

        Private Shared Function MatchOptimalPairsWithinGroup(focal As List(Of PsmObservation), candidates As List(Of PsmObservation),
                                                             options As PsmOptions, invCov As Double(,), caliperDenom As Double,
                                                             setIdOffset As Integer, cancellation As CancellationToken) As List(Of PsmMatchLink)
            Dim matches As New List(Of PsmMatchLink)()
            Dim transposed = focal.Count > candidates.Count
            Dim rows = If(transposed, candidates, focal)
            Dim columns = If(transposed, focal, candidates)
            Dim pairCost(rows.Count - 1, columns.Count - 1) As Double
            For i As Integer = 0 To rows.Count - 1
                cancellation.ThrowIfCancellationRequested()
                For j As Integer = 0 To columns.Count - 1
                    Dim focalPoint = If(transposed, columns(j), rows(i))
                    Dim candidatePoint = If(transposed, rows(i), columns(j))
                    Dim distanceInfo = ComputeDistance(focalPoint, candidatePoint, options, invCov, caliperDenom)
                    pairCost(i, j) = If(distanceInfo.Item4, distanceInfo.Item1, Double.PositiveInfinity)
                Next
            Next

            Dim assignment = SolveRectangularAssignment(pairCost, cancellation)
            For i As Integer = 0 To assignment.Length - 1
                Dim j As Integer = assignment(i)
                If j < 0 Then Continue For
                Dim focalPoint = If(transposed, columns(j), rows(i))
                Dim candidatePoint = If(transposed, rows(i), columns(j))
                Dim distanceInfo = ComputeDistance(focalPoint, candidatePoint, options, invCov, caliperDenom)
                matches.Add(BuildMatchLink(focalPoint, candidatePoint, setIdOffset + matches.Count + 1, distanceInfo))
            Next

            Return matches
        End Function

        Private Shared Function BuildMatchLink(focal As PsmObservation, candidate As PsmObservation, setId As Integer, distanceInfo As Tuple(Of Double, Double, Double, Boolean)) As PsmMatchLink
            Dim treatedIndex As Integer = If(focal.Treated, focal.RowIndex, candidate.RowIndex)
            Dim controlIndex As Integer = If(focal.Treated, candidate.RowIndex, focal.RowIndex)
            Return New PsmMatchLink With {
                .SetId = setId,
                .FocalRowIndex = focal.RowIndex,
                .MatchedRowIndex = candidate.RowIndex,
                .TreatedRowIndex = treatedIndex,
                .ControlRowIndex = controlIndex,
                .Distance = distanceInfo.Item1,
                .PropensityDistance = distanceInfo.Item2,
                .MahalanobisDistance = distanceInfo.Item3,
                .ExactGroupLabel = If(focal.ExactGroupLabel, ""),
                .MatchedWeight = 1.0
            }
        End Function

        ''' <summary>
        ''' Returns (overall distance, propensity-score distance, Mahalanobis distance, eligible).
        ''' </summary>
        Private Shared Function ComputeDistance(a As PsmObservation, b As PsmObservation, options As PsmOptions, invCov As Double(,), caliperDenom As Double) As Tuple(Of Double, Double, Double, Boolean)
            Dim psDistance As Double = If(options.DistanceMetric = PsmDistanceMetric.LogitPropensityScore, Math.Abs(a.LogitPropensityScore - b.LogitPropensityScore), Math.Abs(a.PropensityScore - b.PropensityScore))
            Dim eligible As Boolean = PassesCaliper(a, b, options, caliperDenom)
            Dim mahal As Double = Double.NaN
            Dim distance As Double = psDistance
            If options.DistanceMetric = PsmDistanceMetric.Mahalanobis OrElse options.DistanceMetric = PsmDistanceMetric.MahalanobisWithinPropensityCaliper Then
                If invCov Is Nothing Then
                    eligible = False
                    distance = Double.PositiveInfinity
                Else
                    mahal = MahalanobisDistance(a, b, invCov)
                    distance = mahal
                End If
            End If
            If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(distance) Then eligible = False
            Return Tuple.Create(distance, psDistance, mahal, eligible)
        End Function

        Private Shared Function PassesCaliper(a As PsmObservation, b As PsmObservation, options As PsmOptions, denom As Double) As Boolean
            If options.CaliperScale = PsmCaliperScale.None Then Return True
            Dim d As Double
            Select Case options.CaliperScale
                Case PsmCaliperScale.RawPropensityScore
                    d = Math.Abs(a.PropensityScore - b.PropensityScore)
                Case PsmCaliperScale.StandardizedPropensityScore
                    d = Math.Abs(a.PropensityScore - b.PropensityScore) / denom
                Case PsmCaliperScale.LogitPropensityScore
                    d = Math.Abs(a.LogitPropensityScore - b.LogitPropensityScore)
                Case PsmCaliperScale.StandardizedLogitPropensityScore
                    d = Math.Abs(a.LogitPropensityScore - b.LogitPropensityScore) / denom
                Case Else
                    d = 0.0
            End Select
            Return d <= options.Caliper
        End Function

        Private Shared Function BuildInverseCovariance(observations As List(Of PsmObservation), p As Integer) As Double(,)
            Dim rows As List(Of PsmObservation) = observations.Where(Function(o) o.IsEligible).ToList()
            If rows.Count < 2 Then Return Nothing
            Dim x(rows.Count - 1, p - 1) As Double
            For i As Integer = 0 To rows.Count - 1
                For j As Integer = 0 To p - 1
                    x(i, j) = rows(i).Covariates(j)
                Next
            Next
            Dim cov As Double(,) = Global.BESHStatNG.Core.Matrix.MatrixStatisticsCore.SampleCovariance(x)
            For j As Integer = 0 To p - 1
                cov(j, j) += 0.0000001
            Next
            Return Global.BESHStatNG.Core.Matrix.MatrixDecompositionCore.InvertMatrix(cov, "CHOL")
        End Function

        Private Shared Function MahalanobisDistance(a As PsmObservation, b As PsmObservation, invCov As Double(,)) As Double
            Dim p As Integer = a.Covariates.Length
            Dim diff(p - 1) As Double
            For j As Integer = 0 To p - 1
                diff(j) = a.Covariates(j) - b.Covariates(j)
            Next
            Dim q As Double = 0.0
            For r As Integer = 0 To p - 1
                Dim inner As Double = 0.0
                For c As Integer = 0 To p - 1
                    inner += invCov(r, c) * diff(c)
                Next
                q += diff(r) * inner
            Next
            If Not Global.BESHStatNG.Core.AppInfrastructure.IsFinite(q) Then Return Double.PositiveInfinity
            Return Math.Sqrt(Math.Max(0.0, q))
        End Function

        ''' <summary>
        ''' Rectangular Hungarian assignment over lexicographically ordered costs (unmatched rows, distance).
        ''' A row has one private unmatched column with cost (1, 0). A feasible real edge costs (0, distance).
        ''' Forbidden real edges are absent. Every partial matching extends to a full assignment by using the
        ''' private columns, so minimizing the first cost component maximizes the pair count. Only among equal
        ''' counts does distance affect the result. Unmatched columns do not enlarge the stored distance matrix.
        ''' </summary>
        Private Shared Function SolveRectangularAssignment(cost As Double(,), cancellation As CancellationToken) As Integer()
            Dim n As Integer = cost.GetLength(0)
            Dim realColumns As Integer = cost.GetLength(1)
            Dim m As Integer = realColumns + n
            Dim u(n) As AssignmentCost
            Dim v(m) As AssignmentCost
            Dim p(m) As Integer
            Dim way(m) As Integer

            For i As Integer = 1 To n
                cancellation.ThrowIfCancellationRequested()
                p(0) = i
                Dim j0 As Integer = 0
                Dim minv(m) As AssignmentCost
                Dim used(m) As Boolean
                For j As Integer = 1 To m
                    minv(j) = AssignmentCost.Unreachable
                Next

                Do
                    cancellation.ThrowIfCancellationRequested()
                    used(j0) = True
                    Dim i0 As Integer = p(j0)
                    Dim delta = AssignmentCost.Unreachable
                    Dim j1 As Integer = 0
                    For j As Integer = 1 To m
                        If used(j) Then Continue For
                        Dim distance = If(j <= realColumns, cost(i0 - 1, j - 1), Double.PositiveInfinity)
                        If Not Double.IsPositiveInfinity(distance) OrElse j = realColumns + i0 Then
                            Dim edge = If(j <= realColumns, New AssignmentCost(0, distance), New AssignmentCost(1, 0.0))
                            Dim cur = edge.Subtract(u(i0)).Subtract(v(j))
                            If cur.Precedes(minv(j)) Then
                                minv(j) = cur
                                way(j) = j0
                            End If
                        End If
                        If minv(j).Precedes(delta) Then
                            delta = minv(j)
                            j1 = j
                        End If
                    Next
                    If j1 = 0 Then Throw New InvalidOperationException("No reachable assignment column.")
                    For j As Integer = 0 To m
                        If used(j) Then
                            u(p(j)) = u(p(j)).Add(delta)
                            v(j) = v(j).Subtract(delta)
                        ElseIf minv(j).Reachable Then
                            minv(j) = minv(j).Subtract(delta)
                        End If
                    Next
                    j0 = j1
                Loop While p(j0) <> 0

                Do
                    Dim j1 As Integer = way(j0)
                    p(j0) = p(j1)
                    j0 = j1
                Loop While j0 <> 0
            Next

            Dim assignment(n - 1) As Integer
            For i As Integer = 0 To n - 1
                assignment(i) = -1
            Next
            For j As Integer = 1 To realColumns
                If p(j) > 0 AndAlso p(j) <= n Then assignment(p(j) - 1) = j - 1
            Next
            Return assignment
        End Function

        Private Structure AssignmentCost
            Public Shared ReadOnly Unreachable As New AssignmentCost(Long.MaxValue, 0.0)
            Private ReadOnly unmatched As Long
            Private ReadOnly distance As Double

            Public Sub New(unmatched As Long, distance As Double)
                Me.unmatched = unmatched
                Me.distance = distance
            End Sub

            Public ReadOnly Property Reachable As Boolean
                Get
                    Return unmatched <> Long.MaxValue
                End Get
            End Property

            Public Function Precedes(other As AssignmentCost) As Boolean
                Return unmatched < other.unmatched OrElse (unmatched = other.unmatched AndAlso distance < other.distance)
            End Function

            Public Function Add(other As AssignmentCost) As AssignmentCost
                Return New AssignmentCost(unmatched + other.unmatched, distance + other.distance)
            End Function

            Public Function Subtract(other As AssignmentCost) As AssignmentCost
                Return New AssignmentCost(unmatched - other.unmatched, distance - other.distance)
            End Function
        End Structure

        Private Shared Function BuildCutPoints(input As PsmInputData, scores As Double(), spec As PsmCoarseningSpec) As Double()()
            Dim p As Integer = input.CovariateCount
            Dim totalColumns As Integer = p + If(spec.IncludePropensityScore, 1, 0)
            Dim cutPoints(totalColumns - 1)() As Double

            For j As Integer = 0 To totalColumns - 1
                Dim supplied As Double() = Nothing
                If spec.CutPoints IsNot Nothing AndAlso j < spec.CutPoints.Length Then supplied = spec.CutPoints(j)
                If supplied IsNot Nothing AndAlso supplied.Length > 0 Then
                    cutPoints(j) = supplied.Where(Function(v) Global.BESHStatNG.Core.AppInfrastructure.IsFinite(v)).OrderBy(Function(v) v).Distinct().ToArray()
                Else
                    Dim bins As Integer = If(j < p, GetBinCount(spec, j), Math.Max(2, spec.PropensityScoreBins))
                    cutPoints(j) = BuildQuantileCutPoints(GetColumnValues(input, scores, j), bins)
                End If
            Next

            Return cutPoints
        End Function

        Private Shared Function GetBinCount(spec As PsmCoarseningSpec, columnIndex As Integer) As Integer
            If spec.BinCounts IsNot Nothing AndAlso columnIndex < spec.BinCounts.Length AndAlso spec.BinCounts(columnIndex) > 0 Then Return spec.BinCounts(columnIndex)
            Return Math.Max(2, spec.DefaultCovariateBins)
        End Function

        Private Shared Function BuildQuantileCutPoints(values As IEnumerable(Of Double), bins As Integer) As Double()
            Dim k As Integer = Math.Max(1, bins)
            If k <= 1 Then Return New Double() {}
            Dim cuts As New List(Of Double)()
            For b As Integer = 1 To k - 1
                Dim q As Double = PsmMath.Quantile(values, Convert.ToDouble(b) / Convert.ToDouble(k))
                If Global.BESHStatNG.Core.AppInfrastructure.IsFinite(q) AndAlso Not cuts.Contains(q) Then cuts.Add(q)
            Next
            cuts.Sort()
            Return cuts.ToArray()
        End Function

        Private Shared Function GetColumnValues(input As PsmInputData, scores As Double(), columnIndex As Integer) As IEnumerable(Of Double)
            If columnIndex < input.CovariateCount Then
                Dim vals As New List(Of Double)()
                For i As Integer = 0 To input.RowCount - 1
                    vals.Add(input.Covariates(i, columnIndex))
                Next
                Return vals
            End If
            Return scores
        End Function

        Private Shared Function CemLabel(input As PsmInputData, rowIndex As Integer, bins As String) As String
            If input.ExactGroupLabels Is Nothing Then Return bins
            Return "E=" & If(input.ExactGroupLabels(rowIndex), "") & "|" & bins
        End Function

        Private Shared Function BuildCemBins(input As PsmInputData, scores As Double(), cutPoints As Double()(), spec As PsmCoarseningSpec, rowIndex As Integer) As String
            Dim parts As New List(Of String)()
            For j As Integer = 0 To input.CovariateCount - 1
                parts.Add("X" & j.ToString() & "=" & BinIndex(input.Covariates(rowIndex, j), cutPoints(j)).ToString())
            Next
            If spec.IncludePropensityScore Then
                parts.Add("PS=" & BinIndex(scores(rowIndex), cutPoints(input.CovariateCount)).ToString())
            End If
            Return String.Join("|", parts.ToArray())
        End Function

        Private Shared Function BinIndex(value As Double, cuts As Double()) As Integer
            If cuts Is Nothing OrElse cuts.Length = 0 Then Return 0
            For i As Integer = 0 To cuts.Length - 1
                If value <= cuts(i) Then Return i
            Next
            Return cuts.Length
        End Function

        Friend Shared Function ComputeCemCellWeights(nT As Integer, nC As Integer, estimand As PsmEstimand) As Tuple(Of Double, Double)
            Dim mass = CellTargetMass(nT, nC, estimand)
            If mass = 0.0R Then Return Tuple.Create(0.0R, 0.0R)
            Return Tuple.Create(mass / nT, mass / nC)
        End Function

        ''' <summary>Raw mass contributed by each arm of a retained quantile subclass or CEM cell.</summary>
        Friend Shared Function CellTargetMass(nT As Integer, nC As Integer, estimand As PsmEstimand) As Double
            If nT <= 0 OrElse nC <= 0 Then Return 0.0R
            Dim treated = CDbl(nT)
            Dim control = CDbl(nC)
            Select Case estimand
                Case PsmEstimand.ATT
                    Return treated
                Case PsmEstimand.ATC
                    Return control
                Case PsmEstimand.ATE
                    'Keep the established factor of one half in cell ATE weights.
                    Return (treated + control) / 2.0R
                Case PsmEstimand.ATO
                    Return treated * control / (treated + control)
                Case PsmEstimand.ATM
                    Return Math.Min(treated, control)
                Case Else
                    Throw New ArgumentOutOfRangeException(NameOf(estimand))
            End Select
        End Function

        Friend Shared Function NormalizeWeightsByTreatment(input As PsmInputData, weights As Double()) As (Treated As Double, Control As Double)
            Dim sumT As Double = 0.0
            Dim sumC As Double = 0.0
            Dim nT As Integer = 0
            Dim nC As Integer = 0
            For i As Integer = 0 To input.RowCount - 1
                If input.Treatment(i) >= 0.5 Then
                    nT += 1
                    sumT += weights(i)
                Else
                    nC += 1
                    sumC += weights(i)
                End If
            Next
            Dim scaleT As Double = If(sumT > 0.0, Convert.ToDouble(nT) / sumT, 1.0)
            Dim scaleC As Double = If(sumC > 0.0, Convert.ToDouble(nC) / sumC, 1.0)
            For i As Integer = 0 To input.RowCount - 1
                If input.Treatment(i) >= 0.5 Then
                    weights(i) *= scaleT
                Else
                    weights(i) *= scaleC
                End If
            Next
            Return (scaleT, scaleC)
        End Function
    End Class

    Public NotInheritable Class PsmAdvancedMatchingTables
        Private Sub New()
        End Sub

        Public Shared Function CoarsenedExactStrataTable(result As PsmCoarsenedExactResult) As Object(,)
            If result Is Nothing OrElse result.Strata Is Nothing OrElse result.Strata.Count = 0 Then Return PsmResult.EmptyTable("No coarsened exact strata available")
            Dim rows As List(Of PsmCemStratumRow) = result.Strata
            Dim table(rows.Count, 7) As Object
            table(0, 0) = "Stratum" : table(0, 1) = "Key" : table(0, 2) = "Treated N" : table(0, 3) = "Control N" : table(0, 4) = "Total N" : table(0, 5) = "Retained" : table(0, 6) = "Treated Weight" : table(0, 7) = "Control Weight"
            For i As Integer = 0 To rows.Count - 1
                Dim r As PsmCemStratumRow = rows(i)
                table(i + 1, 0) = r.StratumId
                table(i + 1, 1) = r.Key
                table(i + 1, 2) = r.TreatedN
                table(i + 1, 3) = r.ControlN
                table(i + 1, 4) = r.TotalN
                table(i + 1, 5) = r.Retained
                table(i + 1, 6) = r.WeightTreated
                table(i + 1, 7) = r.WeightControl
            Next
            Return table
        End Function

        Public Shared Function CoarsenedExactWeightsTable(input As PsmInputData, result As PsmCoarsenedExactResult) As Object(,)
            Return CoarsenedExactWeightsTable(input, result, Nothing)
        End Function

        Public Shared Function CoarsenedExactWeightsTable(input As PsmInputData, result As PsmCoarsenedExactResult,
                                                         sourceRows As Integer()) As Object(,)
            If input Is Nothing OrElse result Is Nothing OrElse result.Weights Is Nothing Then Return PsmResult.EmptyTable("No coarsened exact weights available")
            Dim table(input.RowCount, 5) As Object
            table(0, 0) = "Row" : table(0, 1) = "ID" : table(0, 2) = "Treatment" : table(0, 3) = "Stratum" : table(0, 4) = "Weight" : table(0, 5) = "Retained"
            For i As Integer = 0 To input.RowCount - 1
                table(i + 1, 0) = If(sourceRows Is Nothing, i + 1, sourceRows(i))
                table(i + 1, 1) = input.GetId(i)
                table(i + 1, 2) = input.Treatment(i)
                table(i + 1, 3) = If(result.RowStratumIds Is Nothing OrElse i >= result.RowStratumIds.Length, -1, result.RowStratumIds(i))
                table(i + 1, 4) = result.Weights(i)
                table(i + 1, 5) = result.Weights(i) > 0.0
            Next
            Return table
        End Function

    End Class

End Namespace
