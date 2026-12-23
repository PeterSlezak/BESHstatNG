Option Strict On
Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.Matrix

Namespace survival
    Public NotInheritable Class GrayTestResult
        Private ReadOnly covariance As Double(,)

        Friend Sub New(cause As Integer, reason As String, Optional scores As Double() = Nothing,
                       Optional covariance As Double(,) = Nothing, Optional statistic As Double? = Nothing)
            Me.CauseIndex = cause
            Me.Reason = reason
            Me.Scores = Array.AsReadOnly(If(scores, Array.Empty(Of Double)()))
            Me.covariance = covariance
            Me.Statistic = statistic
            If statistic.HasValue Then
                DegreesOfFreedom = scores.Length - 1
                Dim probability = GrayTest.RightTailProbability(statistic.Value, DegreesOfFreedom.Value)
                If probability > 0 AndAlso FineGrayModel.Finite(probability) Then
                    PValue = probability
                Else
                    Me.Reason = "The right-tail probability is below the numeric range."
                End If
            End If
        End Sub

        Public ReadOnly Property CauseIndex As Integer
        Public ReadOnly Property Reason As String
        Public ReadOnly Property Scores As IReadOnlyList(Of Double)
        Public ReadOnly Property Statistic As Double?
        Public ReadOnly Property DegreesOfFreedom As Integer?
        Public ReadOnly Property PValue As Double?

        Public Function CopyCovariance() As Double(,)
            Return If(covariance Is Nothing, Nothing, DirectCast(covariance.Clone(), Double(,)))
        End Function
    End Class

    ''' <summary>Unstratified Gray K-sample CIF test with rho=0 and exact time blocks.</summary>
    Public NotInheritable Class GrayTest
        Public Const MaximumGroups As Integer = 32
        Public Const MaximumWork As Long = 24000000
        Public Const Method As String = "Gray's K-sample test (rho = 0)"

        Public Shared Function RightTailProbability(statistic As Double, degrees As Integer) As Double
            If Not FineGrayModel.Finite(statistic) OrElse statistic < 0 OrElse degrees < 1 OrElse degrees >= MaximumGroups Then
                Throw New ArgumentOutOfRangeException(NameOf(statistic), "Invalid Gray statistic or degrees of freedom.")
            End If
            Return nonparametric.BlockedChiSquareTail.Survival(statistic, degrees)
        End Function

        Private Sub New()
        End Sub

        Private Structure TimeBlock
            Friend Leaving As Integer()
            Friend Target As Integer()
            Friend Competitor As Integer()
        End Structure

        Public Shared Function Compare(observations As IReadOnlyList(Of CompetingRiskObservation),
                                       groups As IReadOnlyList(Of Integer), target As Integer,
                                       Optional cancellation As CancellationToken = Nothing) As GrayTestResult
            cancellation.ThrowIfCancellationRequested()
            If observations Is Nothing OrElse groups Is Nothing OrElse groups.Count <> observations.Count OrElse target < 0 Then
                Throw New ArgumentException("Supply aligned first-event observations, comparison groups and a valid target cause.")
            End If
            If observations.Count > AalenJohansen.MaximumObservations Then Return Unavailable(target, "Too many rows for Gray's test.")
            Dim keys = groups.Distinct().OrderBy(Function(key) key).ToArray()
            Dim size = keys.Length
            If size < 2 Then Return Unavailable(target, "Select a comparison column with at least two observed groups.")
            If size > MaximumGroups Then Return Unavailable(target, "Select a comparison column with at most " & MaximumGroups.ToString() & " observed groups.")
            Dim indices As New Dictionary(Of Integer, Integer)
            For i = 0 To size - 1
                indices.Add(keys(i), i)
            Next
            Dim risk(size - 1) As Integer
            Dim times As New SortedDictionary(Of Double, TimeBlock)
            Dim ids As New HashSet(Of Integer)
            Dim targets = 0
            For i = 0 To observations.Count - 1
                cancellation.ThrowIfCancellationRequested()
                Dim observation = observations(i)
                If Not FineGrayModel.Finite(observation.Time) OrElse observation.Time < 0 OrElse observation.CauseIndex < -1 OrElse
                   observation.SourceIndex < 0 OrElse Not ids.Add(observation.SourceIndex) Then
                    Throw New ArgumentException("Each observation requires a valid time and status and a unique source index.")
                End If
                Dim block As TimeBlock = Nothing
                If Not times.TryGetValue(observation.Time, block) Then
                    If CLng(times.Count + 1) * size * size * size > MaximumWork Then
                        Return Unavailable(target, "The comparison exceeds the Gray test work budget. Reduce the number of groups or rows.")
                    End If
                    block = New TimeBlock With {.Leaving = New Integer(size - 1) {}, .Target = New Integer(size - 1) {},
                                               .Competitor = New Integer(size - 1) {}}
                    times.Add(observation.Time, block)
                End If
                Dim group = indices(groups(i))
                risk(group) += 1
                block.Leaving(group) += 1
                If observation.CauseIndex = target Then
                    block.Target(group) += 1
                    targets += 1
                ElseIf observation.CauseIndex >= 0 Then
                    block.Competitor(group) += 1
                End If
            Next
            If targets = 0 Then Return Unavailable(target, "The comparison cohort has no events of the selected cause.")

            Dim scores(size - 1), total(size - 1, size - 1), covariance(size - 1, size - 1) As Double
            Sweep(times.Values, DirectCast(risk.Clone(), Integer()), total, scores, Nothing, cancellation)
            Sweep(times.Values, risk, New Double(size - 1, size - 1) {}, Nothing, total, cancellation, covariance)
            Dim reduced(size - 2, size - 2), scaledScores(size - 2) As Double
            Dim maximum = 0.0
            For i = 0 To size - 1
                maximum = Math.Max(maximum, covariance(i, i))
                For j = 0 To i
                    covariance(j, i) = covariance(i, j)
                    If Not FineGrayModel.Finite(covariance(i, j)) Then Return Unavailable(target, "The score covariance is outside numeric range.")
                Next
            Next
            If maximum <= 0 Then Return Unavailable(target, "The group score covariance has no estimable contrasts.")
            For i = 0 To size - 2
                scaledScores(i) = scores(i) / Math.Sqrt(maximum)
                For j = 0 To size - 2
                    reduced(i, j) = covariance(i, j) / maximum
                Next
            Next
            Dim fault = 0
            Dim factor = Cholesky(reduced, fault, errorRaise:=False)
            If fault <> 0 OrElse 1 / (FineGrayModel.Norm(reduced) * FineGrayModel.Norm(CholeskyInverse(factor))) < 1.0E-12 Then
                Return Unavailable(target, "The group score covariance is singular or ill-conditioned.")
            End If
            Dim solved = CholeskySolve(factor, scaledScores)
            Dim statistic = scaledScores.Select(Function(value, i) value * solved(i)).Sum()
            If Not FineGrayModel.Finite(statistic) OrElse statistic < 0 Then
                Return Unavailable(target, "The Gray statistic is outside numeric range.")
            End If
            Return New GrayTestResult(target, Method, scores, covariance, statistic)
        End Function

        Private Shared Sub Sweep(blocks As IEnumerable(Of TimeBlock), risk As Integer(), integral As Double(,),
                                 scores As Double(), total As Double(,), cancellation As CancellationToken,
                                 Optional covariance As Double(,) = Nothing)
            Dim size = risk.Length
            Dim survival = Enumerable.Repeat(1.0, size).ToArray()
            Dim cif(size - 1), inverseSurvivalRisk(size - 1), adjustedRisk(size - 1), vector(size - 1) As Double
            Dim partition(size - 1, size - 1) As Double
            Dim nullCif = 0.0
            For Each block In blocks
                cancellation.ThrowIfCancellationRequested()
                Dim failures = block.Target.Sum()
                If failures + block.Competitor.Sum() > 0 Then
                    For g = 0 To size - 1
                        inverseSurvivalRisk(g) = If(risk(g) > 0, risk(g) / survival(g), 0)
                        adjustedRisk(g) = inverseSurvivalRisk(g) * (1 - cif(g))
                    Next
                    Dim totalRisk = inverseSurvivalRisk.Sum()
                    Dim riskForScore = adjustedRisk.Sum()
                    Dim jump = failures / totalRisk
                    For g = 0 To size - 1
                        If scores IsNot Nothing AndAlso failures > 0 Then
                            scores(g) += block.Target(g) - failures * adjustedRisk(g) / riskForScore
                        End If
                        For h = 0 To size - 1
                            Dim entry = inverseSurvivalRisk(g) * (If(g = h, 1.0, 0.0) - inverseSurvivalRisk(h) / totalRisk)
                            partition(g, h) = entry
                            If entry <> 0 AndAlso failures > 0 Then integral(g, h) += entry * jump / (1 - nullCif)
                        Next
                    Next
                    nullCif += jump
                    For g = 0 To size - 1
                        If risk(g) = 0 Then Continue For
                        Dim before = survival(g)
                        cif(g) += before * block.Target(g) / risk(g)
                        survival(g) = before * (risk(g) - block.Target(g) - block.Competitor(g)) / risk(g)
                        If covariance Is Nothing Then Continue For
                        Dim afterRatio = If(survival(g) > 0, (1 - nullCif) / survival(g), 0)
                        If failures > 0 Then
                            Dim adjustment = If(failures > 1, (totalRisk * before - failures) / (totalRisk * before - 1), 1.0)
                            For h = 0 To size - 1
                                vector(h) = partition(h, g) + (1 - afterRatio) * (total(h, g) - integral(h, g))
                            Next
                            ' A tied block can have a negative group-specific correction.
                            ' The full contrast covariance is checked for estimability after accumulation.
                            AddOuterProduct(covariance, vector, adjustment * jump / inverseSurvivalRisk(g))
                        End If
                        If block.Competitor(g) > 0 AndAlso survival(g) > 0 Then
                            Dim adjustment = If(block.Competitor(g) > 1, CDbl(risk(g) - block.Competitor(g)) / (risk(g) - 1), 1.0)
                            For h = 0 To size - 1
                                vector(h) = afterRatio * (total(h, g) - integral(h, g))
                            Next
                            AddOuterProduct(covariance, vector, adjustment * block.Competitor(g) / (inverseSurvivalRisk(g) ^ 2))
                        End If
                    Next
                End If
                For g = 0 To size - 1
                    risk(g) -= block.Leaving(g)
                Next
            Next
        End Sub

        Private Shared Sub AddOuterProduct(covariance As Double(,), vector As Double(), weight As Double)
            For i = 0 To vector.Length - 1
                For j = 0 To i
                    covariance(i, j) += weight * vector(i) * vector(j)
                Next
            Next
        End Sub

        Private Shared Function Unavailable(target As Integer, reason As String) As GrayTestResult
            Return New GrayTestResult(target, reason)
        End Function
    End Class
End Namespace
