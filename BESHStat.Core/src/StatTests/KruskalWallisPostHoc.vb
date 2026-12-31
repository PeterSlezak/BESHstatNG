Option Explicit On
Option Strict On

Imports System.Collections.Generic
Imports System.Threading
Imports BESHStatNG.Core.distributions
Imports BESHStatNG.Core.AppInfrastructure

Namespace nonparametric
    Public Enum KruskalWallisPostHocMethod
        None = 0
        Dunn = 1
        ConoverIman = 2
        Dscf = 3
    End Enum

    Public Enum KruskalWallisAdjustment
        Holm = 0
        Bonferroni = 1
    End Enum

    Public NotInheritable Class KruskalWallisPostHocOptions
        Public Sub New(method As KruskalWallisPostHocMethod, Optional adjustment As KruskalWallisAdjustment? = Nothing)
            If Not [Enum].IsDefined(GetType(KruskalWallisPostHocMethod), method) Then Throw New ArgumentOutOfRangeException(NameOf(method))
            If adjustment.HasValue AndAlso Not [Enum].IsDefined(GetType(KruskalWallisAdjustment), adjustment.Value) Then
                Throw New ArgumentOutOfRangeException(NameOf(adjustment))
            End If
            Select Case method
                Case KruskalWallisPostHocMethod.Dunn
                    Me.Adjustment = If(adjustment, KruskalWallisAdjustment.Bonferroni)
                Case KruskalWallisPostHocMethod.ConoverIman
                    Me.Adjustment = If(adjustment, KruskalWallisAdjustment.Holm)
                Case Else
                    If adjustment.HasValue Then Throw New ArgumentException("This method does not accept a p-value adjustment.", NameOf(adjustment))
            End Select
            Me.Method = method
        End Sub

        Public ReadOnly Property Method As KruskalWallisPostHocMethod
        Public ReadOnly Property Adjustment As KruskalWallisAdjustment?
    End Class

    ' The ordinary path retains the original binary64 values and threshold behavior.
    ' Below the normal range, the log value survives rounding to a subnormal or to zero.
    Friend Structure KruskalWallisTail
        Friend Const MinimumNormal As Double = 2.2250738585072014E-308

        Private Sub New(value As Double, logValue As Double, logarithmic As Boolean)
            Me.Value = If(value > 0.0, CType(value, Double?), Nothing)
            Me.LogValue = logValue
            Me.Logarithmic = logarithmic
        End Sub

        Friend ReadOnly Property Value As Double?
        Friend ReadOnly Property LogValue As Double
        Private ReadOnly Property Logarithmic As Boolean

        Friend Shared Function FromValue(value As Double) As KruskalWallisTail
            Return New KruskalWallisTail(value, Math.Log(value), False)
        End Function

        Friend Shared Function FromLog(logValue As Double) As KruskalWallisTail
            Return New KruskalWallisTail(Math.Exp(logValue), logValue, True)
        End Function

        Friend Function Multiply(factor As Integer) As KruskalWallisTail
            If Logarithmic Then Return FromLog(Math.Min(0.0, LogValue + Math.Log(factor)))
            Return FromValue(Math.Min(1.0, factor * Value.Value))
        End Function

        Friend Function Compare(other As KruskalWallisTail) As Integer
            If Not Logarithmic AndAlso Not other.Logarithmic Then Return Value.Value.CompareTo(other.Value.Value)
            Return LogValue.CompareTo(other.LogValue)
        End Function

        Friend Function AtMost(alpha As Double) As Boolean
            If Logarithmic Then Return LogValue <= Math.Log(alpha)
            Return Value.Value <= alpha
        End Function
    End Structure

    Public NotInheritable Class KruskalWallisPair
        Private _familyTail As KruskalWallisTail?
        Private _reject As Boolean?

        Friend Sub New(first As Integer, second As Integer, difference As Double,
                       Optional standardError As Double? = Nothing, Optional statistic As Double? = Nothing,
                       Optional rangeStatistic As Double? = Nothing, Optional rawTail As KruskalWallisTail? = Nothing,
                       Optional unavailableReason As String = Nothing)
            FirstGroup = first
            SecondGroup = second
            RankDifference = difference
            Me.StandardError = standardError
            Me.Statistic = statistic
            Me.RangeStatistic = rangeStatistic
            Me.RawTail = rawTail
            Me.UnavailableReason = unavailableReason
        End Sub

        Public ReadOnly Property FirstGroup As Integer
        Public ReadOnly Property SecondGroup As Integer
        Public ReadOnly Property RankDifference As Double
        Public ReadOnly Property StandardError As Double?
        Public ReadOnly Property Statistic As Double?
        Public ReadOnly Property RangeStatistic As Double?
        Friend ReadOnly Property RawTail As KruskalWallisTail?
        Public ReadOnly Property RawProbability As Double?
            Get
                Return If(RawTail.HasValue, RawTail.Value.Value, Nothing)
            End Get
        End Property
        Public ReadOnly Property RawLogProbability As Double?
            Get
                Return If(RawTail.HasValue, CType(RawTail.Value.LogValue, Double?), Nothing)
            End Get
        End Property
        Public ReadOnly Property UnavailableReason As String
        Public ReadOnly Property FamilyProbability As Double?
            Get
                Return If(_familyTail.HasValue, _familyTail.Value.Value, Nothing)
            End Get
        End Property
        Public ReadOnly Property FamilyLogProbability As Double?
            Get
                Return If(_familyTail.HasValue, CType(_familyTail.Value.LogValue, Double?), Nothing)
            End Get
        End Property
        Public ReadOnly Property Reject As Boolean?
            Get
                Return _reject
            End Get
        End Property

        Friend Sub SetFamilyProbability(tail As KruskalWallisTail, alpha As Double)
            _familyTail = tail
            _reject = tail.AtMost(alpha)
        End Sub
    End Class

    Public NotInheritable Class KruskalWallisPostHocResult
        Friend Sub New(options As KruskalWallisPostHocOptions, alpha As Double, familySize As Long,
                       pairs As IReadOnlyList(Of KruskalWallisPair), familyReason As String, residualDegreesOfFreedom As Integer?)
            Me.Options = options
            Me.Alpha = alpha
            Me.FamilySize = familySize
            Me.Pairs = pairs
            Me.FamilyReason = familyReason
            Me.ResidualDegreesOfFreedom = residualDegreesOfFreedom
        End Sub

        Public ReadOnly Property Options As KruskalWallisPostHocOptions
        Public ReadOnly Property Alpha As Double
        Public ReadOnly Property FamilySize As Long
        Public ReadOnly Property Pairs As IReadOnlyList(Of KruskalWallisPair)
        Public ReadOnly Property FamilyReason As String
        Public ReadOnly Property ResidualDegreesOfFreedom As Integer?
    End Class

    Friend NotInheritable Class KruskalWallisRanks
        Private ReadOnly _values As Double()
        Private ReadOnly _groupOf As Integer()
        Private ReadOnly _centeredRankSums As Double()

        Friend Sub New(groups As Double()(), cancellation As CancellationToken)
            Dim count As Long = 0
            Dim groupSizes(groups.Length - 1) As Integer
            For i As Integer = 0 To groups.Length - 1
                cancellation.ThrowIfCancellationRequested()
                Dim group = groups(i)
                If group Is Nothing OrElse group.Length = 0 Then Throw New ArgumentException("Every group must contain observations.", NameOf(groups))
                groupSizes(i) = group.Length
                count += group.Length
            Next
            ' Use the conservative CLR maximum array length across both host architectures.
            If count > &H7FEFFFFF Then Throw New ArgumentException("Too many observations to rank.", NameOf(groups))
            Me.Count = CInt(count)
            Sizes = groupSizes
            ReDim _values(Me.Count - 1)
            ReDim _groupOf(Me.Count - 1)
            ReDim _centeredRankSums(groups.Length - 1)

            Dim offset As Integer = 0
            For i As Integer = 0 To groups.Length - 1
                For Each value As Double In groups(i)
                    CheckBatch(offset, cancellation)
                    If Not NumericGuards.IsFinite(value) Then Throw New ArgumentException("Observations must be finite.", NameOf(groups))
                    _values(offset) = value
                    _groupOf(offset) = i
                    offset += 1
                Next
            Next
            cancellation.ThrowIfCancellationRequested()
            Array.Sort(_values, _groupOf)
            cancellation.ThrowIfCancellationRequested()

            Dim totalSquared, betweenSquared, residualSquared As New SquaredRankTotal
            Dim first As Integer = 0
            While first < Me.Count
                Dim last = EndOfTie(first, cancellation)
                Dim centeredRank = (CDbl(first) + last - Me.Count) / 2.0
                totalSquared.Add((last - first) * centeredRank * centeredRank)
                For i As Integer = first To last - 1
                    CheckBatch(i, cancellation)
                    _centeredRankSums(_groupOf(i)) += centeredRank
                Next
                first = last
            End While
            For i As Integer = 0 To groups.Length - 1
                CheckBatch(i, cancellation)
                betweenSquared.Add(_centeredRankSums(i) * _centeredRankSums(i) / Sizes(i))
            Next

            ' Centering avoids subtracting two large uncentered rank moments.
            HStatistic = 12.0 * betweenSquared.Total / (count * (count + 1.0))
            CorrectedHStatistic = If(totalSquared.Total > 0.0, (count - 1.0) * (betweenSquared.Total / totalSquared.Total), Double.NaN)
            Variance = totalSquared.Total / (count - 1.0)

            first = 0
            While first < Me.Count
                Dim last = EndOfTie(first, cancellation)
                Dim centeredRank = (CDbl(first) + last - Me.Count) / 2.0
                For i As Integer = first To last - 1
                    CheckBatch(i, cancellation)
                    Dim group = _groupOf(i)
                    Dim residual = centeredRank - _centeredRankSums(group) / Sizes(group)
                    residualSquared.Add(residual * residual)
                Next
                first = last
            End While
            ResidualSumOfSquares = residualSquared.Total
        End Sub

        Friend ReadOnly Property Count As Integer
        Friend ReadOnly Property Sizes As Integer()
        Friend ReadOnly Property HStatistic As Double
        Friend ReadOnly Property CorrectedHStatistic As Double
        Friend ReadOnly Property Variance As Double
        Friend ReadOnly Property ResidualSumOfSquares As Double

        Friend Function Difference(i As Integer, j As Integer) As Double
            Return _centeredRankSums(i) / Sizes(i) - _centeredRankSums(j) / Sizes(j)
        End Function

        Friend Function SortedGroups(cancellation As CancellationToken) As Double()()
            Dim sorted(Sizes.Length - 1)() As Double
            Dim offsets(Sizes.Length - 1) As Integer
            For i As Integer = 0 To Sizes.Length - 1
                CheckBatch(i, cancellation)
                sorted(i) = New Double(Sizes(i) - 1) {}
            Next
            For i As Integer = 0 To Count - 1
                CheckBatch(i, cancellation)
                Dim group = _groupOf(i)
                sorted(group)(offsets(group)) = _values(i)
                offsets(group) += 1
            Next
            Return sorted
        End Function

        Private Function EndOfTie(first As Integer, cancellation As CancellationToken) As Integer
            Dim last = first + 1
            While last < Count AndAlso _values(last) = _values(first)
                CheckBatch(last, cancellation)
                last += 1
            End While
            Return last
        End Function

        Friend Shared Sub CheckBatch(index As Integer, cancellation As CancellationToken)
            If (index And 4095) = 0 Then cancellation.ThrowIfCancellationRequested()
        End Sub

        ' Positive sums of squares can still lose small contributions to a long tie block.
        Friend Structure SquaredRankTotal
            Private _lost As Double
            Private _total As Double

            Friend Sub Add(value As Double)
                Dim nextValue = value - _lost
                Dim nextTotal = _total + nextValue
                _lost = (nextTotal - _total) - nextValue
                _total = nextTotal
            End Sub

            Friend ReadOnly Property Total As Double
                Get
                    Return _total
                End Get
            End Property
        End Structure
    End Class

    Friend NotInheritable Class KruskalWallisPairwise
        Private Sub New()
        End Sub

        ' A completed family is held in memory and projected through both spreadsheet hosts.
        ' These computation limits are independent of input extraction and visible output caps.
        Friend Const MaximumPairs As Integer = 250000
        Private Const MaximumDscfRankVisits As Long = 50000000
        Private Const MaximumDscfTailEvaluations As Long = 10000000

        Friend Shared Function Compute(ranks As KruskalWallisRanks, omnibus As TestResult, options As KruskalWallisPostHocOptions,
                                       alpha As Double, cancellation As CancellationToken) As KruskalWallisPostHocResult
            cancellation.ThrowIfCancellationRequested()
            Dim k = ranks.Sizes.Length
            Dim familySize As Long = CLng(k) * (k - 1) \ 2
            Dim method = options.Method
            If method = KruskalWallisPostHocMethod.None Then
                Return New KruskalWallisPostHocResult(options, alpha, 0, Array.Empty(Of KruskalWallisPair)(), Nothing, Nothing)
            End If

            Dim df As Integer? = If(method = KruskalWallisPostHocMethod.ConoverIman,
                                    CType(ranks.Count - k, Integer?), Nothing)
            Dim reason = Eligibility(ranks, omnibus, options, alpha, familySize, df)
            If reason IsNot Nothing Then
                Return New KruskalWallisPostHocResult(options, alpha, familySize, Array.Empty(Of KruskalWallisPair)(), reason, df)
            End If

            Dim dscf = method = KruskalWallisPostHocMethod.Dscf
            Dim sorted As Double()() = If(dscf, ranks.SortedGroups(cancellation), Nothing)
            Dim variance = If(df.HasValue, ranks.ResidualSumOfSquares / df.GetValueOrDefault(), ranks.Variance)
            Dim pairs(CInt(familySize) - 1) As KruskalWallisPair
            Dim row As Integer = 0
            Dim remainingTailWork As Long = MaximumDscfTailEvaluations
            For i As Integer = 0 To k - 2
                For j As Integer = i + 1 To k - 1
                    cancellation.ThrowIfCancellationRequested()
                    pairs(row) = If(dscf, DscfPair(sorted(i), sorted(j), i, j, k, alpha, remainingTailWork, cancellation),
                                    PooledPair(ranks, i, j, variance, df))
                    If remainingTailWork < 0 Then
                        reason = "The DSCF family exceeded the studentized-range computation limit."
                        Return New KruskalWallisPostHocResult(options, alpha, familySize, Array.Empty(Of KruskalWallisPair)(), reason, df)
                    End If
                    row += 1
                Next
            Next
            If Not dscf AndAlso Not Adjust(pairs, options.Adjustment.Value, alpha, cancellation) Then
                reason = If(options.Adjustment.Value = KruskalWallisAdjustment.Holm,
                            "At least one raw probability is unavailable. Holm adjustment requires the full family.",
                            Nothing)
            End If
            Return New KruskalWallisPostHocResult(options, alpha, familySize, Array.AsReadOnly(pairs), reason, df)
        End Function

        Private Shared Function Eligibility(ranks As KruskalWallisRanks, omnibus As TestResult, options As KruskalWallisPostHocOptions,
                                            alpha As Double, count As Long, df As Integer?) As String
            If ranks.Sizes.Length < 3 AndAlso options.Method <> KruskalWallisPostHocMethod.Dunn Then
                Return "At least three admitted groups are required."
            End If
            If count > MaximumPairs Then Return "The number of pairs exceeds the post hoc computation limit."
            If options.Method = KruskalWallisPostHocMethod.Dscf AndAlso
                CLng(ranks.Count) * (ranks.Sizes.Length - 1) > MaximumDscfRankVisits Then
                Return "The DSCF family exceeds the pair-ranking computation limit."
            End If
            If df.HasValue Then
                If Not NumericGuards.IsFinite(omnibus.Pvalue2) Then Return "The tie-corrected omnibus probability is undefined."
                If omnibus.Pvalue2 >= KruskalWallisTail.MinimumNormal Then
                    If omnibus.Pvalue2 > alpha Then Return "The tie-corrected omnibus p-value is greater than alpha."
                Else
                    Dim logP = StatisticalSpecialFunctions.UpperIncompleteGammaLog((ranks.Sizes.Length - 1) / 2.0,
                                                                                  ranks.CorrectedHStatistic / 2.0)
                    If Not NumericGuards.IsFinite(logP) Then Return "The tie-corrected omnibus probability is undefined."
                    If logP > Math.Log(alpha) Then Return "The tie-corrected omnibus p-value is greater than alpha."
                End If
                If df.Value <= 0 Then Return "Residual degrees of freedom must be positive."
                If ranks.ResidualSumOfSquares <= 0.0 Then Return "The pooled ranks have zero residual variance."
            End If
            Return Nothing
        End Function

        Friend Shared Function PooledPair(ranks As KruskalWallisRanks, i As Integer, j As Integer, variance As Double,
                                          df As Integer?) As KruskalWallisPair
            Dim difference = ranks.Difference(i, j)
            Dim se = Math.Sqrt(variance * (1.0 / ranks.Sizes(i) + 1.0 / ranks.Sizes(j)))
            If Not NumericGuards.IsFinite(se) OrElse se <= 0.0 Then
                Return New KruskalWallisPair(i, j, difference, unavailableReason:="The rank standard error is undefined or zero.")
            End If
            Dim statistic = difference / se
            Dim p = If(df.HasValue, T_2T(statistic, df.GetValueOrDefault()), Erfc(Math.Abs(statistic) / Math.Sqrt(2.0)))
            If p >= KruskalWallisTail.MinimumNormal AndAlso p <= 1.0 Then
                Return New KruskalWallisPair(i, j, difference, se, statistic, rawTail:=KruskalWallisTail.FromValue(p))
            End If
            If p >= 0.0 AndAlso p < KruskalWallisTail.MinimumNormal AndAlso NumericGuards.IsFinite(statistic) Then
                Dim logP = If(df.HasValue, TwoSidedStudentLogTail(statistic, df.GetValueOrDefault()),
                              StatisticalSpecialFunctions.UpperIncompleteGammaLog(0.5, (statistic * statistic) / 2.0))
                If NumericGuards.IsFinite(logP) AndAlso logP < Math.Log(KruskalWallisTail.MinimumNormal) Then
                    Return New KruskalWallisPair(i, j, difference, se, statistic, rawTail:=KruskalWallisTail.FromLog(logP))
                End If
            End If
            Return New KruskalWallisPair(i, j, difference, se, statistic, unavailableReason:="The raw probability could not be evaluated.")
        End Function

        Private Shared Function Adjust(pairs As KruskalWallisPair(), adjustment As KruskalWallisAdjustment,
                                       alpha As Double, cancellation As CancellationToken) As Boolean
            Dim known As New List(Of KruskalWallisPair)(pairs.Length)
            For i As Integer = 0 To pairs.Length - 1
                KruskalWallisRanks.CheckBatch(i, cancellation)
                If pairs(i).RawTail.HasValue Then known.Add(pairs(i))
            Next
            Dim complete = known.Count = pairs.Length
            If adjustment = KruskalWallisAdjustment.Holm Then
                If Not complete Then Return False
                known.Sort(Function(a, b) a.RawTail.Value.Compare(b.RawTail.Value))
            End If
            cancellation.ThrowIfCancellationRequested()
            Dim running As KruskalWallisTail? = Nothing
            For i As Integer = 0 To known.Count - 1
                KruskalWallisRanks.CheckBatch(i, cancellation)
                Dim factor = If(adjustment = KruskalWallisAdjustment.Holm, pairs.Length - i, pairs.Length)
                Dim adjusted = known(i).RawTail.Value.Multiply(factor)
                If adjustment = KruskalWallisAdjustment.Holm AndAlso running.HasValue AndAlso running.Value.Compare(adjusted) > 0 Then adjusted = running.Value
                running = adjusted
                known(i).SetFamilyProbability(adjusted, alpha)
            Next
            Return complete
        End Function

        Private Shared Function DscfPair(a As Double(), b As Double(), i As Integer, j As Integer, k As Integer,
                                         alpha As Double, ByRef remainingTailWork As Long,
                                         cancellation As CancellationToken) As KruskalWallisPair
            Dim offsetA As Integer = 0
            Dim offsetB As Integer = 0
            Dim count = a.Length + b.Length
            Dim centeredSum As Double = 0.0
            Dim centeredSquares As New KruskalWallisRanks.SquaredRankTotal
            While offsetA < a.Length OrElse offsetB < b.Length
                cancellation.ThrowIfCancellationRequested()
                Dim valueA = If(offsetA < a.Length, a(offsetA), Double.PositiveInfinity)
                Dim valueB = If(offsetB < b.Length, b(offsetB), Double.PositiveInfinity)
                Dim value = Math.Min(valueA, valueB)
                Dim firstA = offsetA
                Dim firstB = offsetB
                While offsetA < a.Length AndAlso a(offsetA) = value
                    KruskalWallisRanks.CheckBatch(offsetA, cancellation)
                    offsetA += 1
                End While
                While offsetB < b.Length AndAlso b(offsetB) = value
                    KruskalWallisRanks.CheckBatch(offsetB, cancellation)
                    offsetB += 1
                End While
                Dim centeredRank = (CDbl(firstA) + firstB + offsetA + offsetB - count) / 2.0
                centeredSum += (offsetA - firstA) * centeredRank
                centeredSquares.Add((offsetA - firstA + offsetB - firstB) * centeredRank * centeredRank)
            End While

            ' The centered sum in A equals U(A) − n(A)n(B)/2.
            Dim difference = centeredSum * (1.0 / a.Length + 1.0 / b.Length)
            ' The centered pair-rank sum of squares already accounts for ties.
            Dim variance = CDbl(a.Length) * b.Length / (CDbl(count) * (count - 1)) * centeredSquares.Total
            If variance <= 0.0 Then Return New KruskalWallisPair(i, j, difference, unavailableReason:="The pair has zero rank variance.")

            Dim z = centeredSum / Math.Sqrt(variance)
            Dim q = Math.Sqrt(2.0) * Math.Abs(z)
            Dim tail = StudentizedRangeIntegration.EvaluateProbability(q, Double.PositiveInfinity, k, True, cancellation)
            remainingTailWork -= tail.Evaluations
            Dim reason As String = Nothing
            If Not tail.Converged OrElse Not NumericGuards.IsFinite(tail.Value) OrElse tail.Value < 0.0 OrElse tail.Value > 1.0 Then
                reason = "The studentized-range integration did not converge."
            ElseIf tail.Value < KruskalWallisTail.MinimumNormal AndAlso Not NumericGuards.IsFinite(tail.LogProbability) Then
                reason = "The studentized-range probability could not be resolved."
            End If
            Dim pair As New KruskalWallisPair(i, j, difference, statistic:=z, rangeStatistic:=q, unavailableReason:=reason)
            If reason Is Nothing Then
                pair.SetFamilyProbability(If(tail.Value >= KruskalWallisTail.MinimumNormal, KruskalWallisTail.FromValue(tail.Value),
                                             KruskalWallisTail.FromLog(tail.LogProbability)), alpha)
            End If
            Return pair
        End Function
    End Class
End Namespace
