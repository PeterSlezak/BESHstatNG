Option Explicit On
Option Strict On
Option Infer On

Imports System.Globalization
Imports System.Threading
Imports BESHStatNG.Core.AppInfrastructure

Namespace nonparametric

    Public Enum WilcoxonInferenceStatus
        NotComputed
        Available
        NoCompletePairs
        NoNonzeroDifferences
        NonfiniteDifference
    End Enum

    Public Enum WilcoxonIntervalMethod
        None
        Exact
        NormalApproximation
    End Enum

    Public Enum WilcoxonShiftUnavailableReason
        NotComputed
        None
        NoCompletePairs
        NonfiniteDifference
        InsufficientPairs
        TiesOrZeros
        UnattainableLevel
        WalshResourceLimit
    End Enum

    ''' <summary>Inclusive tail counts from labelled, equiprobable sign assignments.</summary>
    Public NotInheritable Class WilcoxonExactCounts
        Friend Sub New(twoSided As Long, lower As Long, upper As Long, total As Long)
            Me.TwoSided = twoSided
            Me.Lower = lower
            Me.Upper = upper
            Me.Total = total
        End Sub

        Public ReadOnly Property TwoSided As Long
        Public ReadOnly Property Lower As Long
        Public ReadOnly Property Upper As Long
        Public ReadOnly Property Total As Long
    End Class

    ''' <summary>Signed ranks and shift for ordered, complete pairs.</summary>
    ''' <remarks>Location inference assumes a symmetric distribution of paired differences.</remarks>
    Public Class WilcoxonTest
        Private Const ExactNonzeroLimit As Integer = 60
        Private Const MaximumWalshValues As Long = 8388608L ' 64 MiB of Double values.
        Private Const AllZeroNote As String = "All paired differences are zero. A p-value of 1 is a no-information convention."

        Private ReadOnly pairs As Double(,)
        Private prepared As PreparedPairs
        Private inference As TestResult
        Private shift As ConfidenceIntervalResult
        Private sign As TestResult
        Private distribution As Long()
        Private tailCounts As WilcoxonExactCounts
        Private intervalMethod As WilcoxonIntervalMethod
        Private intervalReason As WilcoxonShiftUnavailableReason
        Private attainedConfidence As Double?

        Public Sub New(data(,) As Double, x1name As String, x2name As String)
            If data Is Nothing Then Throw New ArgumentNullException(NameOf(data))
            If data.GetLength(1) < 2 Then Throw New ArgumentException("Two measurement columns are required.", NameOf(data))
            pairs = DirectCast(data.Clone(), Double(,))
        End Sub

        Public ReadOnly Property SampleSize As Integer
            Get
                Return pairs.GetLength(0)
            End Get
        End Property

        Public ReadOnly Property InferenceStatus As WilcoxonInferenceStatus
            Get
                Return If(inference Is Nothing, WilcoxonInferenceStatus.NotComputed, prepared.Status)
            End Get
        End Property

        ''' <summary>All first-minus-second differences, including signed zeros.</summary>
        Public ReadOnly Property Differences As Double()
            Get
                Return If(prepared Is Nothing, Nothing, DirectCast(prepared.Differences.Clone(), Double()))
            End Get
        End Property

        ''' <summary>Absolute midranks in pair order, with zero at excluded zero differences.</summary>
        Public ReadOnly Property SignedRanks As Double()
            Get
                Return If(prepared?.RanksByPair Is Nothing, Nothing, DirectCast(prepared.RanksByPair.Clone(), Double()))
            End Get
        End Property

        Public ReadOnly Property NonzeroDifferenceCount As Integer
            Get
                Return PositiveDifferenceCount + NegativeDifferenceCount
            End Get
        End Property

        Public ReadOnly Property PositiveDifferenceCount As Integer
            Get
                Return If(prepared?.PositiveCount, 0)
            End Get
        End Property

        Public ReadOnly Property NegativeDifferenceCount As Integer
            Get
                Return If(prepared?.NegativeCount, 0)
            End Get
        End Property

        Public ReadOnly Property PositiveRankSum As Double
            Get
                Return If(prepared?.PositiveRankSum, Double.NaN)
            End Get
        End Property

        Public ReadOnly Property ExactCounts As WilcoxonExactCounts
            Get
                Return tailCounts
            End Get
        End Property

        Public ReadOnly Property HasShiftEstimate As Boolean
            Get
                Return shift IsNot Nothing AndAlso IsFinite(shift.Estimate)
            End Get
        End Property

        Public ReadOnly Property ShiftIntervalMethod As WilcoxonIntervalMethod
            Get
                Return intervalMethod
            End Get
        End Property

        Public ReadOnly Property ShiftUnavailableReason As WilcoxonShiftUnavailableReason
            Get
                Return intervalReason
            End Get
        End Property

        Public ReadOnly Property AttainedConfidenceLevel As Double?
            Get
                Return attainedConfidence
            End Get
        End Property

        Public Function Compute(Optional progress As IProgressReporter = Nothing) As TestResult
            Return Compute(progress, CancellationToken.None)
        End Function

        Public Function Compute(progress As IProgressReporter, cancellation As CancellationToken) As TestResult
            inference = Nothing
            sign = Nothing
            ClearShift()
            tailCounts = Nothing
            distribution = Nothing
            cancellation.ThrowIfCancellationRequested()
            PreparePairs(cancellation)

            Dim result = UnavailableTestResult()
            Dim exactDistribution As Long() = Nothing
            Dim exact As WilcoxonExactCounts = Nothing
            Select Case prepared.Status
                Case WilcoxonInferenceStatus.Available
                    Dim displacement As Double = prepared.PositiveRankSum - prepared.MeanRankSum
                    Dim corrected As Double = Math.Max(0.0R, Math.Abs(displacement) - 0.5R)
                    Dim z As Double = If(corrected = 0.0R, 0.0R, Math.Sign(displacement) * corrected / prepared.RankSumDeviation)
                    result.TestStatistics1 = z
                    result.Pvalue = 2.0R * distributions.PNorm(-Math.Abs(z))

                    If NonzeroDifferenceCount <= ExactNonzeroLimit Then
                        exactDistribution = BuildExactDistribution(prepared.NonzeroRanks, progress, cancellation)
                        exact = CountTails(exactDistribution, PositiveRankSum, NonzeroDifferenceCount, progress, cancellation)
                        result.bExactAvailable = True
                        result.PvalueExact = exact.TwoSided / CDbl(exact.Total)
                        result.pValueExactLowerSide = exact.Lower / CDbl(exact.Total)
                        result.pValueExactUpperSide = exact.Upper / CDbl(exact.Total)
                    End If
                Case WilcoxonInferenceStatus.NoNonzeroDifferences
                    result.Pvalue = 1.0R
                    result.strSpecialInformation = AllZeroNote
                Case WilcoxonInferenceStatus.NoCompletePairs
                    result.strSpecialInformation = "No complete paired measurements are available."
                Case WilcoxonInferenceStatus.NonfiniteDifference
                    result.strSpecialInformation = "A paired difference is outside the finite numeric range."
            End Select

            ReportProgress(progress, cancellation, 100)
            distribution = exactDistribution
            tailCounts = exact
            inference = result
            Return result
        End Function

        Public Function ComputeShift(Optional alpha As Double = 0.05R) As ConfidenceIntervalResult
            Return ComputeShift(alpha, Nothing, CancellationToken.None)
        End Function

        Public Function ComputeShift(alpha As Double, progress As IProgressReporter,
                                     cancellation As CancellationToken) As ConfidenceIntervalResult
            ClearShift()
            If Not (alpha > 0.0R AndAlso alpha < 1.0R) Then Throw New ArgumentOutOfRangeException(NameOf(alpha))
            cancellation.ThrowIfCancellationRequested()
            PreparePairs(cancellation)

            Dim result As New ConfidenceIntervalResult With {
                .alpha = alpha, .Estimate = Double.NaN, .LowerLimit = Double.NaN, .UpperLimit = Double.NaN
            }
            Dim method As WilcoxonIntervalMethod = WilcoxonIntervalMethod.None
            Dim reason As WilcoxonShiftUnavailableReason = IntervalDomainReason()
            Dim attained As Double? = Nothing
            If prepared.Status = WilcoxonInferenceStatus.Available OrElse prepared.Status = WilcoxonInferenceStatus.NoNonzeroDifferences Then
                If prepared.IsConstant Then
                    result.Estimate = prepared.Differences(0)
                    If result.Estimate = 0.0R Then result.Estimate = 0.0R
                Else
                    Dim walshCount As Long = CLng(SampleSize) * (CLng(SampleSize) + 1L) \ 2L
                    Dim walsh As Double() = Nothing
                    If walshCount <= MaximumWalshValues Then walsh = CalculateWalsh(CInt(walshCount), progress, cancellation)
                    If walsh Is Nothing Then
                        reason = WilcoxonShiftUnavailableReason.WalshResourceLimit
                    Else
                        Dim middle As Integer = walsh.Length \ 2
                        result.Estimate = If((walsh.Length And 1) = 0, Midpoint(walsh(middle - 1), walsh(middle)), walsh(middle))
                        If reason = WilcoxonShiftUnavailableReason.None Then
                            Dim cutoff As Integer = -1
                            If SampleSize <= ExactNonzeroLimit Then
                                Dim counts = If(distribution, BuildExactDistribution(prepared.NonzeroRanks, Nothing, cancellation))
                                cutoff = ExactIntervalCutoff(counts, alpha, attained)
                                method = WilcoxonIntervalMethod.Exact
                            Else
                                cutoff = ApproximateIntervalCutoff(alpha)
                                method = WilcoxonIntervalMethod.NormalApproximation
                            End If
                            Dim upper As Integer = walsh.Length - cutoff - 1
                            If cutoff >= 0 AndAlso upper >= cutoff AndAlso upper < walsh.Length Then
                                result.LowerLimit = walsh(cutoff)
                                result.UpperLimit = walsh(upper)
                            Else
                                method = WilcoxonIntervalMethod.None
                                attained = Nothing
                                reason = WilcoxonShiftUnavailableReason.UnattainableLevel
                            End If
                        End If
                    End If
                End If
            End If
            ReportProgress(progress, cancellation, 100)
            shift = result
            intervalMethod = method
            intervalReason = reason
            attainedConfidence = attained
            Return result
        End Function

        ''' <summary>Tests the conditional balance of positive and negative differences.</summary>
        Public Function signTest() As TestResult
            Return signTest(CancellationToken.None)
        End Function

        Public Function signTest(cancellation As CancellationToken) As TestResult
            sign = Nothing
            cancellation.ThrowIfCancellationRequested()
            PreparePairs(cancellation)
            Dim result = UnavailableTestResult()
            If prepared.Status = WilcoxonInferenceStatus.Available Then
                Dim fewer As Integer = Math.Min(PositiveDifferenceCount, NegativeDifferenceCount)
                result.TestStatistics1 = PositiveDifferenceCount
                result.TestStatistics2 = NegativeDifferenceCount
                result.Pvalue = Math.Min(1.0R, 2.0R * distributions.BinomDist(fewer, NonzeroDifferenceCount, 0.5R, True))
            ElseIf prepared.Status = WilcoxonInferenceStatus.NoNonzeroDifferences Then
                result.TestStatistics1 = 0.0R
                result.TestStatistics2 = 0.0R
                result.Pvalue = 1.0R
                result.strSpecialInformation = AllZeroNote
            End If
            cancellation.ThrowIfCancellationRequested()
            sign = result
            Return result
        End Function

        Public Function wrapResults() As List(Of ResultTable)
            Return wrapResults(usePortableValues:=False)
        End Function

        Public Function wrapResults(usePortableValues As Boolean) As List(Of ResultTable)
            If inference Is Nothing Then Throw New InvalidOperationException("Compute the signed-rank test before reporting results.")
            Dim results As New List(Of ResultTable)()
            Dim primary As New ResultTable()
            Dim body As Object(,) = {
                {"Number of admitted data pairs", SampleSize},
                {"Number of nonzero differences", NonzeroDifferenceCount},
                {"Sum of ranks (positive differences)", ReportValue(PositiveRankSum, usePortableValues)},
                {"Z score", ReportValue(inference.TestStatistics1, usePortableValues)},
                {"Two sided p-value (ties and continuity corrected)", ReportValue(inference.Pvalue, usePortableValues)},
                {"Exact Two sided p-value", ReportValue(inference.PvalueExact, usePortableValues)}
            }
            If inference.bExactAvailable Then
                Dim tails As Object(,) = {
                    {"Exact Low-side p-value", inference.pValueExactLowerSide},
                    {"Exact Upper-side p-value", inference.pValueExactUpperSide}
                }
                body = NonparametricArrayHelpers.AppendRows(body, tails)
            End If
            primary.SetBody(body)
            If IsFinite(inference.Pvalue) Then primary.AddPvalueCellToFormat(5, 2)
            If inference.bExactAvailable Then
                primary.AddPvalueCellToFormat(6, 2)
                primary.AddPvalueCellToFormat(7, 2)
                primary.AddPvalueCellToFormat(8, 2)
            End If
            primary.AddHeaderTopRow({"Wilcoxon Signed Rank Test", ""})
            If Not usePortableValues AndAlso inference.strSpecialInformation IsNot Nothing Then primary.AddFootnote(inference.strSpecialInformation)
            results.Add(primary)

            If shift IsNot Nothing Then results.Add(ShiftTable(usePortableValues))
            If sign IsNot Nothing Then
                Dim signs As New ResultTable()
                Dim signBody As Object(,) = {
                    {"Number of positive differences", ReportValue(sign.TestStatistics1, usePortableValues)},
                    {"Number of negative differences", ReportValue(sign.TestStatistics2, usePortableValues)},
                    {"Two sided p-value", ReportValue(sign.Pvalue, usePortableValues)}
                }
                signs.SetBody(signBody)
                If IsFinite(sign.Pvalue) Then signs.AddPvalueCellToFormat(3, 2)
                signs.AddHeaderTopRow({"Sign Test", ""})
                If Not usePortableValues AndAlso sign.strSpecialInformation IsNot Nothing Then signs.AddFootnote(sign.strSpecialInformation)
                results.Add(signs)
            End If
            Return results
        End Function

        Private Function ShiftTable(usePortableValues As Boolean) As ResultTable
            Dim table As New ResultTable()
            table.AddHeaderTopRow({"Hodges-Lehmann estimate of shift", ""})
            If usePortableValues Then
                Dim body As Object(,) = {
                    {"Shift estimate", ReportValue(shift.Estimate, True)},
                    {"Nominal confidence level", 1.0R - shift.alpha},
                    {"Interval lower limit", ReportValue(shift.LowerLimit, True)},
                    {"Interval upper limit", ReportValue(shift.UpperLimit, True)},
                    {"Attained confidence level", ReportValue(If(attainedConfidence, Double.NaN), True)},
                    {"Interval method", intervalMethod.ToString()}
                }
                table.SetBody(body)
            Else
                Dim label As String = "Shift estimate"
                Dim value As String = FormatShiftValue(shift.Estimate)
                If intervalMethod <> WilcoxonIntervalMethod.None Then
                    Dim method As String = If(intervalMethod = WilcoxonIntervalMethod.Exact, "exact", "normal approximation")
                    label = $"{label} ({shift.CIlabel}, {method})"
                    value = $"{value} ({FormatShiftValue(shift.LowerLimit)} to {FormatShiftValue(shift.UpperLimit)})"
                    If attainedConfidence.HasValue Then table.AddFootnote($"Attained confidence level: {attainedConfidence.Value:P4}.")
                Else
                    table.AddFootnote($"{shift.CIlabel} unavailable. {ShiftUnavailableMessage(intervalReason)}")
                End If
                Dim body As Object(,) = {{label, value}}
                table.SetBody(body)
            End If
            Return table
        End Function

        Private Shared Function ShiftUnavailableMessage(reason As WilcoxonShiftUnavailableReason) As String
            Select Case reason
                Case WilcoxonShiftUnavailableReason.NoCompletePairs
                    Return "No complete paired measurements are available."
                Case WilcoxonShiftUnavailableReason.NonfiniteDifference
                    Return "A paired difference is outside the finite numeric range."
                Case WilcoxonShiftUnavailableReason.InsufficientPairs
                    Return "At least four admitted pairs are required."
                Case WilcoxonShiftUnavailableReason.TiesOrZeros
                    Return "The interval requires nonzero differences with untied absolute values."
                Case WilcoxonShiftUnavailableReason.UnattainableLevel
                    Return "A finite interval is unavailable at the requested confidence level."
                Case WilcoxonShiftUnavailableReason.WalshResourceLimit
                    Return "The Walsh averages could not be allocated within the calculation budget."
                Case Else
                    Throw New InvalidOperationException("An unavailable shift interval requires a reason.")
            End Select
        End Function

        Private Shared Function ReportValue(value As Double, usePortableValues As Boolean) As Object
            If IsFinite(value) Then Return value
            If usePortableValues Then Return Nothing
            Return "NE"
        End Function

        Private Shared Function FormatShiftValue(value As Double) As String
            If Not IsFinite(value) Then Return "NE"
            Dim abbreviated As Single = CSng(value)
            If Single.IsInfinity(abbreviated) OrElse (abbreviated = 0.0F AndAlso value <> 0.0R) Then
                Return value.ToString("R", CultureInfo.CurrentCulture)
            End If
            Return abbreviated.ToString(CultureInfo.CurrentCulture)
        End Function

        Private Sub PreparePairs(cancellation As CancellationToken)
            If prepared IsNot Nothing Then Return
            Dim values(SampleSize - 1) As Double
            Dim positions As New List(Of Integer)()
            Dim magnitudes As New List(Of Double)()
            Dim positive As Integer = 0
            Dim finite As Boolean = True
            Dim constant As Boolean = True
            For row As Integer = 0 To values.Length - 1
                If (row And 4095) = 0 Then cancellation.ThrowIfCancellationRequested()
                Dim difference As Double = pairs(row, 0) - pairs(row, 1)
                values(row) = difference
                finite = finite AndAlso IsFinite(difference)
                constant = constant AndAlso difference = values(0)
                If difference <> 0.0R Then
                    positions.Add(row)
                    magnitudes.Add(Math.Abs(difference))
                    If difference > 0.0R Then positive += 1
                End If
            Next

            Dim result As New PreparedPairs With {.Differences = values, .IsConstant = constant}
            If values.Length = 0 Then
                result.Status = WilcoxonInferenceStatus.NoCompletePairs
            ElseIf Not finite Then
                result.Status = WilcoxonInferenceStatus.NonfiniteDifference
            ElseIf positions.Count = 0 Then
                result.Status = WilcoxonInferenceStatus.NoNonzeroDifferences
                result.RanksByPair = New Double(values.Length - 1) {}
                result.PositiveRankSum = 0.0R
            Else
                result.Status = WilcoxonInferenceStatus.Available
                result.PositiveCount = positive
                result.NegativeCount = positions.Count - positive
                result.NonzeroRanks = ComputeAvgRanks(magnitudes.ToArray())
                result.RanksByPair = New Double(values.Length - 1) {}
                result.PositiveRankSum = 0.0R
                Dim rankSquares As Double = 0.0R
                Dim uniqueRanks As New HashSet(Of Double)()
                For i As Integer = 0 To result.NonzeroRanks.Length - 1
                    If (i And 4095) = 0 Then cancellation.ThrowIfCancellationRequested()
                    Dim rank As Double = result.NonzeroRanks(i)
                    Dim row As Integer = positions(i)
                    result.RanksByPair(row) = rank
                    result.HasTies = Not uniqueRanks.Add(rank) OrElse result.HasTies
                    If values(row) > 0.0R Then result.PositiveRankSum += rank
                    rankSquares += rank * rank
                Next
                result.MeanRankSum = result.NonzeroRanks.Length * (result.NonzeroRanks.Length + 1.0R) / 4.0R
                result.RankSumDeviation = Math.Sqrt(rankSquares / 4.0R)
            End If
            cancellation.ThrowIfCancellationRequested()
            prepared = result
        End Sub

        Private Shared Function BuildExactDistribution(ranks As Double(), progress As IProgressReporter,
                                                       cancellation As CancellationToken) As Long()
            Dim maximum As Integer = ranks.Length * (ranks.Length + 1)
            Dim counts(maximum) As Long
            counts(0) = 1L
            Dim reachable As Integer = 0
            For i As Integer = 0 To ranks.Length - 1
                ReportProgress(progress, cancellation, 75 * i \ ranks.Length)
                Dim doubled As Integer = CInt(2.0R * ranks(i))
                For score As Integer = reachable To 0 Step -1
                    counts(score + doubled) += counts(score)
                Next
                reachable += doubled
            Next
            Return counts
        End Function

        Private Shared Function CountTails(counts As Long(), positiveRank As Double, nonzero As Integer,
                                           progress As IProgressReporter, cancellation As CancellationToken) As WilcoxonExactCounts
            Dim maximum As Integer = counts.Length - 1
            Dim observed As Integer = CInt(2.0R * positiveRank)
            Dim observedDistance As Integer = Math.Abs(2 * observed - maximum)
            Dim twoSided As Long = 0L
            Dim lower As Long = 0L
            Dim upper As Long = 0L
            Dim progressStep As Integer = Math.Max(1, maximum \ 25)
            For score As Integer = 0 To maximum
                If score Mod progressStep = 0 Then ReportProgress(progress, cancellation, 75 + (24 * score \ maximum))
                If Math.Abs(2 * score - maximum) >= observedDistance Then twoSided += counts(score)
                If score <= observed Then lower += counts(score)
                If score >= observed Then upper += counts(score)
            Next
            Return New WilcoxonExactCounts(twoSided, lower, upper, 1L << nonzero)
        End Function

        Private Shared Function ExactIntervalCutoff(counts As Long(), alpha As Double, ByRef attained As Double?) As Integer
            Dim total As Long = 0L
            For Each count As Long In counts
                total += count
            Next
            Dim maximumTail As Long = CLng(Math.Floor((alpha / 2.0R) * total))
            Dim cumulative As Long = 0L
            Dim cutoff As Integer = -1
            For score As Integer = 0 To (counts.Length - 1) \ 2
                Dim nextCount As Long = cumulative + counts(2 * score)
                If nextCount > maximumTail Then Exit For
                cumulative = nextCount
                cutoff = score
            Next
            If cutoff >= 0 Then attained = 1.0R - 2.0R * cumulative / total
            Return cutoff
        End Function

        Private Function ApproximateIntervalCutoff(alpha As Double) As Integer
            Dim tail As Double = alpha / 2.0R
            If tail = 0.0R Then Return -1
            Dim lower As Double = Math.Floor(prepared.MeanRankSum + distributions.NormSInv(tail) * prepared.RankSumDeviation - 0.5R)
            If Not IsFinite(lower) OrElse lower < 0.0R Then Return -1
            Return CInt(lower)
        End Function

        Private Function CalculateWalsh(count As Integer, progress As IProgressReporter, cancellation As CancellationToken) As Double()
            Dim values As Double()
            Try
                ReDim values(count - 1)
            Catch ex As OutOfMemoryException
                Return Nothing
            End Try
            Dim index As Integer = 0
            Dim progressStep As Integer = Math.Max(1, SampleSize \ 100)
            For first As Integer = 0 To SampleSize - 1
                If first Mod progressStep = 0 Then ReportProgress(progress, cancellation, 90 * first \ SampleSize)
                For second As Integer = first To SampleSize - 1
                    If (index And 4095) = 0 Then cancellation.ThrowIfCancellationRequested()
                    values(index) = Midpoint(prepared.Differences(first), prepared.Differences(second))
                    index += 1
                Next
            Next
            ReportProgress(progress, cancellation, 90)
            Array.Sort(values)
            cancellation.ThrowIfCancellationRequested()
            Return values
        End Function

        Private Function IntervalDomainReason() As WilcoxonShiftUnavailableReason
            If prepared.Status = WilcoxonInferenceStatus.NoCompletePairs Then Return WilcoxonShiftUnavailableReason.NoCompletePairs
            If prepared.Status = WilcoxonInferenceStatus.NonfiniteDifference Then Return WilcoxonShiftUnavailableReason.NonfiniteDifference
            If SampleSize < 4 Then Return WilcoxonShiftUnavailableReason.InsufficientPairs
            If prepared.HasTies OrElse NonzeroDifferenceCount <> SampleSize Then Return WilcoxonShiftUnavailableReason.TiesOrZeros
            Return WilcoxonShiftUnavailableReason.None
        End Function

        Private Sub ClearShift()
            shift = Nothing
            intervalMethod = WilcoxonIntervalMethod.None
            intervalReason = WilcoxonShiftUnavailableReason.NotComputed
            attainedConfidence = Nothing
        End Sub

        Private Shared Function UnavailableTestResult() As TestResult
            Return New TestResult With {
                .TestStatistics1 = Double.NaN, .TestStatistics2 = Double.NaN,
                .Pvalue = Double.NaN, .PvalueLowerSide = Double.NaN, .PvalueUpperSide = Double.NaN,
                .PvalueExact = Double.NaN, .pValueExactLowerSide = Double.NaN, .pValueExactUpperSide = Double.NaN
            }
        End Function

        Private Shared Function Midpoint(first As Double, second As Double) As Double
            Dim sum As Double = first + second
            If Double.IsInfinity(sum) Then Return first / 2.0R + second / 2.0R
            Return sum / 2.0R
        End Function

        Private Shared Sub ReportProgress(progress As IProgressReporter, cancellation As CancellationToken, percent As Integer)
            cancellation.ThrowIfCancellationRequested()
            progress?.Report(percent)
            cancellation.ThrowIfCancellationRequested()
        End Sub

        Private NotInheritable Class PreparedPairs
            Friend Differences As Double()
            Friend RanksByPair As Double()
            Friend NonzeroRanks As Double()
            Friend Status As WilcoxonInferenceStatus
            Friend PositiveCount As Integer
            Friend NegativeCount As Integer
            Friend PositiveRankSum As Double = Double.NaN
            Friend MeanRankSum As Double
            Friend RankSumDeviation As Double
            Friend HasTies As Boolean
            Friend IsConstant As Boolean
        End Class
    End Class
End Namespace
