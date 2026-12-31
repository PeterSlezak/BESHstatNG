Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.Matrix
Imports BESHStatNG.Core.ManovaNumerics

Public NotInheritable Class ManovaDiagnostic
    Friend Sub New(key As String, item As Integer, statistic As Double, df1 As Double, df2 As Double, p As Double,
                   Optional detail As String = Nothing)
        Me.Key = key
        Me.Item = item
        Me.Statistic = statistic
        Me.Df1 = df1
        Me.Df2 = df2
        Me.P = p
        Me.Detail = detail
    End Sub
    Public ReadOnly Property Key As String
    Public ReadOnly Property Item As Integer
    Public ReadOnly Property Statistic As Double
    Public ReadOnly Property Df1 As Double
    Public ReadOnly Property Df2 As Double
    Public ReadOnly Property P As Double
    Public ReadOnly Property Detail As String
End Class

Public NotInheritable Class ManovaDistance
    Friend Sub New(row As Integer, cell As Integer, squared As Double, cutoff As Double)
        Me.Row = row
        Me.Cell = cell
        Me.Squared = squared
        Me.Cutoff = cutoff
    End Sub
    Public ReadOnly Property Row As Integer
    Public ReadOnly Property Cell As Integer
    Public ReadOnly Property Squared As Double
    Public ReadOnly Property Cutoff As Double
End Class

Partial Public NotInheritable Class ManovaFit
    Public Function EstimateOccasion(weights As Double(), first As Integer, second As Integer,
                                     Optional token As CancellationToken = Nothing) As ManovaMean
        Return CompareOccasion(first, second, {weights}, token)(0).Mean
    End Function

    Public Function TukeyProbability(q As Double, groups As Integer, Optional token As CancellationToken = Nothing) As Double
        If Not Finite(q) OrElse groups < 2 Then Return Double.NaN
        Dim fault As Integer
        token.ThrowIfCancellationRequested()
        Dim p = Distributions.StudentizedRangeUpperTail(q, ResidualDf, groups, fault)
        Return If(fault = 0, p, Double.NaN)
    End Function

    Public Function TukeyProbabilities(statistics As IEnumerable(Of Double), groups As Integer,
                                       Optional token As CancellationToken = Nothing) As Double()
        Dim workspace As New distributions.StudentizedRangeIntegration.RepeatedMeasuresWorkspace()
        workspace.Scratch.Cancellation = token
        Dim known As New Dictionary(Of Double, Double)
        Return statistics.Select(Function(q)
            token.ThrowIfCancellationRequested()
            If Not Finite(q) OrElse groups < 2 Then Return Double.NaN
            Dim probability As Double
            If Not known.TryGetValue(q, probability) Then
                Dim fault As Integer
                probability = Distributions.StudentizedRangeUpperTail(q, ResidualDf, groups, fault, workspace)
                If fault <> 0 Then probability = Double.NaN
                known.Add(q, probability)
            End If
            Return probability
        End Function).ToArray()
    End Function

    Public Function BoxM() As IReadOnlyList(Of ManovaDiagnostic)
        Dim cells = Enumerable.Range(0, counts.Length).Where(Function(i) counts(i) > 0).ToArray()
        Dim groups = cells.Length, p = ResponseCount, v = SampleSize - groups
        Dim pooledSd As Double() = Nothing
        Dim pooledLower = TryCorrelationFactor(within, pooledSd)
        If pooledLower Is Nothing OrElse v <= 0 Then Return {Unavailable("Box M", -1, "singular-pooled")}
        Dim sum = 0.0, precision = -1.0 / v, squarePrecision = -1.0 / (CDbl(v) * v)
        For Each cell In cells
            Dim df = counts(cell) - 1
            Dim sd As Double() = Nothing
            Dim lower = TryCorrelationFactor(cellSscp(cell), sd)
            If df < p OrElse lower Is Nothing Then Return {Unavailable("Box M", cell, "singular-cell")}
            Dim delta = 0.0
            For j = 0 To p - 1
                delta += 2 * (Math.Log(pooledLower(j, j)) - Math.Log(lower(j, j)) +
                              Math.Log(pooledSd(j) / sd(j))) + Math.Log(CDbl(df) / v)
            Next
            sum += df * delta
            precision += 1.0 / df
            squarePrecision += 1.0 / (CDbl(df) * df)
        Next
        If sum < -1024 * Epsilon * v * p Then Return {Unavailable("Box M", -1, "negative-M")}
        sum = Math.Max(0, sum)
        Dim correction = (2.0 * p * p + 3.0 * p - 1) / (6.0 * (p + 1) * (groups - 1)) * precision
        Dim correction2 = (p - 1.0) * (p + 2.0) / (6 * (groups - 1)) * squarePrecision
        Dim df1 = p * (p + 1.0) * (groups - 1) / 2
        Dim df2 = (df1 + 2) / Math.Abs(correction2 - correction * correction)
        Dim f = If(correction2 > correction * correction,
            sum * (1 - correction - df1 / df2) / df1,
            df2 * sum / (df1 * (df2 / (1 - correction + 2 / df2) - sum)))
        Dim approx = If(Finite(f) AndAlso f >= 0 AndAlso Finite(df2), Distributions.F_RT(f, df1, df2), Double.NaN)
        Return {New ManovaDiagnostic("Box M", -1, sum, df1, df2, approx),
                New ManovaDiagnostic("Box F", -1, f, df1, df2, approx)}
    End Function

    Public Function WithinDistances(alpha As Double, Optional token As CancellationToken = Nothing) As IReadOnlyList(Of ManovaDistance)
        Dim rows As New List(Of ManovaDistance)(SampleSize)
        Dim cells = Enumerable.Range(0, SampleSize).GroupBy(Function(row) cellIndex(row))
        Dim p = ResponseCount
        For Each group In cells
            token.ThrowIfCancellationRequested()
            Dim cell = group.Key, n = counts(cell)
            Dim sd As Double() = Nothing
            Dim lower = TryCorrelationFactor(cellSscp(cell), sd)
            Dim maxD = (n - 1.0) * (n - 1) / n
            Dim cutoff = If(lower IsNot Nothing AndAlso n > p + 1,
                maxD * Distributions.InverseRegularizedIncompleteBeta(1 - alpha, p / 2.0, (n - p - 1) / 2.0), Double.NaN)
            For Each row In group
                token.ThrowIfCancellationRequested()
                Dim distance = Double.NaN
                If lower IsNot Nothing AndAlso n > p Then
                    Dim rhs(p - 1, 0) As Double
                    For j = 0 To p - 1
                        rhs(j, 0) = withinResiduals(row, j) / sd(j)
                    Next
                    distance = SolveLower(lower, rhs).Cast(Of Double)().Sum(Function(x) x * x) * (n - 1)
                End If
                rows.Add(New ManovaDistance(row, cell, distance, cutoff))
            Next
        Next
        Return rows.OrderBy(Function(row) row.Row).ToArray()
    End Function

    Public Function BrownForsythe(Optional token As CancellationToken = Nothing) As IReadOnlyList(Of ManovaDiagnostic)
        Dim groups = Enumerable.Range(0, SampleSize).GroupBy(Function(row) cellIndex(row)).ToArray()
        Dim result As New List(Of ManovaDiagnostic)
        For j = 0 To ResponseCount - 1
            token.ThrowIfCancellationRequested()
            Dim coordinate = j
            If groups.Any(Function(group) group.Count() < 2) Then
                result.Add(Unavailable("Brown–Forsythe", j, "singleton-cell"))
                Continue For
            End If
            Dim values = groups.Select(Function(group) group.Select(Function(row) normalized(row, coordinate)).ToArray()).ToArray()
            Dim test = Assumptions.LeveneTEST(values, True)
            result.Add(New ManovaDiagnostic("Brown–Forsythe", j, test.TestStatistics1, groups.Length - 1, SampleSize - groups.Length, test.Pvalue))
        Next
        Return result
    End Function

    Public Function HenzeZirkler(Optional token As CancellationToken = Nothing) As IReadOnlyList(Of ManovaDiagnostic)
        Dim result As New List(Of ManovaDiagnostic)
        Dim p = ResponseCount
        For Each cell In Enumerable.Range(0, SampleSize).GroupBy(Function(row) cellIndex(row))
            token.ThrowIfCancellationRequested()
            Dim n = counts(cell.Key)
            If CLng(n) * n * p > 25000000L Then
                result.Add(Unavailable("Henze–Zirkler", cell.Key, "pair-work"))
                Continue For
            End If
            Dim sd As Double() = Nothing
            Dim lower = TryCorrelationFactor(cellSscp(cell.Key), sd)
            If lower Is Nothing OrElse n <= p + 1 Then
                result.Add(Unavailable("Henze–Zirkler", cell.Key, "singular-cell"))
                Continue For
            End If
            Dim rhs(p - 1, n - 1) As Double
            Dim index = 0
            For Each row In cell
                For j = 0 To p - 1
                    rhs(j, index) = Math.Sqrt(n) * withinResiduals(row, j) / sd(j)
                Next
                index += 1
            Next
            Dim scores = SolveLower(lower, rhs)
            Dim beta2 = 0.5 * (n * (2.0 * p + 1) / 4) ^ (2.0 / (p + 4))
            Dim allPairs = CDbl(n), radial = 0.0
            For i = 0 To n - 1
                token.ThrowIfCancellationRequested()
                Dim norm = 0.0
                For j = 0 To p - 1
                    norm += scores(j, i) ^ 2
                Next
                radial += Math.Exp(-beta2 * norm / (2 * (1 + beta2)))
                For k = 0 To i - 1
                    Dim distance = 0.0
                    For j = 0 To p - 1
                        distance += (scores(j, i) - scores(j, k)) ^ 2
                    Next
                    allPairs += 2 * Math.Exp(-beta2 * distance / 2)
                Next
            Next
            Dim a = 1 + 2 * beta2, w = (1 + beta2) * (1 + 3 * beta2)
            Dim hz = allPairs / n - 2 * (1 + beta2) ^ (-p / 2.0) * radial + n * a ^ (-p / 2.0)
            Dim mu = 1 - a ^ (-p / 2.0) * (1 + p * beta2 / a + p * (p + 2.0) / 2 * beta2 ^ 2 / a ^ 2)
            Dim variance = 2 * (1 + 4 * beta2) ^ (-p / 2.0) +
                2 * a ^ (-p) * (1 + 2 * p * beta2 ^ 2 / a ^ 2 + 3 * p * (p + 2.0) / 4 * beta2 ^ 4 / a ^ 4) -
                4 * w ^ (-p / 2.0) * (1 + 3 * p / 2.0 * beta2 ^ 2 / w + p * (p + 2.0) / 2 * beta2 ^ 4 / w ^ 2)
            If Not (hz > 0 AndAlso mu > 0 AndAlso variance > 0) Then
                result.Add(Unavailable("Henze–Zirkler", cell.Key, "calibration"))
                Continue For
            End If
            Dim sigma = Math.Sqrt(Math.Log(1 + variance / (mu * mu)))
            Dim logMean = Math.Log(mu) - sigma ^ 2 / 2
            Dim probability = Distributions.PNorm((logMean - Math.Log(hz)) / sigma)
            result.Add(New ManovaDiagnostic("Henze–Zirkler", cell.Key, hz, Double.NaN, Double.NaN, probability))
        Next
        Return result
    End Function

    Private Shared Function Unavailable(key As String, item As Integer, reason As String) As ManovaDiagnostic
        Return New ManovaDiagnostic(key, item, Double.NaN, Double.NaN, Double.NaN, Double.NaN, reason)
    End Function
End Class
