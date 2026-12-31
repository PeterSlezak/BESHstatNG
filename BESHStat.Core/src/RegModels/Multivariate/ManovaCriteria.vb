Option Strict On

Imports System
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.Matrix

Public Enum ManovaCriterion
    Pillai
    Wilks
    HotellingLawley
    Roy
End Enum

Public NotInheritable Class ManovaCriterionResult
    Friend Sub New(criterion As ManovaCriterion, statistic As Double, f As Double, df1 As Double, df2 As Double, bound As Boolean)
        Me.Criterion = criterion
        Me.Statistic = statistic
        Me.F = If(df2 > 0 AndAlso f >= 0 AndAlso Not Double.IsInfinity(f), f, Double.NaN)
        Me.Df1 = df1
        Me.Df2 = df2
        Me.IsBound = bound
        Me.P = If(Double.IsNaN(Me.F), Double.NaN, Distributions.F_RT(Me.F, df1, df2))
    End Sub

    Public ReadOnly Property Criterion As ManovaCriterion
    Public ReadOnly Property Statistic As Double
    Public ReadOnly Property F As Double
    Public ReadOnly Property Df1 As Double
    Public ReadOnly Property Df2 As Double
    Public ReadOnly Property P As Double
    Public ReadOnly Property IsBound As Boolean

    Public ReadOnly Property PartialEtaSquared As Double
        Get
            If IsBound OrElse Double.IsNaN(P) Then Return Double.NaN
            If F = 0 Then Return 0
            Return 1.0 / (1.0 + Df2 / Df1 / F)
        End Get
    End Property
End Class

Public NotInheritable Class ManovaEffect
    Friend Sub New(key As String, rank As Integer, h As Double(,), e As Double(,), roots As Double(),
                   criteria As ManovaCriterionResult(), qualification As String, Optional axes As Double(,) = Nothing,
                   Optional coordinateFit As ManovaFit = Nothing)
        Me.Key = key
        Me.Rank = rank
        Me.Hypothesis = h
        Me.ErrorSscp = e
        Me.Roots = roots
        Me.Criteria = criteria
        Me.Qualification = qualification
        Me.Axes = axes
        Me.CoordinateFit = coordinateFit
    End Sub

    Public ReadOnly Property Key As String
    Public ReadOnly Property Rank As Integer
    Public ReadOnly Property Hypothesis As Double(,)
    Public ReadOnly Property ErrorSscp As Double(,)
    Public ReadOnly Property Roots As Double()
    Public ReadOnly Property Criteria As ManovaCriterionResult()
    Public ReadOnly Property Qualification As String
    Friend ReadOnly Property Axes As Double(,)
    Friend ReadOnly Property CoordinateFit As ManovaFit
End Class

Namespace ManovaNumerics
Friend Module ManovaCriteria
    Friend Const Epsilon As Double = 2.2204460492503131E-16

    Friend Function Gram(x As Double(,)) As Double(,)
        Return MatrixArithmeticCore.Multiply(MatrixArithmeticCore.Transpose(x), x)
    End Function

    Friend Function SolveLower(lower As Double(,), rhs As Double(,), Optional transpose As Boolean = False) As Double(,)
        Dim n = lower.GetLength(0)
        Dim answer(n - 1, rhs.GetLength(1) - 1) As Double
        For j = 0 To rhs.GetUpperBound(1)
            For row = 0 To n - 1
                Dim i = If(transpose, n - row - 1, row)
                Dim value = rhs(i, j)
                If transpose Then
                    For k = i + 1 To n - 1
                        value -= lower(k, i) * answer(k, j)
                    Next
                Else
                    For k = 0 To i - 1
                        value -= lower(i, k) * answer(k, j)
                    Next
                End If
                answer(i, j) = value / lower(i, i)
            Next
        Next
        Return answer
    End Function

    Friend Function TryCorrelationFactor(sscp As Double(,), ByRef scales As Double()) As Double(,)
        Dim p = sscp.GetLength(0)
        scales = New Double(p - 1) {}
        Dim correlation(p - 1, p - 1) As Double
        For j = 0 To p - 1
            scales(j) = Math.Sqrt(sscp(j, j))
            If Not (scales(j) > 0) OrElse Double.IsInfinity(scales(j)) Then Return Nothing
        Next
        For i = 0 To p - 1
            For j = 0 To i
                correlation(i, j) = (sscp(i, j) / scales(i)) / scales(j)
                correlation(j, i) = correlation(i, j)
            Next
        Next
        Dim fault As Integer
        Dim lower = MatrixFactorizationCore.Cholesky(correlation, fault, False)
        If fault <> 0 OrElse Enumerable.Range(0, p).Any(Function(i) lower(i, i) ^ 2 <= 64 * p * Epsilon) Then Return Nothing
        Return lower
    End Function

    Friend Function Test(key As String, hypothesisFactor As Double(,), errorSscp As Double(,),
                         v As Integer, token As CancellationToken) As ManovaEffect
        token.ThrowIfCancellationRequested()
        Dim q = hypothesisFactor.GetLength(0), p = hypothesisFactor.GetLength(1)
        Dim h = Gram(hypothesisFactor)
        Dim scales As Double() = Nothing
        Dim lower = TryCorrelationFactor(errorSscp, scales)
        If v < p OrElse lower Is Nothing Then
            Return New ManovaEffect(key, q, h, errorSscp, Array.Empty(Of Double)(),
                                    Array.Empty(Of ManovaCriterionResult)(), "singular-residual")
        End If
        Dim rhs = MatrixArithmeticCore.Transpose(hypothesisFactor)
        For i = 0 To p - 1
            For j = 0 To q - 1
                rhs(i, j) /= scales(i)
            Next
        Next
        ' H is constructed as a Gram matrix. Whitening its factor preserves positive
        ' semidefiniteness and avoids interpreting an indefinite matrix's singular values.
        Dim whitened = SolveLower(lower, rhs)
        If q > p Then whitened = MatrixArithmeticCore.Transpose(whitened)
        Dim svd = MatrixDecompositionCore.DecomposeSvd(whitened, token)
        Dim magnitude = whitened.Cast(Of Double)().Max(Function(value) Math.Abs(value))
        Dim s = Math.Min(p, q)
        Dim tolerance = 512 * Epsilon * Math.Max(p, q)
        Dim roots(p - 1) As Double
        For i = 0 To s - 1
            Dim sigma = svd.SingularValues(i)
            roots(i) = sigma * sigma
            If Double.IsNaN(roots(i)) OrElse Double.IsInfinity(roots(i)) Then
                Return New ManovaEffect(key, q, h, errorSscp, Array.Empty(Of Double)(),
                                        Array.Empty(Of ManovaCriterionResult)(), "root-overflow")
            End If
            For j = 0 To i
                Dim dotU = 0.0, dotV = 0.0
                For row = 0 To whitened.GetUpperBound(0)
                    dotU += svd.U(row, i) * svd.U(row, j)
                Next
                For col = 0 To whitened.GetUpperBound(1)
                    dotV += svd.V(col, i) * svd.V(col, j)
                Next
                Dim expected = If(i = j, 1.0, 0.0)
                If Math.Abs(dotU - expected) > tolerance OrElse Math.Abs(dotV - expected) > tolerance Then
                    Return New ManovaEffect(key, q, h, errorSscp, Array.Empty(Of Double)(),
                                            Array.Empty(Of ManovaCriterionResult)(), "root-certification")
                End If
            Next
            For row = 0 To whitened.GetUpperBound(0)
                Dim projected = 0.0
                For col = 0 To whitened.GetUpperBound(1)
                    projected += whitened(row, col) * svd.V(col, i)
                Next
                If Math.Abs(projected - sigma * svd.U(row, i)) > tolerance * magnitude Then
                    Return New ManovaEffect(key, q, h, errorSscp, Array.Empty(Of Double)(),
                                            Array.Empty(Of ManovaCriterionResult)(), "root-certification")
                End If
            Next
        Next
        Dim ordered = Enumerable.Range(0, s).OrderByDescending(Function(i) roots(i)).ToArray()
        Dim axes = CanonicalAxes(svd, ordered, q > p, lower, scales, v, tolerance * magnitude)
        Array.Sort(roots)
        Array.Reverse(roots)
        Dim pillai = 0.0, complement = 0.0, logWilks = 0.0, hl = 0.0
        For i = 0 To s - 1
            Dim root = roots(i)
            pillai += root / (1.0 + root)
            complement += 1.0 / (1.0 + root)
            Dim sum = 1.0 + root
            logWilks -= If(sum = 1.0, root, Math.Log(sum) * (root / (sum - 1.0)))
            hl += root
        Next
        Dim pq = CDbl(p) * q
        Dim bDenominator = CDbl(p) * p + CDbl(q) * q - 5
        Dim b = If(pq > 2 AndAlso bDenominator > 0, Math.Sqrt((pq * pq - 4) / bDenominator), 1.0)
        Dim pillaiDf = CDbl(s) * (v - p + s)
        Dim wilksDf = (v - (p - q + 1) / 2.0) * b - (pq - 2) / 2.0
        Dim hlDf = CDbl(s) * (v - p - 1) + 2
        Dim royDf1 = Math.Max(p, q), royDf2 = v - royDf1 + q
        Dim logPower = -logWilks / b
        Dim power = If(logPower < 0.00001, logPower * (1 + logPower * (0.5 + logPower / 6)), Math.Exp(logPower) - 1)
        Dim tests = {
            New ManovaCriterionResult(ManovaCriterion.Pillai, pillai, pillaiDf / pq * (pillai / complement), pq, pillaiDf, False),
            New ManovaCriterionResult(ManovaCriterion.Wilks, Math.Exp(logWilks), wilksDf / pq * power, pq, wilksDf, False),
            New ManovaCriterionResult(ManovaCriterion.HotellingLawley, hl, hlDf / pq * (hl / s), pq, hlDf, False),
            New ManovaCriterionResult(ManovaCriterion.Roy, roots(0), CDbl(royDf2) / royDf1 * roots(0), royDf1, royDf2, s > 1)
        }
        Return New ManovaEffect(key, q, h, errorSscp, roots, tests, Nothing, axes)
    End Function
    Private Function CanonicalAxes(svd As MatrixDecompositionCore.SvdResult, ordered As Integer(), wide As Boolean,
                                   lower As Double(,), scales As Double(), v As Integer, tolerance As Double) As Double(,)
        Dim selected = ordered.Where(Function(i) svd.SingularValues(i) > tolerance).Take(2).ToArray()
        If selected.Length = 0 Then Return Nothing
        Dim p = scales.Length
        Dim rhs(p - 1, selected.Length - 1) As Double
        For axis = 0 To selected.Length - 1
            For j = 0 To p - 1
                rhs(j, axis) = If(wide, svd.V(j, selected(axis)), svd.U(j, selected(axis)))
            Next
        Next
        Dim solution = SolveLower(lower, rhs, True)
        For axis = 0 To selected.Length - 1
            Dim largest = 0
            For j = 1 To p - 1
                If Math.Abs(solution(j, axis)) > Math.Abs(solution(largest, axis)) Then largest = j
            Next
            Dim direction = If(solution(largest, axis) < 0, -1.0, 1.0)
            For j = 0 To p - 1
                solution(j, axis) = (solution(j, axis) / scales(j)) * (direction * Math.Sqrt(v))
            Next
        Next
        Return solution
    End Function
End Module
End Namespace
