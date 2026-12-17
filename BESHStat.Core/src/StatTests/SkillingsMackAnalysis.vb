Option Explicit On
Option Strict On

Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.Matrix

Namespace nonparametric
    Friend NotInheritable Class SkillingsMackOutcome
        Friend Sub New(test As TestResult, status As String, rank As Integer, observed As Integer(), supported As Integer(),
                       components As Integer()(), blocks As Integer)
            Me.Test = test
            Me.Status = status
            Me.Rank = rank
            Me.Observed = observed
            Me.Supported = supported
            Me.Components = components
            Me.Blocks = blocks
        End Sub

        Friend ReadOnly Property Test As TestResult
        Friend ReadOnly Property Status As String
        Friend ReadOnly Property Rank As Integer
        Friend ReadOnly Property Observed As Integer()
        Friend ReadOnly Property Supported As Integer()
        Friend ReadOnly Property Components As Integer()()
        Friend ReadOnly Property Blocks As Integer

        Friend Function Explain(labels As IReadOnlyList(Of String), columns As IReadOnlyList(Of Integer)) As String
            If Status = "available" Then Return Nothing
            If Status = "numerical-failure" Then
                Return "The connected treatment covariance could not be solved at the available precision. Check the selected range and rerun."
            End If
            If Status = "invalid-response" Then Return "Enter finite responses or leave missing responses blank."
            Dim position As Func(Of Integer, String) = Function(j) If(columns(j) > 0, columns(j), j + 1).ToString(CultureInfo.InvariantCulture)
            Dim name As Func(Of Integer, String) =
                Function(j) If(labels IsNot Nothing AndAlso j < labels.Count AndAlso Not String.IsNullOrWhiteSpace(labels(j)),
                               labels(j) & " (column " & position(j) & ")",
                               "column " & position(j))
            Dim missing = Enumerable.Range(0, Observed.Length).Where(Function(j) Observed(j) = 0).Select(name).ToArray()
            Dim singleton = Enumerable.Range(0, Observed.Length).Where(Function(j) Observed(j) > 0 AndAlso Supported(j) = 0).Select(name).ToArray()
            Dim detail As New List(Of String)
            If Status = "no-blocks" Then detail.Add("No block compares two selected treatments.")
            If missing.Length > 0 Then detail.Add("Fully missing treatments: " & String.Join(", ", missing) & ".")
            If singleton.Length > 0 Then detail.Add("Treatments observed only in singleton blocks: " & String.Join(", ", singleton) & ".")
            If Status = "disconnected" Then
                detail.Add("Separate treatment groups: " & String.Join("; ", Components.Select(
                    Function(group) "[" & String.Join(", ", group.Select(name)) & "]")) & ".")
            End If
            detail.Add("Supply blocks that connect all selected treatments or explicitly reselect supported treatment columns and rerun.")
            Return String.Join(" ", detail)
        End Function
    End Class

    Friend Module SkillingsMackAnalysis
        Friend Function Compute(data As Double(,), Optional cancellation As CancellationToken = Nothing) As SkillingsMackOutcome
            If data Is Nothing Then Throw New ArgumentNullException(NameOf(data))
            Dim k = data.GetLength(1)
            Dim observed(k - 1) As Integer, supported(k - 1) As Integer
            Dim scores(k - 1) As Double
            Dim bound = Math.Max(0, k - 1) - 1
            Dim reduced(bound, bound) As Double
            Dim parents = Enumerable.Range(0, k).ToArray()
            Dim blocks = 0
            Dim unavailable As New TestResult With {.TestStatistics1 = Double.NaN, .Pvalue = Double.NaN}
            For row = 0 To data.GetLength(0) - 1
                cancellation.ThrowIfCancellationRequested()
                Dim positions As New List(Of Integer), values As New List(Of Double)
                For column = 0 To k - 1
                    Dim value = data(row, column)
                    If Double.IsNaN(value) Then Continue For
                    If Double.IsInfinity(value) Then Return New SkillingsMackOutcome(unavailable, "invalid-response", 0,
                        observed, supported, Array.Empty(Of Integer())(), blocks)
                    positions.Add(column)
                    values.Add(value)
                    observed(column) += 1
                Next
                Dim count = positions.Count
                If count < 2 Then Continue For
                blocks += 1
                Dim ranks = Nonparametric.ComputeAvgRanks(values.ToArray())
                Dim center = (count + 1.0R) / 2.0R, weight = Math.Sqrt(12.0R / (count + 1.0R))
                Dim first = positions(0)
                For i = 0 To count - 1
                    Dim column = positions(i)
                    supported(column) += 1
                    parents(Root(parents, column)) = Root(parents, first)
                    scores(column) += weight * (ranks(i) - center)
                    If column = k - 1 Then Continue For
                    reduced(column, column) += count - 1
                    For j = i + 1 To count - 1
                        Dim other = positions(j)
                        If other = k - 1 Then Continue For
                        reduced(column, other) -= 1.0R
                        reduced(other, column) -= 1.0R
                    Next
                Next
            Next

            ' A co-observation Laplacian has one null direction per component.
            Dim components = Enumerable.Range(0, k).GroupBy(Function(j) Root(parents, j)).
                Select(Function(group) group.ToArray()).ToArray()
            Dim rank = k - components.Length
            If blocks = 0 OrElse rank <> k - 1 Then Return New SkillingsMackOutcome(unavailable,
                If(blocks = 0, "no-blocks", "disconnected"), rank, observed, supported, components, blocks)

            Dim fault As Integer
            Dim lower = MatrixFactorizationCore.Cholesky(reduced, fault, False)
            If fault <> 0 OrElse Not MatrixArithmeticCore.MatrixIsFinite(lower) Then
                Return New SkillingsMackOutcome(unavailable, "numerical-failure", rank, observed, supported, components, blocks)
            End If
            Dim whitened(k - 2) As Double
            Dim statistic As Double
            For i = 0 To whitened.Length - 1
                cancellation.ThrowIfCancellationRequested()
                Dim residual = scores(i)
                For j = 0 To i - 1
                    residual -= lower(i, j) * whitened(j)
                Next
                whitened(i) = residual / lower(i, i)
                statistic += whitened(i) * whitened(i)
            Next
            Dim probability = BlockedChiSquareTail.Survival(statistic, k - 1)
            If Double.IsNaN(probability) OrElse Double.IsInfinity(statistic) Then
                Return New SkillingsMackOutcome(unavailable, "numerical-failure", rank, observed, supported, components, blocks)
            End If
            Dim test As New TestResult With {.TestStatistics1 = statistic, .Pvalue = probability}
            Return New SkillingsMackOutcome(test, "available", rank, observed, supported, components, blocks)
        End Function

        Private Function Root(parents As Integer(), node As Integer) As Integer
            While parents(node) <> node
                parents(node) = parents(parents(node))
                node = parents(node)
            End While
            Return node
        End Function
    End Module
End Namespace
