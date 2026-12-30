Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Numerics

Namespace parametric
    ''' <summary>Centered within-group error and exact information for mean contrasts.</summary>
    Friend Structure OneWayGroupMoments
        Private ReadOnly exactSum As BigInteger
        Private ReadOnly count As Integer
        Friend ReadOnly Mean As Double
        Friend ReadOnly WithinSse As Double

        Private Sub New(exactSum As BigInteger, count As Integer, mean As Double, withinSse As Double)
            Me.exactSum = exactSum
            Me.count = count
            Me.Mean = mean
            Me.WithinSse = withinSse
        End Sub

        Friend Shared Function FromSuppliedMean(mean As Double, count As Integer, withinSse As Double) As OneWayGroupMoments
            Return New OneWayGroupMoments(OneWayMeanSum.FromSuppliedMean(mean, count), count, mean, withinSse)
        End Function

        Friend Shared Function Summarize(values As Double()) As OneWayGroupMoments
            If values Is Nothing OrElse values.Length = 0 Then Throw New ArgumentException("A nonempty finite group is required.")
            Dim origin = values.Min()
            Dim total As New OneWaySum
            Dim exact As New OneWayMeanSum
            For Each value In values
                If Not Dunnett.Finite(value) Then Throw New ArgumentException("A nonempty finite group is required.")
                total.Add(value - origin)
                exact.Add(value)
            Next
            Dim centeredSum = total.Value
            Dim exactSum = exact.ToExactSum()
            Dim mean = OneWayMeanSum.ToDouble(exactSum, values.Length)
            If Not Dunnett.Finite(centeredSum) Then Return New OneWayGroupMoments(exactSum, values.Length, mean, Double.PositiveInfinity)
            Dim offset = centeredSum / values.Length
            Dim squares As New OneWaySquares
            For Each value In values
                squares.Add((value - origin) - offset, 1)
            Next
            Return New OneWayGroupMoments(exactSum, values.Length, mean, squares.Value)
        End Function

        Friend Function Difference(other As OneWayGroupMoments, Optional ByRef ordering As Integer = 0) As Double
            Dim numerator = exactSum * other.count - other.exactSum * count
            ordering = numerator.Sign
            Return OneWayMeanSum.ToDouble(numerator, CLng(count) * other.count)
        End Function

        Friend Shared Function WithinSum(squares As IEnumerable(Of Double)) As Double
            Dim sum As New OneWaySum
            For Each square In squares
                sum.Add(square)
            Next
            Return sum.Value
        End Function
    End Structure

    ''' <summary>Compensated summation, including when a later term dominates the running sum.</summary>
    Friend Structure OneWaySum
        Private sum As Double
        Private correction As Double

        Friend Sub Add(value As Double)
            Dim nextSum = sum + value
            If Dunnett.Finite(nextSum) Then
                correction += If(Math.Abs(sum) >= Math.Abs(value), (sum - nextSum) + value, (value - nextSum) + sum)
            End If
            sum = nextSum
        End Sub

        Friend ReadOnly Property Value As Double
            Get
                Return sum + correction
            End Get
        End Property
    End Structure

    ''' <summary>Accumulates weighted squares in units of the largest term squared.</summary>
    Friend Structure OneWaySquares
        Private scale As Double
        Private scaled As OneWaySum

        Friend Sub Add(value As Double, weight As Integer)
            Dim magnitude = Math.Abs(value)
            If magnitude = 0 Then Return
            If magnitude > scale Then
                Dim ratio = scale / magnitude
                Dim previous = scaled.Value
                scaled = New OneWaySum
                scaled.Add(previous * ratio * ratio)
                scale = magnitude
            End If
            Dim normalized = magnitude / scale
            scaled.Add(weight * normalized * normalized)
        End Sub

        Friend ReadOnly Property Value As Double
            Get
                If scale = 0 Then Return scaled.Value
                Dim result = scale * (scale * scaled.Value)
                Return If(result = 0, Double.NaN, result)
            End Get
        End Property
    End Structure
End Namespace
