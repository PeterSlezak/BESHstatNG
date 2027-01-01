Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Threading

''' <summary>Displaces observations only on the group axis.</summary>
Public Enum JitterPlotLayout
    Jitter
    CenteredStacks
End Enum

Public NotInheritable Class JitterPlotCore
    Public Const DefaultSpread As Double = 0.25R
    Public Const MaximumSpread As Double = 0.45R

    Private Sub New()
    End Sub

    Public Shared Function Offsets(groups As IReadOnlyList(Of Double()), layout As JitterPlotLayout, spread As Double,
                                   Optional cancellation As CancellationToken = Nothing) As Double()()
        If Not [Enum].IsDefined(GetType(JitterPlotLayout), layout) Then Throw New ArgumentOutOfRangeException(NameOf(layout))
        If Not (spread >= 0 AndAlso spread <= MaximumSpread) Then Throw New ArgumentOutOfRangeException(NameOf(spread))
        If groups Is Nothing Then Throw New ArgumentNullException(NameOf(groups))

        Dim groupOffsets(groups.Count - 1)() As Double
        Dim counts As New List(Of Dictionary(Of Double, Integer))()
        Dim largest = 1
        For g = 0 To groups.Count - 1
            cancellation.ThrowIfCancellationRequested()
            Dim values = groups(g)
            If values Is Nothing OrElse values.Length = 0 Then Throw New ArgumentException("Groups must contain observations.", NameOf(groups))
            Dim ties As New Dictionary(Of Double, Integer)()
            For Each value In values
                cancellation.ThrowIfCancellationRequested()
                If Double.IsNaN(value) OrElse Double.IsInfinity(value) Then
                    Throw New ArgumentException("Observations must be finite.", NameOf(groups))
                End If
                If layout = JitterPlotLayout.CenteredStacks Then
                    Dim count As Integer = 0
                    ties.TryGetValue(value, count)
                    count += 1
                    ties(value) = count
                    largest = Math.Max(largest, count)
                End If
            Next
            counts.Add(ties)
            groupOffsets(g) = New Double(values.Length - 1) {}
        Next

        Dim spacing = If(largest = 1, 0.0R, 2.0R * spread / (largest - 1))
        For g = 0 To groups.Count - 1
            cancellation.ThrowIfCancellationRequested()
            Dim values = groups(g)
            Dim result = groupOffsets(g)
            If spread = 0 OrElse values.Length = 1 Then Continue For

            If layout = JitterPlotLayout.Jitter Then
                For i = 0 To result.Length - 1
                    result(i) = spread * (2.0R * i / (result.Length - 1) - 1.0R)
                Next
                ' Fisher–Yates with the Park–Miller generator. Seed 104729 + the
                ' zero-based group ordinal. Int64 multiplication has no overflow.
                Dim state = 1L + (104728L + g) Mod 2147483646L
                For i = result.Length - 1 To 1 Step -1
                    cancellation.ThrowIfCancellationRequested()
                    state = (state * 16807L) Mod 2147483647L
                    Dim j = CInt(state Mod (i + 1L))
                    Dim saved = result(i)
                    result(i) = result(j)
                    result(j) = saved
                Next
            Else
                Dim running As New Dictionary(Of Double, Integer)()
                Dim ties = counts(g)
                For i = 0 To values.Length - 1
                    cancellation.ThrowIfCancellationRequested()
                    Dim value = values(i)
                    Dim count As Integer = 0
                    running.TryGetValue(value, count)
                    count += 1
                    running(value) = count
                    result(i) = (count - (ties(value) + 1.0R) / 2.0R) * spacing
                Next
            End If
        Next
        Return groupOffsets
    End Function
End Class
