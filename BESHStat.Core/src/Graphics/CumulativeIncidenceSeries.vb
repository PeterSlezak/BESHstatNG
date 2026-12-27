Option Strict On
Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.Threading
Imports BESHStatNG.Core.survival

''' <summary>Numeric corners of one right-continuous cumulative incidence curve.</summary>
Public NotInheritable Class CumulativeIncidenceSeries
    Public Const MaximumPoints As Integer = 32000
    Public ReadOnly Property Label As String
    Public ReadOnly Property Times As IReadOnlyList(Of Double)
    Public ReadOnly Property Probabilities As IReadOnlyList(Of Double)

    Private Sub New(label As String, times As List(Of Double), probabilities As List(Of Double))
        Me.Label = label
        Me.Times = times.AsReadOnly()
        Me.Probabilities = probabilities.AsReadOnly()
    End Sub

    Public Shared Function Create(label As String, followUp As Double, steps As IEnumerable(Of KeyValuePair(Of Double, Double)),
                                  Optional cancellation As CancellationToken = Nothing) As CumulativeIncidenceSeries
        Return CreateCore(label, followUp, steps, False, MaximumPoints, cancellation)
    End Function

    Friend Shared Function CreatePortable(label As String, followUp As Double, steps As IEnumerable(Of KeyValuePair(Of Double, Double)),
                                          keepEventGrid As Boolean, maximum As Integer,
                                          cancellation As CancellationToken) As CumulativeIncidenceSeries
        Return CreateCore(label, followUp, steps, keepEventGrid, maximum, cancellation)
    End Function

    Private Shared Function CreateCore(label As String, followUp As Double, steps As IEnumerable(Of KeyValuePair(Of Double, Double)),
                                       keepEventGrid As Boolean, maximum As Integer,
                                       cancellation As CancellationToken) As CumulativeIncidenceSeries
        Const Capacity As String = "One CIF curve exceeds the chart point budget. Run tables only."
        If String.IsNullOrWhiteSpace(label) OrElse Not FineGrayModel.Finite(followUp) OrElse followUp < 0 OrElse steps Is Nothing Then
            Throw New ArgumentException("Supply an identified CIF with finite nonnegative follow-up.")
        End If
        Dim times As New List(Of Double) From {0}
        Dim probabilities As New List(Of Double) From {0}
        Dim previousTime = -1.0, probability = 0.0
        For Each entry In steps
            cancellation.ThrowIfCancellationRequested()
            If Not FineGrayModel.Finite(entry.Key) OrElse entry.Key < 0 OrElse entry.Key <= previousTime OrElse entry.Key > followUp OrElse
               Not FineGrayModel.Finite(entry.Value) OrElse entry.Value < probability OrElse entry.Value > 1 Then
                Throw New ArgumentException("The CIF must have increasing times and nondecreasing probabilities on its observed support.")
            End If
            previousTime = entry.Key
            If entry.Value = probability Then
                If keepEventGrid AndAlso entry.Key > times(times.Count - 1) Then
                    times.Add(entry.Key)
                    probabilities.Add(probability)
                    If times.Count > maximum Then Throw New ArgumentException(Capacity)
                End If
                Continue For
            End If
            If entry.Key > times(times.Count - 1) Then
                times.Add(entry.Key)
                probabilities.Add(probability)
            End If
            times.Add(entry.Key)
            probabilities.Add(entry.Value)
            probability = entry.Value
            If times.Count > maximum Then Throw New ArgumentException(Capacity)
        Next
        If followUp > times(times.Count - 1) Then
            times.Add(followUp)
            probabilities.Add(probability)
        End If
        If times.Count > maximum Then Throw New ArgumentException(Capacity)
        Return New CumulativeIncidenceSeries(label, times, probabilities)
    End Function
End Class
