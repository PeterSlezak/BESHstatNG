Option Explicit On
Option Strict On
Option Infer On
Imports System
Imports System.Linq
Imports System.Collections.Generic
Public NotInheritable Class CoxCurveGeometry
    Private Sub New()
    End Sub
    Public Shared Sub Validate(survTime As Double(), survProb As Double())
        If survTime Is Nothing Then Throw New ArgumentNullException(NameOf(survTime))
        If survProb Is Nothing Then Throw New ArgumentNullException(NameOf(survProb))
        If survTime.Length <> survProb.Length Then Throw New ArgumentException("survTime and survProb must have the same length.")
    End Sub
    Public Shared Function Axis(survTime As Double()) As ChartAxisScaleResult
        Return ChartAxisScalingCore.Compute(0,survTime.Max())
    End Function
    'Read at each original native assignment, never an earlier constructor snapshot.
    Public Shared Function Snapshot(values As Double()) As Double()
        Return DirectCast(values.Clone(),Double())
    End Function

    ''' <summary>Time, survival and cumulative hazard vertices for the native Cox step curve.</summary>
    Public Shared Function StepVertices(baseline As Double(,)) As Double(,)
        Dim count = baseline.GetLength(0)
        Dim vertices(2 * count, 2) As Double
        vertices(0, 1) = 1.0R
        For row = 0 To count - 1
            Dim left = 2 * row + 1
            If baseline.GetLength(1) > 0 Then
                vertices(left, 0) = baseline(row, 0)
                vertices(left + 1, 0) = baseline(row, 0)
            End If
            vertices(left, 1) = vertices(left - 1, 1)
            vertices(left, 2) = vertices(left - 1, 2)
            For column = 1 To baseline.GetLength(1) - 1
                vertices(left + 1, column) = baseline(row, column)
            Next
        Next
        Return vertices
    End Function
End Class
