Option Explicit On
Option Strict On

Imports System
Imports System.Globalization

Namespace ExcelCommon
    ''' <summary>Raw interval fields captured by the original calculation before display formatting.</summary>
    Public NotInheritable Class ConfidenceIntervalSnapshot
        Public Sub New(id As String, label As String, estimate As Double, lower As Double, upper As Double,
                       alpha As Double, Optional standardError As Double? = Nothing,
                       Optional diagnostic As String = "", Optional available As Boolean = True)
            Me.Id = If(id, String.Empty)
            Me.Label = If(label, String.Empty)
            Me.Estimate = estimate
            Me.LowerLimit = lower
            Me.UpperLimit = upper
            Me.Alpha = alpha
            Me.StandardError = standardError
            Me.Diagnostic = If(diagnostic, String.Empty)
            Me.Available = available
        End Sub
        Public ReadOnly Property Id As String
        Public ReadOnly Property Label As String
        Public ReadOnly Property Estimate As Double
        Public ReadOnly Property LowerLimit As Double
        Public ReadOnly Property UpperLimit As Double
        Public ReadOnly Property Alpha As Double
        Public ReadOnly Property StandardError As Double?
        Public ReadOnly Property Diagnostic As String
        Public ReadOnly Property Available As Boolean
    End Class

    ''' <summary>Display-only interval primitives; never evaluates a statistic, SE or critical value.</summary>
    Friend NotInheritable Class IntervalPlotGeometry
        Private Sub New()
        End Sub
        Friend Shared Function Finite(value As Double) As Boolean
            Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
        End Function
        Friend Shared Function ValidAlpha(value As Double) As Boolean
            Return Finite(value) AndAlso value > 0 AndAlso value < 1
        End Function
        Friend Shared Function Number(value As Double) As String
            Return value.ToString("G17", CultureInfo.InvariantCulture)
        End Function
        Friend Shared Function Level(alpha As Double) As String
            Return ((1 - alpha) * 100).ToString("G8", CultureInfo.InvariantCulture) & "% CI (alpha=" & alpha.ToString("G8", CultureInfo.InvariantCulture) & ")"
        End Function
        Friend Shared Function Label(snapshot As ConfidenceIntervalSnapshot, fallback As String) As String
            Return If(String.IsNullOrWhiteSpace(snapshot.Label), fallback, snapshot.Label)
        End Function
        Friend Shared Function CappedInterval(name As String, lower As Double, upper As Double, ordinate As Double,
                                             Optional color As Integer = &HD59B5B) As StatisticalPlotSeries
            Const cap As Double = 0.08
            Return New StatisticalPlotSeries(name,
                {lower, lower, lower, upper, upper, upper},
                {ordinate + cap, ordinate - cap, ordinate, ordinate, ordinate + cap, ordinate - cap},
                False, True, color:=color)
        End Function
    End Class
End Namespace
