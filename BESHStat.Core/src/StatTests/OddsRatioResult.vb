Option Explicit On
Option Strict On
Imports System

Namespace contingencytable
    ''' <summary>Immutable raw interval and original method status; no lazy display getter is evaluated.</summary>
    Public NotInheritable Class RatioIntervalResult
        Private ReadOnly _legacyText As String
        Friend Sub New(value As ConfidenceIntervalResult, available As Boolean, diagnostic As String, legacyText As String)
            Estimate = value.Estimate : LowerLimit = value.LowerLimit : UpperLimit = value.UpperLimit
            Alpha = value.alpha : Me.Available = available : Me.Diagnostic = diagnostic : _legacyText = legacyText
        End Sub
        Public ReadOnly Property Estimate As Double
        Public ReadOnly Property LowerLimit As Double
        Public ReadOnly Property UpperLimit As Double
        Public ReadOnly Property Alpha As Double
        Public ReadOnly Property Available As Boolean
        Public ReadOnly Property Diagnostic As String
        Public Function ToLegacyResult() As ConfidenceIntervalResult
            Dim result As New ConfidenceIntervalResult With {.Estimate=Estimate,.LowerLimit=LowerLimit,.UpperLimit=UpperLimit,.alpha=Alpha}
            If Not String.IsNullOrEmpty(_legacyText) Then result.strConfidenceInterval = _legacyText
            Return result
        End Function
    End Class
    Public NotInheritable Class OddsRatioResult
        Friend Sub New(woolf As RatioIntervalResult, conditional As RatioIntervalResult)
            Me.Woolf = woolf : Cornfield = conditional
        End Sub
        Public ReadOnly Property Woolf As RatioIntervalResult
        Public ReadOnly Property Cornfield As RatioIntervalResult
        Public Function ToLegacyResults() As (ConfidenceIntervalResult, ConfidenceIntervalResult)
            Return (Woolf.ToLegacyResult(), Cornfield.ToLegacyResult())
        End Function
    End Class
End Namespace
