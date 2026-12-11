Option Explicit On
Option Strict On
Imports BESHStatNG.Core.equivalencetests

''' <summary>Immutable copy of the existing engine's separate CI assessment; never recalculates a decision.</summary>
Public NotInheritable Class PreparedMarginAssessment
    Friend Sub New(value As MarginCiAssessmentResult)
        Estimate = value.Estimate : LowerMargin = value.LowerMargin : UpperMargin = value.UpperMargin
        IsPointEstimateWithinMargins = value.IsPointEstimateWithinMargins
        IsConfidenceIntervalWithinMargins = value.IsConfidenceIntervalWithinMargins
        SupportsLowerNonInferiority = value.SupportsLowerNonInferiority : SupportsUpperNonInferiority = value.SupportsUpperNonInferiority
        Conclusion = value.Conclusion
        Dim ci = value.ConfidenceInterval
        IntervalEstimate = ci.Estimate : IntervalAlpha = ci.alpha : LowerLimit = ci.LowerLimit : UpperLimit = ci.UpperLimit
    End Sub
    Public ReadOnly Property Estimate As Double
    Public ReadOnly Property LowerMargin As Double
    Public ReadOnly Property UpperMargin As Double
    Public ReadOnly Property IsPointEstimateWithinMargins As Boolean
    Public ReadOnly Property IsConfidenceIntervalWithinMargins As Boolean
    Public ReadOnly Property SupportsLowerNonInferiority As Boolean
    Public ReadOnly Property SupportsUpperNonInferiority As Boolean
    Public ReadOnly Property Conclusion As String
    Public ReadOnly Property IntervalEstimate As Double
    Public ReadOnly Property IntervalAlpha As Double
    Public ReadOnly Property LowerLimit As Double
    Public ReadOnly Property UpperLimit As Double
End Class
