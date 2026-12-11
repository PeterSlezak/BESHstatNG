Option Explicit On
Option Strict On
Imports System

Namespace parametric
    ''' <summary>Copy of inference already computed by UnpairedTtest. No refit or formatting.</summary>
    Public NotInheritable Class UnpairedTTestSnapshot
        Friend Sub New(statistic As Double, p As Double, df As Double, se As Double, ci As ConfidenceIntervalResult)
            TestStatistic = statistic : PValue = p : DegreesOfFreedom = df : StandardError = se
            Estimate = ci.Estimate : LowerLimit = ci.LowerLimit : UpperLimit = ci.UpperLimit : Alpha = ci.alpha
        End Sub
        Public ReadOnly Property TestStatistic As Double
        Public ReadOnly Property PValue As Double
        Public ReadOnly Property DegreesOfFreedom As Double
        Public ReadOnly Property StandardError As Double
        Public ReadOnly Property Estimate As Double
        Public ReadOnly Property LowerLimit As Double
        Public ReadOnly Property UpperLimit As Double
        Public ReadOnly Property Alpha As Double
    End Class
End Namespace
