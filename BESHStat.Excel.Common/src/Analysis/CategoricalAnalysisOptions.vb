Option Explicit On
Option Strict On

Imports System

Public MustInherit Class CategoricalAnalysisOptions
    Inherits SpreadsheetAnalysisOptions

    Protected Sub New(alpha As Double)
        If Not (alpha > 0.0R AndAlso alpha < 1.0R) Then
            Throw New ArgumentOutOfRangeException(NameOf(alpha), "Alpha must be finite and between zero and one.")
        End If
        Me.Alpha = alpha
    End Sub

    Public ReadOnly Property Alpha As Double
End Class

Public NotInheritable Class TwoByTwoAnalysisOptions
    Inherits CategoricalAnalysisOptions

    Public Sub New(Optional alpha As Double = 0.05R, Optional fisher As Boolean = True,
                   Optional chiSquare As Boolean = True, Optional association As Boolean = True,
                   Optional liddell As Boolean = True, Optional oddsRatio As Boolean = True,
                   Optional riskRatio As Boolean = True)
        MyBase.New(alpha)
        Me.Fisher = fisher
        Me.ChiSquare = chiSquare
        Me.Association = association
        Me.Liddell = liddell
        Me.OddsRatio = oddsRatio
        Me.RiskRatio = riskRatio
    End Sub

    Public ReadOnly Property Fisher As Boolean
    Public ReadOnly Property ChiSquare As Boolean
    Public ReadOnly Property Association As Boolean
    Public ReadOnly Property Liddell As Boolean
    Public ReadOnly Property OddsRatio As Boolean
    Public ReadOnly Property RiskRatio As Boolean
End Class

Public NotInheritable Class ProportionsAnalysisOptions
    Inherits CategoricalAnalysisOptions

    Public Sub New(Optional alpha As Double = 0.05R)
        MyBase.New(alpha)
    End Sub
End Class

Public NotInheritable Class RxCAnalysisOptions
    Inherits CategoricalAnalysisOptions

    Public Sub New(Optional alpha As Double = 0.05R, Optional nominal As Boolean = True,
                   Optional exact As Boolean = True, Optional ordinal As Boolean = True, Optional trend As Boolean = True)
        MyBase.New(alpha)
        Me.Nominal = nominal
        Me.Exact = exact
        Me.Ordinal = ordinal
        Me.Trend = trend
    End Sub

    Public ReadOnly Property Nominal As Boolean
    Public ReadOnly Property Exact As Boolean
    Public ReadOnly Property Ordinal As Boolean
    Public ReadOnly Property Trend As Boolean
End Class

Public NotInheritable Class MantelHaenszelAnalysisOptions
    Inherits CategoricalAnalysisOptions

    Public Sub New(Optional alpha As Double = 0.05R)
        MyBase.New(alpha)
    End Sub
End Class
