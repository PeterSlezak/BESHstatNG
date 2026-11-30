Option Explicit On
Option Strict On
Option Infer On

Imports System

''' <summary>Windows compatibility façade for ladder/slope plot data preparation.</summary>
Public NotInheritable Class LadderPlot
    Private Sub New()
    End Sub

    ''' <summary>Normal X coordinate for the First/Before side.</summary>
    Public Const FirstBaseXPosition As Double = 1.0R

    ''' <summary>Normal X coordinate for the Second/After side.</summary>
    Public Const SecondBaseXPosition As Double = 2.0R
End Class
