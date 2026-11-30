Option Explicit On
Option Strict On
Option Infer On
Imports BESHStatNG.Core

Imports System


''' <summary>
''' Windows compatibility entry point for bullet chart preparation.
'''Calculation and result contracts are owned by BESHStat.Core; the Excel renderer
''' and Windows UI continue to use this original public API.
''' </summary>
Public NotInheritable Class BulletChart
    Public Const MinimumQualitativeRanges As Integer = BulletChartCore.MinimumQualitativeRanges
    Public Const MaximumQualitativeRanges As Integer = BulletChartCore.MaximumQualitativeRanges

    Private Sub New()
    End Sub

End Class
