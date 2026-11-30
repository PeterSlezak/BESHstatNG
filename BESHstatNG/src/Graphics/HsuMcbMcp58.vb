Option Explicit On
Option Strict On
Imports System
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Core.parametric

''' <summary>Display-only bridge to the same standard Excel MCP pipeline as Tukey/Dunnett.</summary>
Friend NotInheritable Class HsuMcbMcp58
    Private Sub New()
    End Sub
    Friend Shared Function Prepare(prepared As HsuMcbPrepared57, ByRef diagnostic As String) As MultipleComparisonPlotData
        diagnostic=""
        If prepared Is Nothing Then diagnostic="No Hsu MCB inference." : Return Nothing
        If prepared.BoundSpec Is Nothing Then diagnostic="Hsu MCB bound plot was not requested." : Return Nothing
        If Not prepared.BoundSpec.Available Then diagnostic=prepared.BoundSpec.Diagnostic : Return Nothing
        Return prepared.BoundSpec.ToPlotData()
    End Function
    Friend Shared Function Height(data As MultipleComparisonPlotData) As Double
        Return HsuMcbBoundSpec58.SuggestedHeight(data.Labels)
    End Function
End Class
