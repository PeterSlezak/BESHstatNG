Option Explicit On
Option Strict On
Imports BESHStatNG.Core
Imports System
Imports System.Linq
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Core.parametric

''' <summary>Windows display adapter only; all interval facts come from stored inference.</summary>
Friend NotInheritable Class DunnettMcp
    Private Sub New()
    End Sub
    Friend Shared Function MarkerStyles(result As DunnettResult) As Integer()
        If result Is Nothing OrElse Not result.Available Then Throw New ArgumentException("An available original Dunnett result is required.")
        Return result.Comparisons.Select(Function(row) CInt(If(row.BoundaryUnresolved,
            Microsoft.Office.Interop.Excel.XlMarkerStyle.xlMarkerStyleDiamond,
            If(row.Reject,Microsoft.Office.Interop.Excel.XlMarkerStyle.xlMarkerStyleSquare,Microsoft.Office.Interop.Excel.XlMarkerStyle.xlMarkerStyleCircle)))).ToArray()
    End Function
    Friend Shared Function Prepare(result As DunnettResult, ByRef diagnostic As String) As MultipleComparisonPlotData
        diagnostic=""
        If result Is Nothing OrElse Not result.Available Then
            diagnostic=If(result Is Nothing,"No Dunnett inference.",result.Diagnostic) : Return Nothing
        End If
        Dim rows=result.Comparisons
        Dim display As Func(Of DunnettGroup,String)=Function(g) If(g.Label,"") & " [" & g.Id & "]"
        If rows.Length>20 OrElse rows.Any(Function(r) display(r.Group).Length>240 OrElse display(r.Group).Any(Function(c) Char.IsControl(c))) OrElse display(result.Control).Length>240 OrElse display(result.Control).Any(Function(c) Char.IsControl(c)) Then
            diagnostic="Windows Dunnett MCP chart: limit is 20 comparisons and 240 UTF-16 units per group identity/label." : Return Nothing
        End If
        For Each row In rows
            If Not {row.Difference,row.Lower,row.Upper,row.Upper-row.Difference,row.Difference-row.Lower}.All(Function(v) Dunnett.Finite(v)) OrElse row.Lower>row.Difference OrElse row.Upper<row.Difference Then
                diagnostic="Windows Dunnett MCP chart: interval/error amounts are not representable." : Return Nothing
            End If
        Next
        Dim data As New MultipleComparisonPlotData With {.ProcedureName="Dunnett",.Alpha=result.Alpha,
            .Labels=rows.Select(Function(r) Wrap(display(r.Group)) & vbLf & Wrap("vs " & display(result.Control)) & vbLf & Wrap(ComparisonChartPolicy.DunnettDecision(r))).ToArray(),
            .Estimates=rows.Select(Function(r) r.Difference).ToArray(),.LowerLimits=rows.Select(Function(r) r.Lower).ToArray(),.UpperLimits=rows.Select(Function(r) r.Upper).ToArray()}
        Dim lo=Math.Min(0,data.LowerLimits.Min()),hi=Math.Max(0,data.UpperLimits.Max())
        Dim scale=ChartAxisScalingCore.Compute(lo,hi)
        If Not {scale.Min,scale.Max,scale.Scale}.All(Function(v) Dunnett.Finite(v)) OrElse scale.Scale<=0 OrElse scale.Min>lo OrElse scale.Max<hi OrElse scale.Max<=scale.Min Then
            diagnostic="Windows Dunnett MCP chart: numeric axis scale is not representable; inference/tables remain available." : Return Nothing
        End If
        Return data
    End Function
    Private Shared Function Wrap(value As String) As String
        Dim lines As New Collections.Generic.List(Of String)
        While value.Length>40
            Dim cut=value.LastIndexOf(" "c,40,40)
            If cut<16 Then cut=40
            If Char.IsHighSurrogate(value(cut-1)) Then cut-=1
            lines.Add(value.Substring(0,cut)) : value=value.Substring(cut)
            If value.StartsWith(" ",StringComparison.Ordinal) Then value=value.Substring(1)
        End While
        lines.Add(value) : Return String.Join(vbLf,lines)
    End Function
    Friend Shared Function Height(data As MultipleComparisonPlotData) As Double
        Dim lines=data.Labels.Max(Function(s) s.Split(ChrW(10)).Length)
        Return Math.Max(320,150+data.Labels.Length*Math.Max(32,lines*11+12))
    End Function
End Class
