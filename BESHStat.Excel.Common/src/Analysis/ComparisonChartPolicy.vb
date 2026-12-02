Option Explicit On
Option Strict On
Option Infer On
Option Compare Text
Imports BESHStatNG.Core.parametric
Imports System
Imports System.Linq
Imports System.Collections.Generic
Imports BESHStatNG.Core

Public NotInheritable Class PlotPointLabel
Public Sub New(orderedOrdinal As Integer,text As String)
Me.OrderedOrdinal=orderedOrdinal:ExcelPointIndex=ComparisonChartPolicy.PointIndex(orderedOrdinal):Me.Text=text
End Sub
Public ReadOnly Property OrderedOrdinal As Integer
Public ReadOnly Property ExcelPointIndex As Integer
Public ReadOnly Property Text As String
End Class
Public Module ComparisonChartPolicy

        Public Sub ValidatePlotData(data As Global.BESHStatNG.Core.parametric.MultipleComparisonPlotData)
            If data Is Nothing Then Throw New ArgumentNullException(NameOf(data))
            If data.Labels Is Nothing OrElse data.Estimates Is Nothing OrElse
               data.LowerLimits Is Nothing OrElse data.UpperLimits Is Nothing Then
                Throw New ArgumentException("Multiple-comparison plot data are incomplete.", NameOf(data))
            End If
            Dim n As Integer = data.Estimates.Length
            If n = 0 OrElse data.Labels.Length <> n OrElse data.LowerLimits.Length <> n OrElse
               data.UpperLimits.Length <> n Then
                Throw New ArgumentException("Multiple-comparison plot arrays must have equal non-zero lengths.", NameOf(data))
            End If
        End Sub

        Public Function BuildTitle(data As Global.BESHStatNG.Core.parametric.MultipleComparisonPlotData) As String
            Dim confidenceLevel As Double = (1.0 - data.Alpha) * 100.0
            If IsHsuMcb(data) Then
                Return "Hsu MCB Simultaneous " & confidenceLevel.ToString("0.####", Globalization.CultureInfo.InvariantCulture) & "% Bounds" & Convert.ToChar(10).ToString() &
                    If(data.ProcedureName="Hsu MCB (highest)","Highest mean is best","Lowest mean is best")
            End If
            Dim qualifier As String
            Select Case data.ProcedureName
                Case "Tukey-Kramer", "Bonferroni", "Games-Howell", "Dunnett"
                    qualifier = " Simultaneous "
                Case Else
                    qualifier = " "
            End Select
            Return data.ProcedureName & qualifier & confidenceLevel.ToString("0.##") & "% CIs" & Convert.ToChar(10).ToString() &
                   "Differences of Means"
        End Function
        Public Function IsHsuMcb(data As Global.BESHStatNG.Core.parametric.MultipleComparisonPlotData) As Boolean
            Return data IsNot Nothing AndAlso (data.ProcedureName="Hsu MCB (highest)" OrElse data.ProcedureName="Hsu MCB (lowest)")
        End Function
        Public Function AxisTitle(data As Global.BESHStatNG.Core.parametric.MultipleComparisonPlotData) As String
            If IsHsuMcb(data) Then Return "Mean minus best of other means"
            If data.ProcedureName="Dunnett" Then Return "Treatment minus control"
            Select Case data.ProcedureName
                Case "Fisher's LSD", "Bonferroni", "Tukey-Kramer", "Games-Howell"
                    Return "Difference of means (first group minus second)"
                Case Else
                    Return "Difference of means"
            End Select
        End Function
        'Native captions are separate from accepted portable illustration captions.
        Public Function NativeTitle(data As MultipleComparisonPlotData, Optional decisionMarkers As Boolean=False) As String
            If data.ProcedureName = "Dunnett" Then
                Return "Two-sided single-step Dunnett simultaneous " & ((1.0 - data.Alpha) * 100).ToString("0.####", Globalization.CultureInfo.InvariantCulture) & "% CIs" & vbLf & "Treatment minus control; null = 0" & If(decisionMarkers, vbLf & "Square: reject; circle: do not reject; diamond: unresolved", "")
            End If
            If IsHsuMcb(data) Then Return BuildTitle(data) & vbLf & "Constrained zero bounds are not equivalence"
            If data.ProcedureName = "Fisher's LSD" Then
                Return "Fisher's LSD individual unadjusted " & ((1.0 - data.Alpha) * 100).ToString("0.####", Globalization.CultureInfo.InvariantCulture) & "% CIs" & vbLf & "Differences of Means"
            End If
            Return BuildTitle(data)
        End Function

        Public Function DunnettDecision(row As DunnettComparison) As String
            If row Is Nothing Then Throw New ArgumentNullException(NameOf(row))
            If row.BoundaryUnresolved Then Return "Numerically unresolved at decision boundary; stored strict decision: " & If(row.Reject,"Reject difference = 0","Do not reject difference = 0")
            Return If(row.Reject, "Reject difference = 0", "Do not reject difference = 0; not equivalence")
        End Function

        Public Function Describe(data As MultipleComparisonPlotData) As String
            ValidatePlotData(data)
            Dim meaning = "Point estimates and stored " & If(IsHsuMcb(data), "simultaneous constrained bounds", "confidence interval endpoints") & "; null/reference = 0; alpha = " & data.Alpha.ToString("R", Globalization.CultureInfo.InvariantCulture) & "."
            If data.ProcedureName="Fisher's LSD" OrElse data.ProcedureName="Bonferroni" OrElse data.ProcedureName="Tukey-Kramer" OrElse data.ProcedureName="Games-Howell" Then meaning &= " Bracketed group ordinals, when present, identify admitted source group order; estimates are first-group mean minus second-group mean."
            If data.ProcedureName="Fisher's LSD" Then meaning &= " These are individual unadjusted intervals, not a simultaneous family confidence statement."
            If IsHsuMcb(data) Then meaning &= " Zero endpoints are weak bounds, not equivalence or strict superiority. Candidate status is stated in each row label."
            If data.ProcedureName = "Dunnett" Then meaning &= " Two-sided single-step simultaneous family; treatment minus the selected control. Decisions come from the original result, not interval rounding."
            Return ChartSemanticDescription.Create(NativeTitle(data), AxisTitle(data), "Ordered comparisons", meaning, seriesNames:=data.Labels)
        End Function

        Public Function DescribeDunnett(result As DunnettResult) As String
            If result Is Nothing Then Throw New ArgumentNullException(NameOf(result))
            Dim rows = result.Comparisons.Select(Function(row) row.Group.Label & " [" & row.Group.Id & "]; " & DunnettDecision(row) & If(String.IsNullOrEmpty(row.Diagnostic), "", "; " & row.Diagnostic))
            Return ChartSemanticDescription.Create("Two-sided single-step Dunnett simultaneous confidence intervals", "Treatment minus control", "Ordered treatments",
                "Point = treatment minus selected control " & result.Control.Label & " [" & result.Control.Id & "]; reference/no effect = 0; alpha = " & result.Alpha.ToString("R", Globalization.CultureInfo.InvariantCulture) & "; confidence = " & (1.0-result.Alpha).ToString("R", Globalization.CultureInfo.InvariantCulture) & "; pooled df = " & result.DegreesOfFreedom.ToString("R", Globalization.CultureInfo.InvariantCulture) & "; simultaneous family contains all " & result.Comparisons.Length.ToString(Globalization.CultureInfo.InvariantCulture) & " treatment-minus-control comparisons. Non-rejection is not equivalence. Square: reject; circle: do not reject; diamond: numerically unresolved.", result.Diagnostic, rows)
        End Function

        Public Function DescribeHsuMcb(result As HsuMcbResult) As String
            If result Is Nothing Then Throw New ArgumentNullException(NameOf(result))
            Dim rows = result.Comparisons.Select(Function(row) HsuMcbPrepared.Display(row.Group) & "; " & HsuMcbPrepared.CandidateText(result,row))
            Return ChartSemanticDescription.Create("Hsu single-step simultaneous constrained MCB bounds", "Mean minus best of other means", "Ordered groups",
                If(result.Direction = BestDirection.HighestMean, "Highest mean is best", "Lowest mean is best") & "; alpha = " & result.Alpha.ToString("R", Globalization.CultureInfo.InvariantCulture) & "; confidence = " & (1.0-result.Alpha).ToString("R", Globalization.CultureInfo.InvariantCulture) & "; pooled df = " & result.DegreesOfFreedom.ToString("R", Globalization.CultureInfo.InvariantCulture) & ". Zero endpoints are weak constrained bounds, not equivalence or strict superiority; candidate status is stated for each group.", result.Diagnostic, rows)
        End Function
Public Function LabelOrdinals(pointCount As Integer,labelCount As Integer) As Integer()
Dim result As New List(Of Integer)
For i As Integer=1 To Math.Min(pointCount,labelCount)
result.Add(i-1)
Next
Return result.ToArray()
End Function
Public Function LabelAt(labels As String(),orderedOrdinal As Integer) As PlotPointLabel
Return New PlotPointLabel(orderedOrdinal,labels(orderedOrdinal))
End Function
Public Function PointIndex(orderedOrdinal As Integer) As Integer
Return orderedOrdinal+1
End Function
Public Function ValueAxisMaximum(count As Integer) As Double
Return count+0.8
End Function
End Module
