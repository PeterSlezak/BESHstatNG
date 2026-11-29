Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Collections.ObjectModel
Imports System.Linq

Namespace ExcelCommon
    ''' <summary>Four ordered association-coefficient plots from the original stored Wald intervals.</summary>
    Public NotInheritable Class OrdinalAssociationPlot
        Private Sub New()
        End Sub

        Public Shared Function Build(intervals As IEnumerable(Of ConfidenceIntervalSnapshot)) As IReadOnlyList(Of StatisticalPlotSpec)
            Dim ids As String() = {"ordinal.tau-b", "ordinal.tau-c", "ordinal.gamma", "ordinal.somers"}
            Dim labels As String() = {"Kendall's tau-b", "Kendall's tau-c", "Goodman-Kruskal's Gamma", "Somers' D (columns as dependent variable)"}
            Dim supplied = If(intervals, Array.Empty(Of ConfidenceIntervalSnapshot)()).ToArray()
            Dim chosen(ids.Length - 1) As ConfidenceIntervalSnapshot
            Dim reasons(ids.Length - 1) As String
            For index = 0 To ids.Length - 1
                Dim id = ids(index)
                Dim matches = supplied.Where(Function(item) item IsNot Nothing AndAlso String.Equals(item.Id, id, StringComparison.Ordinal)).ToArray()
                If matches.Length <> 1 Then
                    reasons(index) = If(matches.Length = 0, "No stored interval result was supplied.", "Duplicate result identities prevent an unambiguous graphical measure.")
                    Continue For
                End If
                Dim reason = IneligibleReason(matches(0))
                If reason <> String.Empty Then
                    reasons(index) = reason & If(matches(0).Diagnostic = String.Empty, String.Empty, " " & matches(0).Diagnostic)
                Else
                    chosen(index) = matches(0)
                End If
            Next

            Dim eligible = chosen.Where(Function(item) item IsNot Nothing).ToArray()
            Dim xmin = -1.0, xmax = 1.0
            If eligible.Length > 0 Then
                xmin = Math.Min(xmin, eligible.Min(Function(item) item.LowerLimit))
                xmax = Math.Max(xmax, eligible.Max(Function(item) item.UpperLimit))
            End If
            'Division precedes subtraction, so a finite signed scale does not overflow merely
            'because the full endpoint span exceeds Double.MaxValue.
            Dim major = xmax / 4 - xmin / 4
            Dim expanded = xmin < -1 OrElse xmax > 1
            Dim output As New List(Of StatisticalPlotSpec)
            For index = 0 To ids.Length - 1
                Dim key = ids(index), snapshot = chosen(index), label = labels(index)
                If snapshot Is Nothing Then
                    output.Add(StatisticalPlotSpec.Unavailable(key, label & " / original Wald confidence interval", label & ": " & reasons(index)))
                    Continue For
                End If
                If Not IntervalPlotGeometry.Finite(xmin) OrElse Not IntervalPlotGeometry.Finite(xmax) OrElse xmin >= xmax OrElse Not IntervalPlotGeometry.Finite(major) OrElse major <= 0 Then
                    output.Add(StatisticalPlotSpec.Unavailable(key, label & " / original Wald confidence interval", "A finite common coefficient axis enclosing the theoretical bounds and every eligible stored endpoint is unavailable."))
                    Continue For
                End If
                If Not String.IsNullOrWhiteSpace(snapshot.Label) AndAlso Not String.Equals(snapshot.Label, label, StringComparison.Ordinal) Then label &= " [" & snapshot.Label & "]"
                Dim lines As New List(Of StatisticalPlotSeries) From {
                    IntervalPlotGeometry.CappedInterval(label & " interval", snapshot.LowerLimit, snapshot.UpperLimit, 1),
                    New StatisticalPlotSeries(label & " estimate", {snapshot.Estimate}, {1.0}, True, False,
                                              {label & "; " & IntervalPlotGeometry.Level(snapshot.Alpha) & "; estimate=" & IntervalPlotGeometry.Number(snapshot.Estimate)}, &HD59B5B),
                    New StatisticalPlotSeries("Null association = 0", {0.0, 0.0}, {0.5, 1.5}, False, True,
                                              {String.Empty, "Null = 0"}, &H606060, True)}
                Dim diagnostic = "Original untruncated normal/Wald approximation; no clipping, transformation or significance shading."
                If expanded Then
                    lines.Add(New StatisticalPlotSeries("Theoretical lower parameter bound", {-1.0, -1.0}, {0.5, 1.5}, False, True,
                                                        {String.Empty, "Theoretical bound -1"}, &HA0A0A0, True))
                    lines.Add(New StatisticalPlotSeries("Theoretical upper parameter bound", {1.0, 1.0}, {0.5, 1.5}, False, True,
                                                        {String.Empty, "Theoretical bound +1"}, &HA0A0A0, True))
                    diagnostic &= " The common axis is expanded beyond theoretical [-1,1] to display every eligible stored interval endpoint. Endpoints beyond the parameter bounds are approximation output, not possible parameter values."
                End If
                If snapshot.Diagnostic <> String.Empty Then diagnostic &= " " & snapshot.Diagnostic
                Dim title = label & " / " & IntervalPlotGeometry.Level(snapshot.Alpha) & "; original untruncated Wald approximation; theoretical parameter [-1,1]"
                output.Add(New StatisticalPlotSpec(key, title, "Association coefficient (original untruncated Wald interval)", "Estimate and confidence interval",
                                                   xmin, xmax, major, 0.5, 1.5, 1, False, lines, diagnostic))
            Next
            Return New ReadOnlyCollection(Of StatisticalPlotSpec)(output)
        End Function

        Private Shared Function IneligibleReason(snapshot As ConfidenceIntervalSnapshot) As String
            If Not snapshot.Available Then Return "The original calculation marked this measure unavailable."
            If Not IntervalPlotGeometry.ValidAlpha(snapshot.Alpha) Then Return "The stored confidence level is unavailable: alpha must be finite and strictly between zero and one."
            If Not IntervalPlotGeometry.Finite(snapshot.Estimate) OrElse snapshot.Estimate < -1 OrElse snapshot.Estimate > 1 Then Return "The stored estimate is nonfinite or outside the association parameter domain [-1,1]; it is not clamped."
            If Not snapshot.StandardError.HasValue OrElse Not IntervalPlotGeometry.Finite(snapshot.StandardError.GetValueOrDefault()) OrElse snapshot.StandardError.GetValueOrDefault() < 0 Then Return "The stored standard error is missing, nonfinite or negative."
            If Not IntervalPlotGeometry.Finite(snapshot.LowerLimit) OrElse Not IntervalPlotGeometry.Finite(snapshot.UpperLimit) Then Return "A stored confidence endpoint is nonfinite; a finite endpoint cannot be manufactured."
            If snapshot.LowerLimit > snapshot.UpperLimit Then Return "The stored confidence interval is reversed; endpoints are not reordered."
            If snapshot.Estimate < snapshot.LowerLimit OrElse snapshot.Estimate > snapshot.UpperLimit Then Return "The original Wald interval is inconsistent with its stored estimate; no replacement interval is calculated."
            If snapshot.StandardError.Value = 0 Then
                If snapshot.LowerLimit <> snapshot.Estimate OrElse snapshot.UpperLimit <> snapshot.Estimate Then Return "The stored zero standard error and interval endpoints are inconsistent."
            ElseIf snapshot.LowerLimit = snapshot.UpperLimit Then
                Return "The positive-SE interval is collapsed at stored precision; its width is not representable."
            End If
            Return String.Empty
        End Function
    End Class
End Namespace
