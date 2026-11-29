Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq

Namespace ExcelCommon
    ''' <summary>Single-table method-specific ratio intervals on an original-unit logarithmic axis.</summary>
    Public NotInheritable Class ContingencyForestPlot
        Private Sub New()
        End Sub

        Public Shared Function BuildOddsRatio(intervals As IEnumerable(Of ConfidenceIntervalSnapshot)) As StatisticalPlotSpec
            Return Build(intervals, {"or.woolf", "or.cornfield"}, {"Woolf", "Conditional mid-p (Cornfield)"},
                         "odds-ratio", "Single-table odds ratio / method-specific confidence intervals")
        End Function

        Public Shared Function BuildRiskRatio(intervals As IEnumerable(Of ConfidenceIntervalSnapshot)) As StatisticalPlotSpec
            Return Build(intervals, {"rr"}, {"Risk ratio (log-normal/Wald)"},
                         "risk-ratio", "Single-table risk ratio / column-based risks; log-normal/Wald interval")
        End Function

        Private Shared Function Build(intervals As IEnumerable(Of ConfidenceIntervalSnapshot), ids As String(), labels As String(),
                                      key As String, title As String) As StatisticalPlotSpec
            Dim supplied = If(intervals, Array.Empty(Of ConfidenceIntervalSnapshot)()).ToArray()
            Dim drawable As New List(Of KeyValuePair(Of ConfidenceIntervalSnapshot, String))
            Dim notes As New List(Of String)
            Dim omitted As New List(Of String)
            If supplied.Any(Function(item) item Is Nothing) Then notes.Add("An absent interval snapshot could not be assigned to a method.")
            For index = 0 To ids.Length - 1
                Dim id = ids(index)
                Dim found = supplied.Where(Function(item) item IsNot Nothing AndAlso String.Equals(item.Id, id, StringComparison.Ordinal)).ToArray()
                If found.Length <> 1 Then
                    notes.Add(labels(index) & If(found.Length = 0, ": no stored interval result was supplied.", ": duplicate result identities prevent an unambiguous graphical row."))
                    omitted.Add(labels(index) & If(found.Length = 0, " (no stored result)", " (duplicate result identities)"))
                    Continue For
                End If
                Dim titleReason As String = String.Empty
                Dim snapshot = found(0), reason = IneligibleReason(snapshot, titleReason)
                Dim label = MethodLabel(snapshot, labels(index))
                If reason <> String.Empty Then
                    notes.Add(label & ": " & reason & If(snapshot.Diagnostic = String.Empty, String.Empty, " " & snapshot.Diagnostic))
                    omitted.Add(labels(index) & " (" & titleReason & ")")
                    Continue For
                End If
                drawable.Add(New KeyValuePair(Of ConfidenceIntervalSnapshot, String)(snapshot, label))
                If snapshot.Diagnostic <> String.Empty Then notes.Add(label & ": " & snapshot.Diagnostic)
                If snapshot.Estimate < snapshot.LowerLimit OrElse snapshot.Estimate > snapshot.UpperLimit Then notes.Add(label & ": estimate lies outside the stored interval; the original interval segment and independent marker are retained without negative error lengths.")
            Next
            If omitted.Count > 0 Then title &= "; unavailable: " & String.Join(", ", omitted)
            If drawable.Count = 0 Then Return StatisticalPlotSpec.Unavailable(key, title, "No eligible finite ratio interval row. " & String.Join(" ", notes))

            Dim coordinates = drawable.SelectMany(Function(row) New Double() {row.Key.Estimate, row.Key.LowerLimit, row.Key.UpperLimit}).Concat({1.0}).ToArray()
            Dim xmin As Double, xmax As Double, axisNote As String = String.Empty
            If Not TryLogBounds(coordinates, xmin, xmax, axisNote) Then Return StatisticalPlotSpec.Unavailable(key, title, "A finite positive logarithmic axis enclosing every stored endpoint, estimate and null=1 is unavailable. " & String.Join(" ", notes))
            If axisNote <> String.Empty Then notes.Add(axisNote)
            Dim lines As New List(Of StatisticalPlotSeries)
            For index = 0 To drawable.Count - 1
                Dim row = drawable(index), snapshot = row.Key, label = row.Value
                Dim ordinate = CDbl(drawable.Count - index)
                lines.Add(IntervalPlotGeometry.CappedInterval(label & " interval", snapshot.LowerLimit, snapshot.UpperLimit, ordinate))
                Dim pointLabel = label & "; " & IntervalPlotGeometry.Level(snapshot.Alpha) & "; estimate=" & IntervalPlotGeometry.Number(snapshot.Estimate)
                If snapshot.Estimate < snapshot.LowerLimit OrElse snapshot.Estimate > snapshot.UpperLimit Then pointLabel &= "; point outside stored interval"
                lines.Add(New StatisticalPlotSeries(label & " estimate", {snapshot.Estimate}, {ordinate}, True, False, {pointLabel}, &HD59B5B))
            Next
            Dim ymin = 0.5, ymax = drawable.Count + 0.5
            lines.Add(New StatisticalPlotSeries("Null ratio = 1", {1.0, 1.0}, {ymin, ymax}, False, True,
                                                {String.Empty, "Null = 1"}, &H606060, True))
            title &= "; null=1; " & String.Join("; ", drawable.Select(Function(row) IntervalPlotGeometry.Level(row.Key.Alpha)).Distinct(StringComparer.Ordinal))
            notes.Add("Raw positive ratio coordinates and the original method-specific intervals are shown; the value axis is logarithmic base ten. This is not a meta-analysis, pooled effect or simultaneous interval family.")
            Return New StatisticalPlotSpec(key, title, "Ratio (original units; logarithmic base ten)", "Interval method", xmin, xmax, 1,
                                           ymin, ymax, 1, True, lines, String.Join(" ", notes))
        End Function

        Private Shared Function MethodLabel(snapshot As ConfidenceIntervalSnapshot, canonical As String) As String
            If String.IsNullOrWhiteSpace(snapshot.Label) OrElse String.Equals(snapshot.Label, canonical, StringComparison.Ordinal) Then Return canonical
            Return canonical & " [" & snapshot.Label & "]"
        End Function

        Private Shared Function IneligibleReason(snapshot As ConfidenceIntervalSnapshot, ByRef titleReason As String) As String
            If Not snapshot.Available Then
                titleReason = "original calculation unavailable"
                Return "The original calculation marked this method unavailable."
            End If
            If Not IntervalPlotGeometry.ValidAlpha(snapshot.Alpha) Then
                titleReason = "invalid stored alpha"
                Return "The stored confidence level is unavailable: alpha must be finite and strictly between zero and one."
            End If
            If Not IntervalPlotGeometry.Finite(snapshot.Estimate) OrElse snapshot.Estimate <= 0 Then
                titleReason = "nonfinite/nonpositive estimate"
                Return "The stored estimate is nonfinite or nonpositive; a logarithmic point cannot be manufactured."
            End If
            If Not IntervalPlotGeometry.Finite(snapshot.LowerLimit) OrElse Not IntervalPlotGeometry.Finite(snapshot.UpperLimit) OrElse snapshot.LowerLimit <= 0 OrElse snapshot.UpperLimit <= 0 Then
                titleReason = "nonfinite/nonpositive endpoint"
                Return "A stored endpoint is nonfinite or nonpositive; no finite logarithmic confidence bar is drawn."
            End If
            If snapshot.LowerLimit >= snapshot.UpperLimit Then
                titleReason = "reversed/degenerate interval"
                Return "The stored interval is reversed or degenerate; endpoints are not reordered or repaired."
            End If
            Return String.Empty
        End Function

        Private Shared Function TryLogBounds(values As Double(), ByRef lower As Double, ByRef upper As Double, ByRef diagnostic As String) As Boolean
            Dim minimum = values.Min(), maximum = values.Max()
            If Not IntervalPlotGeometry.Finite(minimum) OrElse Not IntervalPlotGeometry.Finite(maximum) OrElse minimum <= 0 OrElse minimum >= maximum Then Return False
            Dim lowExponent = Math.Floor(Math.Log10(minimum)), highExponent = Math.Ceiling(Math.Log10(maximum))
            lower = Math.Pow(10, lowExponent)
            upper = Math.Pow(10, highExponent)
            If lower = minimum Then lower = Math.Pow(10, lowExponent - 1)
            If upper = maximum Then upper = Math.Pow(10, highExponent + 1)
            Dim exactBoundary = False
            If Not IntervalPlotGeometry.Finite(lower) OrElse lower <= 0 OrElse lower > minimum Then lower = minimum : exactBoundary = True
            If Not IntervalPlotGeometry.Finite(upper) OrElse upper < maximum Then upper = maximum : exactBoundary = True
            If exactBoundary Then diagnostic = "An outward decade bound was not representable; the exact finite positive data endpoint is retained as the axis boundary, without a synthetic cap or epsilon."
            Return IntervalPlotGeometry.Finite(lower) AndAlso IntervalPlotGeometry.Finite(upper) AndAlso lower > 0 AndAlso lower < upper AndAlso lower <= minimum AndAlso upper >= maximum AndAlso lower <= 1 AndAlso upper >= 1
        End Function
    End Class
End Namespace
