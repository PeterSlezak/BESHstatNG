Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Text

''' <summary>Plain display text derived from already prepared chart facts.
''' Callers supply their bounded, prepared series in source order. This does not
''' infer a decision, calculate uncertainty or alter a wire contract.</summary>
Public NotInheritable Class ChartSemanticDescription
    Private Sub New()
    End Sub

    Public Shared Function Create(title As String, xQuantity As String, yQuantity As String,
                                  meaning As String, Optional warning As String = "",
                                  Optional seriesNames As IEnumerable(Of String) = Nothing) As String
        If String.IsNullOrWhiteSpace(title) Then Throw New ArgumentException("A chart description requires a title.", NameOf(title))
        If String.IsNullOrWhiteSpace(meaning) Then Throw New ArgumentException("A chart description requires its plotted meaning.", NameOf(meaning))
        Dim text As New StringBuilder(title.Trim())
        If Not String.IsNullOrWhiteSpace(xQuantity) Then text.Append("; horizontal: ").Append(xQuantity.Trim())
        If Not String.IsNullOrWhiteSpace(yQuantity) Then text.Append("; vertical: ").Append(yQuantity.Trim())
        text.Append(". ").Append(meaning.Trim())
        If Not String.IsNullOrWhiteSpace(warning) Then text.Append(" Warning: ").Append(warning.Trim())
        If seriesNames IsNot Nothing Then
            Dim count = 0
            For Each name In seriesNames
                text.Append(If(count = 0, " Series: ", "; ")).Append("[").Append(count + 1).Append("] ").Append(If(name, String.Empty))
                count += 1
            Next
        End If
        Return text.ToString()
    End Function

    Public Shared Function ForStatisticalPlot(spec As StatisticalPlotSpec) As String
        If spec Is Nothing Then Throw New ArgumentNullException(NameOf(spec))
        Return Create(spec.Title, If(spec.Available, spec.XAxisTitle & If(spec.Logarithmic, " (logarithmic scale)", " (linear scale)"), String.Empty),
                      If(spec.Available, spec.YAxisTitle, String.Empty), If(spec.Available, "Prepared points, intervals and references retain their named roles.", "Chart unavailable; no zero result is implied."),
                      spec.Diagnostic, Names(spec))
    End Function

    Private Shared Iterator Function Names(spec As StatisticalPlotSpec) As IEnumerable(Of String)
        For Each series In spec.Series
            Yield series.Name
        Next
    End Function
End Class
