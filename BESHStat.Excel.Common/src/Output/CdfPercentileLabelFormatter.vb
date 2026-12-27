Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Core

''' <summary>Formats prepared CDF percentile annotations without editing their numeric coordinates.</summary>
Public NotInheritable Class CdfPercentileLabelFormatter
    Private ReadOnly _percentLabels As Dictionary(Of Double, String)
    Private ReadOnly _valueLabels As Dictionary(Of Double, String)

    Friend Sub New(percentiles As IReadOnlyList(Of CumulativeDistributionPercentile))
        _percentLabels = FormatDistinct(percentiles.Select(Function(item) item.Percent), isPercent:=True)
        _valueLabels = FormatDistinct(percentiles.Select(Function(item) item.XValue), isPercent:=False)
    End Sub

    Friend Function InvariantLabel(percentile As CumulativeDistributionPercentile) As String
        Return _percentLabels(percentile.Percent) & "% = " & _valueLabels(percentile.XValue)
    End Function

    ''' <summary>Localizes an invariant annotation while keeping the optional worksheet label literal.</summary>
    Public Shared Function Localize(label As String, groupLabel As String, culture As CultureInfo) As String
        Dim prefix = If(groupLabel, "") & ": "
        Dim offset = If(label.StartsWith(prefix, StringComparison.Ordinal), prefix.Length, 0)
        ' Office WASM can use invariant numeric data for the Slovak UI culture.
        Dim separator = If(culture.TwoLetterISOLanguageName = "sk", ",", culture.NumberFormat.NumberDecimalSeparator)
        Return label.Substring(0, offset) & label.Substring(offset).Replace(".", separator)
    End Function

    Private Shared Function FormatDistinct(values As IEnumerable(Of Double), isPercent As Boolean) As Dictionary(Of Double, String)
        Dim labels = values.Distinct().ToDictionary(Function(value) value, Function(value) InvariantNumber(value, "G12"))
        ' Ordinary labels can round away binary noise. Increase precision only for ambiguous labels
        ' or interior percentiles that would otherwise display as an endpoint.
        For precision = 13 To 17
            Dim ambiguous = labels.GroupBy(Function(pair) pair.Value, StringComparer.Ordinal).
                Where(Function(bucket) bucket.Count() > 1 OrElse (isPercent AndAlso (bucket.Key = "0" OrElse bucket.Key = "100"))).
                SelectMany(Function(bucket) bucket.Select(Function(pair) pair.Key)).ToArray()
            If ambiguous.Length = 0 Then Exit For
            Dim format = "G" & precision.ToString(CultureInfo.InvariantCulture)
            For Each value In ambiguous
                labels(value) = InvariantNumber(value, format)
            Next
        Next
        Return labels
    End Function

    Private Shared Function InvariantNumber(value As Double, format As String) As String
        Return If(value = 0.0R, "0", value.ToString(format, CultureInfo.InvariantCulture))
    End Function
End Class
