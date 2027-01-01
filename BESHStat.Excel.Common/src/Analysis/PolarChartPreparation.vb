Option Explicit On
Option Strict On
Option Infer On
Imports System
Imports System.Linq
Imports System.Globalization
Imports System.Collections.Generic
Imports BESHStatNG.Core
Namespace ChartPreparation
    Public NotInheritable Class PolarChartSettings
        Public ReadOnly Property SeriesName As String

        Public Sub New(Optional inputSeriesName As String = "Data")
            Me.SeriesName = inputSeriesName
        End Sub
    End Class

    Public Module PolarChartPreparation
        Public Function ResolveSeriesName(group As PolarPlotGroupSeries,
                                          groupIndex As Integer,
                                          result As PolarPlotResult,
                                          appearance As PolarChartSettings) As String
            If result.HasGrouping Then
                If Not String.IsNullOrWhiteSpace(group.Name) Then Return group.Name
                Return "Group " & (groupIndex + 1).ToString(CultureInfo.CurrentCulture)
            End If
            Return If(String.IsNullOrWhiteSpace(appearance.SeriesName), "Data", appearance.SeriesName.Trim())
        End Function

        ''' <summary>Resolves visible captions without changing the prepared groups or their order.</summary>
        Friend Function ResolveSeriesNames(groups As PolarPlotGroupSeries(), result As PolarPlotResult,
                                           appearance As PolarChartSettings, displayCulture As CultureInfo) As String()
            Dim names = groups.Select(Function(group, index) ResolveSeriesName(group, index, result, appearance)).ToArray()
            If Not result.HasGrouping Then Return names

            Dim byName = Enumerable.Range(0, names.Length).
                GroupBy(Function(index) names(index), StringComparer.Ordinal).ToArray()
            Dim used As New HashSet(Of String)(StringComparer.Ordinal)
            Dim numberQualifier = If(displayCulture.TwoLetterISOLanguageName = "sk", " (číslo)", " (number)")
            For Each sameName In byName
                If sameName.Count() = 1 Then
                    used.Add(sameName.Key)
                    Continue For
                End If

                Dim numbers = sameName.Count(Function(index) Not TypeOf groups(index).GroupValue Is String)
                Dim mixed = numbers > 0 AndAlso numbers <> sameName.Count()
                For Each index In sameName
                    Dim value = groups(index).GroupValue
                    If TypeOf value Is String Then
                        If mixed Then names(index) &= " (text)"
                    Else
                        If numbers > 1 Then names(index) = PreciseCaption(value, displayCulture)
                        If mixed Then names(index) &= numberQualifier
                    End If
                Next
            Next

            ' Reserve preferred captions as well as ordinary names before assigning suffixes.
            ' A generated label must not take the name of a different admitted group.
            Dim reserved As New HashSet(Of String)(names, StringComparer.Ordinal)
            For Each index In byName.Where(Function(group) group.Count() > 1).SelectMany(Function(group) group).OrderBy(Function(i) i)
                Dim preferred = names(index)
                If used.Add(preferred) Then Continue For

                Dim ordinal = 2
                Dim candidate As String
                Do
                    candidate = preferred & " [" & ordinal.ToString(CultureInfo.InvariantCulture) & "]"
                    ordinal += 1
                Loop While reserved.Contains(candidate) OrElse Not used.Add(candidate)
                names(index) = candidate
            Next
            Return names
        End Function

        Private Function PreciseCaption(value As Object, culture As CultureInfo) As String
            Select Case Type.GetTypeCode(value.GetType())
                Case TypeCode.Double : Return DirectCast(value, Double).ToString("G17", culture)
                Case TypeCode.Single : Return DirectCast(value, Single).ToString("G9", culture)
                Case Else : Return Convert.ToDecimal(value, CultureInfo.InvariantCulture).ToString("G29", culture)
            End Select
        End Function
    End Module
End Namespace
