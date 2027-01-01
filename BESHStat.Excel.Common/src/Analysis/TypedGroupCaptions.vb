Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq

Namespace ChartPreparation
    ''' <summary>Disambiguates display captions without changing typed grouping or source order.</summary>
    Public Module TypedGroupCaptions
        Public Function Resolve(preferredNames As String(), groupValues As Object(), displayCulture As CultureInfo) As String()
            Dim names = DirectCast(preferredNames.Clone(), String())
            Dim byName = Enumerable.Range(0, names.Length).
                GroupBy(Function(index) names(index), StringComparer.Ordinal).ToArray()
            Dim used As New HashSet(Of String)(StringComparer.Ordinal)
            Dim numberQualifier = If(displayCulture.TwoLetterISOLanguageName = "sk", " (číslo)", " (number)")
            For Each sameName In byName
                If sameName.Count() = 1 Then
                    used.Add(sameName.Key)
                    Continue For
                End If

                Dim numbers = sameName.Count(Function(index) Not TypeOf groupValues(index) Is String)
                Dim mixed = numbers > 0 AndAlso numbers <> sameName.Count()
                For Each index In sameName
                    Dim value = groupValues(index)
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
