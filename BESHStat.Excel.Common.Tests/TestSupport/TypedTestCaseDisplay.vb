Option Explicit On
Option Strict On

Imports System
Imports System.Globalization
Imports System.Reflection
Imports System.Text
Imports Microsoft.VisualStudio.TestTools.UnitTesting

' Legacy MSTest conflates null and empty display text. Providers retain their
' original values and cardinality; only these ambiguous future names are typed.
Public NotInheritable Class TypedTestCaseDisplay
    Private Sub New()
    End Sub

    Public Shared Function GetDisplayName(method As MethodInfo, data As Object()) As String
        If method Is Nothing Then Throw New ArgumentNullException(NameOf(method))
        If data Is Nothing Then Throw New ArgumentNullException(NameOf(data))
        If method.GetParameters().Length <> data.Length Then Throw New ArgumentException("Case arity must match the method.", NameOf(data))
        Dim slot As Integer = If(data.Length > 1, 1, 0)
        If data.Length > 0 AndAlso Environment.Version.Major < 5 AndAlso
            (data(slot) Is Nothing OrElse (TypeOf data(slot) Is String AndAlso DirectCast(data(slot), String).Length = 0)) Then
            Return TypedName(method.Name, data)
        End If
        ' Use the installed framework's public default formatter for every
        ' unaffected legacy row. The dummy provider is never invoked.
        Return New DynamicDataAttribute("__display_only__", DynamicDataSourceType.Method).GetDisplayName(method, data)
    End Function

    Friend Shared Function TypedName(methodName As String, data As Object()) As String
        Dim result As New StringBuilder(methodName & " [")
        For i As Integer = 0 To data.Length - 1
            If i > 0 Then result.Append(";")
            result.Append(Cell(data(i)))
        Next
        Return result.Append("]").ToString()
    End Function

    Private Shared Function Cell(value As Object) As String
        If value Is Nothing Then Return "null"
        If TypeOf value Is String Then
            Dim text = DirectCast(value, String)
            Dim encoded As New StringBuilder("string:" & text.Length.ToString(CultureInfo.InvariantCulture) & ":")
            ' Encode UTF-16 code units exactly, including lone surrogates.
            For Each character As Char In text
                encoded.Append(Convert.ToInt32(character).ToString("X4", CultureInfo.InvariantCulture))
            Next
            Return encoded.ToString()
        End If
        If TypeOf value Is Integer Then Return "int32:" & DirectCast(value, Integer).ToString(CultureInfo.InvariantCulture)
        If TypeOf value Is Boolean Then Return If(DirectCast(value, Boolean), "boolean:true", "boolean:false")
        If TypeOf value Is Double Then Return "binary64:" & BitConverter.DoubleToInt64Bits(DirectCast(value, Double)).ToString("X16", CultureInfo.InvariantCulture)
        If TypeOf value Is Single Then Return "binary32:" & BitConverter.ToInt32(BitConverter.GetBytes(DirectCast(value, Single)), 0).ToString("X8", CultureInfo.InvariantCulture)
        Throw New ArgumentException("Unsupported typed display scalar: " & value.GetType().FullName, NameOf(value))
    End Function
End Class
