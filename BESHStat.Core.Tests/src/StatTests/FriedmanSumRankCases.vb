Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.Linq

Namespace Global.BESHStatNG.TestSupport
    ' Shared fixtures only. No production ranking or distribution routine is used by ReferenceSums.
    Public Module FriedmanSumRankCases
        Public Function MatrixFor(key As String) As Double(,)
            Select Case key
                Case "worked" : Return New Double(,) {{1, 2, 3}, {4, 4, 1}, {9, 2, 2}, {5, 5, 5}}
                Case "untied" : Return New Double(,) {{1, 2, 3}, {2, 1, 4}, {3, 4, 2}, {4, 3, 5}, {5, 6, 1}}
                Case "missing" : Return New Double(,) {{1, 2, 3}, {9, 2, 2}, {5, 5, 5}}
                Case "identical" : Return New Double(,) {{1, 1, 1}, {2, 2, 2}, {3, 3, 3}}
                Case "one" : Return New Double(,) {{1, 2, 3}}
                Case "empty" : Return New Double(-1, 2) {}
                Case "nan" : Return New Double(,) {{1, 2, 3}, {Double.NaN, 2, 4}}
                Case Else : Throw New ArgumentException(key)
            End Select
        End Function

        Public Function ReferenceSums(values As Double(,)) As Double()
            Dim sums(values.GetLength(1) - 1) As Double
            For row = 0 To values.GetLength(0) - 1
                For col = 0 To values.GetLength(1) - 1
                    Dim less = 0, equal = 0
                    For other = 0 To values.GetLength(1) - 1
                        If values(row, other) < values(row, col) Then less += 1
                        If values(row, other) = values(row, col) Then equal += 1
                    Next
                    sums(col) += less + (equal + 1) / 2.0
                Next
            Next
            Return sums
        End Function

        Public Function Token(value As Object) As String
            If TypeOf value Is Double Then Return "D:" & BitConverter.DoubleToInt64Bits(CDbl(value)).ToString("X16", CultureInfo.InvariantCulture)
            If TypeOf value Is Integer Then Return "I:" & CInt(value).ToString(CultureInfo.InvariantCulture)
            If value Is Nothing Then Return "N:"
            Return "S:" & CStr(value)
        End Function

        Public Function Tokens(values As Object(,)) As String()
            Return values.Cast(Of Object)().Select(Function(v) Token(v)).ToArray()
        End Function

        Public Function ValueFromToken(value As String) As Object
            Select Case value.Substring(0, 2)
                Case "D:" : Return BitConverter.ToDouble(BitConverter.GetBytes(ULong.Parse(value.Substring(2), NumberStyles.HexNumber, CultureInfo.InvariantCulture)), 0)
                Case "I:" : Return Integer.Parse(value.Substring(2), CultureInfo.InvariantCulture)
                Case "N:" : Return Nothing
                Case Else : Return value.Substring(2)
            End Select
        End Function

        Public Function Baseline() As Dictionary(Of String, String())
            Return File.ReadAllLines(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "TestData", "Friedman50", "legacy.tsv")).
                Where(Function(line) Not line.StartsWith("#", StringComparison.Ordinal)).
                Select(Function(line) line.Split(ChrW(9))).ToDictionary(Function(parts) parts(0), Function(parts) parts.Skip(1).Select(Function(part) If(part = "<empty>", String.Empty, part)).ToArray())
        End Function
    End Module
End Namespace
