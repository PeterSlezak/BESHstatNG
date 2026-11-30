Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.Linq

Namespace Global.BESHStatNG.TestSupport
    Public Module FriedmanNemenyiCases
        Public Function FriedmanInputMatrix(key As String) As Double(,)
            Select Case key
                Case "four"
                    Dim x(11, 3) As Double
                    For r = 0 To 11
                        For c = 0 To 3
                            x(r, c) = r + c + 1
                        Next
                    Next
                    Return x
                Case "mixed"
                    Dim x(11, 3) As Double
                    Dim rows(,) As Double = {{1, 1, 3, 4}, {1, 2, 2, 4}}
                    For r = 0 To 11
                        For c = 0 To 3
                            x(r, c) = rows(r Mod 2, c)
                        Next
                    Next
                    Return x
                Case "equal" : Return New Double(,) {{1, 2, 3}, {2, 3, 1}, {3, 1, 2}}
                Case Else : Return FriedmanSumRankCases.MatrixFor(key)
            End Select
        End Function

        Public Function ReadNemenyiReferenceRows(file As String) As String()()
            Return FileRead(file).Skip(1).Select(Function(line) line.Split(ChrW(9))).ToArray()
        End Function
        Private Function FileRead(name As String) As String()
            Return File.ReadAllLines(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "TestData", "Friedman51", name & ".tsv"))
        End Function
        Public Function ParseNemenyiReferenceNumber(value As String) As Double
            Return Double.Parse(value, CultureInfo.InvariantCulture)
        End Function
        Public Function CreateTreatmentNames(count As Integer) As String()
            Return Enumerable.Range(1, count).Select(Function(i) "Treatment " & i.ToString(CultureInfo.InvariantCulture)).ToArray()
        End Function
    End Module
End Namespace
