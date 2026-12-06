Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO

Friend NotInheritable Class GamesHowellCaseData
    Private Sub New()
    End Sub

    Friend Shared Function Create(design As String, count As Integer) As Double()()
        If design <> "distinct" AndAlso design <> "hetero" AndAlso design <> "balanced" Then Throw New ArgumentException("Unknown deterministic design.")
        Dim result(count - 1)() As Double
        For g = 0 To count - 1
            Dim n = If(design = "balanced", 8, If(design = "distinct", 4 + g, 6 + (7 * g) Mod 29))
            result(g) = New Double(n - 1) {}
            For i = 0 To n - 1
                If design = "hetero" Then
                    result(g)(i) = ((g Mod 9) - 4) / 8.0R + (1.0R + (g Mod 7) / 2.0R) * (i - (n - 1) / 2.0R) / 8.0R
                Else
                    result(g)(i) = g / 4.0R + If(design = "balanced", 1.0R, 1.0R + (g Mod 4) / 8.0R) * (i - (n - 1) / 2.0R) / 4.0R
                End If
            Next
        Next
        Return result
    End Function

    Friend Shared Function Names(count As Integer) As String()
        Dim result(count - 1) As String
        For i = 0 To count - 1
            result(i) = "G" & (i + 1).ToString("00", CultureInfo.InvariantCulture)
        Next
        Return result
    End Function

    Friend Shared Function Visible() As Double()()
        Dim names As New List(Of String)(), groups As New List(Of List(Of Double))()
        Dim lines = File.ReadAllLines(Path.Combine(AppContext.BaseDirectory, "TestData", "GamesHowellReferences", "visible-long.tsv"))
        For row = 1 To lines.Length - 1
            If lines(row).Length = 0 Then Continue For
            Dim cells = lines(row).Split(Convert.ToChar(9)), index = names.IndexOf(cells(0))
            If index < 0 Then
                index = names.Count : names.Add(cells(0)) : groups.Add(New List(Of Double)())
            End If
            groups(index).Add(Double.Parse(cells(1), CultureInfo.InvariantCulture))
        Next
        Dim result(groups.Count - 1)() As Double
        For i = 0 To groups.Count - 1
            result(i) = groups(i).ToArray()
        Next
        Return result
    End Function
End Class
