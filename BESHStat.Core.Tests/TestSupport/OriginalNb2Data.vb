Option Explicit On
Option Strict On

Imports System
Imports System.Globalization
Imports System.IO

' One test-only owner for reading the unchanged independent input. Each call owns
' fresh lines and a fresh matrix; fitted models and mutable data are never cached.
Friend NotInheritable Class OriginalNb2Data
    Private Sub New()
    End Sub

    Friend Shared Function ReadLines(missingMessage As String) As String()
        Dim directory As New DirectoryInfo(AppDomain.CurrentDomain.BaseDirectory)
        While directory IsNot Nothing
            Dim path = IO.Path.Combine(directory.FullName, "BESHStat.Core.Tests", "TestData", "glm_nb2_full.csv")
            If File.Exists(path) Then Return File.ReadAllLines(path)
            directory = directory.Parent
        End While
        Throw New FileNotFoundException(missingMessage)
    End Function

    Friend Shared Function ParseValues(lines As String()) As Double(,)
        Dim values(lines.Length - 2, 2) As Double
        For i As Integer = 1 To lines.Length - 1
            Dim parts = lines(i).Split(","c)
            For j As Integer = 0 To 2
                values(i - 1, j) = Double.Parse(parts(j + 1), CultureInfo.InvariantCulture)
            Next
        Next
        Return values
    End Function

    Friend Shared Function ReadValues(missingMessage As String) As Double(,)
        Return ParseValues(ReadLines(missingMessage))
    End Function
End Class
