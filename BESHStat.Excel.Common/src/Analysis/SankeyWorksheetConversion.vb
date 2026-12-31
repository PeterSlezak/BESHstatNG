Option Strict On

Imports System
Imports System.Globalization
Imports BESHStatNG.Core

Public Enum SankeyWorksheetRole
    StagedCategory
    Source
    Target
    Weight
    SourceStage
    TargetStage
End Enum

''' <summary>Role-specific admission shared by the Office snapshots and raw Excel-DNA Sankey ranges.</summary>
Public Module SankeyWorksheetConversion
    Public Function ReadWeight(value As Object, row As Integer, column As Integer, slovak As Boolean) As Double
        If Missing(value) Then Return Double.NaN
        Dim number As Double, whole As Boolean
        If SankeyNumbers.Read(value, number, whole) <> SankeyNumberKind.Number OrElse number < 0 Then
            Throw InvalidNumber("sankey.weight", SankeyWorksheetRole.Weight, row, column, slovak,
                "Enter a finite, nonnegative Excel number or unambiguous numeric text.",
                "Zadajte konečné nezáporné číslo v Exceli alebo jednoznačný číselný text.")
        End If
        Return number
    End Function

    Public Function ReadStage(value As Object, role As SankeyWorksheetRole, row As Integer, column As Integer, slovak As Boolean) As Integer
        Dim number As Double, whole As Boolean
        If SankeyNumbers.Read(value, number, whole) <> SankeyNumberKind.Number OrElse Not whole OrElse
            number < 0 OrElse number > Integer.MaxValue Then
            Throw InvalidNumber("sankey.stage", role, row, column, slovak,
                "Enter a nonnegative whole Excel number or unambiguous whole-number text.",
                "Zadajte nezáporné celé číslo v Exceli alebo jednoznačný text celého čísla.")
        End If
        Return CInt(number)
    End Function

    Public Function ReadCategory(value As Object, role As SankeyWorksheetRole, row As Integer, column As Integer, slovak As Boolean) As Object
        If Missing(value) Then Return Nothing
        Dim number As Double, whole As Boolean
        Select Case SankeyNumbers.Read(value, number, whole)
            Case SankeyNumberKind.Number
                Return number
            Case SankeyNumberKind.InvalidNumber
                Throw InvalidNumber("sankey.category", role, row, column, slovak,
                    "Use a finite Excel number, unambiguous numeric text or a descriptive label.",
                    "Použite konečné číslo v Exceli, jednoznačný číselný text alebo slovný názov.")
            Case Else
                Dim text = TryCast(value, String)
                Return If(text Is Nothing, value, CObj(text.Trim()))
        End Select
    End Function

    Public Sub RequireForward(source As Integer, target As Integer, row As Integer, column As Integer, slovak As Boolean)
        If target <= source Then Throw InvalidNumber("sankey.backward", SankeyWorksheetRole.TargetStage, row, column, slovak,
            "Target stage must follow source stage.", "Cieľová etapa musí nasledovať po zdrojovej.")
    End Sub

    Private Function Missing(value As Object) As Boolean
        Return value Is Nothing OrElse Convert.IsDBNull(value) OrElse
            (TypeOf value Is String AndAlso String.IsNullOrWhiteSpace(DirectCast(value, String)))
    End Function

    Private Function InvalidNumber(code As String, role As SankeyWorksheetRole, row As Integer, column As Integer,
                                   sk As Boolean, english As String, slovak As String) As SpreadsheetInputValidationException
        Dim roleNames = If(sk, {"Kategória etapy", "Zdroj", "Cieľ", "Váha", "Etapa zdroja", "Etapa cieľa"},
            {"Stage category", "Source", "Target", "Weight", "Source stage", "Target stage"})
        Dim position = If(sk, " Riadok hárka {0}, stĺpec {1} ({2}{0}).", " Worksheet row {0}, column {1} ({2}{0}).")
        Dim message = roleNames(CInt(role)) & ". " & If(sk, slovak, english) &
            String.Format(CultureInfo.InvariantCulture, position, row, column, SpreadsheetRangeAddress.ColumnLetters(column))
        Return New SpreadsheetInputValidationException(New SpreadsheetValidationReport({
            New SpreadsheetValidationIssue(code, SpreadsheetValidationSeverity.Error, message, "input", worksheetRow:=row, worksheetColumn:=column)}))
    End Function
End Module
