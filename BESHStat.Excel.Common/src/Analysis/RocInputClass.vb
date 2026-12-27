Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq

''' <summary>A ROC class bound to its admitted label and its worksheet role or canonical category key.</summary>
Public NotInheritable Class RocInputClass
    Private Sub New(name As String, source As String, identity As String)
        Me.Name = name
        Me.Source = source
        Me.Identity = identity
    End Sub

    Public ReadOnly Property Name As String
    Public ReadOnly Property Source As String
    Public ReadOnly Property Identity As String

    Public Shared Function Capture(input As GroupedNumericData, orientation As SpreadsheetGroupedOrientation) As IReadOnlyList(Of RocInputClass)
        Dim admitted = TryCast(input, SourcedGroupedNumericData)
        Dim coordinates = SourcedGroupedNumericData.SourcesOf(input).ToLookup(Function(item) item.GroupIndex)
        Dim classes = input.GroupNames.Select(
            Function(name, index)
                Dim ordinal = (index + 1).ToString(CultureInfo.InvariantCulture)
                Dim role As String
                Select Case orientation
                    Case SpreadsheetGroupedOrientation.GroupsInColumns
                        role = "column:" & ordinal
                    Case SpreadsheetGroupedOrientation.GroupsInRows
                        role = "row:" & ordinal
                    Case Else
                        role = If(admitted IsNot Nothing AndAlso admitted.GroupKeys.Count = input.GroupNames.Length,
                                  CategoryRole(admitted.GroupKeys(index)), "group:" & ordinal)
                End Select

                Dim first = coordinates(index).FirstOrDefault()
                Dim address = If(first?.Address, "")
                Dim sheetName = If(first?.WorksheetName, "")
                Dim location = If(address.Contains("!") OrElse sheetName.Length = 0 OrElse address.Length = 0,
                                  address, sheetName & "!" & address)
                Dim source = role & If(location.Length = 0, "", " | " & location)
                Dim identityParts = {role, If(name, ""), If(first?.WorkbookId, ""), If(first?.WorksheetId, ""), sheetName, address}
                Dim identity = String.Concat(identityParts.Select(Function(part) part.Length.ToString(CultureInfo.InvariantCulture) & ":" & part))
                Return New RocInputClass(name, source, identity)
            End Function).ToArray()
        Return Array.AsReadOnly(classes)
    End Function

    Private Shared Function CategoryRole(key As String) As String
        Dim separator = key.IndexOf(":"c)
        Dim kindNumber As Integer
        If separator < 1 OrElse Not Integer.TryParse(key.Substring(0, separator), NumberStyles.None, CultureInfo.InvariantCulture, kindNumber) Then
            Throw New ArgumentException("Expected a typed ROC category identity.", NameOf(key))
        End If
        Dim kind As String
        Select Case CType(kindNumber, SpreadsheetCellKind)
            Case SpreadsheetCellKind.Number
                kind = "number"
            Case SpreadsheetCellKind.Text
                kind = "text"
            Case SpreadsheetCellKind.Bool
                kind = "boolean"
            Case Else
                Throw New ArgumentException("Expected a typed ROC category identity.", NameOf(key))
        End Select
        Return "id:" & kind & ":" & key.Substring(separator + 1)
    End Function
End Class
