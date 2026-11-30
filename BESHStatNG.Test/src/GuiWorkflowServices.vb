Option Strict On
Option Explicit On
Imports BESHStatNG.Core
Imports System
Imports System.Collections.Generic
Imports BESHStatNG.Excel.Common
Namespace GuiWorkflowHarness
 Friend Module FakePlanning
  Friend ReadOnly Requests As New List(Of SampleSizePlanningRequest)
  Friend Function Calculate(request As SampleSizePlanningRequest) As SampleSizePlanningReport
   Requests.Add(request)
   Return New SampleSizePlanningReport(request, Nothing, "synthetic planning response")
  End Function
 End Module
 Friend Module FakeFaults
  Friend ReadOnly Errors As New List(Of Exception)
  Friend Sub Record(failure As Exception, Optional first As Boolean = False, Optional second As Boolean = True)
   Errors.Add(failure)
  End Sub
 End Module
 Friend Module FakeGlobals
  Friend Const gsAPP_TITLE As String = "synthetic application"
  Friend app As New FakeApp()
 End Module
 Friend Class FakeApp
  Friend ActiveWorkbook As New FakeBook()
  Friend Workbooks As New FakeBooks(Me)
 End Class
 Friend Class FakeBooks
  Private ReadOnly app As FakeApp
  Friend Sub New(value As FakeApp)
   app = value
  End Sub
  Friend Function Add() As FakeBook
   FakeOutput.Events.Add("workbook-add") : app.ActiveWorkbook = New FakeBook() : Return app.ActiveWorkbook
  End Function
 End Class
 Friend Class FakeBook
  Friend ActiveSheet As New FakeSheet()
  Friend Worksheets As New FakeSheets(Me)
 End Class
 Friend Class FakeSheets
  Private ReadOnly book As FakeBook
  Friend Sub New(value As FakeBook)
   book = value
  End Sub
  Friend Function Add() As FakeSheet
   FakeOutput.Events.Add("worksheet-add") : book.ActiveSheet = New FakeSheet() : Return book.ActiveSheet
  End Function
 End Class
 Friend Class FakeSheet
  Friend Function Range(address As String) As FakeRange
   FakeOutput.Events.Add("range:" & address) : Return New FakeRange()
  End Function
 End Class
 Friend Class FakeRange
  Friend Row As Integer = 7, Column As Integer = 3
 End Class
 Friend Class FakeResultWriter
  Friend wb As FakeBook, ws As FakeSheet, RowID As Integer, ColID As Integer
  Friend Sub setRowPointer(value As Integer)
   RowID = value
  End Sub
  Friend Sub setColumnPointer(value As Integer)
   ColID = value
  End Sub
 End Class
 Friend Class FakeTables
  Private ReadOnly original As Global.BESHStatNG.Core.ProcessListofResultTables
  Friend Sub New(tables As List(Of ResultTable))
   original = New Global.BESHStatNG.Core.ProcessListofResultTables(tables)
   FakeOutput.TableCount = tables.Count
  End Sub
  Friend ReadOnly Property TotRows As Integer
   Get
    Return original.TotRows
   End Get
  End Property
  Friend ReadOnly Property TotCols As Integer
   Get
    Return original.TotCols
   End Get
  End Property
  Friend Sub writeToSheet(writer As FakeResultWriter, stacked As Boolean)
   FakeOutput.Writes += 1 : FakeOutput.Events.Add("write")
   FakeOutput.LastRow = writer.RowID : FakeOutput.LastColumn = writer.ColID
  End Sub
 End Class
 Friend Module FakeOutput
  Friend ReadOnly Events As New List(Of String)
  Friend ImportCalls As Integer, Writes As Integer, TableCount As Integer, LastRow As Integer, LastColumn As Integer
  Friend Occupied As Boolean
  Friend Imported As DataObj
  Friend Function WorksheetFromRefAdress(address As String) As FakeSheet
   Events.Add("sheet:" & address) : Return FakeGlobals.app.ActiveWorkbook.ActiveSheet
  End Function
  Friend Function AreaCheck(row As Integer, column As Integer, rows As Integer, columns As Integer, sheet As FakeSheet) As Boolean
   Events.Add("area") : Return Occupied
  End Function
  Friend Sub Reset()
   Events.Clear() : ImportCalls = 0 : Writes = 0 : TableCount = 0 : Occupied = False : Imported = Nothing
   FakeGlobals.app = New FakeApp() : FakeFaults.Errors.Clear() : FakeMessages.Messages.Clear() : FakeMessages.Response = 1 : FakePlanning.Requests.Clear()
  End Sub
 End Module
End Namespace
