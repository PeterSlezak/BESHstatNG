Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports BESHStatNG.Excel.Common.Nca
Imports ExcelDna.Integration
Imports InteropExcel = Microsoft.Office.Interop.Excel

Namespace AppInfrastructure
    Friend NotInheritable Class WindowsNcaFormulaScope
        Private ReadOnly _gate As New Object()
        Private ReadOnly _store As NcaFormulaStore
        Private ReadOnly _books As New Dictionary(Of String, String)(StringComparer.Ordinal)
        Private ReadOnly _sheets As New Dictionary(Of String, SheetBinding)(StringComparer.OrdinalIgnoreCase)
        Private ReadOnly _newEpoch As String = Guid.NewGuid().ToString("N")

        Private NotInheritable Class SheetBinding
            Friend Sub New(book As String, instance As String)
                Me.Book = book
                Me.Instance = instance
            End Sub

            Friend ReadOnly Book As String
            Friend ReadOnly Instance As String
            Friend NativeId As IntPtr
        End Class

        Friend Sub New(Optional capacity As Integer = 64)
            _store = New NcaFormulaStore(capacity)
        End Sub

        Friend Sub ObserveWorkbook(instance As String, sheets As IReadOnlyDictionary(Of String, String))
            SyncLock _gate
                If Not _books.ContainsKey(instance) Then
                    _books.Add(instance, _newEpoch & "/" & Guid.NewGuid().ToString("N"))
                End If

                For Each entry In New Dictionary(Of String, SheetBinding)(_sheets)
                    If entry.Value.Book = instance AndAlso Not sheets.ContainsKey(entry.Key) Then
                        RemoveSheet(entry.Key, entry.Value)
                    End If
                Next
                For Each entry In sheets
                    ObserveSheet(instance, entry.Key, entry.Value)
                Next
            End SyncLock
        End Sub

        Private Sub ObserveSheet(book As String, name As String, instance As String)
            Dim previous As SheetBinding = Nothing
            If _sheets.TryGetValue(name, previous) Then
                If previous.Book = book AndAlso previous.Instance = instance Then Return
                RemoveSheet(name, previous)
            End If
            _sheets.Add(name, New SheetBinding(book, instance))
        End Sub

        Friend Sub WorkbookClosing(instance As String)
            SyncLock _gate
                Dim epoch As String = Nothing
                If Not _books.TryGetValue(instance, epoch) Then Return
                _store.InvalidateWorkbook(epoch)
                _books.Remove(instance)
                For Each entry In New Dictionary(Of String, SheetBinding)(_sheets)
                    If entry.Value.Book = instance Then _sheets.Remove(entry.Key)
                Next
            End SyncLock
        End Sub

        Friend Sub SheetDeleting(book As String, instance As String)
            SyncLock _gate
                For Each entry In New Dictionary(Of String, SheetBinding)(_sheets)
                    If entry.Value.Book = book AndAlso entry.Value.Instance = instance Then RemoveSheet(entry.Key, entry.Value)
                Next
            End SyncLock
        End Sub

        Private Sub RemoveSheet(name As String, binding As SheetBinding)
            _store.InvalidateProducers(_books(binding.Book),
                Function(producer) producer.StartsWith(SheetPrefix(binding.Instance), StringComparison.Ordinal))
            _sheets.Remove(name)
        End Sub

        Friend Sub SheetChanged(book As String, name As String, instance As String, firstRow As Integer, lastRow As Integer,
                                firstColumn As Integer, lastColumn As Integer)
            SyncLock _gate
                Dim epoch As String = Nothing
                If Not _books.TryGetValue(book, epoch) Then Return
                ObserveSheet(book, name, instance)
                Dim prefix = SheetPrefix(instance)
                _store.InvalidateProducers(epoch,
                    Function(producer)
                        If Not producer.StartsWith(prefix, StringComparison.Ordinal) Then Return False
                        Dim coordinates = producer.Substring(prefix.Length).Split(":"c)
                        Dim row = Integer.Parse(coordinates(0), CultureInfo.InvariantCulture)
                        Dim column = Integer.Parse(coordinates(1), CultureInfo.InvariantCulture)
                        Return row >= firstRow AndAlso row <= lastRow AndAlso column >= firstColumn AndAlso column <= lastColumn
                    End Function)
            End SyncLock
        End Sub
        Friend Sub EndSession()
            SyncLock _gate
                _store.Clear()
                _sheets.Clear()
                _books.Clear()
            End SyncLock
        End Sub

        Friend Function Invoke(id As String, args As Object(), caller As ExcelReference, sheetName As String,
                               maxInput As Long, maxOutput As Long, sourceIdentity As String) As Object
            ' Use native caller identity only. Calculation never touches COM or active workbook state.
            If id <> "PKNCA" AndAlso id <> "PKPARAMS" Then
                Return _store.Invoke(id, args, maxInputCells:=maxInput, maxOutputCells:=maxOutput, sourceIdentity:=sourceIdentity)
            End If
            SyncLock _gate
                Dim workbook As String = Nothing
                Dim producer As String = Nothing
                Dim binding As SheetBinding = Nothing
                If caller IsNot Nothing AndAlso caller.SheetId <> IntPtr.Zero AndAlso caller.InnerReferences.Count = 1 AndAlso
                   sheetName IsNot Nothing AndAlso _sheets.TryGetValue(sheetName, binding) AndAlso
                   (binding.NativeId = IntPtr.Zero OrElse binding.NativeId = caller.SheetId) AndAlso
                   _books.TryGetValue(binding.Book, workbook) Then
                    binding.NativeId = caller.SheetId
                    producer = SheetPrefix(binding.Instance) &
                        caller.RowFirst.ToString(CultureInfo.InvariantCulture) & ":" &
                        caller.ColumnFirst.ToString(CultureInfo.InvariantCulture)
                End If
                Return _store.Invoke(id, args, workbook, producer, maxInput, maxOutput, sourceIdentity)
            End SyncLock
        End Function

        Private Shared Function SheetPrefix(sheet As String) As String
            Return sheet & ":"
        End Function
    End Class

    ''' <summary>Main-thread lifecycle observations are paired with C API sheet IDs.
    ''' No COM workbook lookup is performed by a worksheet function.</summary>
    Friend NotInheritable Class WindowsNcaFormulaLifecycle
        Private Const MaxCloseSchedules As Integer = 3
        Private ReadOnly _scope As WindowsNcaFormulaScope
        Private ReadOnly _events As InteropExcel.AppEvents_Event
        Private ReadOnly _thread As Integer
        Private ReadOnly _openWorkbooks As Func(Of System.Collections.IEnumerable)
        Private ReadOnly _currentSheets As Func(Of InteropExcel.Workbook, IReadOnlyDictionary(Of String, String))
        Private ReadOnly _schedule As Action(Of Action)
        Private ReadOnly _closing As New Dictionary(Of String, CloseAttempt)(StringComparer.Ordinal)
        Private _closed As Boolean

        Private NotInheritable Class CloseAttempt
            ' Retain the original COM identity while reconciling. Exhaustion keeps only
            ' the managed marker, so a later activation must supply a live workbook.
            Friend Workbook As InteropExcel.Workbook
            Friend Schedules As Integer
            Friend Pending As Integer
        End Class

        Friend Sub New(app As InteropExcel.Application, scope As WindowsNcaFormulaScope)
            Me.New(scope, Function() app.Workbooks, AddressOf ReadCurrentSheets,
                Sub(action) ExcelAsyncUtil.QueueAsMacro(Sub() action()))
            _events = DirectCast(app, InteropExcel.AppEvents_Event)
            Try
                AddHandler _events.NewWorkbook, AddressOf ObserveWorkbook
                AddHandler _events.WorkbookOpen, AddressOf ObserveWorkbook
                AddHandler _events.WorkbookActivate, AddressOf WorkbookActivated
                AddHandler _events.WorkbookAfterSave, AddressOf AfterSave
                AddHandler _events.WorkbookBeforeClose, AddressOf BeforeClose
                AddHandler _events.WorkbookNewSheet, AddressOf NewSheet
                AddHandler _events.SheetActivate, AddressOf SheetActivated
                AddHandler _events.SheetBeforeDelete, AddressOf BeforeDelete
                AddHandler _events.SheetChange, AddressOf SheetChanged
                For Each book As InteropExcel.Workbook In _openWorkbooks()
                    ObserveWorkbook(book)
                Next
            Catch
                Close()
            End Try
        End Sub

        Friend Sub New(scope As WindowsNcaFormulaScope, openWorkbooks As Func(Of System.Collections.IEnumerable),
                       currentSheets As Func(Of InteropExcel.Workbook, IReadOnlyDictionary(Of String, String)),
                       schedule As Action(Of Action))
            _scope = scope
            _thread = Environment.CurrentManagedThreadId
            _openWorkbooks = openWorkbooks
            _currentSheets = currentSheets
            _schedule = schedule
        End Sub

        Friend Sub Close()
            If _closed Then Return
            _closed = True
            For Each attempt In _closing.Values
                attempt.Workbook = Nothing
            Next
            _closing.Clear()
            _scope.EndSession()
            If _events Is Nothing Then Return
            ' Try each detachment even when Excel has started tearing down the application.
            Try : RemoveHandler _events.NewWorkbook, AddressOf ObserveWorkbook : Catch : End Try
            Try : RemoveHandler _events.WorkbookOpen, AddressOf ObserveWorkbook : Catch : End Try
            Try : RemoveHandler _events.WorkbookActivate, AddressOf WorkbookActivated : Catch : End Try
            Try : RemoveHandler _events.WorkbookAfterSave, AddressOf AfterSave : Catch : End Try
            Try : RemoveHandler _events.WorkbookBeforeClose, AddressOf BeforeClose : Catch : End Try
            Try : RemoveHandler _events.WorkbookNewSheet, AddressOf NewSheet : Catch : End Try
            Try : RemoveHandler _events.SheetActivate, AddressOf SheetActivated : Catch : End Try
            Try : RemoveHandler _events.SheetBeforeDelete, AddressOf BeforeDelete : Catch : End Try
            Try : RemoveHandler _events.SheetChange, AddressOf SheetChanged : Catch : End Try
        End Sub

        Private Sub OnOwnerThread(action As Action)
            If _closed Then Return
            If Environment.CurrentManagedThreadId <> _thread Then
                _scope.EndSession()
                Return
            End If
            Try
                action()
            Catch
                _scope.EndSession()
            End Try
        End Sub

        Private Shared Function SheetName(book As InteropExcel.Workbook, sheet As InteropExcel.Worksheet) As String
            Return "[" & book.Name & "]" & sheet.Name
        End Function

        Private Shared Function ReadCurrentSheets(book As InteropExcel.Workbook) As IReadOnlyDictionary(Of String, String)
            Dim sheets As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase)
            For Each sheet As InteropExcel.Worksheet In book.Worksheets
                sheets.Add(SheetName(book, sheet), ExcelDnaOutputTargetAdapter.TargetIdentity(sheet))
            Next
            Return sheets
        End Function

        Private Sub ObserveWorkbook(book As InteropExcel.Workbook)
            ObserveWorkbookCore(book, retryExhausted:=False)
        End Sub

        Private Sub WorkbookActivated(book As InteropExcel.Workbook)
            ObserveWorkbookCore(book, retryExhausted:=True)
        End Sub

        Private Sub ObserveWorkbookCore(book As InteropExcel.Workbook, retryExhausted As Boolean)
            OnOwnerThread(Sub()
                              Dim instance = ExcelDnaOutputTargetAdapter.TargetIdentity(book)
                              Dim attempt As CloseAttempt = Nothing
                              ' Saving is part of some close attempts. A save event does not settle the close.
                              If _closing.TryGetValue(instance, attempt) Then
                                  If retryExhausted AndAlso attempt.Workbook Is Nothing Then StartCloseCheck(instance, book)
                                  Return
                              End If
                              Dim sheets = _currentSheets(book)
                              If Not _closed AndAlso Not _closing.ContainsKey(instance) Then _scope.ObserveWorkbook(instance, sheets)
                          End Sub)
        End Sub
        Private Sub AfterSave(book As InteropExcel.Workbook, success As Boolean)
            If success Then ObserveWorkbook(book)
        End Sub

        Private Sub BeforeClose(book As InteropExcel.Workbook, ByRef cancel As Boolean)
            OnOwnerThread(Sub()
                              Dim instance = ExcelDnaOutputTargetAdapter.TargetIdentity(book)
                              _scope.WorkbookClosing(instance)
                              StartCloseCheck(instance, book)
                          End Sub)
        End Sub

        Private Sub StartCloseCheck(instance As String, book As InteropExcel.Workbook)
            Dim previous As CloseAttempt = Nothing
            If _closing.TryGetValue(instance, previous) Then previous.Workbook = Nothing
            Dim attempt As New CloseAttempt With {.Workbook = book}
            _closing(instance) = attempt
            QueueCloseCheck(instance, attempt)
        End Sub

        Private Sub QueueCloseCheck(instance As String, attempt As CloseAttempt)
            While IsCurrentClose(instance, attempt) AndAlso attempt.Pending = 0
                If attempt.Schedules = MaxCloseSchedules Then
                    attempt.Workbook = Nothing
                    Return
                End If

                attempt.Schedules += 1
                Dim dispatch = attempt.Schedules
                attempt.Pending = dispatch
                Try
                    _schedule(Sub() ReconcileClose(instance, attempt, dispatch))
                    Return
                Catch
                    If Not IsCurrentClose(instance, attempt) OrElse attempt.Pending <> dispatch Then Return
                    ' A dispatch may have thrown after enqueueing. Only the current ticket may read Excel.
                    attempt.Pending = 0
                End Try
            End While
        End Sub

        Private Sub ReconcileClose(instance As String, attempt As CloseAttempt, dispatch As Integer)
            If Not IsCurrentClose(instance, attempt) OrElse attempt.Pending <> dispatch Then Return
            attempt.Pending = 0
            Dim closingBook = attempt.Workbook
            Dim sheets As Dictionary(Of String, String) = Nothing
            Try
                Dim roster = _openWorkbooks()
                If Not IsCurrentClose(instance, attempt) Then Return
                Dim match As InteropExcel.Workbook = Nothing
                For Each openBook As InteropExcel.Workbook In roster
                    If Not IsCurrentClose(instance, attempt) Then Return
                    If ExcelDnaOutputTargetAdapter.TargetIdentity(openBook) = instance Then match = openBook
                    If Not IsCurrentClose(instance, attempt) Then Return
                Next
                If Not IsCurrentClose(instance, attempt) Then Return

                If match IsNot Nothing Then
                    ' Materialize the complete map before exposing a new epoch.
                    Dim current = _currentSheets(match)
                    If Not IsCurrentClose(instance, attempt) Then Return
                    sheets = New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase)
                    For Each entry In current
                        sheets.Add(entry.Key, entry.Value)
                    Next
                End If
            Catch
                ' A failed read leaves the outcome unknown. Read again only on another macro turn.
                QueueCloseCheck(instance, attempt)
                Return
            Finally
                ' The deferred check reads the live roster instance only.
                GC.KeepAlive(closingBook)
            End Try

            If Not IsCurrentClose(instance, attempt) Then Return
            If sheets IsNot Nothing Then _scope.ObserveWorkbook(instance, sheets)
            attempt.Workbook = Nothing
            _closing.Remove(instance)
        End Sub

        Private Function IsCurrentClose(instance As String, attempt As CloseAttempt) As Boolean
            If Environment.CurrentManagedThreadId <> _thread OrElse _closed Then Return False
            Dim pending As CloseAttempt = Nothing
            Return attempt.Workbook IsNot Nothing AndAlso
                _closing.TryGetValue(instance, pending) AndAlso Object.ReferenceEquals(pending, attempt)
        End Function

        Private Sub NewSheet(book As InteropExcel.Workbook, sheet As Object)
            ObserveWorkbook(book)
        End Sub

        Private Sub SheetActivated(sheet As Object)
            OnOwnerThread(Sub()
                              Dim worksheet = TryCast(sheet, InteropExcel.Worksheet)
                              If worksheet IsNot Nothing Then ObserveWorkbook(DirectCast(worksheet.Parent, InteropExcel.Workbook))
                          End Sub)
        End Sub

        Private Sub BeforeDelete(sheet As Object)
            OnOwnerThread(Sub()
                              Dim worksheet = TryCast(sheet, InteropExcel.Worksheet)
                              If worksheet Is Nothing Then Return
                              Dim book = DirectCast(worksheet.Parent, InteropExcel.Workbook)
                              _scope.SheetDeleting(ExcelDnaOutputTargetAdapter.TargetIdentity(book),
                                                   ExcelDnaOutputTargetAdapter.TargetIdentity(worksheet))
                          End Sub)
        End Sub

        Private Sub SheetChanged(sheet As Object, target As InteropExcel.Range)
            OnOwnerThread(Sub()
                              Dim worksheet = TryCast(sheet, InteropExcel.Worksheet)
                              If worksheet Is Nothing Then Return
                              Dim book = DirectCast(worksheet.Parent, InteropExcel.Workbook)
                              Dim instance = ExcelDnaOutputTargetAdapter.TargetIdentity(book)
                              Dim sheetInstance = ExcelDnaOutputTargetAdapter.TargetIdentity(worksheet)
                              For Each area As InteropExcel.Range In target.Areas
                                  Dim row = area.Row - 1
                                  Dim column = area.Column - 1
                                  _scope.SheetChanged(instance, SheetName(book, worksheet), sheetInstance,
                                                      row, row + area.Rows.Count - 1, column, column + area.Columns.Count - 1)
                              Next
                          End Sub)
        End Sub
    End Class
End Namespace
