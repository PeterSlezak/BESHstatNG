Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Threading
Imports BESHStatNG.Core.AppInfrastructure, BESHStatNG.AppInfrastructure
Imports BESHStatNG.Excel.Common
Imports InteropExcel = Microsoft.Office.Interop.Excel

''' <summary>A selected statistical-chart run owns one pinned input/destination session.
''' Destination creation uses captured owners and returned identities, never a later active sheet.</summary>
Friend NotInheritable Class StatisticalOutputSession
    Implements IDisposable

    Private ReadOnly _guard As OptionalChartInputGuard61
    Private ReadOnly _acquire As Func(Of ExcelDnaResultWriter)
    Private ReadOnly _bind As Action(Of ExcelDnaResultWriter)
    Private _writer As ExcelDnaResultWriter
    Private _frozen As Boolean
    Private _attempted As Boolean
    Private _disposed As Boolean

    ''' <summary>The same guard/acquisition/binding path used by the native capture below.
    ''' Managed tests inject writer creation without invoking Excel.</summary>
    Friend Sub New(guard As OptionalChartInputGuard61, acquire As Func(Of ExcelDnaResultWriter),
                   Optional bind As Action(Of ExcelDnaResultWriter) = Nothing)
        If guard Is Nothing Then Throw New ArgumentNullException(NameOf(guard))
        If acquire Is Nothing Then Throw New ArgumentNullException(NameOf(acquire))
        _guard = guard : _acquire = acquire : _bind = bind
        EnsureCurrent()
    End Sub

    Friend ReadOnly Property Guard As OptionalChartInputGuard61
        Get
            Return _guard
        End Get
    End Property

    Friend Sub EnsureCurrent()
        If _disposed Then Throw New DocumentLifecycleException(DocumentInvalidationReason.ContextDisposed)
        _guard.EnsureCurrent()
    End Sub

    Friend Sub FreezeInput()
        EnsureCurrent()
        If _frozen Then Return
        _guard.FreezeInput()
        _frozen = True
        EnsureCurrent()
    End Sub

    Friend Function AcquireWriter() As ExcelDnaResultWriter
        EnsureCurrent()
        If Not _frozen Then Throw New InvalidOperationException("Freeze the successfully prepared input before acquiring an output target.")
        If _writer IsNot Nothing Then Return _writer
        If _attempted Then Throw New InvalidOperationException("Output acquisition has already failed; this session cannot retry creation.")
        _attempted = True
        Dim writer = _acquire()
        If writer Is Nothing Then Throw New InvalidOperationException("Output acquisition returned no writer.")
        EnsureCurrent()
        _bind?.Invoke(writer)
        EnsureCurrent()
        _writer = writer
        Return writer
    End Function

    Friend Shared Function Capture(sourceSheet As InteropExcel.Worksheet, outputKind As Integer,
                                   outputAddress As String, outputContext As Object,
                                   isCurrent As Func(Of Boolean)) As StatisticalOutputSession
        If outputKind < 0 OrElse outputKind > 2 Then Throw New ArgumentOutOfRangeException(NameOf(outputKind))
        If isCurrent Is Nothing Then Throw New ArgumentNullException(NameOf(isCurrent))
        Dim app As InteropExcel.Application = AppGlobals.app
        If app Is Nothing Then Throw New DocumentLifecycleException(DocumentInvalidationReason.Unverifiable)
        Dim capturedBook = TryCast(app.ActiveWorkbook, InteropExcel.Workbook)
        Dim capturedSheet = TryCast(app.ActiveSheet, InteropExcel.Worksheet)
        Dim contextBook = TryCast(outputContext, InteropExcel.Workbook)
        If outputContext IsNot Nothing AndAlso contextBook Is Nothing Then Throw New ArgumentException("The output workbook context is unsupported.", NameOf(outputContext))
        Dim source As WindowsDocumentLifecycle = Nothing, destination As WindowsDocumentLifecycle = Nothing
        Dim guard As OptionalChartInputGuard61 = Nothing
        Try
            source = WindowsDocumentLifecycle.Create(app)
            destination = WindowsDocumentLifecycle.Create(app, outputOnly:=True)
            Dim leases As New List(Of DocumentLifecycleLease)
            If sourceSheet IsNot Nothing Then
                Dim sourceBook = DirectCast(sourceSheet.Parent, InteropExcel.Workbook)
                leases.Add(source.Watch(Function() WindowsDocumentLifecycle.Observe(app, sourceBook, sourceSheet)))
            ElseIf capturedBook IsNot Nothing Then
                'Four-count dialog input still belongs to the initiating workbook context.
                Dim originalBook = capturedBook, originalSheet = capturedSheet
                leases.Add(source.Watch(Function() WindowsDocumentLifecycle.Observe(app, originalBook, originalSheet), requiresWorksheet:=originalSheet IsNot Nothing))
            End If
            Dim targetBook As InteropExcel.Workbook = capturedBook, targetSheet As InteropExcel.Worksheet = Nothing
            Dim startRow = 1, startColumn = 1
            Select Case outputKind
                Case 0
                    If String.IsNullOrWhiteSpace(outputAddress) Then Throw New ArgumentException("An explicit output origin is required.", NameOf(outputAddress))
                    targetSheet = WorksheetFromRefAdress(outputAddress, If(contextBook, capturedBook))
                    targetBook = DirectCast(targetSheet.Parent, InteropExcel.Workbook)
                    Dim anchor = DirectCast(targetSheet.Range(outputAddress), InteropExcel.Range)
                    startRow = anchor.Row : startColumn = anchor.Column
                    Dim originalBook = targetBook, originalSheet = targetSheet
                    destination.Watch(Function() WindowsDocumentLifecycle.Observe(app, originalBook, originalSheet))
                Case 1
                    If targetBook Is Nothing Then Throw New DocumentLifecycleException(DocumentInvalidationReason.Unverifiable)
                    Dim originalBook = targetBook
                    destination.Watch(Function() WindowsDocumentLifecycle.Observe(app, originalBook, Nothing), requiresWorksheet:=False)
                Case 2
                    'No output object exists yet. It is bound immediately after acquisition.
            End Select
            guard = New OptionalChartInputGuard61(source, isCurrent, leases, destination)
            AttachSourceNotices(app, guard)
            Dim acquire As Func(Of ExcelDnaResultWriter) = Function()
                Dim writer As New ExcelDnaResultWriter(startRow, startColumn)
                Select Case outputKind
                    Case 0
                        writer.wb = targetBook : writer.ws = targetSheet
                    Case 1
                        writer.wb = targetBook
                        writer.ws = DirectCast(targetBook.Worksheets.Add(), InteropExcel.Worksheet)
                    Case 2
                        Dim createdBook As InteropExcel.Workbook = app.Workbooks.Add()
                        writer.wb = createdBook
                        writer.ws = DirectCast(createdBook.Worksheets.Item(1), InteropExcel.Worksheet)
                End Select
                Return writer
            End Function
            Dim capturedGuard = guard
            Dim bind As Action(Of ExcelDnaResultWriter) = Sub(writer)
                If writer.wb Is Nothing OrElse writer.ws Is Nothing Then Throw New InvalidOperationException("The acquired writer has no actual workbook/worksheet identity.")
                Dim actualBook = writer.wb, actualSheet = writer.ws
                capturedGuard.WatchOutput(Function() WindowsDocumentLifecycle.Observe(app, actualBook, actualSheet))
            End Sub
            Return New StatisticalOutputSession(guard, acquire, bind)
        Catch failure As Exception
            Try
                If guard IsNot Nothing Then
                    guard.Dispose()
                Else
                    Try : source?.Dispose() : Finally : destination?.Dispose() : End Try
                End If
            Catch cleanup As Exception
                failure.Data("StatisticalOutputSessionCleanupFailure") = cleanup
            End Try
            Throw
        End Try
    End Function

    Private Shared Sub AttachSourceNotices(app As InteropExcel.Application, guard As OptionalChartInputGuard61)
        Dim events = DirectCast(app, InteropExcel.AppEvents_Event), ownerThread = Thread.CurrentThread.ManagedThreadId
        Dim listening = True
        Dim notify As Action(Of Object) = Sub(changed)
            If Not Volatile.Read(listening) Then Return
            If Thread.CurrentThread.ManagedThreadId <> ownerThread Then
                guard.NoticeDataChange(Nothing, Nothing) : Return
            End If
            Try
                Dim sheet = TryCast(changed, InteropExcel.Worksheet)
                If sheet IsNot Nothing Then guard.NoticeDataChange(ExcelDnaOutputTargetAdapter.TargetIdentity(sheet.Parent), ExcelDnaOutputTargetAdapter.TargetIdentity(sheet))
            Catch
                guard.NoticeDataChange(Nothing, Nothing)
            End Try
        End Sub
        Dim changedHandler As InteropExcel.AppEvents_SheetChangeEventHandler = Sub(sheet, target) notify(sheet)
        Dim calculatedHandler As InteropExcel.AppEvents_SheetCalculateEventHandler = Sub(sheet) notify(sheet)
        Dim detach As System.Action = Sub()
            Volatile.Write(listening, False)
            Try : RemoveHandler events.SheetChange, changedHandler : Catch : End Try
            Try : RemoveHandler events.SheetCalculate, calculatedHandler : Catch : End Try
        End Sub
        guard.AttachDetach(detach)
        Try
            AddHandler events.SheetChange, changedHandler
            AddHandler events.SheetCalculate, calculatedHandler
        Catch
            Throw New DocumentLifecycleException(DocumentInvalidationReason.Unverifiable)
        End Try
    End Sub

    Public Sub Dispose() Implements IDisposable.Dispose
        If _disposed Then Return
        _disposed = True
        _guard.Dispose()
    End Sub
End Class
