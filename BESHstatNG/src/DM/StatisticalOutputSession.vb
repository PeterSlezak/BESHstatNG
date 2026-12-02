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

    Private ReadOnly _guard As OptionalChartInputGuard
    Private ReadOnly _acquire As Func(Of ExcelDnaResultWriter)
    Private ReadOnly _bind As Action(Of ExcelDnaResultWriter)
    Private _writer As ExcelDnaResultWriter
    Private _frozen As Boolean
    Private _attempted As Boolean
    Private _disposed As Boolean

    ''' <summary>The same guard/acquisition/binding path used by the native capture below.
    ''' Managed tests inject writer creation without invoking Excel.</summary>
    Friend Sub New(guard As OptionalChartInputGuard, acquire As Func(Of ExcelDnaResultWriter),
                   Optional bind As Action(Of ExcelDnaResultWriter) = Nothing)
        If guard Is Nothing Then Throw New ArgumentNullException(NameOf(guard))
        If acquire Is Nothing Then Throw New ArgumentNullException(NameOf(acquire))
        _guard = guard : _acquire = acquire : _bind = bind
        EnsureCurrent()
    End Sub

    Friend ReadOnly Property Guard As OptionalChartInputGuard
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
        'Worksheet input already has its selected owner. Count-dialog input alone
        'captures an initiating workbook once, before any output is created.
        Dim initiatingBook As InteropExcel.Workbook = Nothing
        Dim initiatingSheet As InteropExcel.Worksheet = Nothing
        If sourceSheet Is Nothing Then
            initiatingBook=TryCast(app.ActiveWorkbook,InteropExcel.Workbook)
            initiatingSheet=TryCast(app.ActiveSheet,InteropExcel.Worksheet)
        End If
        Dim dataBook As InteropExcel.Workbook=Nothing
        Dim startRow=1,startColumn=1
        Dim host As New OptionalChartCaptureOperations With {
            .CreateLifecycle=Function(outputOnly) WindowsDocumentLifecycle.Create(app,outputOnly),
            .CaptureSources=Sub(document,leases,unused)
                If sourceSheet IsNot Nothing Then
                    dataBook=DirectCast(sourceSheet.Parent,InteropExcel.Workbook)
                    Dim book=dataBook,sheet=sourceSheet
                    leases.Add(document.Watch(Function() WindowsDocumentLifecycle.Observe(app,book,sheet)))
                ElseIf initiatingBook IsNot Nothing Then
                    dataBook=initiatingBook
                    Dim book=initiatingBook,sheet=initiatingSheet
                    leases.Add(document.Watch(Function() WindowsDocumentLifecycle.Observe(app,book,sheet),requiresWorksheet:=sheet IsNot Nothing))
                End If
            End Sub,
            .SourceWorkbook=Function() dataBook,
            .ReadOutputAddress=Function() outputAddress,
            .ResolveOutput=Function(address)
                If String.IsNullOrWhiteSpace(address) Then Throw New ArgumentException("An explicit output origin is required.",NameOf(outputAddress))
                'Only the selected explicit-range mode may inspect its RefEdit owner.
                Dim contextBook=TryCast(outputContext,InteropExcel.Workbook)
                If contextBook Is Nothing Then Throw New ArgumentException("The selected output workbook is unavailable.",NameOf(outputContext))
                Dim sheet=WorksheetFromRefAdress(address,contextBook)
                Dim book=DirectCast(sheet.Parent,InteropExcel.Workbook)
                Dim anchor=DirectCast(sheet.Range(address),InteropExcel.Range)
                startRow=anchor.Row : startColumn=anchor.Column
                Return Tuple.Create(DirectCast(book,Object),DirectCast(sheet,Object))
            End Function,
            .ObserveDestination=Function(book,sheet) WindowsDocumentLifecycle.Observe(app,DirectCast(book,InteropExcel.Workbook),TryCast(sheet,InteropExcel.Worksheet)),
            .AttachInputEvents=Sub(guard) AttachSourceNotices(app,guard),
            .NewWorkbookWriter=Function()
                Dim book=app.Workbooks.Add()
                Return New ExcelDnaResultWriter(1,1) With {.wb=book,.ws=DirectCast(book.Worksheets.Item(1),InteropExcel.Worksheet)}
            End Function,
            .NewWorksheetWriter=Function(book)
                Dim selected=DirectCast(book,InteropExcel.Workbook)
                Return New ExcelDnaResultWriter(1,1) With {.wb=selected,.ws=DirectCast(selected.Worksheets.Add(),InteropExcel.Worksheet)}
            End Function,
            .RangeWriter=Function(book,sheet,address) New ExcelDnaResultWriter(startRow,startColumn) With {.wb=DirectCast(book,InteropExcel.Workbook),.ws=DirectCast(sheet,InteropExcel.Worksheet)},
            .WriterTarget=Function(writer) Tuple.Create(DirectCast(writer.wb,Object),DirectCast(writer.ws,Object))}
        Return Capture(outputKind,host,isCurrent)
    End Function

    'Only host metadata/creation effects vary. This orchestration is called by
    'the shipping native entry and managed tests, including its guards and binding.
    Friend Shared Function Capture(outputKind As Integer,host As OptionalChartCaptureOperations,isCurrent As Func(Of Boolean)) As StatisticalOutputSession
        If outputKind<0 OrElse outputKind>2 Then Throw New ArgumentOutOfRangeException(NameOf(outputKind))
        If host Is Nothing Then Throw New ArgumentNullException(NameOf(host))
        If isCurrent Is Nothing Then Throw New ArgumentNullException(NameOf(isCurrent))
        If host.CreateLifecycle Is Nothing OrElse host.CaptureSources Is Nothing OrElse host.ObserveDestination Is Nothing OrElse host.AttachInputEvents Is Nothing OrElse host.WriterTarget Is Nothing Then Throw New ArgumentException("Statistical chart capture requires the host lifecycle and writer effects.",NameOf(host))
        Dim source As WindowsDocumentLifecycle=Nothing,destination As WindowsDocumentLifecycle=Nothing
        Dim guard As OptionalChartInputGuard=Nothing
        Try
            source=host.CreateLifecycle(False)
            destination=host.CreateLifecycle(True)
            Dim leases As New List(Of DocumentLifecycleLease)
            host.CaptureSources.Invoke(source,leases,False)
            Dim target=OptionalChartDestinationSnapshot.Capture(outputKind,host.SourceWorkbook,host.ReadOutputAddress,host.ResolveOutput)
            Select Case outputKind
                Case 0
                    destination.Watch(Function() host.ObserveDestination(target.Workbook,target.Worksheet))
                Case 1
                    destination.Watch(Function() host.ObserveDestination(target.Workbook,Nothing),requiresWorksheet:=False)
                Case 2
                    'Bind only the actual newly returned workbook/worksheet below.
            End Select
            guard=New OptionalChartInputGuard(source,isCurrent,leases,destination)
            host.AttachInputEvents.Invoke(guard)
            Dim capturedGuard=guard
            Dim acquire As Func(Of ExcelDnaResultWriter)=Function()
                capturedGuard.EnsureCurrent()
                Dim writer=target.AcquireWriter(host.NewWorkbookWriter,host.NewWorksheetWriter,host.RangeWriter)
                capturedGuard.EnsureCurrent()
                Return writer
            End Function
            Dim bind As Action(Of ExcelDnaResultWriter)=Sub(writer)
                Dim actual=host.WriterTarget(writer)
                If actual Is Nothing OrElse actual.Item1 Is Nothing OrElse actual.Item2 Is Nothing Then Throw New InvalidOperationException("The acquired writer has no actual workbook/worksheet identity.")
                capturedGuard.WatchOutput(Function() host.ObserveDestination(actual.Item1,actual.Item2))
            End Sub
            Return New StatisticalOutputSession(guard,acquire,bind)
        Catch failure As Exception
            Try
                If guard IsNot Nothing Then
                    guard.Dispose()
                Else
                    Try : source?.Dispose() : Finally : destination?.Dispose() : End Try
                End If
            Catch cleanup As Exception
                failure.Data("StatisticalOutputSessionCleanupFailure")=cleanup
            End Try
            Throw
        End Try
    End Function

    Private Shared Sub AttachSourceNotices(app As InteropExcel.Application, guard As OptionalChartInputGuard)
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
