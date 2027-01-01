Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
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

    Friend Shared Sub PublishTables(owner As System.Windows.Forms.Form,
                                                 tables As IEnumerable(Of Global.BESHStatNG.Core.ResultTable),
                                                 inputs As Excel2007RefEdit(), output As Excel2007RefEdit,
                                                 destinationKind As Func(Of Integer), sourceCurrent As Action,
                                                 Optional inputWarning As String = Nothing, Optional alpha As Double? = Nothing,
                                                 Optional box As graphics.BoxPlot = Nothing,
                                                 Optional friedman As FriedmanPreparation = Nothing,
                                                 Optional newWorksheetBook As InteropExcel.Workbook = Nothing,
                                                 Optional drawings As IReadOnlyList(Of NativeWorksheetDrawing) = Nothing,
                                                 Optional overwriteConsent As Func(Of Boolean) = Nothing,
                                                 Optional previewConsent As Func(Of String, Boolean) = Nothing)
        Dim document = DescribeTables(tables)
        PublishWorksheetReport(owner, document, inputs, output, destinationKind, sourceCurrent, inputWarning, alpha, box, friedman,
                               drawings:=drawings, overwriteConsent:=overwriteConsent, newWorksheetBook:=newWorksheetBook,
                               previewConsent:=previewConsent)
    End Sub

    Friend Shared Function DescribeTables(tables As IEnumerable(Of Global.BESHStatNG.Core.ResultTable)) As OutputDocument
        Return New OutputDocument(tables.Select(
            Function(table, index) New OutputTableArtifact($"report-table-{index + 1}", table.ToOutputModel())))
    End Function

    Friend Shared Function PublishChartSheet(owner As System.Windows.Forms.Form, book As InteropExcel.Workbook,
                                            checkpoint As Action, caption As String, render As Func(Of InteropExcel.Chart),
                                            Optional inputWarning As String = Nothing) As InteropExcel.Chart
        checkpoint()
        Dim app = TryCast(AppGlobals.app, InteropExcel.Application)
        Using lifecycle = WindowsDocumentLifecycle.Create(app)
            lifecycle.Watch(Function() WindowsDocumentLifecycle.Observe(app, book, Nothing), requiresWorksheet:=False)
            lifecycle.EnsureCurrent()
            Dim preview = If(String.IsNullOrEmpty(inputWarning), String.Empty, inputWarning & Environment.NewLine) &
                "Create the " & caption & " chart sheet in " & book.Name & "?"
            If System.Windows.Forms.MessageBox.Show(owner, preview, "Worksheet output",
                System.Windows.Forms.MessageBoxButtons.OKCancel, System.Windows.Forms.MessageBoxIcon.Warning) <>
                System.Windows.Forms.DialogResult.OK Then Return Nothing
            checkpoint()
            lifecycle.EnsureCurrent()
            Return render()
        End Using
    End Function

    Friend Shared Sub PublishDrawing(owner As System.Windows.Forms.Form, output As Excel2007RefEdit,
                                     destination As Func(Of Integer), sourceRanges As IEnumerable(Of InteropExcel.Range),
                                     checkpoint As Action, sourceWorkbook As InteropExcel.Workbook, title As String,
                                     width As Double, height As Double,
                                     draw As Action(Of InteropExcel.Worksheet, InteropExcel.Range, String),
                                     Optional inputWarning As String = Nothing)
        Dim drawing As New NativeWorksheetDrawing(title,
            Sub(sheet, bounds, notice)
                Dim anchor = DirectCast(sheet.Cells(bounds.StartRow, bounds.StartColumn), InteropExcel.Range)
                draw(sheet, anchor, notice)
            End Sub, rows:=CInt(Math.Ceiling(height / 12)), columns:=CInt(Math.Ceiling(width / 42)),
            pointSize:=New System.Drawing.SizeF(CSng(width), CSng(height)))
        PublishWorksheetReport(owner, New OutputDocument(Array.Empty(Of OutputArtifact)()),
            Array.Empty(Of Excel2007RefEdit)(), output, destination, checkpoint, inputWarning,
            drawings:={drawing}, newWorksheetBook:=sourceWorkbook, sourceRanges:=sourceRanges)
    End Sub

    Friend Shared Sub PublishWorksheetReport(owner As System.Windows.Forms.Form, document As OutputDocument,
                                             inputs As Excel2007RefEdit(), output As Excel2007RefEdit,
                                             destinationKind As Func(Of Integer), sourceCurrent As Action,
                                             Optional inputWarning As String = Nothing, Optional alpha As Double? = Nothing,
                                             Optional box As graphics.BoxPlot = Nothing,
                                             Optional friedman As FriedmanPreparation = Nothing,
                                             Optional blankRowsBetweenTables As Integer = 1,
                                             Optional agreement As AgreementPlotPayload = Nothing,
                                             Optional drawings As IReadOnlyList(Of NativeWorksheetDrawing) = Nothing,
                                             Optional overwriteConsent As Func(Of Boolean) = Nothing,
                                             Optional newWorksheetBook As InteropExcel.Workbook = Nothing,
                                             Optional previewConsent As Func(Of String, Boolean) = Nothing,
                                             Optional sourceRanges As IEnumerable(Of InteropExcel.Range) = Nothing,
                                             Optional observeWrite As Action(Of WriteResult) = Nothing,
                                             Optional reportNotice As Action(Of String) = Nothing)
        Using WindowsWorksheetIo.EnsureOperation()
        Dim allowance = WindowsWorksheetIo.Publication()
        Dim maximum = allowance.Maximum
        sourceCurrent?.Invoke()
        Dim kind = destinationKind(), address = If(kind = 0, output.OutputAddress(), Nothing)
        Dim outputBook = If(kind = 0, output.ExcelWorkBook, Nothing)
        Dim ranges = If(sourceRanges?.ToArray(), inputs.Select(Function(input) input.ResolveInputRange()).ToArray())
        Dim sheet = If(ranges.Length = 0, Nothing, DirectCast(ranges.Last().Worksheet, InteropExcel.Worksheet))
        Dim targetBook = If(kind = 1, newWorksheetBook, Nothing)
        If kind = 1 AndAlso sheet Is Nothing AndAlso targetBook Is Nothing Then
            Throw New ArgumentException("The selected destination workbook is no longer available.")
        End If
        Dim current As Func(Of Boolean) =
            Function()
                If owner.IsDisposed OrElse destinationKind() <> kind OrElse
                   Not Nullable.Equals(AppGlobals.GetCurrentSettings().WorksheetOutputCells, maximum) Then Return False
                sourceCurrent?.Invoke()
                Return kind <> 0 OrElse (Object.ReferenceEquals(output.ExcelWorkBook, outputBook) AndAlso
                    String.Equals(output.OutputAddress(), address, StringComparison.Ordinal))
            End Function
        Dim verify = Sub()
                         If Not current() Then Throw New DocumentLifecycleException(DocumentInvalidationReason.SelectionChanged)
                     End Sub
        Dim warning As String
        Using session = Capture(sheet, kind, address, outputBook, current, targetBook)
            warning = WindowsCompetingRiskWorkflow.Write(document, session,
                Function()
                    Dim destination = WindowsCompetingRiskWorkflow.ResolveDestination(ranges, sheet, kind, address, outputBook, verify, targetBook)
                    If overwriteConsent IsNot Nothing Then destination.WriterHost.Confirm = Function(observed) overwriteConsent()
                    Return destination
                End Function,
                alpha:=alpha, outputCells:=allowance.Remaining, inputWarning:=inputWarning,
                confirmProjection:=If(previewConsent, New Func(Of String, Boolean)(Function(preview) ConfirmWorksheetOutput(owner, preview))),
                box:=box, friedman:=friedman, blankRowsBetweenTables:=blankRowsBetweenTables,
                    agreement:=agreement, drawings:=drawings, observeWrite:=observeWrite)
        End Using
        ReportWorksheetNotice(owner, warning, reportNotice)
        End Using
    End Sub

    Friend Shared Sub ReportWorksheetNotice(owner As System.Windows.Forms.Form, warning As String, reportNotice As Action(Of String))
        warning = warning?.Trim()
        If Not String.IsNullOrWhiteSpace(warning) AndAlso
            Not String.Equals(warning, "Output completed.", StringComparison.Ordinal) AndAlso
            Not String.Equals(warning, "Output cancelled. No worksheet changes were made.", StringComparison.Ordinal) Then
            If reportNotice Is Nothing Then
                System.Windows.Forms.MessageBox.Show(owner, warning, "Worksheet output")
            Else
                reportNotice.Invoke(warning)
            End If
        End If
    End Sub

    <ThreadStatic>
    Friend Shared ManagedOutputConfirmation As Func(Of String, Boolean)

    Friend Shared Function ConfirmWorksheetOutput(owner As System.Windows.Forms.IWin32Window, preview As String) As Boolean
        If ManagedOutputConfirmation IsNot Nothing Then Return ManagedOutputConfirmation("extract")
        Return System.Windows.Forms.MessageBox.Show(owner, preview, "Confirm worksheet output",
            System.Windows.Forms.MessageBoxButtons.OKCancel, System.Windows.Forms.MessageBoxIcon.Warning) = System.Windows.Forms.DialogResult.OK
    End Function

    Friend Shared Function ConfirmOverwriteOutput() As Boolean
        If ManagedOutputConfirmation IsNot Nothing Then Return ManagedOutputConfirmation("overwrite")
        Return System.Windows.Forms.MessageBox.Show("The planned output contains cells with data. Overwrite?", "Overwrite",
            System.Windows.Forms.MessageBoxButtons.YesNo, System.Windows.Forms.MessageBoxIcon.Warning) = System.Windows.Forms.DialogResult.Yes
    End Function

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
                                   isCurrent As Func(Of Boolean),
                                   Optional newWorksheetBook As InteropExcel.Workbook = Nothing) As StatisticalOutputSession
        If outputKind < 0 OrElse outputKind > 2 Then Throw New ArgumentOutOfRangeException(NameOf(outputKind))
        If isCurrent Is Nothing Then Throw New ArgumentNullException(NameOf(isCurrent))
        Dim app As InteropExcel.Application = AppGlobals.app
        If app Is Nothing Then Throw New DocumentLifecycleException(DocumentInvalidationReason.Unverifiable)
        'Worksheet input already has its selected owner. Count-dialog input alone
        'captures an initiating workbook once, before any output is created.
        Dim initiatingBook As InteropExcel.Workbook = Nothing
        Dim initiatingSheet As InteropExcel.Worksheet = Nothing
        If sourceSheet Is Nothing Then
            initiatingBook=If(newWorksheetBook,TryCast(app.ActiveWorkbook,InteropExcel.Workbook))
            If newWorksheetBook Is Nothing Then initiatingSheet=TryCast(app.ActiveSheet,InteropExcel.Worksheet)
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
            .SourceWorkbook=Function() If(newWorksheetBook, dataBook),
            .ReadOutputAddress=Function() outputAddress,
            .ResolveOutput=Function(address)
                If String.IsNullOrWhiteSpace(address) Then Throw New ArgumentException("An explicit output origin is required.",NameOf(outputAddress))
                'Only the selected explicit-range mode may inspect its RefEdit owner.
                Dim contextBook=TryCast(outputContext,InteropExcel.Workbook)
                If contextBook Is Nothing Then Throw New ArgumentException("The selected output workbook is unavailable.",NameOf(outputContext))
                Dim sheet=WorksheetFromRefAdress(address,contextBook)
                Dim book=DirectCast(sheet.Parent,InteropExcel.Workbook)
                Dim anchor=DirectCast(sheet.Range(SpreadsheetRangeAddress.Parse(address).Address),InteropExcel.Range)
                startRow=anchor.Row : startColumn=anchor.Column
                Return Tuple.Create(DirectCast(book,Object),DirectCast(sheet,Object))
            End Function,
            .ObserveDestination=Function(book,sheet) WindowsDocumentLifecycle.Observe(app,DirectCast(book,InteropExcel.Workbook),TryCast(sheet,InteropExcel.Worksheet)),
            .AttachInputEvents=Sub(guard) AttachSourceNotices(app,guard),
            .NewWorkbookWriter=Function()
                Dim book=app.Workbooks.Add(InteropExcel.XlWBATemplate.xlWBATWorksheet)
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

    Friend Shared Function WatchReportSource(inputs As IReadOnlyList(Of Excel2007RefEdit), current As Func(Of Boolean)) As OptionalChartInputGuard
        Dim app = TryCast(AppGlobals.app, InteropExcel.Application)
        If app Is Nothing Then Throw New DocumentLifecycleException(DocumentInvalidationReason.Unverifiable)
        Dim ranges = inputs.Select(Function(input) input.ResolveInputRange()).ToArray()
        Dim document = WindowsDocumentLifecycle.Create(app, outputOnly:=True)
        Dim guard As OptionalChartInputGuard = Nothing
        Try
            Dim leases As New List(Of DocumentLifecycleLease)
            For Each sourceSheet In ranges.Select(Function(area) DirectCast(area.Worksheet, InteropExcel.Worksheet)).Distinct()
                Dim sheet = sourceSheet
                Dim book = DirectCast(sheet.Parent, InteropExcel.Workbook)
                leases.Add(document.Watch(Function() WindowsDocumentLifecycle.Observe(app, book, sheet)))
            Next
            guard = New OptionalChartInputGuard(document, Function() app.EnableEvents AndAlso current(), leases)
            AttachSourceNotices(app, guard, ranges)
            guard.EnsureCurrent()
            Return guard
        Catch
            If guard Is Nothing Then
                document.Dispose()
            Else
                guard.Dispose()
            End If
            Throw
        End Try
    End Function

    Friend Shared Sub AttachSourceNotices(app As InteropExcel.Application, guard As OptionalChartInputGuard,
                                           Optional ranges As IReadOnlyList(Of InteropExcel.Range) = Nothing)
        If Not System.Runtime.InteropServices.Marshal.IsComObject(app) Then Return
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
        Dim changedHandler As InteropExcel.AppEvents_SheetChangeEventHandler =
            Sub(sheet, target)
                If Not Volatile.Read(listening) Then Return
                If ranges Is Nothing OrElse Thread.CurrentThread.ManagedThreadId <> ownerThread Then
                    notify(sheet)
                    Return
                End If
                Try
                    If ranges.Any(Function(area) Object.ReferenceEquals(area.Worksheet, sheet) AndAlso
                        app.Intersect(area, target) IsNot Nothing) Then notify(sheet)
                Catch
                    guard.NoticeDataChange(Nothing, Nothing)
                End Try
            End Sub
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

''' <summary>A fitted worksheet report and its source observation belong to one form.</summary>
Friend NotInheritable Class WorksheetReportSession
    Implements IDisposable

    Private source As OptionalChartInputGuard
    Private sourceCheck As Action
    Private document As OutputDocument
    Private workbookReport As DeferredWorksheetWorkbook
    Private workbookSource As Action
    Private competingRiskPublication As Func(Of String)
    Private fineGrayPublication As Func(Of Action, String)
    Private chartSheetPublication As Func(Of InteropExcel.Chart)
    Private inputNotice As String
    Private alpha As Double?
    Private drawings As IReadOnlyList(Of NativeWorksheetDrawing)
    Private box As graphics.BoxPlot
    Private agreement As AgreementPlotPayload
    Private inputs As Excel2007RefEdit()
    Private gaps As Integer
    Friend ReadOnly Property HasReport As Boolean
        Get
            Return document IsNot Nothing OrElse workbookReport IsNot Nothing OrElse competingRiskPublication IsNot Nothing OrElse
                chartSheetPublication IsNot Nothing OrElse fineGrayPublication IsNot Nothing
        End Get
    End Property

    Friend ReadOnly Property HasSource As Boolean
        Get
            Return sourceCheck IsNot Nothing
        End Get
    End Property

    Friend Shared Iterator Function ControlOptions(parent As System.Windows.Forms.Control,
                                                   ignored As IReadOnlyCollection(Of System.Windows.Forms.Control)) As IEnumerable(Of Object)
        For Each optionControl As System.Windows.Forms.Control In parent.Controls
            If ignored.Contains(optionControl) OrElse TypeOf optionControl Is Excel2007RefEdit Then Continue For
            If TypeOf optionControl Is System.Windows.Forms.CheckBox Then
                Yield DirectCast(optionControl, System.Windows.Forms.CheckBox).CheckState
            ElseIf TypeOf optionControl Is System.Windows.Forms.RadioButton Then
                Yield DirectCast(optionControl, System.Windows.Forms.RadioButton).Checked
            ElseIf TypeOf optionControl Is System.Windows.Forms.NumericUpDown Then
                Yield DirectCast(optionControl, System.Windows.Forms.NumericUpDown).Value
            ElseIf TypeOf optionControl Is System.Windows.Forms.ComboBox Then
                Yield DirectCast(optionControl, System.Windows.Forms.ComboBox).Text
            ElseIf TypeOf optionControl Is System.Windows.Forms.TextBoxBase Then
                Yield optionControl.Text
            ElseIf TypeOf optionControl Is System.Windows.Forms.Button Then
                Yield optionControl.BackColor
            ElseIf TypeOf optionControl Is System.Windows.Forms.DataGridView Then
                Dim grid = DirectCast(optionControl, System.Windows.Forms.DataGridView)
                For Each row As System.Windows.Forms.DataGridViewRow In grid.Rows
                    For Each cell As System.Windows.Forms.DataGridViewCell In row.Cells
                        Yield cell.Value
                    Next
                Next
            ElseIf TypeOf optionControl Is System.Windows.Forms.Button Then
                Yield optionControl.BackColor
            ElseIf TypeOf optionControl Is System.Windows.Forms.DataGridView Then
                Dim grid = DirectCast(optionControl, System.Windows.Forms.DataGridView)
                For Each row As System.Windows.Forms.DataGridViewRow In grid.Rows
                    For Each cell As System.Windows.Forms.DataGridViewCell In row.Cells
                        Yield cell.Value
                    Next
                Next
            ElseIf TypeOf optionControl Is System.Windows.Forms.ListBox Then
                For Each value In DirectCast(optionControl, System.Windows.Forms.ListBox).Items
                    Yield value
                Next
            End If
            For Each value In ControlOptions(optionControl, ignored)
                Yield value
            Next
        Next
    End Function

    Friend Sub Begin(owner As System.Windows.Forms.Form, selection As Excel2007RefEdit(),
                     excluded As System.Windows.Forms.Control(), Optional roleControls As Excel2007RefEdit() = Nothing,
                     Optional watch As Func(Of IReadOnlyList(Of Excel2007RefEdit), Func(Of Boolean), OptionalChartInputGuard) = Nothing)
        Dim options = ControlOptions(owner, excluded).ToArray()
        Dim roles = If(roleControls, selection)
        Dim addresses = roles.Select(Function(control) control.Address).ToArray()
        Begin(selection, Function() Not owner.IsDisposed AndAlso options.SequenceEqual(ControlOptions(owner, excluded)) AndAlso
            addresses.SequenceEqual(roles.Select(Function(control) control.Address), StringComparer.Ordinal), watch)
    End Sub

    Friend Sub Begin(selection As Excel2007RefEdit(), current As Func(Of Boolean),
                     Optional watch As Func(Of IReadOnlyList(Of Excel2007RefEdit), Func(Of Boolean), OptionalChartInputGuard) = Nothing)
        Dispose()
        inputs = selection.ToArray()
        Dim selected = WindowsInputRanges.CaptureInputContext(inputs)
        Dim maximum = WindowsWorksheetIo.Capture().Input.Maximum
        Dim alphaDefault = AppGlobals.DefaultAlpha
        Dim seedDefault = AppGlobals.DefaultRandomSeed
        sourceCheck = Sub()
                          selected()
                          If Not current() OrElse Not Nullable.Equals(maximum, AppGlobals.GetCurrentSettings().WorksheetInputCells) OrElse
                              alphaDefault <> AppGlobals.DefaultAlpha OrElse seedDefault <> AppGlobals.DefaultRandomSeed Then
                              Throw New DocumentLifecycleException(DocumentInvalidationReason.SelectionChanged)
                          End If
                      End Sub
        'An event-disabled document cannot establish that its values stayed intact between publications.
        Dim application = TryCast(AppGlobals.app, InteropExcel.Application)
        If watch Is Nothing AndAlso application IsNot Nothing AndAlso application.EnableEvents Then watch = AddressOf StatisticalOutputSession.WatchReportSource
        If watch IsNot Nothing Then
            source = watch(inputs, Function()
                                       sourceCheck.Invoke()
                                       Return True
                                   End Function)
        End If
    End Sub

    Friend Sub BeginWorkbook(owner As System.Windows.Forms.Form, sheet As InteropExcel.Worksheet,
                             Optional relatedSources As IEnumerable(Of InteropExcel.Worksheet) = Nothing,
                             Optional selectedSheet As Func(Of InteropExcel.Worksheet) = Nothing,
                             Optional presentationControls As System.Windows.Forms.Control() = Nothing)
        Dispose()
        Dim app = TryCast(AppGlobals.app, InteropExcel.Application)
        If app Is Nothing OrElse sheet Is Nothing Then Return
        Dim ownerBook = DirectCast(sheet.Parent, InteropExcel.Workbook)
        Dim maximum = WindowsWorksheetIo.Capture().Input.Maximum
        Dim alphaDefault = AppGlobals.DefaultAlpha
        Dim seedDefault = AppGlobals.DefaultRandomSeed
        Dim ignored = If(presentationControls, Array.Empty(Of System.Windows.Forms.Control)())
        Dim options = ControlOptions(owner, ignored).ToArray()
        sourceCheck = Sub()
                          If owner.IsDisposed OrElse Not Nullable.Equals(maximum, AppGlobals.GetCurrentSettings().WorksheetInputCells) OrElse
                              alphaDefault <> AppGlobals.DefaultAlpha OrElse seedDefault <> AppGlobals.DefaultRandomSeed OrElse
                              (selectedSheet IsNot Nothing AndAlso Not Object.ReferenceEquals(selectedSheet.Invoke(), sheet)) OrElse
                              Not options.SequenceEqual(ControlOptions(owner, ignored)) OrElse
                              Not Object.ReferenceEquals(ownerBook.Worksheets.Item(sheet.Name), sheet) OrElse
                              Not Object.ReferenceEquals(app.Workbooks.Item(ownerBook.Name), ownerBook) Then
                              Throw New DocumentLifecycleException(DocumentInvalidationReason.SelectionChanged)
                          End If
                      End Sub
        If Not System.Runtime.InteropServices.Marshal.IsComObject(app) OrElse Not app.EnableEvents Then Return
        Dim lifecycle = WindowsDocumentLifecycle.Create(app, outputOnly:=True)
        Try
            Dim inputs = {sheet}.Concat(If(relatedSources, Array.Empty(Of InteropExcel.Worksheet)())).Distinct()
            Dim leases As New List(Of DocumentLifecycleLease)
            For Each sourceSheet In inputs
                Dim watchedSheet = sourceSheet
                Dim book = DirectCast(watchedSheet.Parent, InteropExcel.Workbook)
                leases.Add(lifecycle.Watch(Function() WindowsDocumentLifecycle.Observe(app, book, watchedSheet)))
            Next
            source = New OptionalChartInputGuard(lifecycle, Function() app.EnableEvents, leases)
            StatisticalOutputSession.AttachSourceNotices(app, source)
        Catch
            Dispose()
            lifecycle.Dispose()
            Throw
        End Try
    End Sub

    Friend Sub BindSourceCheck(verify As Action)
        If verify Is Nothing Then Return
        Dim original = sourceCheck
        sourceCheck = Sub()
                          original?.Invoke()
                          verify()
                      End Sub
    End Sub

    Friend Sub CompleteWorkbook(report As DeferredWorksheetWorkbook, acquisition As WindowsImportOperation)
        CompleteWorkbook(report, AddressOf acquisition.Verify, acquisition.InputWarning)
        workbookSource = acquisition.VerifyRetainedValues
    End Sub

    Friend Sub CompleteWorkbook(report As DeferredWorksheetWorkbook, verify As Action, disclosure As String)
        verify()
        workbookReport = report
        inputNotice = disclosure
        Dim sourceOnly = sourceCheck
        sourceCheck = Sub()
                          sourceOnly?.Invoke()
                          verify()
                      End Sub
    End Sub

    Friend Sub ProjectWorkbook(report As DeferredWorksheetWorkbook)
        EnsureCurrent()
        workbookReport = report
    End Sub

    Friend Sub PublishWorkbook(owner As System.Windows.Forms.Form, Optional recording As DeferredRegressionPublication = Nothing)
        EnsureCurrent()
        If workbookReport Is Nothing Then Throw New InvalidOperationException("The worksheet calculation has no completed workbook report.")
        workbookReport.Publish(owner, AddressOf EnsureCurrent, inputNotice, workbookSource, recording)
    End Sub

    Friend Sub CompleteChartSheet(owner As System.Windows.Forms.Form, book As InteropExcel.Workbook,
                                  caption As String, render As Func(Of InteropExcel.Chart), disclosure As String)
        EnsureCurrent()
        chartSheetPublication = Function() StatisticalOutputSession.PublishChartSheet(owner, book, AddressOf EnsureCurrent,
                                                                                       caption, render, disclosure)
    End Sub

    Friend Function PublishChartSheet() As InteropExcel.Chart
        EnsureCurrent()
        If chartSheetPublication Is Nothing Then Throw New InvalidOperationException("The worksheet calculation has no completed chart.")
        Return chartSheetPublication()
    End Function

    Friend ReadOnly Property HasSourceEvents As Boolean
        Get
            Return source IsNot Nothing
        End Get
    End Property

    Friend Sub BeginDetachedWorkbook(verify As Action)
        Dispose()
        sourceCheck = verify
        inputs = Array.Empty(Of Excel2007RefEdit)()
    End Sub

    Friend Sub CompleteFineGrayWorkbook(publish As Func(Of Action, String))
        EnsureCurrent()
        fineGrayPublication = publish
    End Sub

    Friend Function PublishFineGrayWorkbook(interruption As Action) As String
        Return fineGrayPublication(
            Sub()
                interruption()
                EnsureCurrent()
            End Sub)
    End Function

    Friend Sub CompleteCompetingRisk(training As CompetingRiskCapture, profiles As CompetingRiskCapture,
                                     report As OutputDocument, plots As IReadOnlyList(Of CumulativeIncidencePlot),
                                     disclosure As String, destination As Func(Of Integer),
                                     output As Excel2007RefEdit, Optional alpha As Double? = Nothing)
        EnsureCurrent()
        If source Is Nothing Then Return
        competingRiskPublication =
            Function()
                Dim kind = destination()
                Dim address = If(kind = 0, output.OutputAddress(), Nothing)
                Dim book = If(kind = 0, output.ExcelWorkBook, Nothing)
                Dim current As Func(Of Boolean) =
                    Function()
                        EnsureCurrent()
                        Return kind = destination() AndAlso (kind <> 0 OrElse
                            (Object.ReferenceEquals(book, output.ExcelWorkBook) AndAlso address = output.OutputAddress()))
                    End Function
                Using lease = WindowsCompetingRiskWorkflow.OpenOutput(training, profiles, kind, address, book, current,
                                                                      AddressOf EnsureCurrent)
                    Return lease.Publish(report, plots, alpha, disclosure)
                End Using
            End Function
    End Sub

    Friend Function PublishCompetingRisk() As String
        EnsureCurrent()
        If competingRiskPublication Is Nothing Then Throw New InvalidOperationException("The worksheet calculation has no completed competing-risk report.")
        Return competingRiskPublication()
    End Function

    Friend Sub EnsureCurrent()
        sourceCheck?.Invoke()
        source?.EnsureCurrent()
    End Sub

    Friend Function CanReplay() As Boolean
        If Not HasReport OrElse (source Is Nothing AndAlso (inputs Is Nothing OrElse inputs.Length > 0)) Then Return False
        Try
            EnsureCurrent()
            Return True
        Catch ex As Exception When TypeOf ex Is DocumentLifecycleException OrElse TypeOf ex Is ArgumentException OrElse
            TypeOf ex Is System.Runtime.InteropServices.COMException OrElse TypeOf ex Is InvalidOperationException
            Dispose()
            Return False
        End Try
    End Function

    Friend Sub Complete(report As OutputDocument, disclosure As String, Optional highlightAlpha As Double? = Nothing,
                        Optional chartRequirements As IReadOnlyList(Of NativeWorksheetDrawing) = Nothing,
                        Optional blankRowsBetweenTables As Integer = 1, Optional box As graphics.BoxPlot = Nothing,
                        Optional agreement As AgreementPlotPayload = Nothing)
        EnsureCurrent()
        document = report
        inputNotice = disclosure
        alpha = highlightAlpha
        drawings = chartRequirements?.ToArray()
        gaps = blankRowsBetweenTables
        Me.box = box
        Me.agreement = agreement
    End Sub

    Friend Sub PublishDrawing(owner As System.Windows.Forms.Form, output As Excel2007RefEdit,
                              destination As Func(Of Integer), checkpoint As Action,
                              sourceWorkbook As InteropExcel.Workbook, title As String, width As Double, height As Double,
                              draw As Action(Of InteropExcel.Worksheet, InteropExcel.Range, String), disclosure As String)
        checkpoint()
        Complete(New OutputDocument(Array.Empty(Of OutputArtifact)()), disclosure,
            chartRequirements:={NativeWorksheetDrawing.AtAnchor(title, width, height, draw)})
        Publish(owner, output, destination, checkpoint, newWorksheetBook:=sourceWorkbook)
    End Sub

    Friend Sub Publish(owner As System.Windows.Forms.Form, output As Excel2007RefEdit, destination As Func(Of Integer),
                       Optional verify As Action = Nothing, Optional overwriteConsent As Func(Of Boolean) = Nothing,
                       Optional previewConsent As Func(Of String, Boolean) = Nothing,
                       Optional newWorksheetBook As InteropExcel.Workbook = Nothing,
                       Optional observeWrite As Action(Of WriteResult) = Nothing, Optional reportNotice As Action(Of String) = Nothing,
                       Optional sourceRanges As IEnumerable(Of InteropExcel.Range) = Nothing)
        If document Is Nothing Then Throw New InvalidOperationException("The worksheet calculation has no completed report.")
        Dim guard = Sub()
                        EnsureCurrent()
                        verify?.Invoke()
                    End Sub
        StatisticalOutputSession.PublishWorksheetReport(owner, document, inputs, output, destination, guard, inputNotice, alpha,
            box:=box, blankRowsBetweenTables:=gaps, drawings:=drawings, overwriteConsent:=overwriteConsent, agreement:=agreement,
            newWorksheetBook:=newWorksheetBook, previewConsent:=previewConsent, observeWrite:=observeWrite,
            reportNotice:=reportNotice, sourceRanges:=sourceRanges)
    End Sub

    Public Sub Dispose() Implements IDisposable.Dispose
        source?.Dispose()
        source = Nothing
        sourceCheck = Nothing
        document = Nothing
        workbookReport = Nothing
        workbookSource = Nothing
        competingRiskPublication = Nothing
        fineGrayPublication = Nothing
        chartSheetPublication = Nothing
        inputs = Nothing
        drawings = Nothing
        box = Nothing
        agreement = Nothing
        inputNotice = Nothing
    End Sub
End Class
