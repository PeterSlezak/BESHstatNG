Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Reflection
Imports System.Reflection.Emit
Imports System.Runtime.ExceptionServices
Imports System.Text
Imports System.Threading
Imports BESHStatNG
Imports BESHStatNG.AppInfrastructure
Imports BESHStatNG.Core
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass><DoNotParallelize>
Public Class OptionalChartDestinationTests
    Private NotInheritable Class OwnerToken
        Friend Sub New(identity As String, Optional book As OwnerToken = Nothing)
            Me.Identity = identity : Me.Book = book
        End Sub
        Friend ReadOnly Identity As String
        Friend ReadOnly Book As OwnerToken
        Friend Available As Boolean = True
    End Class

    Private NotInheritable Class RecordingWriter
        Inherits ExcelDnaResultWriter
        Friend ReadOnly Blocks As New List(Of ResultTableOutputBlock)
        Friend ReadOnly Presentations As New List(Of ResultTablePresentationIntent)
        Friend Overrides Sub EnsureOutputWorksheet()
            Assert.IsNull(AppGlobals.app, "This test must never acquire Excel.")
        End Sub
        Friend Overrides Sub WriteNativeOutputBlock(block As ResultTableOutputBlock, presentation As ResultTablePresentationIntent,
                                                    numberFormat As String, alpha As Double?, autoFit As Boolean,
                                                    Optional bounds As OutputRectangle = Nothing)
            Blocks.Add(block) : Presentations.Add(presentation)
        End Sub
    End Class

    Private NotInheritable Class OwnedChart
        Friend Id As String
        Friend Deleted As Boolean
    End Class

    'These callbacks replace only host metadata/creation. The real form capture,
    'guard, captured destination and GetResultWriter dispatch are executed.
    Private NotInheritable Class ManagedHost
        Friend ReadOnly DataBook As New OwnerToken("selected-data-book")
        Friend ReadOnly FirstBook As New OwnerToken("first-independent-book")
        Friend ReadOnly ExplicitBook As New OwnerToken("explicit-output-book")
        Friend ReadOnly ActiveSentinel As New OwnerToken("unrelated-active-book")
        Friend ReadOnly DataSheet As OwnerToken
        Friend ReadOnly FirstSheet As OwnerToken
        Friend ReadOnly ExplicitSheet As OwnerToken
        Friend ReadOnly Events As New List(Of String)
        Friend ReadOnly Observed As New List(Of Tuple(Of Object, Object))
        Friend ReadOnly Targets As New Dictionary(Of ExcelDnaResultWriter, Tuple(Of Object, Object))
        Friend AddressReads As Integer, Resolutions As Integer, SourceBookReads As Integer
        Friend WriterAcquisitions As Integer, LifecycleDetaches As Integer, InputDetaches As Integer
        Friend CreatedDestinations As Integer
        Friend SourceCaptureCount As Integer, FirstRequired As Boolean
        Friend PoisonOutput As Boolean, MismatchedOutput As Boolean, FailCapture As Boolean, FailCreation As Boolean
        Friend CreatedBook As OwnerToken, CreatedSheet As OwnerToken
        Private ReadOnly form As UibyID

        Friend Sub New(owner As UibyID)
            form = owner
            DataSheet = New OwnerToken("data-sheet", DataBook)
            FirstSheet = New OwnerToken("first-data-sheet", FirstBook)
            ExplicitSheet = New OwnerToken("explicit-output-sheet", ExplicitBook)
            form.RefEditOutput.InputWorksheetName = Function() "Output"
        End Sub

        Friend Function Operations() As OptionalChartCaptureOperations
            Return New OptionalChartCaptureOperations With {
                .CreateLifecycle = Function(outputOnly)
                                       Events.Add(If(outputOnly, "destination lifecycle", "source lifecycle"))
                                       Return New WindowsDocumentLifecycle(Function(notify)
                                                                               Return Sub() LifecycleDetaches += 1
                                                                           End Function)
                                   End Function,
                .CaptureSources = Sub(document, sources, firstSourceRequired)
                                      SourceCaptureCount += 1 : FirstRequired = firstSourceRequired
                                      If FailCapture Then Throw New InvalidOperationException("synthetic capture failure")
                                      sources.Add(document.Watch(Function() Snapshot(DataBook, DataSheet)))
                                      If firstSourceRequired Then
                                          Dim independent = CInt(form.Tag) = CInt(HelpTopic.MannWhitneyTest)
                                          Dim firstOwner = If(independent, FirstBook, DataBook), firstWorksheet = If(independent, FirstSheet, DataSheet)
                                          sources.Add(document.Watch(Function() Snapshot(firstOwner, firstWorksheet)))
                                      End If
                                  End Sub,
                .SourceWorkbook = Function()
                                      SourceBookReads += 1
                                      Return DataBook
                                  End Function,
                .ReadOutputAddress = Function()
                                         AddressReads += 1
                                         If PoisonOutput Then Throw New InvalidOperationException("Disabled output must not be evaluated.")
                                         Return form.RefEditOutput.OutputAddress()
                                     End Function,
                .ResolveOutput = Function(address)
                                     Resolutions += 1
                                     Assert.IsFalse(String.IsNullOrWhiteSpace(address))
                                     Dim area = SpreadsheetRangeAddress.Parse(address)
                                     If area.WorkbookName <> "" AndAlso area.WorkbookName <> "Output.xlsx" Then Throw New ArgumentException("Synthetic selected output workbook mismatch.")
                                     If MismatchedOutput Then Throw New ArgumentException("Synthetic selected output owner mismatch.")
                                     Return Tuple.Create(DirectCast(ExplicitBook, Object), DirectCast(ExplicitSheet, Object))
                                 End Function,
                .ObserveDestination = Function(book, sheet)
                                          Assert.AreNotSame(ActiveSentinel, book, "Later active context must not supply a target.")
                                          Observed.Add(Tuple.Create(book, sheet))
                                          Return Snapshot(DirectCast(book, OwnerToken), TryCast(sheet, OwnerToken))
                                      End Function,
                .AttachInputEvents = Sub(guard) guard.AttachDetach(Sub() InputDetaches += 1),
                .NewWorkbookWriter = Function()
                                         WriterAcquisitions += 1 : Events.Add("create workbook")
                                         If FailCreation Then Throw New InvalidOperationException("synthetic creation failure")
                                         CreatedDestinations += 1
                                         CreatedBook = New OwnerToken("created-workbook")
                                         CreatedSheet = New OwnerToken("created-workbook-sheet", CreatedBook)
                                         Return Writer(CreatedBook, CreatedSheet, Nothing)
                                     End Function,
                .NewWorksheetWriter = Function(book)
                                          Assert.AreSame(DataBook, book, "New worksheet must follow the RefEdit2 selected data book, including independent samples.")
                                          WriterAcquisitions += 1 : Events.Add("create worksheet")
                                          If FailCreation Then Throw New InvalidOperationException("synthetic creation failure")
                                          CreatedDestinations += 1
                                          CreatedBook = DataBook : CreatedSheet = New OwnerToken("created-data-sheet", DataBook)
                                          Return Writer(DataBook, CreatedSheet, Nothing)
                                      End Function,
                .RangeWriter = Function(book, sheet, address)
                                   Assert.AreSame(ExplicitBook, book) : Assert.AreSame(ExplicitSheet, sheet)
                                   Assert.AreNotSame(DataBook, book, "A separately selected output book is supported.")
                                   WriterAcquisitions += 1 : Events.Add("bind explicit range")
                                   Return Writer(ExplicitBook, ExplicitSheet, address)
                               End Function,
                .WriterTarget = Function(writer) Targets(writer)}
        End Function

        Private Shared Function Snapshot(book As OwnerToken, sheet As OwnerToken) As DocumentLifecycleSnapshot
            Assert.IsNotNull(book)
            If sheet IsNot Nothing Then Assert.AreSame(book, sheet.Book)
            Return New DocumentLifecycleSnapshot(book.Identity, If(sheet Is Nothing, Nothing, sheet.Identity),
                If(sheet Is Nothing, Nothing, sheet.Identity), available:=book.Available AndAlso (sheet Is Nothing OrElse sheet.Available))
        End Function

        Private Function Writer(book As OwnerToken, sheet As OwnerToken, address As String) As ExcelDnaResultWriter
            Dim result As New RecordingWriter
            If address IsNot Nothing Then
                Dim area = SpreadsheetRangeAddress.Parse(address)
                result.setRowPointer(area.StartRow) : result.setColumnPointer(area.StartColumn)
            End If
            Targets.Add(result, Tuple.Create(DirectCast(book, Object), DirectCast(sheet, Object)))
            Return result
        End Function
    End Class

    Private Shared Sub OnSta(body As Action)
        Dim failure As Exception = Nothing
        Dim worker As New Thread(Sub()
                                     Try
                                         Assert.IsNull(AppGlobals.app)
                                         body()
                                     Catch ex As Exception
                                         failure = ex
                                     End Try
                                 End Sub)
        worker.IsBackground = True : worker.SetApartmentState(ApartmentState.STA) : worker.Start()
        Assert.IsTrue(worker.Join(60000), "Small managed destination fixture exceeded its work bound.")
        If failure IsNot Nothing Then ExceptionDispatchInfo.Capture(failure).Throw()
    End Sub

    Private Shared Sub SetDestination(form As UibyID, kind As Integer)
        form.optWorkbook.Checked = kind = 2 : form.optWorksheet.Checked = kind = 1 : form.optOutputRange.Checked = kind = 0
        form.RefEditOutput.Enabled = kind = 0
    End Sub

    Private Shared Function Topic(route As String) As Integer
        Select Case route
            Case "ks" : Return CInt(HelpTopic.NormalityTests)
            Case "mann-whitney" : Return CInt(HelpTopic.MannWhitneyTest)
            Case "cochran" : Return CInt(HelpTopic.HomogeneityOfVariance)
            Case "grubbs" : Return CInt(HelpTopic.UnivariateOutliers)
            Case Else : Throw New ArgumentException(NameOf(route))
        End Select
    End Function

    Private Shared Sub Configure(form As UibyID, route As String, kind As Integer)
        SetDestination(form, kind)
        form.optByColumn.Checked = True : form.optByID.Checked = False
        form.RefEdit1.txtAddress.Text = "'Sheet7'!A:A" : form.RefEdit2.txtAddress.Text = "'Sheet7'!B:B"
        form.RefEditOutput.txtAddress.Text = If(kind = 0, "J2", If(kind = 1, "J:J", "invalid disabled destination"))
        form.ckKolmogorovSmirnov.Checked = route = "ks" : form.cmbKsNullMode.SelectedIndex = 1
        form.txtKsMean.Text = "0" : form.txtKsStandardDeviation.Text = "1"
        form.ckCochranC.Checked = route = "cochran"
        form.optGrubbs.Checked = route = "grubbs"
        If route = "ks" Then
            form.ckDescriptiveStatistics_Normality.Checked = False : form.ckBoxPlot_Normality.Checked = False
        Else
            form.ckDescriptiveStatistics.Checked = False : form.ckBoxPlot.Checked = False
        End If
    End Sub

    Private Shared Function InvokePrivate(form As UibyID, name As String, ParamArray arguments As Object()) As Object
        Try
            Return GetType(UibyID).GetMethod(name, BindingFlags.Instance Or BindingFlags.NonPublic).Invoke(form, arguments)
        Catch ex As TargetInvocationException When ex.InnerException IsNot Nothing
            ExceptionDispatchInfo.Capture(ex.InnerException).Throw() : Throw
        End Try
    End Function

    Private Shared Function AcquireCapturedDestination(form As UibyID, guard As OptionalChartInputGuard) As ExcelDnaResultWriter
        Try
            guard.EnsureCurrent()
            Dim flags = BindingFlags.Instance Or BindingFlags.NonPublic
            Dim host = DirectCast(GetType(UibyID).GetField("optionalChartOperations", flags).GetValue(form), OptionalChartCaptureOperations)
            Dim target = form.CapturedOptionalDestination
            Dim writer = target.AcquireWriter(host.NewWorkbookWriter, host.NewWorksheetWriter, host.RangeWriter)
            guard.EnsureCurrent()
            Return writer
        Catch
            form.EndOptionalChartRun()
            Throw
        End Try
    End Function

    Private Shared Function AcquireAndBind(form As UibyID, guard As OptionalChartInputGuard) As RecordingWriter
        guard.FreezeInput()
        Dim writer = DirectCast(AcquireCapturedDestination(form, guard), RecordingWriter)
        InvokePrivate(form, "BindOptionalOutput", guard, writer)
        Return writer
    End Function

    <DataTestMethod>
    <DataRow("ks", 0)><DataRow("ks", 1)><DataRow("ks", 2)>
    <DataRow("mann-whitney", 0)><DataRow("mann-whitney", 1)><DataRow("mann-whitney", 2)>
    <DataRow("cochran", 0)><DataRow("cochran", 1)><DataRow("cochran", 2)>
    <DataRow("grubbs", 0)><DataRow("grubbs", 1)><DataRow("grubbs", 2)>
    Public Sub ActiveShippingRoutesCaptureAndDispatchEveryDestination(route As String, kind As Integer)
        OnSta(Sub()
                  Using form As New UibyID(Topic(route))
                      Configure(form, route, kind)
                      Dim host As New ManagedHost(form) With {.PoisonOutput = kind <> 0}
                      form.OptionalChartOperationsFactory = AddressOf host.Operations
                      Assert.IsNull(form.OptionalChartLifecycle, "The old lifecycle bypass cannot prove this correction.")
                      Dim guard = form.BeginOptionalChartRun()
                      Try
                          Dim target = form.CapturedOptionalDestination
                          Assert.IsNotNull(guard) : Assert.AreEqual(kind, target.Kind)
                          Assert.AreEqual(route = "mann-whitney", host.FirstRequired)
                          Assert.AreEqual(If(kind = 0, 1, 0), host.AddressReads)
                          Assert.AreEqual(If(kind = 0, 1, 0), host.Resolutions)
                          If kind = 2 Then
                              Assert.IsNull(target.Workbook) : Assert.IsNull(target.Worksheet)
                              Assert.AreEqual(0, host.Observed.Count) : Assert.AreEqual(0, host.SourceBookReads)
                          ElseIf kind = 1 Then
                              Assert.AreSame(host.DataBook, target.Workbook) : Assert.IsNull(target.Worksheet)
                              Assert.IsTrue(host.Observed.Any(Function(pair) Object.ReferenceEquals(pair.Item1, host.DataBook) AndAlso pair.Item2 Is Nothing))
                          Else
                              Assert.AreSame(host.ExplicitBook, target.Workbook) : Assert.AreSame(host.ExplicitSheet, target.Worksheet)
                          End If
                          Assert.AreEqual(0, host.WriterAcquisitions, "Capture must not acquire an output writer.")
                          Assert.AreEqual(0, host.CreatedDestinations, "Capture must not create output objects.")
                          Dim writer = AcquireAndBind(form, guard), bound = host.Targets(writer)
                          Assert.AreEqual(1, host.WriterAcquisitions)
                          Assert.AreEqual(If(kind = 0, 0, 1), host.CreatedDestinations)
                          Assert.AreSame(If(kind = 2, host.CreatedBook, If(kind = 1, host.DataBook, host.ExplicitBook)), bound.Item1)
                          Assert.AreEqual(If(kind = 0, 2, 1), writer.RowID) : Assert.AreEqual(If(kind = 0, 10, 1), writer.ColID)
                          Assert.IsTrue(host.Observed.Any(Function(pair) Object.ReferenceEquals(pair.Item1, bound.Item1) AndAlso Object.ReferenceEquals(pair.Item2, bound.Item2)), "Actual created target must be watched after binding.")
                          guard.EnsureCurrent()
                      Finally
                          form.EndOptionalChartRun()
                      End Try
                      Assert.IsNull(form.CapturedOptionalDestination)
                      Assert.AreEqual(2, host.LifecycleDetaches) : Assert.AreEqual(1, host.InputDetaches)
                  End Using
              End Sub)
    End Sub

    <DataTestMethod>
    <DataRow(1, "")><DataRow(2, "")><DataRow(1, "J2")><DataRow(2, "J2")>
    <DataRow(1, "invalid reference")><DataRow(2, "invalid reference")>
    <DataRow(1, "J:J")><DataRow(2, "J:J")>
    <DataRow(1, "'[Closed.xlsx]Output'!J2")><DataRow(2, "'[Closed.xlsx]Output'!J2")>
    Public Sub DisabledDestinationDataIsNeverEvaluated(kind As Integer, unusedText As String)
        OnSta(Sub()
                  Using form As New UibyID(HelpTopic.NormalityTests)
                      Configure(form, "ks", kind) : form.RefEditOutput.txtAddress.Text = unusedText
                      Dim host As New ManagedHost(form) With {.PoisonOutput = True}
                      host.ExplicitBook.Available = False
                      form.OptionalChartOperationsFactory = AddressOf host.Operations
                      Dim guard = form.BeginOptionalChartRun()
                      Try
                          form.RefEditOutput.txtAddress.Text = "'[Different closed owner]Other'!A:A"
                          form.RefEditOutput.ExcelConnector = Nothing
                          guard.EnsureCurrent()
                          AcquireAndBind(form, guard)
                          Assert.AreEqual(0, host.AddressReads) : Assert.AreEqual(0, host.Resolutions)
                          Assert.AreEqual(1, host.WriterAcquisitions) : Assert.AreEqual(1, host.CreatedDestinations)
                      Finally
                          form.EndOptionalChartRun()
                      End Try
                  End Using
              End Sub)
    End Sub

    <DataTestMethod><DataRow("ks", "")><DataRow("ks", "invalid reference")><DataRow("ks", "J:J")>
    <DataRow("ks", "J1:J1048576")><DataRow("ks", "J2,K3")><DataRow("ks", "J0")>
    <DataRow("mann-whitney", "J:J")><DataRow("cochran", "J:J")><DataRow("grubbs", "J:J")>
    Public Sub ActiveExplicitDestinationUsesStrictActualRefEditValidation(route As String, address As String)
        OnSta(Sub()
                  Using form As New UibyID(Topic(route))
                      Configure(form, route, 0) : form.RefEditOutput.txtAddress.Text = address
                      Dim host As New ManagedHost(form)
                      form.OptionalChartOperationsFactory = AddressOf host.Operations
                      Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() form.BeginOptionalChartRun())
                      Assert.AreEqual(1, host.AddressReads) : Assert.AreEqual(0, host.Resolutions) : Assert.AreEqual(0, host.WriterAcquisitions)
                      Assert.AreEqual(0, host.CreatedDestinations)
                      Assert.IsNull(form.CapturedOptionalDestination)
                      Assert.AreEqual(2, host.LifecycleDetaches)
                  End Using
              End Sub)
    End Sub

    <DataTestMethod><DataRow("J2")><DataRow("$J$2:$K$4")>
    Public Sub ActiveExplicitAnchorResolvesOnceAndRetainsConcreteCoordinates(address As String)
        OnSta(Sub()
                  Using form As New UibyID(HelpTopic.NormalityTests)
                      Configure(form, "ks", 0) : form.RefEditOutput.txtAddress.Text = address
                      Dim host As New ManagedHost(form)
                      form.OptionalChartOperationsFactory = AddressOf host.Operations
                      Dim guard = form.BeginOptionalChartRun()
                      Try
                          Dim writer = AcquireAndBind(form, guard)
                          Assert.AreEqual(1, host.AddressReads) : Assert.AreEqual(1, host.Resolutions)
                          Assert.AreEqual(2, writer.RowID) : Assert.AreEqual(10, writer.ColID)
                      Finally
                          form.EndOptionalChartRun()
                      End Try
                  End Using
              End Sub)
    End Sub

    <DataTestMethod><DataRow("source closed")><DataRow("output closed")><DataRow("output mismatch")>
    Public Sub ClosedOrMismatchedCapturedOwnersPreventCreation(reason As String)
        OnSta(Sub()
                  Using form As New UibyID(HelpTopic.NormalityTests)
                      Configure(form, "ks", If(reason = "source closed", 1, 0))
                      Dim host As New ManagedHost(form)
                      If reason = "source closed" Then host.DataBook.Available = False
                      If reason = "output closed" Then host.ExplicitBook.Available = False
                      If reason = "output mismatch" Then host.MismatchedOutput = True
                      form.OptionalChartOperationsFactory = AddressOf host.Operations
                      If reason = "output mismatch" Then
                          Assert.ThrowsException(Of ArgumentException)(Sub() form.BeginOptionalChartRun())
                      Else
                          Assert.ThrowsException(Of DocumentLifecycleException)(Sub() form.BeginOptionalChartRun())
                      End If
                      Assert.AreEqual(0, host.WriterAcquisitions) : Assert.AreEqual(0, host.CreatedDestinations)
                      Assert.IsNull(form.CapturedOptionalDestination)
                      Assert.AreEqual(2, host.LifecycleDetaches)
                  End Using
              End Sub)
    End Sub

    <DataTestMethod><DataRow("mode")><DataRow("data address")><DataRow("data generation")>
    <DataRow("first source")><DataRow("output address")><DataRow("output generation")><DataRow("disposed")>
    Public Sub ActiveContextChangesInvalidateBeforeWriterCreation(change As String)
        OnSta(Sub()
                  Using form As New UibyID(If(change = "first source", CInt(HelpTopic.MannWhitneyTest), CInt(HelpTopic.NormalityTests)))
                      Configure(form, If(change = "first source", "mann-whitney", "ks"), 0)
                      Dim host As New ManagedHost(form)
                      form.OptionalChartOperationsFactory = AddressOf host.Operations
                      Dim guard = form.BeginOptionalChartRun()
                      Try
                          Select Case change
                              Case "mode" : SetDestination(form, 2)
                              Case "data address" : form.RefEdit2.txtAddress.Text = "'Sheet7'!C:C"
                              Case "data generation" : form.RefEdit2.ExcelConnector = Nothing
                              Case "first source" : form.RefEdit1.ExcelConnector = Nothing
                              Case "output address" : form.RefEditOutput.txtAddress.Text = "K3"
                              Case "output generation" : form.RefEditOutput.ExcelConnector = Nothing
                              Case "disposed" : form.Dispose()
                          End Select
                          Assert.ThrowsException(Of DocumentLifecycleException)(Sub() guard.EnsureCurrent())
                          Assert.AreEqual(0, host.WriterAcquisitions) : Assert.AreEqual(0, host.CreatedDestinations)
                      Finally
                          form.EndOptionalChartRun()
                      End Try
                  End Using
              End Sub)
    End Sub

    <TestMethod>
    Public Sub NormalityCaptureUsesOnlyDedicatedAndActiveSettings()
        OnSta(Sub()
                  Using form As New UibyID("Normality", HelpTopic.NormalityTests)
                      Configure(form, "ks", 0)
                      Dim host As New ManagedHost(form)
                      form.OptionalChartOperationsFactory = AddressOf host.Operations
                      Dim guard = form.BeginOptionalChartRun()
                      Try
                          form.ckDescriptiveStatistics.Checked = Not form.ckDescriptiveStatistics.Checked
                          form.ckBoxPlot.Checked = Not form.ckBoxPlot.Checked
                          form.cmbKsReplicates.SelectedIndex = 0
                          guard.EnsureCurrent()
                          form.ckBoxPlot_Normality.Checked = True
                          Assert.ThrowsException(Of DocumentLifecycleException)(Sub() guard.EnsureCurrent())
                          Assert.AreEqual(0, host.WriterAcquisitions)
                      Finally
                          form.EndOptionalChartRun()
                      End Try
                  End Using
              End Sub)
    End Sub


    <TestMethod>
    Public Sub CaptureAndCreationFailuresClearStateBeforeCrossModeRetry()
        OnSta(Sub()
                  Using form As New UibyID(HelpTopic.NormalityTests)
                      Configure(form, "ks", 0)
                      Dim failed As New ManagedHost(form) With {.FailCapture = True}
                      form.OptionalChartOperationsFactory = AddressOf failed.Operations
                      Assert.ThrowsException(Of InvalidOperationException)(Sub() form.BeginOptionalChartRun())
                      Assert.IsNull(form.CapturedOptionalDestination) : Assert.AreEqual(2, failed.LifecycleDetaches)
                      SetDestination(form, 1)
                      Dim creation As New ManagedHost(form) With {.FailCreation = True, .PoisonOutput = True}
                      form.OptionalChartOperationsFactory = AddressOf creation.Operations
                      Dim guard = form.BeginOptionalChartRun()
                      Assert.ThrowsException(Of InvalidOperationException)(Sub() AcquireAndBind(form, guard))
                      Assert.IsNull(form.CapturedOptionalDestination, "Creation failure must clear captured target immediately.")
                      Assert.ThrowsException(Of DocumentLifecycleException)(Sub() guard.EnsureCurrent())
                      Assert.AreEqual(0, creation.CreatedDestinations)
                      form.EndOptionalChartRun()
                      Assert.IsNull(form.CapturedOptionalDestination)
                      SetDestination(form, 2)
                      Dim retry As New ManagedHost(form) With {.PoisonOutput = True}
                      form.OptionalChartOperationsFactory = AddressOf retry.Operations
                      guard = form.BeginOptionalChartRun()
                      Try
                          AcquireAndBind(form, guard)
                          Assert.AreEqual(1, retry.WriterAcquisitions) : Assert.AreEqual(1, retry.CreatedDestinations)
                          Assert.AreEqual(0, retry.AddressReads)
                          Assert.AreEqual(2, form.CapturedOptionalDestination.Kind)
                      Finally
                          form.EndOptionalChartRun()
                      End Try
                      Assert.AreEqual(2, retry.LifecycleDetaches)
                  End Using
              End Sub)
    End Sub

    <TestMethod>
    Public Sub CapturedNewWorksheetWorkbookClosureAfterInputFreezePreventsCreationAndClearsTarget()
        OnSta(Sub()
                  Using form As New UibyID(HelpTopic.NormalityTests)
                      Configure(form, "ks", 1)
                      Dim host As New ManagedHost(form) With {.PoisonOutput = True}
                      form.OptionalChartOperationsFactory = AddressOf host.Operations
                      Dim guard = form.BeginOptionalChartRun()
                      Try
                          guard.FreezeInput()
                          host.DataBook.Available = False
                          Assert.ThrowsException(Of DocumentLifecycleException)(Sub() AcquireCapturedDestination(form, guard))
                          Assert.AreEqual(0, host.WriterAcquisitions) : Assert.AreEqual(0, host.CreatedDestinations)
                          Assert.AreEqual(0, host.Targets.Count)
                          Assert.IsNull(form.CapturedOptionalDestination, "A retired captured destination must not survive for a retry.")
                          Assert.ThrowsException(Of DocumentLifecycleException)(Sub() guard.EnsureCurrent())
                      Finally
                          form.EndOptionalChartRun()
                      End Try
                      Assert.AreEqual(2, host.LifecycleDetaches) : Assert.AreEqual(1, host.InputDetaches)
                  End Using
              End Sub)
    End Sub

    <DataTestMethod><DataRow(0)><DataRow(1)><DataRow(2)>
    Public Sub NormalityWithoutKsDoesNotActivateOptionalCapture(kind As Integer)
        OnSta(Sub()
                  Using form As New UibyID(HelpTopic.NormalityTests)
                      Configure(form, "ks", kind) : form.ckKolmogorovSmirnov.Checked = False
                      Dim captures = 0
                      form.OptionalChartOperationsFactory = Function()
                                                                captures += 1
                                                                Throw New InvalidOperationException("Inactive optional route must not capture.")
                                                            End Function
                      Assert.IsNull(form.BeginOptionalChartRun()) : Assert.IsNull(form.CapturedOptionalDestination)
                      Assert.AreEqual(0, captures)
                  End Using
              End Sub)
    End Sub

    Private Shared Function Populate(form As UibyID, wide As Boolean, bounded As Boolean, Optional oneColumn As Boolean = False) As Double()()
        Dim samples As Double()() = {New Double() {7, 1, 5, 2, 4, 3, 8, 6}, New Double() {17, 11, 15, 12, 14, 13, 18, 16}}
        Dim reader As New MannWhitneyChartAdapterTests.BoundedReader
        If oneColumn Then
            reader.Put(1, 7, "result")
            For row = 0 To 7 : reader.Put(row + 2, 7, samples(0)(row)) : Next
            form.RefEdit2.txtAddress.Text = "'Sheet7'!" & If(bounded, "$G$1:$G$9", "$G:$G")
        ElseIf wide Then
            For group = 0 To 1
                reader.Put(1, group + 1, If(group = 0, "result", "other"))
                For row = 0 To 7 : reader.Put(row + 2, group + 1, samples(group)(row)) : Next
            Next
            form.RefEdit2.txtAddress.Text = "'Sheet7'!" & If(bounded, "A1:B9", "A:B")
        Else
            reader.Put(1, 1, "Group") : reader.Put(1, 2, "Value")
            For group = 0 To 1
                For row = 0 To 7
                    reader.Put(group * 8 + row + 2, 1, If(group = 0, "result", "other"))
                    reader.Put(group * 8 + row + 2, 2, samples(group)(row))
                Next
            Next
            form.RefEdit2.txtAddress.Text = "'Sheet7'!" & If(bounded, "B1:B17", "B:B")
        End If
        form.optByColumn.Checked = wide : form.optByID.Checked = Not wide
        form.RefEdit1.txtAddress.Text = "'Sheet7'!" & If(bounded, "A1:A17", "A:A")
        form.GroupedRangeReader = reader
        Return If(oneColumn, New Double()() {samples(0)}, samples)
    End Function

    Private Shared Function Fingerprint(prepared As WindowsPreparedAssumptionReport, charts As KolmogorovSmirnovPreparedCharts) As String
        Dim text As New StringBuilder
        For Each table In prepared.Tables
            Dim values = table.ToOutputModel().Values
            text.Append(values.GetLength(0)).Append(",").Append(values.GetLength(1)).Append(";")
            For Each value In values
                text.Append(If(value Is Nothing, "null", value.GetType().FullName)).Append(":")
                If TypeOf value Is Double Then
                    text.Append(BitConverter.DoubleToInt64Bits(CDbl(value)))
                Else
                    text.Append(Convert.ToString(value, CultureInfo.InvariantCulture))
                End If
                text.Append("|")
            Next
        Next
        For Each spec In charts.Specs
            text.Append(spec.GroupId).Append(spec.GroupLabel).Append(spec.NullMode).Append(spec.CalibrationLabel).Append(spec.Title)
            text.Append(BitConverter.DoubleToInt64Bits(spec.Statistic.D))
            If spec.PValue.HasValue Then text.Append(BitConverter.DoubleToInt64Bits(spec.PValue.Value))
            For Each series In spec.Series
                text.Append(series.Name).Append(series.Kind).Append(series.Color).Append(series.Dashed)
                For Each value In series.Payload.XValues.Concat(series.Payload.YValues) : text.Append(BitConverter.DoubleToInt64Bits(value)).Append(",") : Next
            Next
        Next
        Return text.ToString()
    End Function

    Private Shared Function ExecuteKs(form As UibyID, prepared As WindowsPreparedAssumptionReport, guard As OptionalChartInputGuard,
                                      withBox As Boolean) As RecordingWriter
        Dim writer As RecordingWriter = Nothing
        Dim events As New List(Of String), owned As New List(Of OwnedChart), preexisting As New OwnedChart
        Dim destination = form.SelectedOptionalDestination()
        KolmogorovSmirnovChartOutput.Execute(guard, Function() prepared,
            Function()
                writer = DirectCast(AcquireCapturedDestination(form, guard), RecordingWriter)
                events.Add($"acquire|{destination}|{writer.RowID}|{writer.ColID}")
                Return writer
            End Function,
            Sub(active, target) InvokePrivate(form, "BindOptionalOutput", active, target),
            Function(target, rows, columns)
                Assert.AreSame(writer, target)
                events.Add($"consent|True|{rows}|{columns}")
                Return True
            End Function,
            Function(target, spec, index)
                Assert.AreSame(writer, target)
                Assert.AreEqual(0, writer.Blocks.Count)
                Dim item As New OwnedChart With {.Id = spec.GroupId}
                owned.Add(item) : events.Add($"create|{item.Id}|{target.RowID}|{target.ColID}") : Return item
            End Function,
            Function(target, result)
                Assert.IsTrue(withBox)
                Assert.AreSame(prepared, result)
                Assert.IsTrue(writer.Blocks.Count > 0)
                events.Add("box|700") : Return 700.0R
            End Function,
            Function(target) 500.0R,
            Function(target, item, top)
                Assert.IsTrue(owned.Contains(item)) : Assert.IsTrue(writer.Blocks.Count > 0)
                Assert.AreEqual(If(withBox, 724.0R, 524.0R) + events.Where(Function(value) value.StartsWith("move|", StringComparison.Ordinal)).Count() * 124.0R, top)
                events.Add($"move|{item.Id}|{top}") : Return top + 100.0R
            End Function,
            Sub(item) item.Deleted = True,
            Sub(ex) Assert.Fail(ex.ToString()))
        Assert.IsFalse(preexisting.Deleted)
        Assert.IsTrue(owned.All(Function(item) Not item.Deleted))
        Assert.AreEqual(prepared.Computation.KolmogorovSmirnov.Count, owned.Count)
        Assert.AreEqual(owned.Count, events.Where(Function(value) value.StartsWith("move|", StringComparison.Ordinal)).Count())
        Assert.AreEqual(If(withBox, 1, 0), events.Where(Function(value) value.StartsWith("box|", StringComparison.Ordinal)).Count())
        Console.WriteLine("NORMALITY_KS_NATIVE_ORDER=" & String.Join(";", events) & ";tables=" &
                          String.Join(",", writer.Blocks.Select(Function(b) $"{b.Model.Values(0, 0)}|{b.StartRow}|{b.StartColumn}")))
        Return writer
    End Function

    <DataTestMethod><DataRow(True)><DataRow(False)>
    Public Sub FixedKsWholeAndBoundedLayoutsKeepStatisticsSourcesAndOwnedChartsForAllDestinations(wide As Boolean)
        OnSta(Sub()
                  Dim expected As String = Nothing
                  For Each bounded In {False, True}
                      For kind = 0 To 2
                          Using form As New UibyID(HelpTopic.NormalityTests)
                              Configure(form, "ks", kind)
                              Dim samples = Populate(form, wide, bounded)
                              Dim host As New ManagedHost(form) With {.PoisonOutput = kind <> 0}
                              form.OptionalChartOperationsFactory = AddressOf host.Operations
                              Dim guard = form.BeginOptionalChartRun()
                              Try
                                  Dim message = "", data = form.getDataMultipleGroups(message)
                                  Assert.AreEqual("", message)
                                  For group = 0 To 1 : CollectionAssert.AreEqual(samples(group), data.X(group)) : Next
                                  Dim prepared = form.PrepareNormalityKolmogorovSmirnovNormality(data)
                                  Dim charts = KolmogorovSmirnovChartPreparation.Prepare(prepared.Computation.KolmogorovSmirnov)
                                  Dim actual = Fingerprint(prepared, charts)
                                  If expected Is Nothing Then expected = actual Else Assert.AreEqual(expected, actual)
                                  For group = 0 To 1
                                      Dim admitted = prepared.Computation.KolmogorovSmirnov(group)
                                      CollectionAssert.AreEqual(samples(group), admitted.Statistic.OriginalValues)
                                      CollectionAssert.AreEqual(Enumerable.Range(If(wide, 2, group * 8 + 2), 8).ToArray(), admitted.Sources.Select(Function(source) source.WorksheetRow).ToArray())
                                      For Each source In admitted.Sources
                                          'The existing generic legacy sidecar explicitly leaves physical
                                          'column unknown; retain it and verify its original selected area.
                                          Assert.AreEqual(0, source.WorksheetColumn)
                                          Dim areas = WindowsInputRanges.Columns(source.Address)
                                          Assert.AreEqual(If(wide, group + 1, 2), areas(source.SelectedColumn - 1).StartColumn)
                                      Next
                                  Next
                                  ExecuteKs(form, prepared, guard, False)
                                  Assert.AreEqual(1, host.WriterAcquisitions)
                                  Assert.AreEqual(If(kind = 0, 1, 0), host.AddressReads)
                              Finally
                                  form.EndOptionalChartRun()
                              End Try
                          End Using
                      Next
                  Next
              End Sub)
    End Sub

    <DataTestMethod><DataRow(1, 1999)><DataRow(2, 9999)>
    Public Sub OwnerOptionPatternReachesNewDestinationWithFittedMonteCarloAndBothSupplements(kind As Integer, replicates As Integer)
        OnSta(Sub()
                  Using form As New UibyID(HelpTopic.NormalityTests)
                      Configure(form, "ks", kind)
                      Dim samples = Populate(form, True, False, oneColumn:=True)
                      form.RefEditOutput.txtAddress.Text = "" 'The owner's exact disabled/blank output pattern.
                      form.cmbKsNullMode.SelectedIndex = 0 : form.cmbKsReplicates.SelectedIndex = If(replicates = 1999, 0, 1)
                      form.ckDescriptiveStatistics_Normality.Checked = True : form.ckBoxPlot_Normality.Checked = True
                      Dim host As New ManagedHost(form) With {.PoisonOutput = True}
                      form.OptionalChartOperationsFactory = AddressOf host.Operations
                      Dim guard = form.BeginOptionalChartRun()
                      Try
                          Dim message = "", data = form.getDataMultipleGroups(message)
                          Assert.AreEqual("", message) : CollectionAssert.AreEqual(samples(0), data.X(0))
                          Dim options = form.ReadKsOptions()
                          Assert.AreEqual(replicates, options.Replicates)
                          Dim prepared = form.PrepareNormalityKolmogorovSmirnovNormality(data)
                          Assert.IsTrue(prepared.Computation.Success) : Assert.IsNotNull(prepared.Box)
                          'One normality table, one independent KS group table,
                          'descriptive statistics, then the Windows box summary.
                          Assert.AreEqual(4, prepared.Tables.Count)
                          CollectionAssert.AreEqual(New String() {"Normality Tests", "Kolmogorov-Smirnov / result [group-1]", "Descriptive Statistics", "Groups"},
                              prepared.Tables.Select(Function(table) CStr(table.ToOutputModel().Values(0, 0))).ToArray())
                          CollectionAssert.AreEqual(samples(0), prepared.Computation.KolmogorovSmirnov(0).Statistic.OriginalValues)
                          Dim writer = ExecuteKs(form, prepared, guard, True)
                          Assert.AreEqual(5, prepared.Tables.Count)
                          Assert.AreEqual("KS group", prepared.Tables(4).ToOutputModel().Values(0, 0))
                          Assert.IsTrue(writer.Blocks.Count >= 5)
                          Assert.AreEqual(0, host.AddressReads) : Assert.AreEqual(0, host.Resolutions)
                          Assert.AreEqual(1, host.WriterAcquisitions) : Assert.AreEqual(1, host.CreatedDestinations)
                      Finally
                          form.EndOptionalChartRun()
                      End Try
                  End Using
              End Sub)
    End Sub

    <DataTestMethod><DataRow("declined")><DataRow("cancelled")><DataRow("write fault")>
    Public Sub DestinationBindingPreservesConsentCancellationAndOwnedFailureRules(mode As String)
        OnSta(Sub()
                  Using form As New UibyID(HelpTopic.MannWhitneyTest)
                      Configure(form, "mann-whitney", 2)
                      Dim host As New ManagedHost(form) With {.PoisonOutput = True}
                      form.OptionalChartOperationsFactory = AddressOf host.Operations
                      Dim guard = form.BeginOptionalChartRun(), created = 0, wrote = False, owned As New OwnedChart, preexisting As New OwnedChart
                      Try
                          AcquireAndBind(form, guard)
                          If mode = "cancelled" Then form.EndOptionalChartRun()
                          Dim work As Action = Sub()
                                                   form.ExecuteMannWhitneyChartFirst(guard, Function() mode <> "declined",
                                                       Function()
                                                           created += 1 : Return owned
                                                       End Function,
                                                       Sub()
                                                           If mode = "write fault" Then Throw New InvalidOperationException("synthetic write failure")
                                                           wrote = True
                                                       End Sub,
                                                       Nothing, Function() 500.0R,
                                                       Sub(item, top) Assert.AreSame(owned, item),
                                                       Sub(item) item.Deleted = True, Sub(ex) Assert.Fail("A write fault must not become chart-only success."))
                                               End Sub
                          If mode = "cancelled" Then
                              Assert.ThrowsException(Of DocumentLifecycleException)(work)
                          ElseIf mode = "write fault" Then
                              Assert.ThrowsException(Of InvalidOperationException)(work)
                          Else
                              work()
                          End If
                          Assert.IsFalse(wrote) : Assert.IsFalse(preexisting.Deleted)
                          Assert.AreEqual(If(mode = "write fault", 1, 0), created)
                          Assert.AreEqual(mode = "write fault", owned.Deleted)
                      Finally
                          form.EndOptionalChartRun()
                      End Try
                  End Using
              End Sub)
    End Sub

    Private Shared Function CalledMethods(method As MethodBase) As List(Of MethodBase)
        Dim result As New List(Of MethodBase), body = method.GetMethodBody()
        If body Is Nothing Then Return result
        Dim bytes = body.GetILAsByteArray(), position = 0
        Dim instructions = GetType(OpCodes).GetFields(BindingFlags.Public Or BindingFlags.Static).
            Where(Function(field) field.FieldType Is GetType(OpCode)).
            Select(Function(field) DirectCast(field.GetValue(Nothing), OpCode)).
            ToDictionary(Function(value) CInt(value.Value) And &HFFFF)
        While position < bytes.Length
            Dim key As Integer = bytes(position) : position += 1
            If key = &HFE Then
                key = &HFE00 Or CInt(bytes(position)) : position += 1
            End If
            Dim instruction = instructions(key), size As Integer
            Select Case instruction.OperandType
                Case OperandType.InlineNone : size = 0
                Case OperandType.ShortInlineBrTarget, OperandType.ShortInlineI, OperandType.ShortInlineVar : size = 1
                Case OperandType.InlineVar : size = 2
                Case OperandType.InlineI8, OperandType.InlineR : size = 8
                Case OperandType.InlineSwitch : size = 4 + 4 * BitConverter.ToInt32(bytes, position)
                Case Else : size = 4
            End Select
            If instruction.OperandType = OperandType.InlineMethod Then result.Add(method.Module.ResolveMethod(BitConverter.ToInt32(bytes, position)))
            position += size
        End While
        Return result
    End Function

    Private Shared Function ReachableShippingCalls(start As MethodBase) As List(Of MethodBase)
        Dim found As New List(Of MethodBase), pending As New Queue(Of MethodBase), visited As New HashSet(Of MethodBase)
        pending.Enqueue(start)
        While pending.Count > 0
            Dim current = pending.Dequeue()
            If Not visited.Add(current) Then Continue While
            Assert.IsTrue(visited.Count <= 256, "The small native callback binding unexpectedly expanded its local call graph.")
            For Each target In CalledMethods(current)
                found.Add(target)
                If target.DeclaringType IsNot Nothing AndAlso target.DeclaringType.Assembly Is GetType(UibyID).Assembly Then pending.Enqueue(target)
            Next
        End While
        Return found
    End Function

    <TestMethod>
    Public Sub ActualNativeCallbackConstructionPinsSourceAndReusesValidatedExplicitAddress()
        OnSta(Sub()
                  Using form As New UibyID(HelpTopic.NormalityTests)
                      Configure(form, "ks", 1)
                      'The real native callback factory only constructs delegates. No
                      'callback is invoked here and AppGlobals.app remains Nothing.
                      Dim native = DirectCast(InvokePrivate(form, "CreateNativeOptionalChartOperations"), OptionalChartCaptureOperations)
                      Assert.IsNull(AppGlobals.app)
                      Dim sourceCalls = ReachableShippingCalls(native.SourceWorkbook.Method)
                      Assert.IsFalse(sourceCalls.Any(Function(member) member.Name = "get_ActiveWorkbook"), "The real new-sheet source callback must never substitute later ActiveWorkbook.")
                      Assert.IsFalse(sourceCalls.Any(Function(member) member.Name = "OutputAddress" OrElse member.Name = "ResolveOutputRange"), "A source-book callback must not evaluate the disabled output field.")
                      Dim explicitCalls = CalledMethods(native.ReadOutputAddress.Method)
                      Assert.AreEqual(1, explicitCalls.Where(Function(member) member.DeclaringType Is GetType(Excel2007RefEdit) AndAlso member.Name = "OutputAddress").Count())
                      Dim rangeCalls = ReachableShippingCalls(native.RangeWriter.Method)
                      Assert.IsFalse(rangeCalls.Any(Function(member) member.Name = "OutputAddress" OrElse member.Name = "ResolveOutputRange"), "Actual native writer must reuse the already captured address.")
                      Assert.IsFalse(ReachableShippingCalls(native.NewWorksheetWriter.Method).Any(Function(member) member.Name = "get_ActiveWorkbook"))
                  End Using
              End Sub)
    End Sub
End Class
