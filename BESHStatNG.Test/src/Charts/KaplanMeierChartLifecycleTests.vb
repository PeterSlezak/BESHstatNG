Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG
Imports BESHStatNG.AppInfrastructure
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Core.survival
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports InteropExcel = Microsoft.Office.Interop.Excel

<TestClass><DoNotParallelize>
Public Class KaplanMeierChartLifecycleTests
    Private NotInheritable Class RecordingWriter
        Inherits ExcelDnaResultWriter
        Friend ReadOnly Blocks As New List(Of ResultTableOutputBlock)
        Friend ReadOnly Events As List(Of String)
        Friend ExpectedAutoFit As Boolean
        Friend FailAtBlock As Integer
        Friend ReadOnly Primary As New InvalidOperationException("synthetic KM table write failure")
        Friend Sub New(events As List(Of String), row As Integer, column As Integer)
            MyBase.New(row, column)
            Me.Events = events
        End Sub
        Friend Overrides Sub EnsureOutputWorksheet()
            Assert.IsNull(AppGlobals.app, "Managed host must not attach Excel.")
        End Sub
        Friend Overrides Sub WriteNativeOutputBlock(block As ResultTableOutputBlock, presentation As ResultTablePresentationIntent,
                                                    numberFormat As String, alpha As Double?, autoFit As Boolean,
                                                    Optional bounds As OutputRectangle = Nothing)
            Blocks.Add(block) : Events.Add("write block/AutoFit")
            Assert.AreEqual(ExpectedAutoFit, autoFit, "Retain the actual writer route's AutoFit policy.")
            If FailAtBlock = Blocks.Count Then Throw Primary
        End Sub
    End Class

    Private NotInheritable Class Host
        Friend ReadOnly Events As New List(Of String)
        Friend ReadOnly SourceBook As New Object, SourceSheet As New Object
        Friend ReadOnly OutputBook As New Object, OutputSheet As New Object
        Friend ReadOnly NewBook As New Object, NewSheet As New Object
        Friend SelectionCurrent As Boolean = True, SourceAvailable As Boolean = True, DestinationAvailable As Boolean = True
        Friend AddressReads As Integer, Acquisitions As Integer
        Friend Writer As RecordingWriter
        Friend SelectedOutputBook As Object
        Private targetBook As Object, targetSheet As Object
        Friend Function Session(kind As Integer) As StatisticalOutputSession
            SelectedOutputBook = OutputBook
            Dim capturedOutputBook = SelectedOutputBook
            Dim operations As New OptionalChartCaptureOperations With {
                .CreateLifecycle = Function(outputOnly) New WindowsDocumentLifecycle(Function(notify) Sub() Events.Add("detach lifecycle")),
                .CaptureSources = Sub(document, leases, unused) leases.Add(document.Watch(Function() New DocumentLifecycleSnapshot("source", "source-sheet", "Data", available:=SourceAvailable))),
                .SourceWorkbook = Function() SourceBook,
                .ReadOutputAddress = Function()
                                         AddressReads += 1 : Return "'Output'!C6"
                                     End Function,
                .ResolveOutput = Function(address)
                                     Assert.AreEqual("'Output'!C6", address)
                                     Return Tuple.Create(OutputBook, OutputSheet)
                                 End Function,
                .ObserveDestination = Function(book, sheet)
                                          Dim key = If(Object.ReferenceEquals(book, SourceBook), "source", If(Object.ReferenceEquals(book, OutputBook), "explicit", "created"))
                                          Return New DocumentLifecycleSnapshot(key, If(sheet Is Nothing, Nothing, key & "-sheet"), key, available:=DestinationAvailable)
                                      End Function,
                .AttachInputEvents = Sub(guard) guard.AttachDetach(Sub() Events.Add("detach input")),
                .NewWorkbookWriter = Function()
                                         targetBook = NewBook : targetSheet = NewSheet
                                         Return Acquire(1, 1)
                                     End Function,
                .NewWorksheetWriter = Function(book)
                                          Assert.AreSame(SourceBook, book)
                                          targetBook = SourceBook : targetSheet = NewSheet
                                          Return Acquire(1, 1)
                                      End Function,
                .RangeWriter = Function(book, sheet, address)
                                   Assert.AreSame(OutputBook, book) : Assert.AreSame(OutputSheet, sheet)
                                   targetBook = book : targetSheet = sheet
                                   Return Acquire(6, 3)
                               End Function,
                .WriterTarget = Function(writer)
                                    Assert.AreSame(Me.Writer, writer)
                                    Return Tuple.Create(targetBook, targetSheet)
                                End Function}
            Return StatisticalOutputSession.Capture(kind, operations, Function() SelectionCurrent AndAlso SourceAvailable AndAlso
                (kind <> 0 OrElse Object.ReferenceEquals(capturedOutputBook, SelectedOutputBook)))
        End Function
        Private Function Acquire(row As Integer, column As Integer) As ExcelDnaResultWriter
            Acquisitions += 1 : Events.Add("acquire selected target")
            Writer = New RecordingWriter(Events, row, column)
            Return Writer
        End Function
    End Class

    Private Shared Sub Prepared(ByRef plot As KaplanMeierPlotData, ByRef tables As List(Of ResultTable))
        Dim intent = SurvivalWorkflowRequests.Km("KM|Logrank|single"), model = intent.Execute()
        plot = model.GetKaplanMeierPlotData()
        tables = SurvivalReportPolicy.Compose(intent, model.wrapResults()).LegacyTables()
    End Sub

    <DataTestMethod><DataRow(0, False)><DataRow(1, True)><DataRow(2, True)>
    Public Sub ActualOwnedKmCreationPrecedesReportsAndMovesSameChartForEachDestination(kind As Integer, plotCi As Boolean)
        Assert.IsNull(AppGlobals.app)
        Dim plot As KaplanMeierPlotData = Nothing, tables As List(Of ResultTable) = Nothing
        Prepared(plot, tables)
        Dim host As New Host, commands As New LegacyInteropChartCommandTests.NativeCommands, prior As New LegacyInteropChartCommandTests.NativeCommands
        Dim owned As InteropExcel.Shape = Nothing, moved As InteropExcel.Shape = Nothing
        Dim bottom = 700.0, movedTop = Double.NaN, width = 0.0F, height = 0.0F
        Using session = host.Session(kind)
            session.FreezeInput()
            Dim writer = session.AcquireWriter(), rr As New ProcessListofResultTables(tables)
            MannWhitneyChartOutput.Execute(Function()
                                               host.Events.Add("consent") : Return True
                                           End Function,
                Function()
                    host.Events.Add("create")
                    owned = graphics.KaplanMeierPlotExcel.CreateKaplanMeierPlot(plot, commands.Native(Of InteropExcel.Worksheet)(), plotCi, False, "Synthetic KM", "years")
                    width = owned.Width : height = owned.Height
                    Return owned
                End Function,
                Sub() rr.writeToSheet(writer, True), Nothing, Function() bottom,
                Sub(item, top)
                    host.Events.Add("move") : moved = item : movedTop = top
                    item.Left = 123 : item.Top = CSng(top)
                    Assert.AreEqual(width, item.Width) : Assert.AreEqual(height, item.Height)
                End Sub,
                Sub(item) item.Delete(), Function() session.Guard.Checkpoint())
            Assert.AreSame(commands.Native(Of InteropExcel.Shape)(), owned)
            Assert.AreSame(owned, moved) : Assert.AreEqual(bottom + 24, movedTop)
            Assert.IsTrue(host.Events.IndexOf("consent") < host.Events.IndexOf("create"))
            Assert.IsTrue(host.Events.IndexOf("create") < host.Events.IndexOf("write block/AutoFit"))
            Assert.IsTrue(host.Events.LastIndexOf("write block/AutoFit") < host.Events.IndexOf("move"))
            Assert.AreEqual(tables.Count, host.Writer.Blocks.Count)
            For i = 0 To tables.Count - 1
                CollectionAssert.AreEqual(tables(i).ToOutputModel().Values, host.Writer.Blocks(i).Model.Values)
            Next
            Assert.AreEqual(If(kind = 0, 6, 1), host.Writer.Blocks(0).StartRow)
            Assert.AreEqual(If(kind = 0, 3, 1), host.Writer.Blocks(0).StartColumn)
            Assert.AreEqual(If(kind = 0, 1, 0), host.AddressReads)
            Assert.AreEqual(1, host.Acquisitions)
        End Using
        Assert.AreEqual(1, commands.Allocations) : Assert.AreEqual(0, commands.Deletes) : Assert.AreEqual(0, prior.Deletes)
        Assert.AreEqual(If(plotCi, 4, 2), commands.Series.Count)
        Dim curve = KaplanMeierSeriesGeometry.Survival(plot, 0), censor = KaplanMeierSeriesGeometry.Censor(plot, 0)
        LegacyInteropChartCommandTests.Bits(curve.XValues, commands.Series(0).X)
        LegacyInteropChartCommandTests.Bits(curve.YValues, commands.Series(0).Y)
        LegacyInteropChartCommandTests.Bits(censor.XValues, commands.Series(1).X)
        LegacyInteropChartCommandTests.Bits(censor.YValues, commands.Series(1).Y)
        Assert.AreEqual(plot.GroupLabels(0), commands.Series(0).Name)
        Assert.AreEqual("Censored " & plot.GroupLabels(0), commands.Series(1).Name)
        If plotCi Then
            For role = 2 To 3
                Dim ci = KaplanMeierSeriesGeometry.Confidence(plot, 0, role = 2)
                LegacyInteropChartCommandTests.Bits(ci.XValues, commands.Series(role).X)
                LegacyInteropChartCommandTests.Bits(ci.YValues, commands.Series(role).Y)
            Next
        End If
        Assert.AreEqual(1.0, commands.AxisValues("-2:set_MaximumScale"))
        Assert.AreEqual(0.0, commands.AxisValues("-1:set_MinimumScale"))
        StringAssert.Contains(commands.Description, "+ marks censoring")
        LegacyInteropChartCommandTests.Capture("km-owned-destination-" & kind & ".txt", commands)
    End Sub

    <DataTestMethod>
    <DataRow("decline")><DataRow("cancel-before")><DataRow("cancel-after-create")><DataRow("source-stale")>
    <DataRow("destination-after-write")><DataRow("write")><DataRow("create")><DataRow("move")><DataRow("size")><DataRow("same-address-owner")>
    Public Sub OwnedKmFaultsPreserveUnrelatedChartsAndTruthfulPartialWrites(mode As String)
        Dim plot As KaplanMeierPlotData = Nothing, tables As List(Of ResultTable) = Nothing
        Prepared(plot, tables)
        Dim host As New Host, commands As New LegacyInteropChartCommandTests.NativeCommands With {.FailAlternativeText = mode = "create"}
        Dim prior As New LegacyInteropChartCommandTests.NativeCommands, notices = 0, cancellation = mode = "cancel-before"
        Dim primary As New InvalidOperationException("synthetic owned KM placement failure")
        Using session = host.Session(0)
            session.FreezeInput()
            Dim writer = session.AcquireWriter(), rr As New ProcessListofResultTables(tables)
            If mode = "source-stale" Then host.SourceAvailable = False
            If mode = "same-address-owner" Then host.SelectedOutputBook = New Object()
            If mode = "write" Then host.Writer.FailAtBlock = 2
            Dim run As Action = Sub()
                MannWhitneyChartOutput.Execute(Function() mode <> "decline",
                    Function()
                        Dim shape = graphics.KaplanMeierPlotExcel.CreateKaplanMeierPlot(plot, commands.Native(Of InteropExcel.Worksheet)(), True, False, "", "days")
                        Try
                            If mode = "size" Then Throw primary
                            Dim width = shape.Width, height = shape.Height
                            If mode = "cancel-after-create" Then cancellation = True
                            Return shape
                        Catch
                            shape.Delete() : Throw
                        End Try
                    End Function,
                    Sub()
                        rr.writeToSheet(writer, True)
                        If mode = "destination-after-write" Then host.DestinationAvailable = False
                    End Sub, Nothing, Function() 700.0,
                    Sub(shape, top)
                        If mode = "move" Then Throw primary
                        shape.Top = CSng(top)
                    End Sub,
                    Sub(shape) shape.Delete(),
                    Function()
                        session.Guard.Checkpoint() : Return cancellation
                    End Function,
                    Sub(failure)
                        notices += 1
                        If mode = "move" OrElse mode = "size" Then Assert.AreSame(primary, failure)
                    End Sub)
            End Sub
            Select Case mode
                Case "cancel-before", "cancel-after-create"
                    Assert.ThrowsException(Of OperationCanceledException)(run)
                Case "source-stale", "destination-after-write", "same-address-owner"
                    Assert.ThrowsException(Of DocumentLifecycleException)(run)
                Case "write"
                    Assert.AreSame(host.Writer.Primary, Assert.ThrowsException(Of InvalidOperationException)(run))
                Case Else
                    run()
            End Select
            Dim noCreate = mode = "decline" OrElse mode = "cancel-before" OrElse mode = "source-stale" OrElse mode = "same-address-owner"
            Dim noWrite = noCreate OrElse mode = "cancel-after-create"
            Assert.AreEqual(If(noCreate, 0, 1), commands.Allocations)
            Assert.AreEqual(If(noCreate, 0, 1), commands.Deletes)
            If noWrite Then
                Assert.AreEqual(0, host.Writer.Blocks.Count)
            ElseIf mode = "write" Then
                Assert.AreEqual(2, host.Writer.Blocks.Count, "Partial report writes are not reported as atomic rollback.")
            Else
                Assert.AreEqual(tables.Count, host.Writer.Blocks.Count)
            End If
            Assert.AreEqual(If(mode = "create" OrElse mode = "move" OrElse mode = "size", 1, 0), notices)
        End Using
        Assert.AreEqual(0, prior.Deletes)
        Assert.IsNull(AppGlobals.app)
        LegacyInteropChartCommandTests.Capture("km-owned-fault-" & mode & ".txt", commands)
    End Sub

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub SharedRequestAutoFitIsExplicitAndStillPrecedesOwnedChartMovement(autoFit As Boolean)
        Dim host As New Host, owned As New Object, moved As Object = Nothing
        Using session = host.Session(0)
            session.FreezeInput()
            Dim writer = session.AcquireWriter()
            host.Writer.ExpectedAutoFit = autoFit
            Dim request As New ResultTableWriteRequest With {.Values = New List(Of List(Of Object)) From {New List(Of Object) From {"stored value", 0.5}}, .AutoFit = autoFit}
            MannWhitneyChartOutput.Execute(Function() True, Function() owned,
                Sub() writer.WriteSharedRequest(request), Nothing, Function() 100.0,
                Sub(item, top)
                    moved = item
                    Assert.AreEqual(1, host.Writer.Blocks.Count)
                    Assert.AreEqual(124.0, top)
                End Sub, Sub(item) Assert.Fail("Successful owned chart must not be discarded."), Function() session.Guard.Checkpoint())
            Assert.AreSame(owned, moved)
            Assert.AreEqual(1, host.Writer.Blocks.Count)
        End Using
    End Sub

    <TestMethod>
    Public Sub SourceCellChangeDuringPreparationRefusesBeforeOutputAndAllowsFreshSession()
        Dim host As New Host
        Using session = host.Session(0)
            session.EnsureCurrent()
            'The same source notice used by the shipping event lease spans
            'calculation/report/plot preparation, before FreezeInput.
            session.Guard.NoticeDataChange("source", "source-sheet")
            Assert.ThrowsException(Of DocumentLifecycleException)(Sub() session.FreezeInput())
            Assert.AreEqual(0, host.Acquisitions)
            Assert.IsNull(host.Writer)
        End Using
        Using retry = host.Session(0)
            retry.FreezeInput()
            Assert.IsNotNull(retry.AcquireWriter())
            Assert.AreEqual(1, host.Acquisitions)
        End Using
        Assert.IsNull(AppGlobals.app)
    End Sub
End Class
