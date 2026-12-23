Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Threading
Imports System.Reflection
Imports System.Runtime.ExceptionServices
Imports BESHStatNG
Imports BESHStatNG.AppInfrastructure
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass><DoNotParallelize>
Public Class ChartDestinationSemanticTests
    Private NotInheritable Class Owner
        Friend Sub New(id As String,Optional book As Owner=Nothing)
            Me.Id=id : Me.Book=book
        End Sub
        Friend ReadOnly Id As String
        Friend ReadOnly Book As Owner
        Friend Available As Boolean=True
    End Class

    Private NotInheritable Class ManagedHost
        Friend ReadOnly DataBook As New Owner("selected B")
        Friend ReadOnly ActiveBook As New Owner("unrelated active A")
        Friend ReadOnly ExplicitBook As New Owner("selected output C")
        Friend ReadOnly DataSheet As Owner
        Friend ReadOnly ExplicitSheet As Owner
        Friend CreatedBook As Owner,CreatedSheet As Owner
        Friend ReadOnly Targets As New Dictionary(Of ExcelDnaResultWriter,Tuple(Of Object,Object))
        Friend ReadOnly Events As New List(Of String)
        Friend AddressReads As Integer,OwnerResolutions As Integer,DataBookReads As Integer,Creations As Integer,WriterBindings As Integer
        Friend LifecycleDetaches As Integer,InputDetaches As Integer
        Friend PoisonDisabled As Boolean,InvalidRange As Boolean,FailCreation As Boolean,FailBinding As Boolean
        Friend Sub New()
            DataSheet=New Owner("data B input",DataBook)
            ExplicitSheet=New Owner("output C sheet",ExplicitBook)
        End Sub
        Friend Function Operations() As OptionalChartCaptureOperations
            Return New OptionalChartCaptureOperations With {
                .CreateLifecycle=Function(outputOnly)
                    Events.Add(If(outputOnly,"destination lifecycle","source lifecycle"))
                    Return New WindowsDocumentLifecycle(Function(notice) Sub() LifecycleDetaches+=1)
                End Function,
                .CaptureSources=Sub(document,leases,unused)
                    Events.Add("capture selected input")
                    leases.Add(document.Watch(Function() Snapshot(DataBook,DataSheet)))
                End Sub,
                .SourceWorkbook=Function()
                    DataBookReads+=1 : Return DataBook
                End Function,
                .ReadOutputAddress=Function()
                    AddressReads+=1
                    If PoisonDisabled Then Throw New InvalidOperationException("disabled stale output address")
                    If InvalidRange Then Throw New SpreadsheetInputValidationException(New SpreadsheetValidationReport({New SpreadsheetValidationIssue("output.range",SpreadsheetValidationSeverity.Error,"A whole column is not an output destination.","output")}))
                    Return "Output!D12"
                End Function,
                .ResolveOutput=Function(address)
                    OwnerResolutions+=1
                    If PoisonDisabled Then Throw New InvalidOperationException("disabled stale output owner")
                    Assert.AreEqual("Output!D12",address)
                    Return Tuple.Create(DirectCast(ExplicitBook,Object),DirectCast(ExplicitSheet,Object))
                End Function,
                .ObserveDestination=Function(book,sheet)
                    Assert.AreNotSame(ActiveBook,book,"The later active workbook is never an output fallback.")
                    Events.Add("observe " & DirectCast(book,Owner).Id)
                    Return Snapshot(DirectCast(book,Owner),TryCast(sheet,Owner))
                End Function,
                .AttachInputEvents=Sub(guard)
                    Events.Add("attach input notices")
                    guard.AttachDetach(Sub() InputDetaches+=1)
                End Sub,
                .NewWorkbookWriter=Function()
                    Creations+=1 : Events.Add("new workbook")
                    If FailCreation Then Throw New InvalidOperationException("synthetic creation failure")
                    CreatedBook=New Owner("returned new book") : CreatedSheet=New Owner("returned new sheet",CreatedBook)
                    Return Writer(CreatedBook,CreatedSheet,1,1)
                End Function,
                .NewWorksheetWriter=Function(book)
                    Assert.AreSame(DataBook,book)
                    Creations+=1 : Events.Add("new worksheet in selected B")
                    If FailCreation Then Throw New InvalidOperationException("synthetic creation failure")
                    CreatedBook=DataBook : CreatedSheet=New Owner("new sheet in B",CreatedBook)
                    Return Writer(CreatedBook,CreatedSheet,1,1)
                End Function,
                .RangeWriter=Function(book,sheet,address)
                    Assert.AreSame(ExplicitBook,book) : Assert.AreSame(ExplicitSheet,sheet)
                    Assert.AreEqual("Output!D12",address)
                    Events.Add("range writer from captured destination")
                    Return Writer(ExplicitBook,ExplicitSheet,12,4)
                End Function,
                .WriterTarget=Function(writer)
                    WriterBindings+=1
                    If FailBinding Then Return Tuple.Create(DirectCast(Nothing,Object),DirectCast(Nothing,Object))
                    Return Targets(writer)
                End Function}
        End Function
        Private Function Writer(book As Owner,sheet As Owner,row As Integer,column As Integer) As ExcelDnaResultWriter
            Dim result As New ExcelDnaResultWriter(row,column)
            Targets.Add(result,Tuple.Create(DirectCast(book,Object),DirectCast(sheet,Object)))
            Return result
        End Function
        Private Shared Function Snapshot(book As Owner,sheet As Owner) As DocumentLifecycleSnapshot
            Return New DocumentLifecycleSnapshot(book.Id,If(sheet Is Nothing,Nothing,sheet.Id),If(sheet Is Nothing,Nothing,sheet.Id),available:=book.Available AndAlso (sheet Is Nothing OrElse sheet.Available))
        End Function
    End Class

    <DataTestMethod><DataRow(0)><DataRow(1)><DataRow(2)>
    Public Sub ActualCaptureLifecycleAndWriterBindAreModeFirstAndKeepReturnedIdentity(kind As Integer)
        Assert.IsNull(AppGlobals.app)
        Dim host As New ManagedHost With {.PoisonDisabled=kind<>0}
        Dim writer As ExcelDnaResultWriter
        Using session=StatisticalOutputSession.Capture(kind,host.Operations(),Function() True)
            Assert.AreEqual(0,host.Creations)
            Assert.AreEqual(If(kind=0,1,0),host.AddressReads)
            Assert.AreEqual(If(kind=0,1,0),host.OwnerResolutions)
            Assert.AreEqual(If(kind=1,1,0),host.DataBookReads)
            Assert.ThrowsException(Of InvalidOperationException)(Sub() session.AcquireWriter())
            session.FreezeInput()
            writer=session.AcquireWriter()
            Assert.AreSame(writer,session.AcquireWriter(),"One session acquires its writer once.")
            Assert.AreEqual(1,host.WriterBindings)
            Dim expectedBook=If(kind=0,host.ExplicitBook,If(kind=1,host.DataBook,host.CreatedBook))
            Assert.AreSame(expectedBook,host.Targets(writer).Item1)
            Assert.AreEqual(If(kind=0,12,1),writer.RowID)
            Assert.AreEqual(If(kind=0,4,1),writer.ColID)
            Assert.AreEqual(If(kind=0,0,1),host.Creations)
            Assert.AreEqual(If(kind=0,1,0),host.AddressReads,"No address re-read during writer creation/binding.")
            session.EnsureCurrent()
        End Using
        Assert.AreEqual(2,host.LifecycleDetaches) : Assert.AreEqual(1,host.InputDetaches)
    End Sub

    <TestMethod>
    Public Sub ActiveInvalidRangeFailsBeforeWriterButDisabledStaleRangeIsNeverRead()
        Dim host As New ManagedHost With {.InvalidRange=True}
        Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() StatisticalOutputSession.Capture(0,host.Operations(),Function() True))
        Assert.AreEqual(1,host.AddressReads) : Assert.AreEqual(0,host.OwnerResolutions)
        Assert.AreEqual(0,host.Creations) : Assert.AreEqual(2,host.LifecycleDetaches)
        For Each kind In {1,2}
            host=New ManagedHost With {.InvalidRange=True,.PoisonDisabled=True}
            Using session=StatisticalOutputSession.Capture(kind,host.Operations(),Function() True)
                session.FreezeInput() : session.AcquireWriter()
            End Using
            Assert.AreEqual(0,host.AddressReads) : Assert.AreEqual(0,host.OwnerResolutions)
        Next
    End Sub

    <DataTestMethod><DataRow(0)><DataRow(1)><DataRow(2)>
    Public Sub StaleSourceDisposedSessionAndClosedBoundOutputRejectWithoutDuplicateCreation(kind As Integer)
        Dim host As New ManagedHost,session=StatisticalOutputSession.Capture(kind,host.Operations(),Function() True)
        host.DataBook.Available=False
        Assert.ThrowsException(Of DocumentLifecycleException)(Sub() session.FreezeInput())
        Assert.AreEqual(0,host.Creations)
        session.Dispose()
        Assert.ThrowsException(Of DocumentLifecycleException)(Sub() session.AcquireWriter())
        host=New ManagedHost : session=StatisticalOutputSession.Capture(kind,host.Operations(),Function() True)
        session.FreezeInput()
        Dim writer=session.AcquireWriter(),bound=DirectCast(host.Targets(writer).Item1,Owner)
        bound.Available=False
        Assert.ThrowsException(Of DocumentLifecycleException)(Sub() session.EnsureCurrent())
        session.Dispose()
        Assert.AreEqual(If(kind=0,0,1),host.Creations)
    End Sub

    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub CreationOrBindingFailureCannotCreateAgainInTheSameSession(failBind As Boolean)
        Dim host As New ManagedHost With {.FailBinding=failBind,.FailCreation=Not failBind}
        Using session=StatisticalOutputSession.Capture(2,host.Operations(),Function() True)
            session.FreezeInput()
            Assert.ThrowsException(Of InvalidOperationException)(Sub() session.AcquireWriter())
            Assert.ThrowsException(Of InvalidOperationException)(Sub() session.AcquireWriter())
            Assert.AreEqual(1,host.Creations)
            Assert.AreEqual(If(failBind,1,0),host.WriterBindings)
        End Using
        Assert.AreEqual(2,host.LifecycleDetaches) : Assert.AreEqual(1,host.InputDetaches)
    End Sub

    <DataTestMethod><DataRow(1)><DataRow(2)>
    Public Sub ActualFormStampsIgnoreDisabledStaleOutputButRangeStampTracksIt(kind As Integer)
        Assert.IsNull(AppGlobals.app,"Managed control inspection never attaches Excel.")
        OnSta(Sub()
            Using ratio As New Ui82x2(CInt(HelpTopic.T2x2Table))
                ratio.optWorkbook.Checked=(kind=2) : ratio.optWorksheet.Checked=(kind=1)
                Dim stamp=GetType(Ui82x2).GetMethod("RatioPlotStamp",BindingFlags.Instance Or BindingFlags.NonPublic)
                ratio.RefEditOutput.txtAddress.Text="stale one"
                Dim first=CStr(stamp.Invoke(ratio,Nothing))
                ratio.RefEditOutput.txtAddress.Text="stale two"
                Assert.AreEqual(first,CStr(stamp.Invoke(ratio,Nothing)))
                ratio.optOutputRange.Checked=True
                first=CStr(stamp.Invoke(ratio,Nothing))
                ratio.RefEditOutput.txtAddress.Text="stale three"
                Assert.AreNotEqual(first,CStr(stamp.Invoke(ratio,Nothing)))
            End Using
            Using ordinal As New Ui0OneRefeditMulticol("RxC",HelpTopic.RxCTable)
                ordinal.optWorkbook.Checked=(kind=2) : ordinal.optWorksheet.Checked=(kind=1)
                Dim stamp=GetType(Ui0OneRefeditMulticol).GetMethod("OrdinalPlotStamp",BindingFlags.Instance Or BindingFlags.NonPublic)
                ordinal.RefEditOutput.txtAddress.Text="stale one"
                Dim first=CStr(stamp.Invoke(ordinal,Nothing))
                ordinal.RefEditOutput.txtAddress.Text="stale two"
                Assert.AreEqual(first,CStr(stamp.Invoke(ordinal,Nothing)))
                ordinal.optOutputRange.Checked=True
                first=CStr(stamp.Invoke(ordinal,Nothing))
                ordinal.RefEditOutput.txtAddress.Text="stale three"
                Assert.AreNotEqual(first,CStr(stamp.Invoke(ordinal,Nothing)))
            End Using
            Using paired As New UiTwoInputRefedits("Paired input",HelpTopic.PairedSingleSampleTTests)
                paired.RefEdit1.InputWorksheetName=Function() "Input"
                paired.RefEdit2.InputWorksheetName=Function() "Input"
                paired.RefEdit1.txtAddress.Text="A1:A4" : paired.RefEdit2.txtAddress.Text="B1:B4"
                paired.optWorkbook.Checked=(kind=2) : paired.optWorksheet.Checked=(kind=1)
                Dim ignored As System.Windows.Forms.Control() = {paired.RefEditOutput, paired.optOutputRange, paired.optWorksheet, paired.optWorkbook}
                paired.RefEditOutput.txtAddress.Text="stale one"
                Dim first = WorksheetReportSession.ControlOptions(paired, ignored).ToArray()
                paired.RefEditOutput.txtAddress.Text="stale two"
                CollectionAssert.AreEqual(first, WorksheetReportSession.ControlOptions(paired, ignored).ToArray())
                paired.optOutputRange.Checked=True
                paired.RefEditOutput.txtAddress.Text="Output!A:A"
                CollectionAssert.AreEqual(first, WorksheetReportSession.ControlOptions(paired, ignored).ToArray())
                Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() paired.RefEditOutput.OutputAddress())
            End Using
        End Sub)
    End Sub

    <TestMethod>
    Public Sub NativeCaptureNullCurrentPreconditionPrecedesAnyHostAccess()
        Assert.IsNull(AppGlobals.app)
        Dim failure=Assert.ThrowsException(Of ArgumentNullException)(Sub() StatisticalOutputSession.Capture(Nothing,0,"Output!D12",Nothing,Nothing))
        Assert.AreEqual("isCurrent",failure.ParamName)
    End Sub
    Private Shared Sub OnSta(action As Action)
        Dim failure As Exception=Nothing
        Dim worker As New Thread(Sub()
            Try : action() : Catch ex As Exception : failure=ex : End Try
        End Sub)
        worker.IsBackground=True : worker.SetApartmentState(ApartmentState.STA) : worker.Start()
        Assert.IsTrue(worker.Join(TimeSpan.FromSeconds(30)),"Managed control test timed out.")
        If failure IsNot Nothing Then ExceptionDispatchInfo.Capture(failure).Throw()
    End Sub
End Class
