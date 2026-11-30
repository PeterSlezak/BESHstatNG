Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Reflection
Imports BESHStatNG.Core, BESHStatNG
Imports BESHStatNG.Core.AppInfrastructure, BESHStatNG.AppInfrastructure
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class StatisticalOutputSessionTests
    Private Shared Function Snapshot(Optional book As String = "source-book", Optional sheet As String = "source-sheet",
                                     Optional name As String = "Data", Optional available As Boolean = True) As DocumentLifecycleSnapshot
        Return New DocumentLifecycleSnapshot(book, sheet, name, available:=available)
    End Function

    <TestMethod>
    Public Sub FrozenAcquisitionBindsExactWriterOnceAndKeepsCapturedOrigin()
        Dim sourceState = Snapshot(), targetState = Snapshot("target-book", "target-sheet", "Output")
        Dim source As New WindowsDocumentLifecycle, destination As New WindowsDocumentLifecycle
        Dim sourceLease = source.Watch(Function() sourceState)
        destination.Watch(Function() targetState)
        Dim events As New List(Of String), writer As New ExcelDnaResultWriter(17, 9), liveOriginRow = 999, acquisitions = 0, bindings = 0
        Dim guard As New OptionalChartInputGuard61(source, Function() True, {sourceLease}, destination)
        Using session As New StatisticalOutputSession(guard,
            Function()
                events.Add("acquire captured target") : acquisitions += 1
                Return writer
            End Function,
            Sub(actual)
                events.Add("bind returned writer") : bindings += 1
                Assert.AreSame(writer, actual)
                Assert.AreEqual(17, actual.RowID) : Assert.AreEqual(9, actual.ColID)
            End Sub)
            session.EnsureCurrent()
            Assert.ThrowsException(Of InvalidOperationException)(Sub() session.AcquireWriter())
            Assert.AreEqual(0, acquisitions)
            session.FreezeInput()
            liveOriginRow = 1001
            sourceState = Snapshot("different-active-book", "different-sheet", "Other")
            Dim actual = session.AcquireWriter()
            Assert.AreSame(writer, actual)
            Assert.AreNotEqual(liveOriginRow, actual.RowID)
            Assert.AreSame(actual, session.AcquireWriter())
            session.EnsureCurrent()
            Assert.AreEqual(1, acquisitions) : Assert.AreEqual(1, bindings)
            CollectionAssert.AreEqual({"acquire captured target", "bind returned writer"}, events.ToArray())
        End Using
    End Sub

    <DataTestMethod>
    <DataRow("stamp")> <DataRow("source-change")> <DataRow("source-retire")>
    <DataRow("target-replace")> <DataRow("target-retire")>
    Public Sub StaleInputOrDestinationCannotReachAcquisition(change As String)
        Dim sourceState = Snapshot(), targetState = Snapshot("target-book", "target-sheet", "Output"), current = True
        Dim source As New WindowsDocumentLifecycle, destination As New WindowsDocumentLifecycle
        Dim lease = source.Watch(Function() sourceState)
        destination.Watch(Function() targetState)
        Dim acquired = 0
        Using session As New StatisticalOutputSession(New OptionalChartInputGuard61(source, Function() current, {lease}, destination),
            Function()
                acquired += 1 : Return New ExcelDnaResultWriter
            End Function)
            Select Case change
                Case "stamp" : current = False
                Case "source-change" : session.Guard.NoticeDataChange("source-book", "source-sheet")
                Case "source-retire" : sourceState = Snapshot(available:=False)
                Case "target-replace" : targetState = Snapshot("target-book", "replacement", "Output")
                Case "target-retire" : targetState = Snapshot("target-book", "target-sheet", "Output", available:=False)
            End Select
            Assert.ThrowsException(Of DocumentLifecycleException)(AddressOf session.FreezeInput)
            Assert.ThrowsException(Of DocumentLifecycleException)(Sub() session.AcquireWriter())
            Assert.AreEqual(0, acquired)
        End Using
    End Sub

    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub IntentionalNewOutputDoesNotRetireFrozenSourceButActualReturnedTargetStaysLive(newWorkbook As Boolean)
        Dim sourceState = Snapshot(), outputState As DocumentLifecycleSnapshot = Nothing
        Dim targetBook = Snapshot("captured-target-book", Nothing, Nothing)
        Dim source As New WindowsDocumentLifecycle, destination As New WindowsDocumentLifecycle
        Dim lease = source.Watch(Function() sourceState)
        If Not newWorkbook Then destination.Watch(Function() targetBook, requiresWorksheet:=False)
        Dim original As New ExcelDnaResultWriter(1, 1), acquired = 0
        Dim guard As New OptionalChartInputGuard61(source, Function() True, {lease}, destination)
        Using session As New StatisticalOutputSession(guard,
            Function()
                acquired += 1
                sourceState = Snapshot("now-active-output", "now-active-sheet", "Created")
                outputState = Snapshot(If(newWorkbook, "returned-new-book", "captured-target-book"), "returned-sheet", "Created")
                Return original
            End Function,
            Sub(actual)
                Assert.AreSame(original, actual)
                guard.WatchOutput(Function() outputState)
            End Sub)
            session.FreezeInput()
            Assert.AreSame(original, session.AcquireWriter())
            session.EnsureCurrent()
            Assert.AreEqual(1, acquired)
            outputState = Snapshot(If(newWorkbook, "returned-new-book", "captured-target-book"), "returned-sheet", "Created", available:=False)
            Assert.ThrowsException(Of DocumentLifecycleException)(AddressOf session.EnsureCurrent)
            Assert.ThrowsException(Of DocumentLifecycleException)(Sub() session.AcquireWriter())
            Assert.AreEqual(1, acquired)
        End Using
    End Sub

    <DataTestMethod> <DataRow("acquire")> <DataRow("bind")> <DataRow("retire-acquire")>
    Public Sub FailedAcquisitionCannotRetryOrReturnAnUnboundWriter(stage As String)
        Dim source As New WindowsDocumentLifecycle, destination As New WindowsDocumentLifecycle, current = True
        Dim acquisitions = 0, bindings = 0, original As New InvalidOperationException("synthetic " & stage)
        Using session As New StatisticalOutputSession(New OptionalChartInputGuard61(source, Function() current, Nothing, destination),
            Function()
                acquisitions += 1
                If stage = "acquire" Then Throw original
                If stage = "retire-acquire" Then current = False
                Return New ExcelDnaResultWriter
            End Function,
            Sub(actual)
                bindings += 1
                If stage = "bind" Then Throw original
            End Sub)
            session.FreezeInput()
            Dim caught As Exception = Nothing
            Try
                session.AcquireWriter()
            Catch ex As Exception
                caught = ex
            End Try
            Assert.IsNotNull(caught)
            If stage = "retire-acquire" Then
                Assert.IsInstanceOfType(caught, GetType(DocumentLifecycleException))
            Else
                Assert.AreSame(original, caught)
            End If
            Try
                session.AcquireWriter()
                Assert.Fail("Failed acquisition cannot start another creation.")
            Catch ex As DocumentLifecycleException
            Catch ex As InvalidOperationException
            End Try
            Assert.AreEqual(1, acquisitions)
            Assert.AreEqual(If(stage = "bind", 1, 0), bindings)
        End Using
    End Sub

    <TestMethod>
    Public Sub FreezeDetachesSourceNoticesExactlyOnceAndDisposeRetiresTheSession()
        Dim sourceState = Snapshot(), sourceDetach = 0, targetDetach = 0, sourceNoticeDetach = 0
        Dim source As New WindowsDocumentLifecycle(Function(notify)
            Return Sub() sourceDetach += 1
        End Function)
        Dim destination As New WindowsDocumentLifecycle(Function(notify)
            Return Sub() targetDetach += 1
        End Function)
        Dim lease = source.Watch(Function() sourceState)
        Dim guard As New OptionalChartInputGuard61(source, Function() True, {lease}, destination)
        guard.AttachDetach(Sub() sourceNoticeDetach += 1)
        Dim acquired = 0
        Dim session As New StatisticalOutputSession(guard, Function()
            acquired += 1 : Return New ExcelDnaResultWriter
        End Function)
        session.FreezeInput() : session.FreezeInput()
        Assert.AreEqual(1, sourceDetach) : Assert.AreEqual(1, sourceNoticeDetach)
        guard.NoticeDataChange("source-book", "source-sheet")
        session.EnsureCurrent()
        session.Dispose() : session.Dispose()
        Assert.AreEqual(1, targetDetach)
        Assert.ThrowsException(Of DocumentLifecycleException)(AddressOf session.EnsureCurrent)
        Assert.ThrowsException(Of DocumentLifecycleException)(Sub() session.AcquireWriter())
        Assert.AreEqual(0, acquired)
    End Sub

    <TestMethod>
    Public Sub NativeCaptureUsesTheSameManagedAcquisitionContract()
        Dim method = GetType(StatisticalOutputSession).GetMethod("Capture", BindingFlags.Static Or BindingFlags.NonPublic)
        Assert.IsNotNull(method)
        Dim bytes = method.GetMethodBody().GetILAsByteArray(), found = False
        For index = 0 To bytes.Length - 5
            If bytes(index) <> &H73 Then Continue For
            Try
                Dim called = method.Module.ResolveMethod(BitConverter.ToInt32(bytes, index + 1))
                If called.DeclaringType Is GetType(StatisticalOutputSession) Then found = True
            Catch ex As ArgumentException
            End Try
        Next
        Assert.IsTrue(found)
    End Sub
End Class
