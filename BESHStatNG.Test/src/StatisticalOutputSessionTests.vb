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
        Dim guard As New OptionalChartInputGuard(source, Function() True, {sourceLease}, destination)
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
        Using session As New StatisticalOutputSession(New OptionalChartInputGuard(source, Function() current, {lease}, destination),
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
        Dim guard As New OptionalChartInputGuard(source, Function() True, {lease}, destination)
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
        Using session As New StatisticalOutputSession(New OptionalChartInputGuard(source, Function() current, Nothing, destination),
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
        Dim guard As New OptionalChartInputGuard(source, Function() True, {lease}, destination)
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
        Dim owner=GetType(StatisticalOutputSession),native As MethodInfo=Nothing,managed As MethodInfo=Nothing
        For Each candidate In owner.GetMethods(BindingFlags.Static Or BindingFlags.NonPublic Or BindingFlags.DeclaredOnly)
            If candidate.Name<>"Capture" Then Continue For
            If HasParameters(candidate,GetType(Microsoft.Office.Interop.Excel.Worksheet),GetType(Integer),GetType(String),GetType(Object),GetType(Func(Of Boolean)),
                             GetType(Microsoft.Office.Interop.Excel.Workbook)) Then
                Assert.IsNull(native,"There must be one exact native capture signature with an optional workbook for scalar commands.") : native=candidate
            End If
            If HasParameters(candidate,GetType(Integer),GetType(OptionalChartCaptureOperations),GetType(Func(Of Boolean))) Then
                Assert.IsNull(managed,"There must be one exact managed mode/host/current signature.") : managed=candidate
            End If
        Next
        Assert.IsNotNull(native) : Assert.IsNotNull(managed)
        Assert.IsTrue(native.GetParameters()(5).IsOptional)
        Assert.AreEqual(owner,native.ReturnType) : Assert.AreEqual(owner,managed.ReturnType)
        Assert.IsTrue(ReadCalledMethods(native).Exists(Function(called) called.Equals(managed)),"The exact shipping native signature must call this managed capture overload.")
        Dim calls=ReadCalledMethods(managed)
        Assert.IsTrue(calls.Exists(Function(called) called.DeclaringType Is GetType(OptionalChartDestinationSnapshot) AndAlso called.Name="Capture"),"The shared acquisition path must capture the accepted mode-first destination snapshot.")
        Assert.IsTrue(calls.Exists(Function(called) called.DeclaringType Is owner AndAlso called.IsConstructor AndAlso HasParameters(called,GetType(OptionalChartInputGuard),GetType(Func(Of ExcelDnaResultWriter)),GetType(Action(Of ExcelDnaResultWriter)))),"The actual delegated capture body must construct the same guarded acquisition/binding session tested above.")
    End Sub

    Private Shared Function HasParameters(method As MethodBase,ParamArray expected As Type()) As Boolean
        Dim actual=method.GetParameters()
        If actual.Length<>expected.Length Then Return False
        For index=0 To expected.Length-1
            If actual(index).ParameterType IsNot expected(index) AndAlso Not actual(index).ParameterType.IsEquivalentTo(expected(index)) Then Return False
        Next
        Return True
    End Function

Private Shared Function ReadCalledMethods(method As MethodBase,Optional delegateTargets As Boolean=False) As Collections.Generic.List(Of MethodBase)
Assert.IsNotNull(method)
Assert.IsNotNull(method.GetMethodBody())
Dim bytes=method.GetMethodBody().GetILAsByteArray(),result As New Collections.Generic.List(Of MethodBase)
Dim opcodes As New Collections.Generic.Dictionary(Of Short,Reflection.Emit.OpCode)
For Each field In GetType(Reflection.Emit.OpCodes).GetFields(BindingFlags.Public Or BindingFlags.Static)
If field.FieldType Is GetType(Reflection.Emit.OpCode) Then
Dim opcode=DirectCast(field.GetValue(Nothing),Reflection.Emit.OpCode) : opcodes(opcode.Value)=opcode
End If
Next
Dim index=0
While index<bytes.Length
Dim value As Short=CShort(bytes(index)) : index+=1
If value=&HFE Then value=CShort(-512+CInt(bytes(index))) : index+=1
Dim opcode=opcodes(value),size=0
Select Case opcode.OperandType
Case Reflection.Emit.OperandType.InlineNone : size=0
Case Reflection.Emit.OperandType.ShortInlineBrTarget,Reflection.Emit.OperandType.ShortInlineI,Reflection.Emit.OperandType.ShortInlineVar : size=1
Case Reflection.Emit.OperandType.InlineVar : size=2
Case Reflection.Emit.OperandType.InlineI8,Reflection.Emit.OperandType.InlineR : size=8
Case Reflection.Emit.OperandType.InlineSwitch : size=4+4*BitConverter.ToInt32(bytes,index)
Case Else : size=4
End Select
Dim isDelegate=opcode.Value=Reflection.Emit.OpCodes.Ldftn.Value OrElse opcode.Value=Reflection.Emit.OpCodes.Ldvirtftn.Value
Dim isCall=opcode.Value=Reflection.Emit.OpCodes.Call.Value OrElse opcode.Value=Reflection.Emit.OpCodes.Callvirt.Value OrElse opcode.Value=Reflection.Emit.OpCodes.Newobj.Value
If opcode.OperandType=Reflection.Emit.OperandType.InlineMethod AndAlso If(delegateTargets,isDelegate,isCall) Then
result.Add(method.Module.ResolveMethod(BitConverter.ToInt32(bytes,index)))
End If
index+=size
End While
Assert.AreEqual(bytes.Length,index,"Decode full IL instructions, never scan operand bytes as method tokens.")
Return result
End Function

End Class
