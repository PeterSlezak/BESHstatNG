Option Explicit On
Option Strict On
Option Infer On
Imports System
Imports System.Reflection
Imports System.Threading
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

' Managed committed-owner policy and actual control boundaries only. These tests
' do not simulate Excel event connection points, COM identities or native focus.
<TestClass>
Public Class RefEditInputOwnerTests
    <TestMethod>
    Public Sub EmptyInitialCaptureCommitsItsParticularWorkbookAndWorksheet()
        Dim owner As New RefEditInputOwner(Of Object, Object), book As New Object, sheet As New Object
        owner.BeginCapture(book, sheet, True)
        Assert.AreSame(book, owner.Book)
        Assert.AreSame(sheet, owner.Sheet)
    End Sub

    <TestMethod>
    Public Sub RevisitingPopulatedTextCannotReplaceCommittedOwnerWithLaterActiveContext()
        Dim owner As New RefEditInputOwner(Of Object, Object), book As New Object, sheet As New Object
        owner.Publish(book, sheet)
        owner.BeginCapture(New Object, New Object, False)
        Assert.AreSame(book, owner.Book)
        Assert.AreSame(sheet, owner.Sheet)
    End Sub

    <TestMethod>
    Public Sub PopulatedTextWithoutCommittedOwnerCannotAcquireAnOwnerMerelyFromFocus()
        Dim owner As New RefEditInputOwner(Of Object, Object)
        owner.BeginCapture(New Object, New Object, False)
        Assert.IsNull(owner.Book)
        Assert.IsNull(owner.Sheet)
    End Sub

    <TestMethod>
    Public Sub ActualSuccessfulSelectionCanPublishNewOwnerAfterActiveContextChanges()
        Dim owner As New RefEditInputOwner(Of Object, Object), firstBook As New Object, firstSheet As New Object
        Dim selectedBook As New Object, selectedSheet As New Object
        owner.BeginCapture(firstBook, firstSheet, True)
        owner.BeginCapture(selectedBook, selectedSheet, False)
        Assert.AreSame(firstBook, owner.Book)
        owner.Publish(selectedBook, selectedSheet)
        Assert.AreSame(selectedBook, owner.Book)
        Assert.AreSame(selectedSheet, owner.Sheet)
    End Sub

    <TestMethod>
    Public Sub ClearingTextPermitsNewCapturedContextWithoutPublishingOldTextInNewBook()
        Dim owner As New RefEditInputOwner(Of Object, Object), book As New Object, sheet As New Object
        owner.Publish(New Object, New Object)
        owner.BeginCapture(book, sheet, True)
        Assert.AreSame(book, owner.Book)
        Assert.AreSame(sheet, owner.Sheet)
    End Sub

    <TestMethod>
    Public Sub ConnectorResetWithPopulatedTextRemainsUnownedUntilNewSelection()
        Dim owner As New RefEditInputOwner(Of Object, Object)
        owner.Publish(New Object, New Object)
        owner.Clear()
        owner.BeginCapture(New Object, New Object, False)
        Assert.IsNull(owner.Book)
        Assert.IsNull(owner.Sheet)
    End Sub

    <DataTestMethod>
    <DataRow(True)>
    <DataRow(False)>
    Public Sub MissingInitialContextClearsBothReferencesTogether(missingBook As Boolean)
        Dim owner As New RefEditInputOwner(Of Object, Object)
        owner.Publish(New Object, New Object)
        owner.BeginCapture(If(missingBook, Nothing, New Object), If(missingBook, New Object, Nothing), True)
        Assert.IsNull(owner.Book)
        Assert.IsNull(owner.Sheet)
    End Sub

    <DataTestMethod>
    <DataRow(True)>
    <DataRow(False)>
    Public Sub IncompletePublicationThrowsWithoutPublishingHalfAnOwner(missingBook As Boolean)
        Dim owner As New RefEditInputOwner(Of Object, Object), book As New Object, sheet As New Object
        owner.Publish(book, sheet)
        Assert.ThrowsException(Of ArgumentException)(Sub() owner.Publish(If(missingBook, Nothing, New Object), If(missingBook, New Object, Nothing)))
        Assert.AreSame(book, owner.Book)
        Assert.AreSame(sheet, owner.Sheet)
    End Sub

    <TestMethod>
    Public Sub SavedOldGenerationCannotPublishAnOwnerIntoReboundCapture()
        Dim owner As New RefEditInputOwner(Of Object, Object), lease As New RefEditEventLease(Of Tuple(Of Object, Object))
        Dim oldCallback As Action(Of Tuple(Of Object, Object)) = Nothing, currentCallback As Action(Of Tuple(Of Object, Object)) = Nothing
        lease.Rebind(Function(callback)
                         oldCallback = callback
                         Return Sub() Return
                     End Function, Sub(value) owner.Publish(value.Item1, value.Item2))
        lease.Rebind(Function(callback)
                         currentCallback = callback
                         Return Sub() Return
                     End Function, Sub(value) owner.Publish(value.Item1, value.Item2))
        Dim book As New Object, sheet As New Object
        currentCallback(Tuple.Create(book, sheet))
        oldCallback(Tuple.Create(New Object, New Object))
        Assert.AreSame(book, owner.Book)
        Assert.AreSame(sheet, owner.Sheet)
        lease.Dispose()
    End Sub

    Private Shared Sub OnSta(body As Action)
        Dim failure As Exception = Nothing
        Dim worker As New Thread(Sub()
                                    Try
                                        body()
                                    Catch ex As Exception
                                        failure = ex
                                    End Try
                                End Sub)
        worker.IsBackground = True
        worker.SetApartmentState(ApartmentState.STA)
        worker.Start()
        Assert.IsTrue(worker.Join(10000), "Managed RefEdit boundary exceeded deadline")
        If failure IsNot Nothing Then Throw failure
    End Sub

    Private Shared Function Field(control As Excel2007RefEdit, name As String) As Object
        Return GetType(Excel2007RefEdit).GetField(name, BindingFlags.NonPublic Or BindingFlags.Instance).GetValue(control)
    End Function

    Private Shared Sub SetField(control As Excel2007RefEdit, name As String, value As Object)
        GetType(Excel2007RefEdit).GetField(name, BindingFlags.NonPublic Or BindingFlags.Instance).SetValue(control, value)
    End Sub

    Private Shared Sub Invoke(control As Excel2007RefEdit, name As String, ParamArray arguments As Object())
        GetType(Excel2007RefEdit).GetMethod(name, BindingFlags.NonPublic Or BindingFlags.Instance).Invoke(control, arguments)
    End Sub

    Private Shared Sub ArmSelectionLease(Of T)(value As Object)
        ' Use the actual runtime type argument from the shipping control. Embedded
        ' interop type identities cannot be used as compile-time generic casts here.
        Dim lease = DirectCast(value, RefEditEventLease(Of T))
        lease.Rebind(Function(callback)
                         Return Sub() Return
                     End Function, Sub(target) Return)
    End Sub

    <TestMethod>
    Public Sub ActualConnectorResetRejectsOldTextInsteadOfReturningAnActiveSheetAddress()
        OnSta(Sub()
                  Using control As New Excel2007RefEdit
                      control.Address = "'O''Brien, Data!'!$A:$A"
                      control.InputWorksheetName = Function() "Later active sheet"
                      control.ExcelConnector = Nothing
                      Dim failure = Assert.ThrowsException(Of ArgumentException)(Function() control.InputAddress())
                      StringAssert.Contains(failure.Message, "select the range again")
                      Assert.AreEqual("'O''Brien, Data!'!$A:$A", control.Address)
                      Assert.IsNull(control.ExcelWorkBook)
                      Assert.IsFalse(control.CaptureRequiresRecreation)
                  End Using
              End Sub)
    End Sub

    <TestMethod>
    Public Sub ActualResetOutputRequiresNewDestinationWithoutChangingRawText()
        OnSta(Sub()
                  Using control As New Excel2007RefEdit
                      control.Address = "'Output'!$C$7"
                      control.ExcelConnector = Nothing
                      Dim failure = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Function() control.OutputAddress())
                      StringAssert.Contains(failure.Message, "output")
                      Assert.AreEqual("'Output'!$C$7", control.Address)
                      Assert.IsNull(control.ExcelWorkBook)
                  End Using
              End Sub)
    End Sub

    <TestMethod>
    Public Sub ActualMissingOwnerCannotResolveInputOrOutputAgainstWhateverIsActive()
        OnSta(Sub()
                  Using control As New Excel2007RefEdit
                      control.Address = "'Data'!A:A"
                      Assert.ThrowsException(Of ArgumentException)(Function() control.ResolveInputRange())
                      Assert.ThrowsException(Of ArgumentException)(Function() control.ResolveOutputRange())
                      Assert.AreEqual("'Data'!A:A", control.Address)
                  End Using
              End Sub)
    End Sub

    <TestMethod>
    Public Sub ActualFaultClearsOwnerAndPreservesTypedSelectionAcrossRetry()
        OnSta(Sub()
                  Using control As New Excel2007RefEdit
                      control.Address = "'Data'!$A:$B"
                      control.RunCaptureBoundary("synthetic metadata failure", Sub() Throw New Runtime.InteropServices.COMException("synthetic closed workbook"))
                      Assert.IsTrue(control.CaptureRequiresRecreation)
                      Assert.IsNull(control.ExcelWorkBook)
                      Assert.ThrowsException(Of ArgumentException)(Function() control.InputAddress())
                      Dim ran As Boolean
                      control.RunCaptureBoundary("retry", Sub() ran = True)
                      Assert.IsFalse(ran)
                      Assert.AreEqual("'Data'!$A:$B", control.Address)
                  End Using
              End Sub)
    End Sub

    <TestMethod>
    Public Sub ActualStaleWriteGenerationCannotPublishOrReplaceText()
        OnSta(Sub()
                  Using control As New Excel2007RefEdit
                      control.Address = "'Selected'!A:A"
                      Dim lease = Field(control, "selectionLease")
                      GetType(RefEditInputOwnerTests).GetMethod(NameOf(ArmSelectionLease), BindingFlags.NonPublic Or BindingFlags.Static).
                          MakeGenericMethod(lease.GetType().GetGenericArguments()).Invoke(Nothing, {lease})
                      Dim oldGeneration = control.InputGeneration
                      lease.GetType().GetMethod("Clear", BindingFlags.NonPublic Or BindingFlags.Instance).Invoke(lease, Nothing)
                      SetField(control, "pbInTextAdressHandler", True)
                      Dim changes As Integer
                      AddHandler control.Changed, Sub(sender, args) changes += 1
                      Invoke(control, "WriteData", "'Later active'!C:C", oldGeneration)
                      Assert.AreEqual("'Selected'!A:A", control.Address)
                      Assert.AreEqual(0, changes)
                      Assert.IsNull(control.ExcelWorkBook)
                      Assert.IsFalse(control.CaptureRequiresRecreation)
                  End Using
              End Sub)
    End Sub

    <TestMethod>
    Public Sub ActualManagedReaderRetainsQuotedWholeColumnSyntaxWithoutConnector()
        OnSta(Sub()
                  Using control As New Excel2007RefEdit
                      control.InputWorksheetName = Function() "O'Brien, Data!"
                      control.Address = "$A:$B"
                      Assert.AreEqual("'O''Brien, Data!'!$A:$B", control.InputAddress())
                      Assert.AreEqual("$A:$B", control.Address)
                  End Using
              End Sub)
    End Sub

    <TestMethod>
    Public Sub ActualDisposedControlCannotResolveItsRetainedInputText()
        OnSta(Sub()
                  Dim control As New Excel2007RefEdit
                  control.Address = "'Data'!A:A"
                  control.Dispose()
                  Assert.IsNull(control.ExcelWorkBook)
                  Assert.IsTrue(control.CaptureRequiresRecreation)
                  Assert.ThrowsException(Of ArgumentException)(Function() control.InputAddress())
              End Sub)
    End Sub
End Class
