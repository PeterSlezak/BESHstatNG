Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Reflection
Imports System.Reflection.Emit
Imports System.Threading
Imports System.Windows.Forms
Imports BESHStatNG
Imports BESHStatNG.AppInfrastructure
Imports BESHStatNG.Core.DataManagement
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class FormSelectionGenerationTests
    Private Shared Sub OnSta(body As System.Action)
        Dim failure As Exception = Nothing
        Dim worker As New Thread(Sub()
                                     Try
                                         Assert.IsNull(AppGlobals.app)
                                         body()
                                     Catch ex As Exception
                                         failure = ex
                                     End Try
                                 End Sub)
        worker.IsBackground = True
        worker.SetApartmentState(ApartmentState.STA)
        worker.Start()
        Assert.IsTrue(worker.Join(30000))
        If failure IsNot Nothing Then Throw failure
    End Sub

    Private Shared Function SelectedControls(route As String, ByRef owner As IDisposable) As Excel2007RefEdit()
        Select Case route
            Case "survival"
                Dim form As New Ui4KMandLogRank("Synthetic selected-owner check", CInt(HelpTopic.LogrankTest))
                owner = form
                Return {form.RefEdit1_SurvivalTime, form.RefEdit2_Censor, form.RefEdit3_GroupID, form.RefEdit4_StrataID}
            Case "xyz"
                Dim form As New Ui3XYZplot(CInt(HelpTopic.XYZ3DScatterplot))
                owner = form
                Return {form.RefEdit1_X, form.RefEdit2_Y, form.RefEdit3_Z, form.RefEdit4_Group,
                    form.RefEdit5_Labels, form.RefEdit1_3Dobjects, form.RefEdit6_AnimatedGif}
            Case "centers"
                'The PCA constructor requires a native worksheet. Use its actual declared
                'control type; the compiled-wrapper test below establishes the shipping link.
                Dim field = GetType(Ui11PCA).GetField("_refKmeansCenters", BindingFlags.Instance Or BindingFlags.NonPublic)
                If field Is Nothing Then field = GetType(Ui11PCA).GetField("refKmeansCenters", BindingFlags.Instance Or BindingFlags.NonPublic Or BindingFlags.Public)
                Assert.IsNotNull(field)
                Assert.AreEqual(GetType(Excel2007RefEdit), field.FieldType)
                Dim control As New Excel2007RefEdit()
                owner = control
                Return {control}
            Case Else
                Throw New ArgumentException(NameOf(route))
        End Select
    End Function

    Private Shared Function Prepare(controls As Excel2007RefEdit(), payloadRead As System.Action) As WindowsImportOperation
        For index = 0 To controls.Length - 1
            controls(index).Enabled = True
            controls(index).txtAddress.Text = "'[Selected.xlsx]S'!" & SpreadsheetRangeAddress.ColumnLetters(index + 1) & ":" & SpreadsheetRangeAddress.ColumnLetters(index + 1)
        Next
        Dim verify = WindowsInputRanges.CaptureInputContext(controls)
        Dim selections = controls.Select(Function(control) New String() {control.InputAddress()}).ToArray()
        Dim plan = ExcelDnaDataImporter.PlanImportSelections(selections,
            controls.Select(Function(control) True).ToArray(),
            Function(role, address)
                verify()
                Return 3
            End Function)
        Return New WindowsImportOperation(plan.Length,
            Function(index)
                payloadRead()
                Return ExcelDnaDataImporter.ImportPhysicalSelection(controls(index).Address, plan(index),
                    Function(addresses)
                        Dim selection As New SpreadsheetRangeSelection With {.SelectionId = "generation-check"}
                        For Each address In addresses
                            selection.Ranges.Add(SpreadsheetRangeReference.FromAddress(address, "S", "Selected.xlsx"))
                        Next
                        Return ExcelDnaSharedApplicationAdapter.SnapshotSelection(selection,
                            Function(reference) ExcelDnaSharedApplicationAdapter.SnapshotValues(reference,
                                New Object(,) {{"value"}, {10.0}, {30.0}}, Function(row, column) "General", Nothing, SpreadsheetDateSystem.Excel1900))
                    End Function)
            End Function, verify, plan)
    End Function

    <DataTestMethod><DataRow("survival", 0)><DataRow("survival", 1)><DataRow("survival", 2)><DataRow("survival", 3)>
    <DataRow("xyz", 0)><DataRow("xyz", 1)><DataRow("xyz", 2)><DataRow("xyz", 3)><DataRow("xyz", 4)><DataRow("xyz", 5)><DataRow("xyz", 6)>
    <DataRow("centers", 0)>
    Public Sub SameAddressConnectorRebindInAnyActiveRolePreventsFirstPayload(route As String, changedRole As Integer)
        OnSta(Sub()
                  Dim owner As IDisposable = Nothing
                  Dim controls = SelectedControls(route, owner)
                  Using owner
                      Dim reads As Integer
                      Dim operation = Prepare(controls, Sub() reads += 1)
                      Dim selected = controls(changedRole), original = selected.Address
                      Dim inputGeneration = selected.InputGeneration, workbookGeneration = selected.WorkbookGeneration
                      selected.ExcelConnector = Nothing
                      Assert.AreEqual(original, selected.Address)
                      Assert.AreNotEqual(inputGeneration, selected.InputGeneration)
                      Assert.AreNotEqual(workbookGeneration, selected.WorkbookGeneration)
                      Assert.ThrowsException(Of ArgumentException)(Function() operation.Acquire(0))
                      Assert.AreEqual(0, reads)
                  End Using
              End Sub)
    End Sub

    <DataTestMethod><DataRow("survival")><DataRow("xyz")><DataRow("centers")>
    Public Sub SameAddressRebindAfterAcquirePreventsOutputVerification(route As String)
        OnSta(Sub()
                  Dim owner As IDisposable = Nothing
                  Dim controls = SelectedControls(route, owner)
                  Using owner
                      Dim reads As Integer, writes As Integer
                      Dim operation = Prepare(controls, Sub() reads += 1)
                      Dim table = operation.Acquire(0)
                      Assert.AreEqual(3, table.RowCount)
                      Assert.AreEqual(1, table.FirstSourceRow)
                      Assert.AreEqual(10.0, CDbl(table.ObjectMatrix(1, 0)))
                      controls(controls.Length - 1).ExcelConnector = Nothing
                      Assert.ThrowsException(Of ArgumentException)(
                          Sub()
                              operation.Verify()
                              writes += 1
                          End Sub)
                      Assert.AreEqual(1, reads) : Assert.AreEqual(0, writes)
                  End Using
              End Sub)
    End Sub

    <DataTestMethod><DataRow("Ui4KMandLogRank", "PrepareSurvivalImport")><DataRow("Ui3XYZplot", "PreparePlotInputs")>
    <DataRow("Ui11PCA", "PrepareMultivariateInputs")>
    Public Sub CompiledFormPlanningCapturesSharedSelectionGenerations(typeName As String, methodName As String)
        Dim owner = GetType(UiGLM).Assembly.GetType("BESHStatNG." & typeName, True)
        Dim method = owner.GetMethod(methodName, BindingFlags.Instance Or BindingFlags.NonPublic)
        Dim code = method.GetMethodBody().GetILAsByteArray()
        Dim instructions = GetType(OpCodes).GetFields(BindingFlags.Public Or BindingFlags.Static).
            Where(Function(field) field.FieldType Is GetType(OpCode)).Select(Function(field) DirectCast(field.GetValue(Nothing), OpCode)).
            ToDictionary(Function(value) CInt(value.Value) And &HFFFF)
        Dim calls As New List(Of MethodBase), position As Integer
        While position < code.Length
            Dim key As Integer = code(position) : position += 1
            If key = &HFE Then
                key = &HFE00 Or CInt(code(position)) : position += 1
            End If
            Dim instruction = instructions(key), size As Integer
            Select Case instruction.OperandType
                Case OperandType.InlineNone : size = 0
                Case OperandType.ShortInlineBrTarget, OperandType.ShortInlineI, OperandType.ShortInlineVar : size = 1
                Case OperandType.InlineVar : size = 2
                Case OperandType.InlineI8, OperandType.InlineR : size = 8
                Case OperandType.InlineSwitch : size = 4 + 4 * BitConverter.ToInt32(code, position)
                Case Else : size = 4
            End Select
            If instruction.OperandType = OperandType.InlineMethod Then calls.Add(method.Module.ResolveMethod(BitConverter.ToInt32(code, position)))
            position += size
        End While
        Assert.AreEqual(1, calls.Where(Function(callSite) callSite.DeclaringType Is GetType(WindowsInputRanges) AndAlso callSite.Name = "CaptureInputContext").Count())
    End Sub
End Class
