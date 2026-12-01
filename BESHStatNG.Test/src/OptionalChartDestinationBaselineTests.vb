Option Explicit On
Option Strict On
Imports System
Imports BESHStatNG
Imports BESHStatNG.Core
Imports BESHStatNG.AppInfrastructure
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class OptionalChartDestinationBaselineTests
    <DataTestMethod><DataRow(1)><DataRow(2)>
    Public Sub RealFormCaptureDoesNotReadDisabledBlankOutput(kind As Integer)
        Assert.IsNull(AppGlobals.app)
        Using form As New UibyID(HelpTopic.NormalityTests)
            form.ckKolmogorovSmirnov.Checked = True
            form.optByColumn.Checked = True : form.optByID.Checked = False
            form.optWorksheet.Checked = kind = 1 : form.optWorkbook.Checked = kind = 2
            form.RefEdit2.txtAddress.Text = "'Sheet9'!G:G"
            form.RefEditOutput.txtAddress.Text = ""
            form.RefEditOutput.Enabled = False
            form.RefEditOutput.InputWorksheetName = Function() "Sheet9"
            Dim reads = 0, book As New Object
            form.OptionalChartOperationsFactory = Function() New OptionalChartCaptureOperations With {
                .CreateLifecycle = Function(outputOnly) New WindowsDocumentLifecycle,
                .CaptureSources = Sub(document, sources, firstRequired)
                    sources.Add(document.Watch(Function() New DocumentLifecycleSnapshot("selected data", "Sheet9 identity", "Sheet9")))
                End Sub,
                .SourceWorkbook = Function() book,
                .ReadOutputAddress = Function()
                    reads += 1
                    Return form.RefEditOutput.OutputAddress()
                End Function,
                .ResolveOutput = Function(address)
                    Assert.Fail("Disabled output must not resolve a workbook or worksheet.")
                    Return Nothing
                End Function,
                .ObserveDestination = Function(targetBook, targetSheet) New DocumentLifecycleSnapshot("selected data", Nothing, Nothing),
                .AttachInputEvents = Sub(guard) guard.AttachDetach(Sub() Return)}
            Using guard = form.BeginOptionalChartRun()
                guard.EnsureCurrent()
                Assert.AreEqual(0, reads)
                Assert.AreEqual(kind, form.CapturedOptionalDestination.Kind)
                Assert.IsNull(form.CapturedOptionalDestination.Address)
                Assert.IsNull(form.CapturedOptionalDestination.Worksheet)
                If kind = 1 Then
                    Assert.AreSame(book, form.CapturedOptionalDestination.Workbook)
                Else
                    Assert.IsNull(form.CapturedOptionalDestination.Workbook)
                End If
            End Using
            form.EndOptionalChartRun()
            Assert.IsNull(form.CapturedOptionalDestination)
        End Using
    End Sub

    <TestMethod>
    Public Sub ActualDisabledOutputValidatorStillRejectsBlankAndWholeColumn()
        Using form As New UibyID(HelpTopic.NormalityTests)
            form.RefEditOutput.InputWorksheetName = Function() "Sheet9"
            For Each selectedText As String In {"", "J:J", "$J$1:$J$1048576"}
                form.RefEditOutput.txtAddress.Text = selectedText
                Dim errorState = Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() form.RefEditOutput.OutputAddress())
                StringAssert.Contains(errorState.Message, "A whole column is not an output destination.")
            Next
        End Using
    End Sub
End Class
