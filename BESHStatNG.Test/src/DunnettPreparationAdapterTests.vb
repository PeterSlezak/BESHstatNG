Option Strict On
Imports BESHStatNG.Core
Imports BESHStatNG.Core.parametric
Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Windows.Forms
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Core.AppInfrastructure, BESHStatNG.AppInfrastructure
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class DunnettPreparationAdapterTests
    Private Class DunnettFaultReporter
        Implements IErrorReporter
        Public Property LastException As Exception
        Public Property ThrowRequested As Boolean
        Public Property ShowRequested As Boolean
        Public Sub LogAndThrow(err As Exception, Optional bThrow As Boolean=True, Optional bShowMsg As Boolean=False, Optional context As String=Nothing) Implements IErrorReporter.LogAndThrow
            LastException=err : ThrowRequested=bThrow : ShowRequested=bShowMsg
        End Sub
    End Class
    <TestMethod>
    Public Sub UnexpectedDesignerLoadFaultUsesTheExistingErrorReporter()
        Dim saved=CoreServices.Errors, reporter As New DunnettFaultReporter
        Try
            CoreServices.Errors=reporter
            Using form As New UibyID(HelpTopic.OneWayANOVA)
                form.ckDunnett.Checked=True
                form.DunnettChoiceAcquisition=Function(ByRef errorText As String)
                                                    Throw New InvalidOperationException("injected acquisition fault")
                                                End Function
                ClickLoad(form)
                Assert.IsInstanceOfType(reporter.LastException,GetType(InvalidOperationException))
                Assert.IsFalse(reporter.ThrowRequested)
                Assert.IsTrue(reporter.ShowRequested)
                Assert.AreEqual(0,form.cmbDunnettControl.Items.Count)
                Assert.IsTrue(form.btDunnettChoices.Enabled)
            End Using
        Finally
            CoreServices.Errors=saved
        End Try
    End Sub
    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub AutomaticChartRequestRetainsTablesWhenInferenceOrSceneIsUnavailable(geometryOnly As Boolean)
        Dim data As New MultiGroupsUnpairedData With {.X=If(geometryOnly,{New Double(){1,2,3},New Double(){3,4,5,6}},{New Double(){1,1,1},New Double(){2,2,2}}),.varNames={If(geometryOnly,New String("L"c,241),"T"),"C"}}
        Dim captured=WindowsAnovaWorkflowAdapter.CaptureDunnettInput(data)
        Using form As New UibyID(HelpTopic.OneWayANOVA)
            form.DunnettChoiceAcquisition=Function(ByRef message As String) captured
            form.ckDunnett.Checked=True : ClickLoad(form) : form.cmbDunnettControl.SelectedIndex=1
            Dim options=form.CreateDunnettGuiOptions()
            Assert.IsTrue(options.SimultaneousCiPlot)
            Dim workflow=WindowsAnovaWorkflowAdapter.AnalyzeGrouped(data,New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova,dunnett:=options))
            Assert.IsFalse(workflow.Dunnett.Scene.Available)
            Dim chartDiagnostic=""
            Assert.IsNull(DunnettMcp.Prepare(workflow.Dunnett.Result,chartDiagnostic))
            Assert.IsFalse(String.IsNullOrWhiteSpace(chartDiagnostic))
            Assert.AreEqual(geometryOnly,workflow.Dunnett.Result.Available)
            Assert.AreEqual(If(geometryOnly,2,1),workflow.Dunnett.Tables.Count)
            Assert.IsFalse(String.IsNullOrWhiteSpace(workflow.Dunnett.Scene.Diagnostic))
            Dim surface As New DunnettPlotAdapterTests.DunnettPlotRecorder
            Assert.AreEqual(0,DunnettPlotRenderer.Render(workflow.Dunnett.Scene,314,987,surface))
            Assert.AreEqual(0,surface.Created.Count)
        End Using
    End Sub
    <TestMethod>
    Public Sub BalancedDunnettWithAnExtremeContrastPublishesNumericProbabilityAndAllChartLabels()
        ' Synthetic groups with 25 observations each, unit contrast SE, and repeated values.
        Dim means = {0.0, -1.3863789193517557, -4.945612583940112, 5.226906857431773, -3.978304725096341,
                     16.088310233885277, -3.9840454245553536, -4.848020693136883, -4.084507665088091}
        Dim data As New MultiGroupsUnpairedData With {
            .X = means.Select(Function(mean) Enumerable.Repeat(mean + Math.Sqrt(12.5), 12).
                Concat(Enumerable.Repeat(mean - Math.Sqrt(12.5), 12)).Concat({mean}).ToArray()).ToArray(),
            .varNames = means.Select(Function(mean, index) "Group " & index.ToString()).ToArray()}
        Using form As New UibyID(HelpTopic.OneWayANOVA)
            form.DunnettChoiceAcquisition = Function(ByRef message As String) WindowsAnovaWorkflowAdapter.CaptureDunnettInput(data)
            form.ckDunnett.Checked = True
            ClickLoad(form)
            form.cmbDunnettControl.SelectedIndex = 0
            Dim options As New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova, dunnett:=form.CreateDunnettGuiOptions())
            Dim workflow = WindowsAnovaWorkflowAdapter.AnalyzeGrouped(data, options)
            Dim result = workflow.Dunnett.Result
            Assert.IsTrue(result.Available, result.Diagnostic)
            Assert.AreEqual(216.0, result.DegreesOfFreedom)
            Assert.AreEqual(12.5, result.MeanSquareError, 0.000000000001)
            Assert.AreEqual("Group 0", result.Control.Label)
            Assert.AreEqual(8, result.Comparisons.Length)
            Const expected As Double = 6.63637108588E-38
            Dim writer As New DunnettPreparationWriter()
            Dim report As New ProcessListofResultTables(workflow.Dunnett.Tables.Select(Function(table) table.ToLegacyTable()).ToList())
            report.writeToSheet(writer, True)
            Dim cells = writer.Blocks.SelectMany(Function(block) block.Model.Values.Cast(Of Object)()).OfType(Of Double)().ToArray()
            Assert.IsTrue(cells.Any(Function(value) value > 0 AndAlso Math.Abs(value - expected) < expected * 0.000001))
            Dim diagnostic As String = ""
            Dim chart = DunnettMcp.Prepare(result, diagnostic)
            Assert.IsNotNull(chart, diagnostic)
            Assert.AreEqual(8, chart.Labels.Length)
            Assert.IsTrue(chart.Labels.All(Function(label) label.Contains("vs Group 0")))
            CollectionAssert.AreEqual(result.Comparisons.Select(Function(row) row.Lower).ToArray(), chart.LowerLimits)
            CollectionAssert.AreEqual(result.Comparisons.Select(Function(row) row.Upper).ToArray(), chart.UpperLimits)
            Assert.AreEqual(7, DunnettMcp.MarkerStyles(result).Where(
                Function(marker) marker = CInt(Microsoft.Office.Interop.Excel.XlMarkerStyle.xlMarkerStyleSquare)).Count())
        End Using
    End Sub

    Private Class DunnettPreparationWriter
        Inherits ExcelDnaResultWriter
        Public ReadOnly Blocks As New List(Of ResultTableOutputBlock)
        Public Sub New()
            MyBase.New(31,7)
        End Sub
        Friend Overrides Sub EnsureOutputWorksheet()
        End Sub
        Friend Overrides Sub WriteNativeOutputBlock(block As ResultTableOutputBlock, presentation As ResultTablePresentationIntent, numberFormat As String, alpha As Double?, autoFit As Boolean, Optional bounds As OutputRectangle = Nothing)
            Blocks.Add(block)
        End Sub
    End Class
    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub ActualWideAndLongProducersUseOneControlAndTheRealWriter(byId As Boolean)
        Dim data As MultiGroupsUnpairedData, errorText As String=""
        If byId Then
            Dim imported As New DataObj
            imported.DataImportRawMatrix(New Object(,){{"T",3},{"C",1},{"T",4},{"C",2},{"T",6},{"C",3},{"C",4}}, {"Group","Value"}, firstSourceRow:=101, CharCols:=0)
            data=WindowsUnivariateInputAdapter.SelectById(imported,errorText)
        Else
            Dim t As New DataObj, c As New DataObj
            t.DataImportRawMatrix(New Object(,){{3},{4},{6}}, {"T"},firstSourceRow:=101)
            c.DataImportRawMatrix(New Object(,){{1},{2},{3},{4}}, {"C"},firstSourceRow:=101)
            data=WindowsUnivariateInputAdapter.SelectColumns({t,c},errorText)
        End If
        Assert.IsNotNull(data,errorText)
        Dim captured=WindowsAnovaWorkflowAdapter.CaptureDunnettInput(data)
        Dim guiOptions As DunnettOptions
        Using form As New UibyID(HelpTopic.OneWayANOVA)
            form.DunnettChoiceAcquisition=Function(ByRef message As String) captured
            form.ckDunnett.Checked=True
            ClickLoad(form)
            form.cmbDunnettControl.SelectedIndex=1
            guiOptions=form.CreateDunnettGuiOptions()
        End Using
        Dim options=New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova,dunnett:=guiOptions,descriptive:=True)
        Dim workflow=WindowsAnovaWorkflowAdapter.AnalyzeGrouped(data,options)
        Assert.IsTrue(workflow.Dunnett.Scene.Available)
        Assert.AreSame(workflow.Dunnett.Result,workflow.Dunnett.Scene.Source)
        Assert.AreEqual(5.0,workflow.Dunnett.Result.DegreesOfFreedom)
        Assert.AreEqual(3,workflow.Dunnett.Result.Comparisons(0).Group.Count)
        Assert.AreEqual(4,workflow.Dunnett.Result.Control.Count)
        Assert.AreEqual(1.833333333333333,workflow.Dunnett.Result.Comparisons(0).Difference,1.0E-12)
        Dim tables=workflow.LegacyAnalysis.Tables.Select(Function(model) New AnovaReportTableForTest(model)).ToList()
        Dim supplements=WindowsAnovaWorkflowAdapter.PrepareSupplements(data,options).Tables
        supplements.InsertRange(0,workflow.Dunnett.Tables.Select(Function(t) t.ToLegacyTable()))
        Dim writer As New DunnettPreparationWriter
        Dim process As New ProcessListofResultTables(supplements)
        Assert.AreEqual(13,process.TotCols)
        process.writeToSheet(writer,True)
        Assert.AreEqual(31,writer.Blocks(0).StartRow)
        Assert.AreEqual(7,writer.Blocks(0).StartColumn)
        Assert.IsTrue(writer.Blocks.Any(Function(b) b.StartRow>31))
        Assert.IsTrue(supplements.Last().returnSelf().Cast(Of Object)().Any(Function(v) If(TryCast(v,String),"").Contains("Mean")))
        Dim drawing As New DunnettMcpFollowupTests.DunnettPlotShape, diagnostic=""
        Dim chartData=DunnettMcp.Prepare(workflow.Dunnett.Result,diagnostic)
        Assert.IsNotNull(chartData,diagnostic)
        graphics.MultipleComparisonPlotExcel.RenderMcp(chartData,314,DunnettPlotRenderer.NextTop(987,1300,1600),560,Function() drawing)
        Assert.AreEqual(2,drawing.Chart.Collection.Count)
    End Sub
    'Retains a strongly typed capture of the unchanged primary output without native Excel.
    Private Class AnovaReportTableForTest
        Public Sub New(model As ResultTableOutputModel)
            Me.Model=model
        End Sub
        Public ReadOnly Property Model As ResultTableOutputModel
    End Class
    <TestMethod>
    Public Sub ActualDesignerInitializationIsOffEmptyAndUnavailableForOtherMethods()
        Using form As New UibyID(HelpTopic.OneWayANOVA)
            Assert.IsFalse(form.ckDunnett.Checked)
            Assert.AreEqual(-1,form.cmbDunnettControl.SelectedIndex)
            Assert.AreEqual(0,form.cmbDunnettControl.Items.Count)
            Assert.AreEqual(ComboBoxStyle.DropDownList,form.cmbDunnettControl.DropDownStyle)
            Assert.IsFalse(form.cmbDunnettControl.Enabled)
            Assert.IsFalse(form.btDunnettChoices.Enabled)
            Assert.AreSame(form.grpANOVA1MCP,form.ckDunnett.Parent)
            Assert.AreSame(form.grpANOVA1MCP,form.cmbDunnettControl.Parent)
            Assert.AreSame(form.grpANOVA1MCP,form.btDunnettChoices.Parent)
            Assert.AreEqual(1,form.Controls.Find("ckDunnett",True).Length)
            Assert.AreEqual(1,form.Controls.Find("cmbDunnettControl",True).Length)
            Assert.AreEqual(1,form.Controls.Find("btDunnettChoices",True).Length)
            Assert.IsNull(form.CreateDunnettGuiOptions())
        End Using
        Using form As New UibyID(HelpTopic.KruskalWallisTest)
            form.ckDunnett.Checked=True
            Assert.IsFalse(form.ckDunnett.Enabled)
            Assert.IsFalse(form.btDunnettChoices.Enabled)
            Assert.IsNull(form.CreateDunnettGuiOptions())
        End Using
    End Sub

    'Raise the actual Designer button's Click event without showing a window or connecting Excel.
    Friend Shared Sub ClickLoad(form As UibyID)
        GetType(Control).GetMethod("OnClick",Reflection.BindingFlags.Instance Or Reflection.BindingFlags.NonPublic).Invoke(form.btDunnettChoices,{System.EventArgs.Empty})
    End Sub
    Private Shared Function DunnettInput() As AssumptionReportInput
        Return New AssumptionReportInput({New Double(){1,2,3},New Double(){4,5,6},New Double(){2,3,4}},{"","same","same"})
    End Function
    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub InvalidationDuringAcquisitionCannotRepopulateAnOldRequest(disable As Boolean)
        Using form As New UibyID(HelpTopic.OneWayANOVA)
            form.ckDunnett.Checked=True
            Dim calls=0
            form.DunnettChoiceAcquisition=Function(ByRef errorText As String)
                                                calls+=1
                                                ClickLoad(form) 'Reentrant button event is ignored while loading.
                                                If disable Then
                                                    form.ckDunnett.Checked=False
                                                Else
                                                    form.RefEdit2.txtAddress.Text="changed during acquisition"
                                                End If
                                                Return DunnettInput()
                                            End Function
            form.DunnettChoiceFault=Sub(ex) Assert.Fail(ex.ToString())
            ClickLoad(form)
            Assert.AreEqual(1,calls)
            Assert.AreEqual(0,form.cmbDunnettControl.Items.Count)
            Assert.AreEqual(-1,form.cmbDunnettControl.SelectedIndex)
            Assert.AreEqual(Not disable,form.btDunnettChoices.Enabled)
        End Using
    End Sub
    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub LoaderUsesActualInputRoleValidationWithoutCheckingOutput(byId As Boolean)
        Using form As New UibyID(HelpTopic.OneWayANOVA)
            form.optByID.Checked=byId : form.optByColumn.Checked=Not byId
            form.RefEdit1.txtAddress.Text="Sheet1!A1:A5"
            form.RefEdit2.txtAddress.Text=If(byId,"Sheet1!B1:B5","Sheet1!A1:C5")
            form.optOutputRange.Checked=True
            form.RefEditOutput.txtAddress.Text="INVALID OUTPUT MUST NOT BE CHECKED"
            Dim addresses As New List(Of String), columns As New List(Of Boolean)
            form.DunnettInputReferenceCheck=Function(address,singleColumn)
                                                  addresses.Add(address) : columns.Add(singleColumn)
                                                  Return False
                                              End Function
            Assert.IsFalse(form.ValidateDunnettInputReferences())
            Assert.AreEqual(If(byId,2,1),addresses.Count)
            Assert.IsFalse(addresses.Any(Function(a) a.Contains("INVALID OUTPUT")))
            Assert.IsTrue(columns.All(Function(c) c=byId))
            'Actual default acquisition must stop before workbook access on invalid references.
            Dim faults As New List(Of Exception)
            form.DunnettChoiceFault=Sub(ex) faults.Add(ex)
            form.DunnettInputReferenceCheck=Function(address,singleColumn) True
            form.ckDunnett.Checked=True
            ClickLoad(form)
            Assert.AreEqual(1,faults.Count)
            Assert.IsInstanceOfType(faults(0),GetType(ArgumentException))
            Assert.AreEqual(0,form.cmbDunnettControl.Items.Count)
            Assert.IsTrue(form.btDunnettChoices.Enabled)
            faults.Clear()
            form.optByID.Checked=False : form.optByColumn.Checked=False
            ClickLoad(form)
            Assert.AreEqual(1,faults.Count)
            Assert.AreEqual("Select one input layout.",faults(0).Message)
        End Using
    End Sub
    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub DesignerEventLoadsOnceWithoutOutputOrPreselectionAndRunRequestsChart(byId As Boolean)
        Using form As New UibyID(HelpTopic.OneWayANOVA)
            form.grpANOVA1MCP.Enabled=True
            form.optByID.Checked=byId : form.optByColumn.Checked=Not byId
            Dim calls=0, input=DunnettInput()
            form.DunnettChoiceAcquisition=Function(ByRef errorText As String)
                                                calls+=1
                                                Assert.AreEqual(0,form.cmbDunnettControl.Items.Count)
                                                Assert.AreEqual(-1,form.cmbDunnettControl.SelectedIndex)
                                                Return input
                                            End Function
            form.DunnettChoiceFault=Sub(ex) Assert.Fail(ex.ToString())
            ClickLoad(form) : Assert.AreEqual(0,calls)
            form.ckDunnett.Checked=True
            form.grpANOVA1MCP.Enabled=False
            ClickLoad(form) : Assert.AreEqual(0,calls,"Disabled busy-state parent blocks acquisition.")
            form.grpANOVA1MCP.Enabled=True
            ClickLoad(form)
            Assert.AreEqual(1,calls,"One Designer event registration and one acquisition.")
            Assert.AreEqual(3,form.cmbDunnettControl.Items.Count)
            Assert.AreEqual(-1,form.cmbDunnettControl.SelectedIndex)
            Assert.ThrowsException(Of ArgumentException)(Function() form.CreateDunnettGuiOptions())
            form.cmbDunnettControl.SelectedIndex=1
            Dim options=form.CreateDunnettGuiOptions()
            Assert.IsTrue(options.SimultaneousCiPlot)
            Assert.AreEqual(1,options.Control.Ordinal)
            options.Validate(input,0.05)
            Assert.IsFalse(New DunnettOptions(options.Control).SimultaneousCiPlot,"Common programmatic default stays table-only.")
            Dim changed=New AssumptionReportInput({New Double(){1,2,30},New Double(){4,5,6},New Double(){2,3,4}},{"","same","same"})
            Assert.ThrowsException(Of ArgumentException)(Sub() form.ValidateDunnettGuiRequest(options,changed,0.05))
            Assert.AreEqual(0,form.cmbDunnettControl.Items.Count)
            ClickLoad(form) : form.cmbDunnettControl.SelectedIndex=1
            options=form.CreateDunnettGuiOptions()
            Dim otherSource=New AssumptionReportInput(input.Groups,input.Names,{New UnivariateObservationSource(0,0,1,1,1,1,"other-book","sheet-id","Sheet1","A1")})
            Assert.ThrowsException(Of ArgumentException)(Sub() form.ValidateDunnettGuiRequest(options,otherSource,0.05))
            Assert.AreEqual(0,form.cmbDunnettControl.Items.Count)
            form.ckDunnett.Checked=False
            Assert.AreEqual(0,form.cmbDunnettControl.Items.Count)
            Assert.IsNull(form.CreateDunnettGuiOptions())
            form.ckDunnett.Checked=True
            Assert.AreEqual(-1,form.cmbDunnettControl.SelectedIndex)
            ClickLoad(form) : form.cmbDunnettControl.SelectedIndex=1
            form.RefEdit1.txtAddress.Text="changed grouping"
            Assert.AreEqual(0,form.cmbDunnettControl.Items.Count)
            ClickLoad(form) : form.cmbDunnettControl.SelectedIndex=1
            form.RefEdit2.txtAddress.Text="changed values"
            Assert.AreEqual(0,form.cmbDunnettControl.Items.Count)
            ClickLoad(form) : form.cmbDunnettControl.SelectedIndex=1
            form.optByID.Checked=Not byId : form.optByColumn.Checked=byId
            Assert.AreEqual(0,form.cmbDunnettControl.Items.Count)
        End Using
    End Sub
    <DataTestMethod>
    <DataRow("nothing")> <DataRow("empty-error")> <DataRow("whitespace-error")>
    <DataRow("import-error")> <DataRow("missing-reference")> <DataRow("malformed-reference")>
    <DataRow("none")> <DataRow("one")> <DataRow("empty-group")> <DataRow("nonfinite")>
    <DataRow("unexpected")>
    Public Sub DesignerLoadFailureClearsPriorIdentityReportsAndAllowsRetry(failure As String)
        Using form As New UibyID(HelpTopic.OneWayANOVA)
            form.ckDunnett.Checked=True
            form.DunnettChoiceAcquisition=Function(ByRef errorText As String) DunnettInput()
            ClickLoad(form) : form.cmbDunnettControl.SelectedIndex=1
            Dim faults As New List(Of Exception)
            form.DunnettChoiceFault=Sub(ex) faults.Add(ex)
            form.DunnettChoiceAcquisition=Function(ByRef errorText As String)
                                                Assert.AreEqual(0,form.cmbDunnettControl.Items.Count)
                                                Select Case failure
                                                    Case "unexpected" : Throw New InvalidOperationException("acquisition fault")
                                                    Case "missing-reference", "malformed-reference" : Throw New ArgumentException("Select valid input ranges.")
                                                    Case "none" : Return New AssumptionReportInput({}, {})
                                                    Case "one" : Return New AssumptionReportInput({New Double(){1,2}}, {"one"})
                                                    Case "empty-group" : Return New AssumptionReportInput({New Double(){1,2},New Double(){}}, {"A","B"})
                                                    Case "nonfinite" : Return New AssumptionReportInput({New Double(){1,2},New Double(){Double.NaN}}, {"A","B"})
                                                    Case "whitespace-error" : errorText="   "
                                                    Case "empty-error" : errorText=""
                                                    Case "import-error" : errorText="Invalid grouped input."
                                                End Select
                                                Return Nothing
                                            End Function
            ClickLoad(form)
            Assert.AreEqual(1,faults.Count)
            Assert.IsFalse(String.IsNullOrWhiteSpace(faults(0).Message))
            Assert.AreEqual(failure="unexpected",TypeOf faults(0) Is InvalidOperationException)
            Assert.AreEqual(0,form.cmbDunnettControl.Items.Count)
            Assert.AreEqual(-1,form.cmbDunnettControl.SelectedIndex)
            Assert.IsTrue(form.ckDunnett.Checked)
            Assert.IsTrue(form.btDunnettChoices.Enabled)
            Assert.ThrowsException(Of ArgumentException)(Function() form.CreateDunnettGuiOptions())
            form.DunnettChoiceAcquisition=Function(ByRef errorText As String) DunnettInput()
            ClickLoad(form)
            Assert.AreEqual(3,form.cmbDunnettControl.Items.Count)
            Assert.AreEqual(-1,form.cmbDunnettControl.SelectedIndex)
        End Using
    End Sub
    <TestMethod>
    Public Sub ActualCapturedAdapterRunsOnWorkerAndPropagatesCancellation()
        Dim data As New MultiGroupsUnpairedData With {.X={New Double(){1,2,3},New Double(){3,4,5,6}},.varNames={"C","T"}}
        Dim captured=WindowsAnovaWorkflowAdapter.CaptureDunnettInput(data)
        Dim options=New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova,dunnett:=New DunnettOptions(DunnettControlSelection.Choices(captured)(0)))
        data.X(0)(0)=1000
        Dim task=System.Threading.Tasks.Task.Run(Function() WindowsAnovaWorkflowAdapter.AnalyzeCapturedGrouped(captured,options))
        Dim result=task.GetAwaiter().GetResult()
        Assert.IsTrue(result.Dunnett.Result.Available)
        Assert.AreEqual(2.5,result.Dunnett.Result.Comparisons(0).Difference)
        Dim token As New System.Threading.CancellationToken(True), cancelled=False
        Try
            System.Threading.Tasks.Task.Run(Function() WindowsAnovaWorkflowAdapter.AnalyzeCapturedGrouped(captured,options,token)).GetAwaiter().GetResult()
        Catch ex As OperationCanceledException
            cancelled=True : Assert.AreEqual(token,ex.CancellationToken)
        End Try
        Assert.IsTrue(cancelled)
    End Sub
End Class
