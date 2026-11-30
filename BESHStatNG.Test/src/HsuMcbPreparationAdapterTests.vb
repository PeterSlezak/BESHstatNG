Option Strict On
Imports BESHStatNG.Core
Imports System
Imports System.Linq
Imports System.Collections.Generic
Imports System.Windows.Forms
Imports System.Xml.Linq
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Core.parametric
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class HsuMcbPreparationAdapterTests
    <TestMethod>
    Public Sub ActualDesignerDirectionPolicyIsIndependentOffByDefaultAndUsesOneInstance()
        Using form As New UibyID(HelpTopic.OneWayANOVA)
            Assert.IsFalse(form.ckHsuMcb.Checked)
            Assert.AreEqual(0,form.cmbHsuMcbBest.SelectedIndex)
            Assert.AreEqual("Highest mean is best",form.cmbHsuMcbBest.SelectedItem)
            Assert.IsFalse(form.cmbHsuMcbBest.Enabled)
            Assert.AreEqual(ComboBoxStyle.DropDownList,form.cmbHsuMcbBest.DropDownStyle)
            Assert.IsNull(form.CreateHsuMcbGuiOptions())
            Assert.AreEqual(1,form.Controls.Find("ckHsuMcb",True).Length)
            Assert.AreEqual(1,form.Controls.Find("cmbHsuMcbBest",True).Length)
            Assert.AreSame(form.grpANOVA1MCP,form.ckHsuMcb.Parent)
            Assert.IsTrue(form.cmbHsuMcbBest.Bottom<form.grpANOVA1MCP.Height)
            Assert.IsTrue(form.grpANOVA1MCP.Bottom<=form.TabPage_Options.Height)
            'WinForms applies font/DPI autoscaling in managed construction. Compare
            'live alignment/bounds; the receipt also pins every old Designer assignment.
            Assert.AreEqual(form.ckTukey.Left,form.cmbDunnettControl.Left)
            Assert.AreEqual(form.ckLSD.Left,form.cmbHsuMcbBest.Left)
            Assert.AreEqual(form.cmbDunnettControl.Top,form.btDunnettChoices.Top)
            Assert.IsTrue(form.btDunnettChoices.Right<form.grpANOVA1MCP.Width)
            Assert.IsTrue(form.ckHsuMcb.TabIndex>form.btDunnettChoices.TabIndex)
            form.ckHsuMcb.Checked=True
            Assert.IsTrue(form.cmbHsuMcbBest.Enabled)
            Assert.IsTrue(form.CreateHsuMcbGuiOptions().SimultaneousBoundPlot)
            Assert.AreEqual(BestDirection.HighestMean,form.CreateHsuMcbGuiOptions().Direction)
            Assert.IsNull(form.CreateDunnettGuiOptions())
            form.cmbHsuMcbBest.SelectedIndex=1
            Dim captured=form.CreateHsuMcbGuiOptions()
            Assert.AreEqual(BestDirection.LowestMean,captured.Direction)
            form.cmbHsuMcbBest.SelectedIndex=0
            Assert.AreEqual(BestDirection.LowestMean,captured.Direction)
            form.ckHsuMcb.Checked=False : Assert.IsNull(form.CreateHsuMcbGuiOptions())
            Assert.IsFalse(form.cmbHsuMcbBest.Enabled)
            form.ckHsuMcb.Checked=True : form.cmbHsuMcbBest.SelectedIndex=-1
            Assert.ThrowsException(Of ArgumentException)(Sub() form.CreateHsuMcbGuiOptions())
        End Using
        For Each kind In {HelpTopic.KruskalWallisTest,HelpTopic.DescriptiveStatistics}
            Using form As New UibyID(kind)
                form.ckHsuMcb.Checked=True
                Assert.IsFalse(form.ckHsuMcb.Enabled)
                Assert.IsFalse(form.cmbHsuMcbBest.Enabled)
                Assert.IsNull(form.CreateHsuMcbGuiOptions())
            End Using
        Next
    End Sub
    <DataTestMethod> <DataRow(False,True)> <DataRow(True,True)> <DataRow(False,False)> <DataRow(True,False)>
    Public Sub ScreenshotRealWholeAndBoundedAcquisitionFeedsMcbAndPreservesOrdinaryAnova(wide As Boolean,highest As Boolean)
        Dim all As New List(Of AnovaGroupedWorkflowResult)
        For Each whole In {False,True}
            Using form As New UibyID(HelpTopic.OneWayANOVA)
                Dim reader=DunnettInputFollowupTests.Screenshot(wide),message=""
                form.GroupedRangeReader=reader
                form.optByColumn.Checked=wide : form.optByID.Checked=Not wide
                form.RefEdit1.txtAddress.Text=If(whole,"'Sheet7'!$B:$B","'Sheet7'!B1:B19")
                form.RefEdit2.txtAddress.Text=If(wide,If(whole,"'Sheet7'!$A:$C","'Sheet7'!A1:C7"),If(whole,"'Sheet7'!$A:$A","'Sheet7'!A1:A19"))
                Dim data=form.getDataMultipleGroups(message)
                Assert.IsNotNull(data,message)
                Dim input=WindowsAnovaWorkflowAdapter.CaptureDunnettInput(data)
                Assert.AreEqual(If(wide,7,19),reader.MaxReadRows)
                form.ckHsuMcb.Checked=True : form.cmbHsuMcbBest.SelectedIndex=If(highest,0,1)
                Dim options As New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova,Nothing,form.CreateHsuMcbGuiOptions(),tukey:=True)
                Dim workflow=WindowsAnovaWorkflowAdapter.AnalyzeCapturedGrouped(input,options)
                Dim off=WindowsAnovaWorkflowAdapter.AnalyzeCapturedGrouped(input,New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova,tukey:=True))
                Assert.AreEqual(15.0,workflow.HsuMcb.Result.DegreesOfFreedom)
                Assert.AreEqual(306238.0/45,workflow.HsuMcb.Result.MeanSquareError,1e-9)
                Assert.AreEqual(3,workflow.HsuMcb.Result.Comparisons.Count)
                Assert.IsNull(workflow.Dunnett)
                For i=0 To off.LegacyAnalysis.Tables.Count-1
                    CollectionAssert.AreEqual(off.LegacyAnalysis.Tables(i).Values,workflow.LegacyAnalysis.Tables(i).Values)
                Next
                all.Add(workflow)
                Dim x As New XElement("MCB-acquisition",New XAttribute("wide",wide),New XAttribute("whole",whole),New XAttribute("direction",CInt(options.HsuMcb.Direction)),New XAttribute("df",workflow.HsuMcb.Result.DegreesOfFreedom),New XAttribute("mse",workflow.HsuMcb.Result.MeanSquareError),reader.Reads.Select(Function(a) New XElement("read",a)))
                For Each row In workflow.HsuMcb.Result.Comparisons
                    x.Add(New XElement("row",New XAttribute("id",row.Group.Id),New XAttribute("n",row.Group.Count),New XAttribute("mean",row.Group.Mean),New XAttribute("estimate",row.Estimate),New XAttribute("lower",row.Lower),New XAttribute("upper",row.Upper),New XAttribute("retained",row.Retained)))
                Next
                DunnettInputFollowupTests.Capture("MCB-input-" & wide & "-" & whole & "-" & highest,x)
            End Using
        Next
        For i=0 To all(0).Input.Groups.Length-1
            CollectionAssert.AreEqual(all(0).Input.Groups(i),all(1).Input.Groups(i))
            Dim a=all(0).HsuMcb.Result.Comparisons(i),b=all(1).HsuMcb.Result.Comparisons(i)
            CollectionAssert.AreEqual(New Double(){a.Estimate,a.Lower,a.Upper,a.CandidateMargin},New Double(){b.Estimate,b.Lower,b.Upper,b.CandidateMargin})
            Assert.AreEqual(a.Retained,b.Retained)
        Next
    End Sub
    Private Class Writer
        Inherits ExcelDnaResultWriter
        Public ReadOnly Blocks As New List(Of ResultTableOutputBlock)
        Public Sub New()
            MyBase.New(31,7)
        End Sub
        Friend Overrides Sub EnsureOutputWorksheet()
        End Sub
        Friend Overrides Sub WriteNativeOutputBlock(block As ResultTableOutputBlock,presentation As ResultTablePresentationIntent,numberFormat As String,alpha As Double?,autoFit As Boolean,Optional bounds As OutputRectangle=Nothing)
            Blocks.Add(block)
        End Sub
    End Class
    <DataTestMethod> <DataRow(False,False)> <DataRow(False,True)> <DataRow(True,False)> <DataRow(True,True)>
    Public Sub ActualGuiOptionsSupportNeitherEitherBothAndRecordingWriter(dunnett As Boolean,mcb As Boolean)
        Dim data As New MultiGroupsUnpairedData With {.X={New Double(){1,2,3},New Double(){4,5,6}},.varNames={"duplicate","duplicate"}}
        Dim input=WindowsAnovaWorkflowAdapter.CaptureDunnettInput(data)
        Using form As New UibyID(HelpTopic.OneWayANOVA)
            form.ckHsuMcb.Checked=mcb
            If dunnett Then
                form.DunnettChoiceAcquisition=Function(ByRef message As String) input
                form.ckDunnett.Checked=True : DunnettPreparationAdapterTests.ClickLoad(form)
                form.cmbDunnettControl.SelectedIndex=1
            End If
            Dim options As New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova,form.CreateDunnettGuiOptions(),form.CreateHsuMcbGuiOptions(),descriptive:=True,tukey:=True)
            Dim result=WindowsAnovaWorkflowAdapter.AnalyzeCapturedGrouped(input,options)
            Assert.AreEqual(dunnett,result.Dunnett IsNot Nothing) : Assert.AreEqual(mcb,result.HsuMcb IsNot Nothing)
            Dim supplements=WindowsAnovaWorkflowAdapter.PrepareSupplements(data,options).Tables
            Dim baselineColumns=(New ProcessListofResultTables(supplements)).TotCols
            Dim tables As New List(Of ResultTable)
            If result.Dunnett IsNot Nothing Then tables.AddRange(result.Dunnett.Tables.Select(Function(t) t.ToLegacyTable()))
            If result.HsuMcb IsNot Nothing Then tables.AddRange(result.HsuMcb.Tables.Select(Function(t) t.ToLegacyTable()))
            tables.AddRange(supplements)
            Dim process As New ProcessListofResultTables(tables),writer As New Writer
            process.writeToSheet(writer,True)
            Assert.AreEqual(31,writer.Blocks(0).StartRow) : Assert.AreEqual(7,writer.Blocks(0).StartColumn)
            Assert.AreEqual(Math.Max(baselineColumns,If(dunnett,13,If(mcb,11,0))),process.TotCols)
            For i=1 To writer.Blocks.Count-1
                Assert.IsTrue(writer.Blocks(i).StartRow>writer.Blocks(i-1).StartRow)
            Next
        End Using
    End Sub
End Class
