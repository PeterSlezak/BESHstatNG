Option Strict On
Imports BESHStatNG.Core
Imports System
Imports System.Linq
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Core.AppInfrastructure, BESHStatNG.AppInfrastructure
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class GrubbsAdmissionTests
    <DataTestMethod>
    <DataRow(True,True,False)> <DataRow(True,False,False)> <DataRow(False,True,False)> <DataRow(False,False,False)>
    <DataRow(True,True,True)> <DataRow(True,False,True)> <DataRow(False,True,True)> <DataRow(False,False,True)>
    Public Sub ActualAdmissionRetainsMissingRowsPhysicalIdentityAndStoredCalculation(wide As Boolean,bounded As Boolean,supplements As Boolean)
        Using form As New UibyID(HelpTopic.UnivariateOutliers)
            form.optGrubbs.Checked=True : form.optRosner.Checked=False
            form.ckDescriptive_Outliers.Checked=supplements : form.ckBoxPlot_Outliers.Checked=supplements
            form.optByColumn.Checked=wide : form.optByID.Checked=Not wide
            form.OptionalChartLifecycle61=Function() New WindowsDocumentLifecycle()
            Dim reader As New MannWhitney59AdapterTests.BoundedReader
            reader.Put(20,3,If(wide,"A","Group")) : reader.Put(20,4,If(wide,"B","Value"))
            Dim rows={21,22,24,25,26},first As Double()={50,10,12,11,13},second As Double()={-50,10,12,11,13}
            For i=0 To 4
                reader.Put(rows(i),3,If(wide,CType(first(i),Object),"A"))
                reader.Put(rows(i),4,If(wide,second(i),first(i)))
                If Not wide Then reader.Put(rows(i)+7,3,"B") : reader.Put(rows(i)+7,4,second(i))
            Next
            If Not wide Then reader.Put(23,3,"A") : reader.Put(30,3,"B")
            form.GroupedRangeReader55=reader
            form.RefEdit1.txtAddress.Text="'Shifted'!" & If(bounded,"C20:C33","C:C")
            form.RefEdit2.txtAddress.Text="'Shifted'!" & If(wide,If(bounded,"C20:D33","C:D"),If(bounded,"D20:D33","D:D"))
            Using guard=form.BeginOptionalChartRun61()
                Dim message="",data=form.getDataMultipleGroups(message)
                Assert.AreEqual("",message)
                Dim prepared=form.PrepareGrubbs(data),groups=prepared.Computation.GrubbsResults
                Assert.AreEqual(2,groups.Count)
                For g=0 To 1
                    Dim group=groups(g),plot=group.PreparePlot()
                    Assert.AreSame(group.Result,plot.Result)
                    CollectionAssert.AreEqual(If(g=0,first,second),group.Result.Values)
                    Assert.AreEqual(0,group.Result.SelectedIndex.Value)
                    Assert.AreEqual(5,group.Sources.Count)
                    Dim source=group.Sources.Single(Function(s) s.ObservationIndex=0)
                    Assert.AreEqual(If(g=1 AndAlso Not wide,28,21),source.WorksheetRow)
                    Assert.AreEqual(If(wide,3+g,4),source.WorksheetColumn)
                    Assert.IsTrue(plot.Available,plot.Diagnostic)
                    Assert.AreEqual(group.Result.ObservedStatistic,CDbl(prepared.Tables(0).returnSelf()(3,g+1)))
                Next
                Assert.AreEqual(supplements,prepared.Box IsNot Nothing)
                form.RefEdit2.txtAddress.Text="'Other'!D:D"
                Assert.ThrowsException(Of DocumentLifecycleException)(Sub() guard.EnsureCurrent())
            End Using
        End Using
    End Sub
End Class
