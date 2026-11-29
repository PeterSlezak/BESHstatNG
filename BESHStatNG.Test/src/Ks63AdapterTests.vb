Option Strict On
Imports System
Imports System.Linq
Imports System.Globalization
Imports BESHStatNG.ExcelCommon
Imports BESHStatNG.AppInfrastructure
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass> <DoNotParallelize>
Public Class Ks63AdapterTests
    <DataTestMethod> <DataRow("en-US")> <DataRow("sk-SK")>
    Public Sub DesignerDefaultOffModesCultureAndEffectiveAlpha(culture As String)
        Dim oldCulture=CultureInfo.CurrentCulture,oldAlpha=AppGlobals.DefaultAlpha
        Try
            CultureInfo.CurrentCulture=CultureInfo.GetCultureInfo(culture) : CoreServices.AnalysisDefaults.DefaultAlpha=0.01
            Using form As New UibyID(HelpTopic.NormalityTests)
                Assert.IsFalse(form.ckKolmogorovSmirnov.Checked) : Assert.IsNull(form.ReadKsOptions63())
                Assert.AreEqual(0,form.cmbKsNullMode.SelectedIndex) : Assert.AreEqual(1,form.cmbKsReplicates.SelectedIndex)
                form.ckKolmogorovSmirnov.Checked=True
                Assert.IsFalse(form.txtKsMean.Enabled) : Assert.IsTrue(form.cmbKsReplicates.Enabled)
                form.cmbKsNullMode.SelectedIndex=1
                form.txtKsMean.Text=1.5.ToString(CultureInfo.CurrentCulture) : form.txtKsStandardDeviation.Text=2.5.ToString(CultureInfo.CurrentCulture)
                Dim selected=form.ReadKsOptions63()
                Assert.AreEqual(1.5,selected.Mean) : Assert.AreEqual(2.5,selected.StandardDeviation) : Assert.IsFalse(form.cmbKsReplicates.Enabled)
                Dim prepared=form.PrepareNormalityKs63(New MultiGroupsUnpairedData With {.X={New Double(){1,2,3,4,5,6}},.varNames={"X"}})
                Assert.AreEqual(AppGlobals.DefaultAlpha,prepared.Computation.KolmogorovSmirnov(0).Statistic.Alpha)
                StringAssert.Contains(form.lblKsAlpha.Text,AppGlobals.DefaultAlpha.ToString(CultureInfo.CurrentCulture))
                form.txtKsMean.Text="not a number"
                Assert.IsTrue(Double.IsNaN(form.ReadKsOptions63().Mean))
            End Using
            Using form As New UibyID(HelpTopic.NormalPlot)
                Assert.IsNull(form.ReadKsOptions63()) : Assert.IsFalse(form.grpKolmogorovSmirnov.Visible)
            End Using
        Finally
            CultureInfo.CurrentCulture=oldCulture : CoreServices.AnalysisDefaults.DefaultAlpha=oldAlpha
        End Try
    End Sub
    <DataTestMethod> <DataRow(True,True)> <DataRow(True,False)> <DataRow(False,True)> <DataRow(False,False)>
    Public Sub ActualGroupedAcquisitionPreservesOriginalKsSamplesAndSources(wide As Boolean,bounded As Boolean)
        Using form As New UibyID(HelpTopic.NormalityTests)
            form.ckKolmogorovSmirnov.Checked=True : form.cmbKsNullMode.SelectedIndex=1
            form.ckDescriptiveStatistics.Checked=False : form.ckBoxPlot.Checked=False
            form.optByColumn.Checked=wide : form.optByID.Checked=Not wide
            form.OptionalChartLifecycle61=Function() New WindowsDocumentLifecycle
            Dim reader As New MannWhitney59AdapterTests.BoundedReader
            reader.Put(1,1,If(wide,"A","Group")) : reader.Put(1,2,If(wide,"B","Value"))
            Dim first={7.0,1,5,2,4,3},second={15.0,12,16,11,14,13}
            For i=0 To 5
                reader.Put(i+2,1,If(wide,CType(first(i),Object),"A")) : reader.Put(i+2,2,If(wide,second(i),first(i)))
                If Not wide Then reader.Put(i+8,1,"B") : reader.Put(i+8,2,second(i))
            Next
            form.GroupedRangeReader55=reader
            form.RefEdit1.txtAddress.Text="'Sheet7'!" & If(bounded,"A1:A13","A:A")
            form.RefEdit2.txtAddress.Text="'Sheet7'!" & If(wide,If(bounded,"A1:B7","A:B"),If(bounded,"B1:B13","B:B"))
            Using guard=form.BeginOptionalChartRun61()
                Dim errorText="",data=form.getDataMultipleGroups(errorText)
                Assert.AreEqual("",errorText)
                Dim prepared=form.PrepareNormalityKs63(data),ks=prepared.Computation.KolmogorovSmirnov
                CollectionAssert.AreEqual(first,ks(0).Statistic.OriginalValues) : CollectionAssert.AreEqual(second,ks(1).Statistic.OriginalValues)
                Assert.AreEqual(2,ks.Count) : Assert.IsTrue(ks.All(Function(g) g.Sources.Count=g.N))
                Assert.IsTrue(ks(0).Sources.All(Function(s) s.WorksheetRow>0))
                form.txtKsMean.Text="9"
                Assert.ThrowsException(Of DocumentLifecycleException)(Sub() guard.EnsureCurrent())
            End Using
        End Using
    End Sub
End Class
