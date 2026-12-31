Option Strict On
Imports BESHStatNG.Core
Imports System
Imports System.Linq
Imports System.Globalization
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Core.AppInfrastructure, BESHStatNG.AppInfrastructure
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass> <DoNotParallelize>
Public Class KolmogorovSmirnovNormalityAdapterTests
    <DataTestMethod> <DataRow("en-US")> <DataRow("sk-SK")>
    Public Sub DesignerDefaultOffModesCultureAndEffectiveAlpha(culture As String)
        Dim oldCulture=CultureInfo.CurrentCulture,oldAlpha=AppGlobals.DefaultAlpha
        Try
            CultureInfo.CurrentCulture=CultureInfo.GetCultureInfo(culture) : CoreServices.AnalysisDefaults.DefaultAlpha=0.01
            Using form As New UibyID(HelpTopic.NormalityTests)
                Assert.IsFalse(form.ckKolmogorovSmirnov.Checked) : Assert.IsNull(form.ReadKsOptions())
                Assert.AreEqual(0,form.cmbKsNullMode.SelectedIndex) : Assert.AreEqual(1,form.cmbKsReplicates.SelectedIndex)
                form.ckKolmogorovSmirnov.Checked=True
                Assert.IsFalse(form.txtKsMean.Enabled) : Assert.IsTrue(form.cmbKsReplicates.Enabled)
                form.cmbKsNullMode.SelectedIndex=1
                form.txtKsMean.Text=1.5.ToString(CultureInfo.CurrentCulture) : form.txtKsStandardDeviation.Text=2.5.ToString(CultureInfo.CurrentCulture)
                Dim selected=form.ReadKsOptions()
                Assert.AreEqual(1.5,selected.Mean) : Assert.AreEqual(2.5,selected.StandardDeviation) : Assert.IsFalse(form.cmbKsReplicates.Enabled)
                Dim prepared=form.PrepareNormalityKolmogorovSmirnovNormality(New MultiGroupsUnpairedData With {.X={New Double(){1,2,3,4,5,6}},.varNames={"X"}})
                Assert.AreEqual(AppGlobals.DefaultAlpha,prepared.Computation.KolmogorovSmirnov(0).Statistic.Alpha)
                StringAssert.Contains(form.lblKsAlpha.Text,AppGlobals.DefaultAlpha.ToString(CultureInfo.CurrentCulture))
                form.txtKsMean.Text="not a number"
                Assert.IsTrue(Double.IsNaN(form.ReadKsOptions().Mean))
            End Using
            Using form As New UibyID(HelpTopic.NormalPlot)
                Assert.IsNull(form.ReadKsOptions()) : Assert.IsFalse(form.grpKolmogorovSmirnov.Visible)
            End Using
        Finally
            CultureInfo.CurrentCulture=oldCulture : CoreServices.AnalysisDefaults.DefaultAlpha=oldAlpha
        End Try
    End Sub
    <DataTestMethod> <DataRow(True,True)> <DataRow(True,False)> <DataRow(False,True)> <DataRow(False,False)>
    Public Sub ActualGroupedAcquisitionPreservesOriginalKsSamplesAndSources(wide As Boolean,bounded As Boolean)
        Using form As New UibyID(HelpTopic.NormalityTests)
            form.ckKolmogorovSmirnov.Checked=True : form.cmbKsNullMode.SelectedIndex=1
            form.ckDescriptiveStatistics_Normality.Checked=False : form.ckBoxPlot_Normality.Checked=False
            form.optByColumn.Checked=wide : form.optByID.Checked=Not wide
            form.OptionalChartLifecycle=Function() New WindowsDocumentLifecycle
            Dim reader As New MannWhitneyChartAdapterTests.BoundedReader
            reader.Put(1,1,If(wide,"A","Group")) : reader.Put(1,2,If(wide,"B","Value"))
            Dim first={7.0,1,5,2,4,3},second={15.0,12,16,11,14,13}
            For i=0 To 5
                reader.Put(i+2,1,If(wide,CType(first(i),Object),"A")) : reader.Put(i+2,2,If(wide,second(i),first(i)))
                If Not wide Then reader.Put(i+8,1,"B") : reader.Put(i+8,2,second(i))
            Next
            form.GroupedRangeReader=reader
            form.RefEdit1.txtAddress.Text="'Sheet7'!" & If(bounded,"A1:A13","A:A")
            form.RefEdit2.txtAddress.Text="'Sheet7'!" & If(wide,If(bounded,"A1:B7","A:B"),If(bounded,"B1:B13","B:B"))
            Using guard=form.BeginOptionalChartRun()
                Dim errorText="",data=form.getDataMultipleGroups(errorText)
                Assert.AreEqual("",errorText)
                Dim prepared=form.PrepareNormalityKolmogorovSmirnovNormality(data),ks=prepared.Computation.KolmogorovSmirnov
                CollectionAssert.AreEqual(first,ks(0).Statistic.OriginalValues) : CollectionAssert.AreEqual(second,ks(1).Statistic.OriginalValues)
                Assert.AreEqual(2,ks.Count) : Assert.IsTrue(ks.All(Function(g) g.Sources.Count=g.N))
                Assert.IsTrue(ks(0).Sources.All(Function(s) s.WorksheetRow>0))
                form.txtKsMean.Text="9"
                Assert.ThrowsException(Of DocumentLifecycleException)(Sub() guard.EnsureCurrent())
            End Using
        End Using
    End Sub
    <DataTestMethod>
    <DataRow(True,True,False)> <DataRow(True,False,False)> <DataRow(False,True,False)> <DataRow(False,False,False)>
    <DataRow(True,True,True)> <DataRow(True,False,True)> <DataRow(False,True,True)> <DataRow(False,False,True)>
    Public Sub TiedMixedGroupsThroughActualWindowsAdmissionAndOptions(wide As Boolean,bounded As Boolean,fixed As Boolean)
        Using form As New UibyID(HelpTopic.NormalityTests)
            form.ckKolmogorovSmirnov.Checked=True : form.cmbKsReplicates.SelectedIndex=0
            form.cmbKsNullMode.SelectedIndex=If(fixed,1,0)
            form.txtKsMean.Text="6" : form.txtKsStandardDeviation.Text="10"
            form.ckDescriptiveStatistics_Normality.Checked=False : form.ckBoxPlot_Normality.Checked=True
            form.optByColumn.Checked=wide : form.optByID.Checked=Not wide
            form.OptionalChartLifecycle=Function() New WindowsDocumentLifecycle
            Dim reader As New MannWhitneyChartAdapterTests.BoundedReader
            Dim samples={New Double(){1,1,2,3,4,5},New Double(){7,7,7,7,7,7},New Double(){10,11,12,13,14,15}}
            If wide Then
                For g=0 To 2
                    reader.Put(1,g+1,"Sample" & g)
                    For i=0 To 5 : reader.Put(i+2,g+1,samples(g)(i)) : Next
                Next
            Else
                reader.Put(1,1,"Group") : reader.Put(1,2,"Value")
                For g=0 To 2 : For i=0 To 5
                    reader.Put(g*6+i+2,1,"Sample" & g) : reader.Put(g*6+i+2,2,samples(g)(i))
                Next : Next
            End If
            form.GroupedRangeReader=reader
            form.RefEdit1.txtAddress.Text="'Sheet7'!" & If(bounded,"A1:A19","A:A")
            form.RefEdit2.txtAddress.Text="'Sheet7'!" & If(wide,If(bounded,"A1:C7","A:C"),If(bounded,"B1:B19","B:B"))
            Using guard=form.BeginOptionalChartRun()
                Dim errorText="",data=form.getDataMultipleGroups(errorText)
                Assert.AreEqual("",errorText)
                Dim prepared=form.PrepareNormalityKolmogorovSmirnovNormality(data),groups=prepared.Computation.KolmogorovSmirnov
                Assert.IsTrue(prepared.Computation.Success) : Assert.AreEqual(3,groups.Count)
                Assert.IsTrue(groups(0).PValue.HasValue AndAlso groups(0).Statistic.HasTies)
                Assert.AreEqual(fixed,groups(1).PValue.HasValue) : Assert.IsTrue(groups(2).PValue.HasValue)
                StringAssert.Contains(groups(0).Diagnostic,"unrounded continuous reference")
                StringAssert.Contains(groups(0).CalibrationMethod,"Approximate")
                For g=0 To 2
                    CollectionAssert.AreEqual(samples(g),data.X(g))
                    Assert.AreEqual("group-" & (g+1),groups(g).GroupId)
                    Assert.AreEqual(6,groups(g).Sources.Count)
                    Assert.IsTrue(groups(g).Sources.All(Function(s) s.WorksheetRow>0))
                Next
                Dim charts=KolmogorovSmirnovChartPreparation.Prepare(groups)
                StringAssert.Contains(charts.Specs(0).Title,"p (approx.; ties)=")
                guard.EnsureCurrent()
            End Using
        End Using
    End Sub
End Class
