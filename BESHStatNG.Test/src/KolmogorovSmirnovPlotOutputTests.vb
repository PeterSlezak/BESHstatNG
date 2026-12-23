Option Strict On
Imports BESHStatNG.Core
Imports System
Imports System.Linq
Imports System.Collections.Generic
Imports System.Reflection
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Core.AppInfrastructure, BESHStatNG.AppInfrastructure
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class KolmogorovSmirnovPlotOutputTests
    Private Class Owned
        Friend Id As String
        Friend Deleted As Boolean
    End Class
    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub ShippingBatchCreatesAllBeforeWriteThenMovesSameIdentities(box As Boolean)
        Dim prepared=KolmogorovSmirnovChartPreparation.Prepare(KolmogorovSmirnovChartPreparationTests.Groups(3)),events As New List(Of String),owned As New List(Of Owned),postFitLeft=320.0
        Using guard As New OptionalChartInputGuard(New WindowsDocumentLifecycle,Function() True)
            KolmogorovSmirnovChartOutput.Execute(guard,prepared,Function() True,Function(spec,index)
                Assert.AreEqual(index,owned.Count) : Assert.IsFalse(events.Contains("write"))
                Dim chart As New Owned With {.Id=spec.GroupId} : owned.Add(chart) : events.Add("create " & chart.Id) : Return chart
            End Function,Sub()
                Assert.AreEqual(3,owned.Count) : events.Add("write") : postFitLeft=777.0
            End Sub,If(box,DirectCast(Function()
                events.Add("box") : Return 1600.0
            End Function,Func(Of Double)),Nothing),Function() 1000.0,Function(chart,top)
                Dim index=owned.IndexOf(chart)
                Assert.IsTrue(index>=0) : Assert.AreEqual(777.0,postFitLeft)
                Assert.AreEqual(If(box,1624.0,1024.0)+index*484.0,top)
                events.Add("move " & chart.Id) : Return top+460
            End Function,Sub(chart) chart.Deleted=True,Sub(ex) Assert.Fail(ex.ToString()))
        End Using
        CollectionAssert.AreEqual(If(box,New String(){"create group-1","create group-2","create group-3","write","box","move group-1","move group-2","move group-3"},New String(){"create group-1","create group-2","create group-3","write","move group-1","move group-2","move group-3"}),events.ToArray())
        Assert.IsTrue(owned.All(Function(c) Not c.Deleted))
        Capture("success-box-" & box.ToString(),events)
        Dim run=GetType(UibyID).GetMethod("RunNormalityKolmogorovSmirnovNormality",BindingFlags.Instance Or BindingFlags.NonPublic)
        Assert.IsTrue(Calls(run,"PublishWorksheetTables"))
        Assert.IsFalse(Calls(run,"AcquireWriter"))
    End Sub
    <DataTestMethod> <DataRow("decline")> <DataRow("create-second")> <DataRow("write")> <DataRow("box")> <DataRow("move-second")> <DataRow("retire-create")> <DataRow("retire-write")> <DataRow("retire-box")> <DataRow("retire-move")> <DataRow("cancel-create")> <DataRow("cancel-move")>
    Public Sub OwnedBatchFaultsPreserveReportsOtherChartsAndDistinctRetirement(mode As String)
        Dim events As New List(Of String),prepared=KolmogorovSmirnovChartPreparation.Prepare(KolmogorovSmirnovChartPreparationTests.Groups(3)),items As New List(Of Owned),preexisting As New Owned,current=True,wrote=False,notices=0,caught As Exception=Nothing
        Using guard As New OptionalChartInputGuard(New WindowsDocumentLifecycle,Function() current)
            Try
                KolmogorovSmirnovChartOutput.Execute(guard,prepared,Function() mode<>"decline",Function(spec,index)
                    events.Add("create " & index)
                    If mode="create-second" AndAlso index=1 Then Throw New InvalidOperationException("create")
                    If mode="cancel-create" Then Throw New OperationCanceledException()
                    Dim item As New Owned With {.Id=spec.GroupId} : items.Add(item)
                    If mode="retire-create" Then current=False
                    Return item
                End Function,Sub()
                    events.Add("write")
                    If mode="write" Then Throw New InvalidOperationException("write")
                    wrote=True
                    If mode="retire-write" Then current=False
                End Sub,Function()
                    events.Add("box")
                    If mode="box" Then Throw New InvalidOperationException("box")
                    If mode="retire-box" Then current=False
                    Return 200.0
                End Function,Function() 250.0,Function(item,top)
                    events.Add("move " & item.Id)
                    If mode="move-second" AndAlso item.Id="group-2" Then Throw New InvalidOperationException("move")
                    If mode="cancel-move" Then Throw New OperationCanceledException()
                    If mode="retire-move" Then current=False
                    Return top+460
                End Function,Sub(item)
                    Assert.AreNotSame(preexisting,item) : item.Deleted=True : events.Add("delete " & item.Id)
                End Sub,Sub(ex)
                    notices+=1 : Assert.IsTrue(wrote) : Assert.IsTrue(items.All(Function(c) c.Deleted)) : events.Add("notice")
                End Sub)
            Catch ex As Exception
                caught=ex
            End Try
        End Using
        Assert.IsFalse(preexisting.Deleted) : Assert.IsTrue(items.All(Function(c) c.Deleted)) : Assert.IsTrue(notices<=1)
        If mode="decline" Then Assert.AreEqual(0,events.Count) : Assert.IsNull(caught)
        If mode="create-second" OrElse mode="move-second" Then Assert.AreEqual(1,notices) : Assert.IsNull(caught)
        If mode="write" OrElse mode="box" Then Assert.IsInstanceOfType(caught,GetType(InvalidOperationException)) : Assert.AreEqual(0,notices)
        If mode.StartsWith("retire",StringComparison.Ordinal) Then Assert.IsInstanceOfType(caught,GetType(DocumentLifecycleException)) : Assert.AreEqual(0,notices)
        If mode.StartsWith("cancel",StringComparison.Ordinal) Then Assert.IsInstanceOfType(caught,GetType(OperationCanceledException)) : Assert.AreEqual(0,notices)
        Capture("fault-" & mode,events)
    End Sub
    <TestMethod>
    Public Sub UnavailableGeometryNoticeIsDeferredAndDeclineNeverClaimsTables()
        Dim input As New AssumptionReportInput({New Double(){2,2,2,2}},{"constant"})
        Dim charts=KolmogorovSmirnovChartPreparation.Prepare(KolmogorovSmirnovNormalityPreparation.Prepare(input,New KolmogorovSmirnovNormalityOptions(replicates:=1999),0.05))
        For Each approved In {False,True}
            Dim wrote=False,notice=0,box=0
            KolmogorovSmirnovChartOutput.Execute(Of Owned)(Nothing,charts,Function() approved,Function(spec,index)
                Assert.Fail("Unavailable must not reach native factory") : Return Nothing
            End Function,Sub() wrote=True,Function()
                box+=1 : Return 100.0
            End Function,Function() 200.0,Function(item,top)
                Assert.Fail("No chart to move") : Return 0.0
            End Function,Sub(item) Assert.Fail("No chart to delete"),Sub(ex)
                Assert.IsTrue(wrote) : Assert.AreEqual(1,box) : notice+=1
            End Sub)
            Assert.AreEqual(approved,wrote) : Assert.AreEqual(If(approved,1,0),notice)
        Next
    End Sub
    <TestMethod>
    Public Sub PartialGeometryKeepsCompletedChartsAndOneHonestNotice()
        Dim input As New AssumptionReportInput({New Double(){2,2,2,2},New Double(){1,2,3,4,5,6}},{"constant","valid"})
        Dim charts=KolmogorovSmirnovChartPreparation.Prepare(KolmogorovSmirnovNormalityPreparation.Prepare(input,New KolmogorovSmirnovNormalityOptions(replicates:=1999),0.05))
        Dim item As New Owned,created=0,moved=0,wrote=False,notices=0
        KolmogorovSmirnovChartOutput.Execute(Nothing,charts,Function() True,Function(spec,index)
            Assert.AreEqual("group-2",spec.GroupId) : created+=1 : Return item
        End Function,Sub() wrote=True,Nothing,Function() 200.0,Function(actual,top)
            Assert.AreSame(item,actual) : moved+=1 : Return top+460
        End Function,Sub(actual) actual.Deleted=True,Sub(ex)
            Assert.IsTrue(wrote) : Assert.AreEqual(1,moved) : Assert.IsFalse(item.Deleted) : notices+=1
        End Sub)
        Assert.AreEqual(1,created) : Assert.AreEqual(1,notices) : Assert.IsFalse(item.Deleted)
    End Sub
    <DataTestMethod> <DataRow(True,True)> <DataRow(True,False)> <DataRow(False,True)> <DataRow(False,False)>
    Public Sub RealPreparedGroupsFlowThroughOwnedOutputForLayoutsBoundsAndDestinations(wide As Boolean,bounded As Boolean)
        For Each withBox In {False,True}
            For Each destination In {0,1}
                Using form As New UibyID(HelpTopic.NormalityTests)
                    form.ckKolmogorovSmirnov.Checked=True : form.cmbKsNullMode.SelectedIndex=1
                    form.txtKsMean.Text="8" : form.txtKsStandardDeviation.Text="10"
                    form.ckDescriptiveStatistics.Checked=False : form.ckBoxPlot.Checked=withBox
                    form.optByColumn.Checked=wide : form.optByID.Checked=Not wide
                    form.optOutputRange.Checked=destination=0 : form.optWorksheet.Checked=destination=1
                    form.OptionalChartLifecycle=Function() New WindowsDocumentLifecycle
                    Dim reader As New MannWhitneyChartAdapterTests.BoundedReader
                    reader.Put(1,1,If(wide,"A","Group")) : reader.Put(1,2,If(wide,"B","Value"))
                    For i=0 To 5
                        reader.Put(i+2,1,If(wide,CType(CDbl(i+1),Object),"A")) : reader.Put(i+2,2,If(wide,CDbl(i+11),CDbl(i+1)))
                        If Not wide Then reader.Put(i+8,1,"B") : reader.Put(i+8,2,CDbl(i+11))
                    Next
                    form.GroupedRangeReader=reader
                    form.RefEdit1.txtAddress.Text="'Sheet7'!" & If(bounded,"A1:A13","A:A")
                    form.RefEdit2.txtAddress.Text="'Sheet7'!" & If(wide,If(bounded,"A1:B7","A:B"),If(bounded,"B1:B13","B:B"))
                    Using guard=form.BeginOptionalChartRun()
                        Dim message="",data=form.getDataMultipleGroups(message),prepared=form.PrepareNormalityKolmogorovSmirnovNormality(data),charts=KolmogorovSmirnovChartPreparation.Prepare(prepared.Computation.KolmogorovSmirnov)
                        Assert.AreEqual("",message) : Assert.AreEqual(2,charts.Specs.Count) : Assert.IsFalse(charts.HasUnavailable)
                        Assert.AreEqual(withBox,prepared.Box IsNot Nothing)
                        guard.FreezeInput()
                        Dim target="",writes=0,creates=0,moves=0,boxCalls=0,postFitLeft=If(destination=0,320.0,0.0)
                        OptionalChartOutput.AcquireTarget(form.SelectedOptionalDestination(),Sub() Assert.Fail("Unexpected workbook"),Sub() target="new worksheet",Sub() target="explicit origin")
                        KolmogorovSmirnovChartOutput.Execute(guard,charts,Function() True,Function(spec,index)
                            Assert.AreEqual(If(destination=0,"explicit origin","new worksheet"),target)
                            Assert.AreEqual(0,writes) : Assert.AreEqual(0,boxCalls) : creates+=1
                            Assert.AreEqual(6,spec.Statistic.N) : Return New Owned With {.Id=spec.GroupId}
                        End Function,Sub()
                            Assert.AreEqual(2,creates) : writes+=1 : postFitLeft=777
                        End Sub,If(withBox,DirectCast(Function()
                            boxCalls+=1 : Return 1600.0
                        End Function,Func(Of Double)),Nothing),Function() 1000.0,Function(item,top)
                            Assert.AreEqual(1,writes) : Assert.AreEqual(777.0,postFitLeft)
                            Assert.AreEqual(If(withBox,1624.0,1024.0)+moves*484,top) : moves+=1 : Return top+460
                        End Function,Sub(item) Assert.Fail("Completed chart discarded"),Sub(ex) Assert.Fail(ex.ToString()))
                        Assert.AreEqual(2,creates) : Assert.AreEqual(2,moves) : Assert.AreEqual(1,writes) : Assert.AreEqual(If(withBox,1,0),boxCalls)
                    End Using
                End Using
            Next
        Next
    End Sub
    Private Shared Sub Capture(id As String,events As IEnumerable(Of String))
        Dim folder=Environment.GetEnvironmentVariable("BESH_5961_CAPTURE")
        If String.IsNullOrEmpty(folder) Then Return
        IO.Directory.CreateDirectory(folder) : IO.File.WriteAllLines(IO.Path.Combine(folder,"KS64-" & id & ".txt"),events)
    End Sub
    Private Shared Function Calls(method As MethodBase,name As String) As Boolean
        Dim bytes=method.GetMethodBody().GetILAsByteArray()
        For i=0 To bytes.Length-5
            If bytes(i)<>&H28 AndAlso bytes(i)<>&H6F Then Continue For
            Try
                Dim member=method.Module.ResolveMethod(BitConverter.ToInt32(bytes,i+1))
                If member.Name=name Then Return True
            Catch ex As ArgumentException
            End Try
        Next
        Return False
    End Function
End Class
